import os, json, sqlite3, uuid, io, re
from pathlib import Path
from datetime import datetime
from typing import Optional
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from docx import Document
from openai import OpenAI

BASE=Path(__file__).resolve().parent
DATA=Path(os.getenv('DATA_DIR',str(BASE/'data')))
DATA.mkdir(parents=True,exist_ok=True)
DB=DATA/'hub.db'
app=FastAPI(title='AI Job Hub')
app.mount('/static',StaticFiles(directory=BASE/'static'),name='static')

def db():
 c=sqlite3.connect(DB);c.row_factory=sqlite3.Row;return c
with db() as c:
 c.execute('CREATE TABLE IF NOT EXISTS applications (id TEXT PRIMARY KEY,company TEXT NOT NULL,role TEXT NOT NULL,city TEXT DEFAULT "",channel TEXT DEFAULT "",status TEXT DEFAULT "待投递",applied_at TEXT DEFAULT "",notes TEXT DEFAULT "",jd TEXT DEFAULT "",created_at TEXT NOT NULL)')
 c.execute('CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY,value TEXT NOT NULL)')

@app.get('/')
def home():return FileResponse(BASE/'static'/'index.html')

class Application(BaseModel):
 company:str;role:str;city:str='';channel:str='';status:str='待投递';applied_at:str='';notes:str='';jd:str=''
def ensure_application_links(c):
    columns={r['name'] for r in c.execute('PRAGMA table_info(applications)')}
    for name in ('workspace_id','resume_filename','resume_exported_at','resume_export_id'):
        if name not in columns:
            c.execute(f'ALTER TABLE applications ADD COLUMN {name} TEXT DEFAULT ""')
    c.execute('CREATE TABLE IF NOT EXISTS resume_export_files (id TEXT PRIMARY KEY, application_id TEXT NOT NULL, workspace_id TEXT NOT NULL, filename TEXT NOT NULL, content BLOB NOT NULL, created_at TEXT NOT NULL)')
    c.execute('CREATE INDEX IF NOT EXISTS idx_resume_export_app ON resume_export_files(application_id,created_at)')

@app.get('/api/applications')
def applications():
 with db() as c:
        ensure_application_links(c)
        return [dict(r) for r in c.execute('SELECT * FROM applications ORDER BY created_at DESC')]
@app.post('/api/applications')
def add_application(a:Application):
 id=str(uuid.uuid4());created=datetime.now().isoformat(timespec='seconds')
 with db() as c:c.execute('INSERT INTO applications VALUES (?,?,?,?,?,?,?,?,?,?)',(id,a.company,a.role,a.city,a.channel,a.status,a.applied_at,a.notes,a.jd,created))
 return {'id':id}
@app.put('/api/applications/{id}')
def update_application(id:str,a:Application):
 with db() as c:
  cur=c.execute('UPDATE applications SET company=?,role=?,city=?,channel=?,status=?,applied_at=?,notes=?,jd=? WHERE id=?',(a.company,a.role,a.city,a.channel,a.status,a.applied_at,a.notes,a.jd,id))
  if not cur.rowcount:raise HTTPException(404,'记录不存在')
 return {'ok':True}
@app.delete('/api/applications/{id}')
def delete_application(id:str):
 with db() as c:
        ensure_application_links(c)
        c.execute('DELETE FROM resume_export_files WHERE application_id=?',(id,))
        c.execute('DELETE FROM applications WHERE id=?',(id,))
 return {'ok':True}

@app.post('/api/template')
async def upload_template(file:UploadFile=File(...)):
 if not file.filename.lower().endswith('.docx'):raise HTTPException(400,'请上传.docx文件')
 content=await file.read()
 if len(content)>5*1024*1024:raise HTTPException(400,'文件超过5MB')
 try:doc=Document(io.BytesIO(content))
 except Exception:raise HTTPException(400,'Word文件无法解析')
 (DATA/'template.docx').write_bytes(content)
 placeholders=sorted(set(re.findall(r'\{\{([A-Z0-9_]+)\}\}', '\n'.join(p.text for p in doc.paragraphs)+'\n'+'\n'.join(cell.text for t in doc.tables for row in t.rows for cell in row.cells))))
 with db() as c:c.execute('INSERT OR REPLACE INTO settings VALUES (?,?)',('template_name',file.filename))
 return {'name':file.filename,'placeholders':placeholders,'template_ready':bool(placeholders)}
@app.get('/api/template')
def template_info():
 with db() as c:r=c.execute('SELECT value FROM settings WHERE key="template_name"').fetchone()
 return {'name':r['value'] if r else None,'exists':(DATA/'template.docx').exists()}

class AnalyzeRequest(BaseModel):
 jd:str;experience:str=''
SYSTEM='''你是严谨的中文求职顾问。目标方向：Marketing、内容营销、海外GTM、用户/产品运营、营销项目管理。警惕纯销售、纯数据分析、订单交付/供应链主导岗位。只根据用户提供的JD和经历判断，不能编造经历或量化数据。不要把主观评分称为录用概率。输出JSON对象，字段为: company, role, recommendation(优先投递/可以投递/谨慎投递/不建议投递), score(0-100的主观匹配分), keywords(字符串数组), strengths(字符串数组), gaps(字符串数组), risks(字符串数组), resume_summary(针对该JD的简历概要，不能杜撰), resume_bullets(字符串数组，必须仅基于已提供经历，否则为空), rationale(字符串)。''' 
@app.post('/api/analyze')
def analyze(req:AnalyzeRequest):
 if not os.getenv('OPENAI_API_KEY'):raise HTTPException(503,'尚未配置OPENAI_API_KEY，JD分析暂不可用')
 if len(req.jd.strip())<30:raise HTTPException(400,'请粘贴至少30字的岗位JD')
 try:
  client=OpenAI()
  res=client.chat.completions.create(model=os.getenv('OPENAI_MODEL','gpt-4o-mini'),temperature=0.2,response_format={'type':'json_object'},messages=[{'role':'system','content':SYSTEM},{'role':'user','content':f'岗位JD：\n{req.jd[:16000]}\n\n我的真实经历：\n{req.experience[:16000]}'}])
  return json.loads(res.choices[0].message.content)
 except Exception as e:raise HTTPException(502,f'AI分析失败：{str(e)[:250]}')

class ExportRequest(BaseModel):
 fields:dict[str,str];filename:str='定制简历.docx'

def replace_in_paragraph(p,fields):
 # Preserve run formatting when placeholders fit within one run; cross-run placeholders use first run's style.
 text=''.join(r.text for r in p.runs)
 if not text or '{{' not in text:return
 new=text
 for k,v in fields.items():new=new.replace('{{'+k+'}}',str(v))
 if new==text:return
 if len(p.runs)==1:p.runs[0].text=new;return
 # Map each placeholder across runs; keep unaffected run text and formatting.
 for k,v in fields.items():
  needle='{{'+k+'}}'
  while needle in ''.join(r.text for r in p.runs):
   combined=''.join(r.text for r in p.runs);start=combined.index(needle);end=start+len(needle)
   offsets=[];pos=0
   for r in p.runs:offsets.append((pos,pos+len(r.text)));pos+=len(r.text)
   hits=[i for i,(a,b) in enumerate(offsets) if a<end and b>start]
   if not hits:break
   first=hits[0]
   for i in hits:
    a,b=offsets[i];r=p.runs[i]
    if i==first:r.text=r.text[:max(0,start-a)]+str(v)+(r.text[max(0,end-a):] if end<=b else '')
    else:r.text=r.text[max(0,end-a):] if end<b else ''

def walk(doc):
 for p in doc.paragraphs:yield p
 for t in doc.tables:
  for row in t.rows:
   for cell in row.cells:
    for p in cell.paragraphs:yield p
 for section in doc.sections:
  for part in [section.header,section.footer]:
   for p in part.paragraphs:yield p

@app.post('/api/export')
def export(req:ExportRequest):
 path=DATA/'template.docx'
 if not path.exists():raise HTTPException(400,'请先上传Word模板')
 if not req.fields:raise HTTPException(400,'请填写至少一个占位符')
 doc=Document(path)
 for p in walk(doc):replace_in_paragraph(p,req.fields)
 out=io.BytesIO();doc.save(out);out.seek(0)
 name=re.sub(r'[^\w\u4e00-\u9fff.-]','_',req.filename)
 if not name.endswith('.docx'):name+='.docx'
 from urllib.parse import quote
 return StreamingResponse(out,media_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document',headers={'Content-Disposition':"attachment; filename*=UTF-8''"+quote(name)})


# Review workspaces: independent versions, automatic snapshots, legacy migration.
class WorkspacePayload(BaseModel):
    name: str = '未命名岗位'
    data: dict

class VersionCreate(BaseModel):
    name: str = '新岗位简历'
    source_id: Optional[str] = None

class VersionRename(BaseModel):
    name: str


def ensure_workspace_tables(c):
    c.execute('CREATE TABLE IF NOT EXISTS review_workspaces (id TEXT PRIMARY KEY, name TEXT NOT NULL, data TEXT NOT NULL, updated_at TEXT NOT NULL)')
    c.execute('CREATE TABLE IF NOT EXISTS review_snapshots (id TEXT PRIMARY KEY, workspace_id TEXT NOT NULL, name TEXT NOT NULL, data TEXT NOT NULL, created_at TEXT NOT NULL, reason TEXT NOT NULL)')


def get_version(c, version_id):
    ensure_workspace_tables(c)
    r=c.execute('SELECT * FROM review_workspaces WHERE id=?',(version_id,)).fetchone()
    if not r:raise HTTPException(404,'简历版本不存在')
    return r


def snapshot(c, r, reason):
    c.execute('INSERT INTO review_snapshots VALUES (?,?,?,?,?,?)', (str(uuid.uuid4()),r['id'],r['name'],r['data'],datetime.now().isoformat(timespec='seconds'),reason))
    # Keep latest 20 snapshots per version.
    c.execute('DELETE FROM review_snapshots WHERE workspace_id=? AND id NOT IN (SELECT id FROM review_snapshots WHERE workspace_id=? ORDER BY rowid DESC LIMIT 20)',(r['id'],r['id']))


@app.get('/api/workspace/versions')
def list_versions():
    with db() as c:
        ensure_workspace_tables(c)
        return [dict(r) for r in c.execute('SELECT id,name,updated_at FROM review_workspaces ORDER BY updated_at DESC')]


@app.post('/api/workspace/versions')
def create_version(payload:VersionCreate):
    name=payload.name.strip()[:120]
    if not name:raise HTTPException(400,'请填写版本名称')
    with db() as c:
        ensure_workspace_tables(c)
        if payload.source_id:
            source=get_version(c,payload.source_id)
            data=source['data']
        else:
            data='{}'
        new_id=str(uuid.uuid4())
        c.execute('INSERT INTO review_workspaces VALUES (?,?,?,?)',(new_id,name,data,datetime.now().isoformat(timespec='seconds')))
    return {'id':new_id,'name':name}


@app.put('/api/workspace/versions/{version_id}/name')
def rename_version(version_id:str,payload:VersionRename):
    name=payload.name.strip()[:120]
    if not name:raise HTTPException(400,'名称不能为空')
    with db() as c:
        r=get_version(c,version_id)
        snapshot(c,r,'重命名前')
        c.execute('UPDATE review_workspaces SET name=? WHERE id=?',(name,version_id))
    return {'ok':True}


@app.delete('/api/workspace/versions/{version_id}')
def delete_version(version_id:str):
    with db() as c:
        r=get_version(c,version_id)
        snapshot(c,r,'删除前')
        c.execute('DELETE FROM review_workspaces WHERE id=?',(version_id,))
    return {'ok':True}


@app.get('/api/workspace')
def get_workspace(version_id:str='default'):
    with db() as c:
        ensure_workspace_tables(c)
        r=c.execute('SELECT * FROM review_workspaces WHERE id=?',(version_id,)).fetchone()
    return {'id':r['id'],'name':r['name'],'data':json.loads(r['data']),'updated_at':r['updated_at']} if r else {'id':version_id,'name':None,'data':None}


@app.put('/api/workspace')
def save_workspace(payload:WorkspacePayload,version_id:str='default'):
    serialized=json.dumps(payload.data,ensure_ascii=False)
    if len(serialized)>250000:raise HTTPException(400,'工作台内容过大')
    now=datetime.now().isoformat(timespec='seconds')
    with db() as c:
        ensure_workspace_tables(c)
        previous=c.execute('SELECT * FROM review_workspaces WHERE id=?',(version_id,)).fetchone()
        if previous and previous['data']!=serialized:snapshot(c,previous,'保存前自动备份')
        c.execute('INSERT OR REPLACE INTO review_workspaces VALUES (?,?,?,?)',(version_id,payload.name[:120],serialized,now))
    return {'ok':True,'updated_at':now}


@app.post('/api/workspace/snapshot')
def create_snapshot(version_id:str='default',reason:str='手动备份'):
    with db() as c:
        r=get_version(c,version_id)
        snapshot(c,r,reason[:80])
    return {'ok':True}


@app.get('/api/workspace/snapshots')
def list_snapshots(version_id:str='default'):
    with db() as c:
        ensure_workspace_tables(c)
        return [dict(r) for r in c.execute('SELECT id,name,created_at,reason FROM review_snapshots WHERE workspace_id=? ORDER BY rowid DESC LIMIT 20',(version_id,))]


@app.post('/api/workspace/snapshots/{snapshot_id}/restore')
def restore_snapshot(snapshot_id:str,version_id:str='default'):
    with db() as c:
        current=get_version(c,version_id)
        old=c.execute('SELECT * FROM review_snapshots WHERE id=? AND workspace_id=?',(snapshot_id,version_id)).fetchone()
        if not old:raise HTTPException(404,'备份不存在')
        snapshot(c,current,'恢复前自动备份')
        c.execute('UPDATE review_workspaces SET name=?,data=?,updated_at=? WHERE id=?',(old['name'],old['data'],datetime.now().isoformat(timespec='seconds'),version_id))
    return {'ok':True}


from word_review_export import build_review_docx

@app.post('/api/workspace/export-word')
def export_review_word(version_id:str='default'):
    master=BASE/'resume_master'/'简历母版.docx'
    if not master.is_file():raise HTTPException(400,'未找到 resume_master/简历母版.docx，请确认母版路径')
    with db() as c:
        r=get_version(c,version_id)
    try: output=build_review_docx(master,json.loads(r['data']))
    except Exception as e:raise HTTPException(422,'为保护母版，导出已停止：'+str(e))
    from urllib.parse import quote
    filename=re.sub(r'[^\w\u4e00-\u9fff.-]','_',r['name'])[:80]+'_审核定制简历.docx'
    return StreamingResponse(output,media_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document',headers={'Content-Disposition':"attachment; filename*=UTF-8''"+quote(filename)})


@app.post('/api/workspace/export-and-record')
def export_and_record(version_id:str='default'):
    """Export current saved workspace and upsert its linked application atomically.

    Existing application status and follow-up fields are never overwritten.
    The exact DOCX bytes are kept for later download.
    """
    master=BASE/'resume_master'/'简历母版.docx'
    if not master.is_file():raise HTTPException(400,'未找到 resume_master/简历母版.docx')
    with db() as c:
        r=get_version(c,version_id)
        payload=json.loads(r['data'])
        company=str(payload.get('meta',{}).get('company','')).strip()
        city=str(payload.get('meta',{}).get('city','')).strip()
        role=r['name'].strip()
        if not company:raise HTTPException(400,'请先填写目标公司并保存草稿')
        if not role:raise HTTPException(400,'请先填写岗位名称并保存草稿')
    try:
        output=build_review_docx(master,payload)
        content=output.getvalue() if hasattr(output,'getvalue') else output.read()
    except Exception as e:raise HTTPException(422,'导出已停止：'+str(e))
    now=datetime.now().isoformat(timespec='seconds')
    filename=re.sub(r'[^\w\u4e00-\u9fff.-]','_',role)[:80]+'_审核定制简历.docx'
    with db() as c:
        ensure_application_links(c)
        old=c.execute('SELECT id FROM applications WHERE workspace_id=? ORDER BY created_at LIMIT 1',(version_id,)).fetchone()
        if old:
            application_id=old['id']
            # Keep any user-entered company/role/city, status, dates, channel and notes unchanged.
        else:
            application_id=str(uuid.uuid4())
            c.execute('INSERT INTO applications (id,company,role,city,channel,status,applied_at,notes,jd,created_at,workspace_id) VALUES (?,?,?,?,?,?,?,?,?,?,?)',
                      (application_id,company,role,city,'','待投递','','','',now,version_id))
        export_id=str(uuid.uuid4())
        c.execute('INSERT INTO resume_export_files VALUES (?,?,?,?,?,?)',(export_id,application_id,version_id,filename,content,now))
        c.execute('UPDATE applications SET resume_filename=?,resume_exported_at=?,resume_export_id=? WHERE id=?',(filename,now,export_id,application_id))
    from urllib.parse import quote
    return StreamingResponse(io.BytesIO(content),media_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document',headers={
        'Content-Disposition':"attachment; filename*=UTF-8''"+quote(filename),
        'X-Application-Id':application_id,
        'X-Application-Action':'updated' if old else 'created',
        'Access-Control-Expose-Headers':'X-Application-Id, X-Application-Action'
    })


@app.get('/api/applications/{application_id}/resume')
def download_application_resume(application_id:str):
    with db() as c:
        ensure_application_links(c)
        row=c.execute('SELECT f.filename,f.content FROM applications a JOIN resume_export_files f ON f.id=a.resume_export_id WHERE a.id=?',(application_id,)).fetchone()
    if not row:raise HTTPException(404,'该投递记录暂无已保存的 Word 简历')
    from urllib.parse import quote
    return StreamingResponse(io.BytesIO(row['content']),media_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document',headers={
        'Content-Disposition':"attachment; filename*=UTF-8''"+quote(row['filename'])})
