# Word export of reviewed workbench, without LLM calls.
import io
from copy import deepcopy
from difflib import SequenceMatcher
from docx import Document
from fastapi import HTTPException

SOURCES={'xqb': ('星桥内容实验室', []), 'expo': ('云湾活动工作室', []), 'ai': ('纸舟渠道分析', []), 'biz': ('微光库存模拟', [])}

def _find(doc,prefix):
 for p in doc.paragraphs:
  if p.text.strip().startswith(prefix):return p
 raise ValueError('母版中找不到经历：'+prefix)

def _block(doc,key):
 p=_find(doc,SOURCES[key][0]);ps=doc.paragraphs;i=next(j for j,q in enumerate(ps) if q._element is p._element)
 if doc.core_properties.identifier == 'ai-job-hub-demo-master':
  end=next((j for j in range(i+1,len(ps)) if ps[j].style.name=='Heading 1' or any(ps[j].text.startswith(v[0]) for v in SOURCES.values())),len(ps))
  return [x._element for x in ps[i:end]]
 # Each experience ends at next known experience title or section boundary.
 endings=[j for j in range(i+1,len(ps)) if any(ps[j].text.strip().startswith(v[0]) for k,v in SOURCES.items() if k!=key)]
 if key in ('expo','xt','xqb'):
  # internship end: before the project section's drawing anchors
  boundary=next((j for j in range(i+1,len(ps)) if ps[j].text.strip().startswith('AI数字营销分析｜')),len(ps))
  # project section drawing is anchored in a blank paragraph preceding first project
  if boundary<len(ps):boundary=max(i+1,boundary-3)
 else:
  boundary=next((j for j in range(i+1,len(ps)) if ps[j].text.strip().startswith('所获奖项：')),len(ps))
  if boundary<len(ps):boundary=max(i+1,boundary-4)
 end=min(endings+[boundary])
 # avoid moving trailing section headings or drawing objects
 while end>i+1 and not ps[end-1].text.strip() and not ps[end-1]._element.xpath('.//wp:anchor'):
  end-=1
 return [x._element for x in ps[i:end]]

def _replace_bullet(p,title,body,bold_ranges=None,bold_edited=False):
 """Retain original formatting for unchanged body text; bold the new title.

 Inserted or substantially rewritten words use normal body formatting rather
 than guessing which new claims deserve emphasis.
 """
 title=title.strip().rstrip('：:').strip()
 body=body.strip()
 if not title or not body:raise ValueError('小标题或正文不能为空')
 if len(title)+len(body)>900:raise ValueError('单条经历超过900字，请精简')
 runs=list(p.runs)
 if not runs:raise ValueError('原段落缺少文本格式')
 original=''.join(r.text for r in runs)
 colon=original.find('：')
 if colon<0:colon=original.find(':')
 if colon<0:raise ValueError('母版条目缺少标题分隔符，停止导出以保护格式')
 original_body=original[colon+1:]
 # Map each original body character to its source run, preserving run styles.
 char_runs=[]
 pos=0
 for r in runs:
  for _ in r.text:
   if pos>colon:char_runs.append(r)
   pos+=1
 assert len(char_runs)==len(original_body)
 # Keep a body font/color template from the first non-bold body run.
 body_template=next((r for r in char_runs if r.bold is not True),runs[-1])
 title_template=next((r for r in runs if r.bold is True),runs[0])
 # Avoid changing an unchanged paragraph at all: preserves every original run.
 if original==title+'：'+body:return
 # Use exact unchanged substrings to transfer bold/color from the master.
 styles=[None]*len(body)
 matcher=SequenceMatcher(None,original_body,body,autojunk=False)
 for old_start,new_start,size in matcher.get_matching_blocks():
  for offset in range(size):
   styles[new_start+offset]=char_runs[old_start+offset]
 # Reuse original paragraph, but create fresh runs with copied formatting.
 # The old runs are cleared rather than deleting non-text objects/drawings.
 for r in runs:r.text=''
 def add(text,template,bold=None):
  if not text:return
  nr=p.add_run(text)
  if template._element.rPr is not None:
   nr._element.insert(0,deepcopy(template._element.rPr))
  if bold is not None:nr.bold=bold
 add(title+'：',title_template,True)
 explicit=[False]*len(body)
 if bold_edited:
  for span in (bold_ranges or []):
   if not isinstance(span,(list,tuple)) or len(span)!=2:continue
   try:a,z=int(span[0]),int(span[1])
   except (TypeError,ValueError):continue
   for q in range(max(0,a),min(len(body),z)):explicit[q]=True
 i=0
 while i<len(body):
  template=styles[i] or body_template
  # User-selected bold text is black; unchanged original styles remain intact otherwise.
  selected_bold=explicit[i]
  j=i+1
  while j<len(body) and (styles[j] or body_template) is template and explicit[j]==selected_bold:j+=1
  if selected_bold:
   add(body[i:j],template,True)
   try:p.runs[-1].font.color.rgb=__import__('docx').shared.RGBColor(0,0,0)
   except Exception:pass
  else:
   add(body[i:j],template,False if styles[i] is None else None)
  i=j

def build_review_docx(master,ws):
 if not isinstance(ws,dict) or not isinstance(ws.get('items'),dict):raise ValueError('审核数据格式不正确')
 sections=ws.get('sections',[])
 if sections!=['intern','project']:
  raise ValueError('当前安全导出版本仅支持「实习在前、项目在后」；板块倒序涉及浮动标题锚点，暂不导出以免破坏格式。请先恢复板块顺序。')
 orders=ws.get('orders',{})
 if set(orders.get('intern',[]))!={'expo','xqb'} or set(orders.get('project',[]))!={'ai','biz'}:
  raise ValueError('经历列表与当前母版不一致，请检查')
 selected=[k for s in sections for k in orders[s] if ws['items'].get(k,{}).get('enabled')]
 if not selected:raise ValueError('请至少选择一段经历')
 doc=Document(master)
 blocks={k:_block(doc,k) for k in SOURCES}
 # The master uses four floating blue heading paragraphs, in order:
 # Education, Internships, Projects, Awards & Skills.
 heading_paras=[p for p in doc.paragraphs if len(p._element.xpath('.//wp:anchor')) >= 3]
 if doc.core_properties.identifier == 'ai-job-hub-demo-master':
  heading_paras=[p for p in doc.paragraphs if p.style.name=='Heading 1']
 if len(heading_paras)!=4:
  raise ValueError('母版蓝色栏目锚点结构已变化，为保护排版停止导出')
 section_anchors={'intern':heading_paras[2]._element, 'project':heading_paras[3]._element}
 bullet_paragraphs={k:{} for k in selected}
 # Match reviewed bullet by original prefix, not UI order: AI demo bullets differ from source order.
 for key in selected:
  item=ws['items'][key]
  for bullet in item.get('bullets',[]):
   old=bullet.get('oldTitle','').strip()
   if not old:continue
   matches=[p for p in doc.paragraphs if p.text.strip().startswith(old)]
   if len(matches)!=1:
    raise ValueError(f'{key} 的原文定位失败：{old}；为保护母版，已停止导出')
   bullet_paragraphs[key][old]=matches[0]
   if bullet.get('status')=='approved':
    _replace_bullet(matches[0],bullet.get('finalTitle',''),bullet.get('finalBody',''),bullet.get('finalBold',[]),bullet.get('finalBoldEdited',False))
   # pending bullets keep original text; no silent approval.
 # Reorder original bullet paragraphs within each experience block.
 # Move the existing XML nodes (rather than reconstructing paragraphs), preserving
 # their original run-level bold, colors, spacing and paragraph properties.
 for key in selected:
  item=ws['items'][key]
  bullets=item.get('bullets',[])
  if not bullets:continue
  # A separate pre-replacement lookup is required for approved renamed paragraphs.
  original_paras=[bullet_paragraphs[key][b['oldTitle']] for b in bullets]
  if len({id(p._element) for p in original_paras})!=len(original_paras):
   raise ValueError(f'{key} 条目重复，停止导出')
  parent=original_paras[0]._element.getparent()
  if any(p._element.getparent() is not parent for p in original_paras):
   raise ValueError(f'{key} 条目不在同一容器，停止导出')
  # Only reorder when these bullets form a contiguous run of paragraphs.
  indices=[parent.index(p._element) for p in original_paras]
  low,high=min(indices),max(indices)
  if high-low+1!=len(indices):
   raise ValueError(f'{key} 条目之间有其他排版对象，为保护母版停止排序')
  ordered=[p._element for p in original_paras]
  marker=parent[high+1] if high+1<len(parent) else None
  for el in ordered:parent.remove(el)
  for el in ordered:
   if marker is None:parent.append(el)
   else:marker.addprevious(el)
 # Refresh block node order after bullet reordering, so experience moves keep the new order.
 blocks={k:_block(doc,k) for k in SOURCES}
 # Remove unselected blocks and excluded experiences. Preserve all other document parts.
 for key in SOURCES:
  if key not in selected:
   for el in blocks[key]:
    if el.getparent() is not None:el.getparent().remove(el)
 # Reorder complete experience blocks inside each section without rebuilding paragraphs.
 for typ in ['intern','project']:
  ids=[k for k in orders[typ] if k in selected]
  if len(ids)<2:continue
  anchor=blocks[ids[0]][0]
  parent=anchor.getparent()
  for k in ids:
   for el in blocks[k]:
    if el.getparent() is not None:el.getparent().remove(el)
  # Reinsert before the following section's floating heading anchor.
  # The awards heading is anchored BEFORE its text, so text-based insertion is unsafe.
  target=section_anchors[typ]
  if target.getparent() is None:raise ValueError('无法定位安全插入位置')
  for k in ids:
   for el in blocks[k]:target.addprevious(el)
 # Short intent field replacement within original run; no global flattening.
 for p in doc.paragraphs[:6]:
  if '意向岗位' in p.text:
   for r in p.runs:
    if r.text=='运营':r.text='数字营销';break
   break
 out=io.BytesIO();doc.save(out);out.seek(0);return out
