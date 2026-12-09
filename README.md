# AI Job Hub｜AI 求职工作台

AI Job Hub 是一个个人求职工具项目，将岗位要求、AI 文案建议、人工审核、Word 导出与投递跟进串成一条流程。作品集使用虚构岗位与经历，可以在本地免 API 密钥演示。

**产品流程**　阅读岗位 JD → 在 ChatGPT 整理建议 → 粘贴 JSON 并预览 → 对照原文逐条审核 → 导出 Word → 在投递管理中跟进。

| 产品问题 | 界面如何处理 |
| --- | --- |
| 同一份简历要适配多个岗位 | 按岗位创建简历版本，单独保存草稿和快照 |
| AI 文案可能改写事实 | 保留原文与建议，用户编辑并逐条确认终稿 |
| 反复导出容易弄混文件与岗位 | 同一版本关联一条投递记录，可重新下载对应 Word |

![简历定制工作台运行截图](screenshots/01-review.png)

![投递管理运行截图](screenshots/02-application.png)

## 本地启动

测试环境为 Windows 与 Python 3.14.7。解压后在仓库目录打开 PowerShell。

```powershell
py -3.14 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m uvicorn main:app --host 127.0.0.1 --port 8001
```

若 Python 通过 Conda 安装且没有 `py` 命令，可在已激活的 Python 3.14 环境运行 `python -m venv .venv`。打开浏览器访问 `http://127.0.0.1:8001`。默认本地数据目录为 `data/`，首次启动会初始化 SQLite。

## 60–90 秒演示

1. 首次进入「简历定制工作台」先点击「保存草稿」，为导入前的自动备份建立版本。再粘贴 [示例 JSON](examples/import.json) 的全文，预览并确认导入。样例来自 [虚构岗位 JD](examples/job-description.md)。
2. 打开一张经历卡片，展开原文、对照建议并确认终稿。可调整实习和项目各自的经历顺序。
3. 填写目标公司「示例企业」，保存草稿。点击「导出 Word 并记录到投递管理」。若有待审核项，先检查导出提示再继续。
4. 切到「投递管理」，展示自动建立的「待投递」记录，下载关联的 Word。重复导出同一版本会更新附件。

单独体验「简历模板」时，可上传 [占位符示例](examples/占位符示例.docx)，填写识别出的字段并导出。工作台使用仓库自带的演示母版。工作台 Word 导出要求「实习在前、项目在后」。

「JD 智能分析」是源代码中的可选 OpenAI API 功能，需要在服务端运行环境设置 `OPENAI_API_KEY`，可选设置 `OPENAI_MODEL`。上述演示使用样例 JSON，覆盖免密钥路径。API 分支需要可用的服务端凭据和网络。

## 代码来源与公开版改动

前端、FastAPI 后端及 Word 导出逻辑来自本机 AI Job Hub 原项目。作品集替换了前端内嵌简历原文、建议和默认岗位，使用从空白创建的虚构 Word 母版，并让导出模块兼容此母版的标准标题结构。原始手册、私人母版、历史数据库及备份留在本地。应用按本地单人使用设计。

## 上传到 GitHub

1. 在 GitHub 新建 `AI-Job-Hub` 空仓库，选择公开可见性以便 HR 访问。仓库首页将自动显示本文件。
2. 解压交付包，在仓库目录运行以下命令，替换 `YOUR-USERNAME`。也可在空仓库网页选择上传文件，将解压后的仓库内容连同 `.gitignore` 一起上传。

```bash
git init -b main
git add .
git diff --cached --name-only
git commit -m "Publish AI Job Hub portfolio demo"
git remote add origin https://github.com/YOUR-USERNAME/AI-Job-Hub.git
git push -u origin main
```

3. 用未登录的浏览器打开仓库，检查 README、截图、示例文件。可在简历项目标题旁附上仓库链接。

