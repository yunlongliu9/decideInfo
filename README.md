# DecideInfo

按个人 Markdown 画像筛选活动、资讯和机会。用中文给出参加、关注、跳过或补充信息的建议，每次评估都可下载 PowerPoint 与完整 Markdown。

## 启动（默认免费本地 AI）

需要 Python 3.10+ 和最新版 [Ollama](https://ollama.com/download)。安装并打开 Ollama。如果安装后没有后台服务，在另一个终端运行 `ollama serve`。

```bash
ollama pull qwen3:4b
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python app.py
```

Windows PowerShell 用 `.venv\Scripts\Activate.ps1` 激活环境。打开 http://127.0.0.1:8000 ，点击「加载示例」可以试用。

第一次需要联网下载模型。模型下载后，本地评估可以离线进行，使用本机硬件，无需 API 密钥或按次付费。模型较慢时，可以减少每批条目，或下载 `qwen3:1.7b` 并设置 `OLLAMA_MODEL=qwen3:1.7b`。较小模型的判断质量可能降低。

### 可选云端配置

默认使用 `ollama`。显式设置环境变量 `DECIDEINFO_PROVIDER=openai` 和 `OPENAI_API_KEY` 才会启用 OpenAI，使用云端 API 可能产生费用。可选环境变量 `OPENAI_MODEL` 默认是 `gpt-4.1-mini`，`OPENAI_BASE_URL` 可指向兼容服务。切换模型服务后，重启应用。

可通过 `PORT` 修改网站端口，通过 `OLLAMA_BASE_URL` 修改 Ollama 地址（默认 `http://127.0.0.1:11434`）。

## 使用

1. 新建或选择人物，选好文件后点击「上传并保存」。同名文件会更新，以后打开网站即可继续使用。每人最多上传 30 份 Markdown，所有文件合计最多 150,000 字符（含空白和 Markdown 标记）。长画像会先在本机按关键词搜索整份画像，再把相关原文片段交给模型。长画像下，批量评估按每组最多 3 条处理。跨语言表述或同义词可能漏掉相关片段。可以按姓名在本地整理文件，例如 `profiles/刘云龙/目标.md` 和 `profiles/刘云龙/时间预算.md`。网页内也按人物组织文件，可随时切换。仓库含一份示例画像，网页可直接加载示例和测试信息。
2. 单条模式粘贴一条信息。批量模式可添加输入框，也可在一个输入框中用独占一行的 `---` 分隔条目。每批最多 20 条。请粘贴链接里的正文，模型不会自动打开链接。
3. 开始 AI 评估，查看分类、判断理由、画像依据、下一步和待核实项。
4. 下载 PowerPoint，在放映模式中用目录跳转并查看淡入转场。下载 Markdown 保留本批输入原文与逐条判断，适合复查。

## 数据

应用默认只监听本机。画像由应用持久保存到本机后台的 `.decideinfo/profiles.sqlite3`。可以通过 `DECIDEINFO_DATA_DIR` 更改存储目录。更新到此版本后，使用原浏览器和原网址打开网站会自动迁移旧画像。同名后台文件优先保留。点击评估时，应用从后台读取所选画像，并将其与本批信息提交给所配置的模型。默认使用本机 Ollama。应用不保存评估历史。API 密钥从服务端环境变量读取。
