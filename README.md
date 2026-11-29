# DecideInfo

按个人 Markdown 画像筛选活动、资讯和机会。用中文给出参加、关注、跳过或补充信息的建议，每次评估都可下载 PowerPoint 与完整 Markdown。

## 启动

需要 Python 3.10+ 和支持 JSON Schema 结构化输出的 OpenAI API 模型。

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
read -rsp 'OpenAI API key: ' OPENAI_API_KEY
export OPENAI_API_KEY
python app.py
```

在浏览器打开 http://127.0.0.1:8000 。可以用环境变量 `PORT` 修改端口，`OPENAI_MODEL` 修改默认模型 `gpt-4.1-mini`，`OPENAI_BASE_URL` 指向支持同一接口的可信服务。

## 使用

1. 新建人物，上传多份 Markdown。可以按姓名在本地整理文件，例如 `profiles/刘云龙/目标.md` 和 `profiles/刘云龙/时间预算.md`。网页内也按人物组织文件，可随时切换。仓库含一份示例画像，网页可直接加载示例和测试信息。
2. 单条模式粘贴一条信息。批量模式可添加输入框，也可在一个输入框中用独占一行的 `---` 分隔条目。每批最多 20 条。请粘贴链接里的正文，模型不会自动打开链接。
3. 开始 AI 评估，查看分类、判断理由、画像依据、下一步和待核实项。
4. 下载 PowerPoint，在放映模式中用目录跳转并查看淡入转场。下载 Markdown 保留本批输入原文与逐条判断，适合复查。

## 数据

应用默认只监听本机。上传的画像存在当前浏览器的本地存储里，清除站点数据时会一并清除。服务端点击评估后才把所选画像和本批信息提交给模型；应用不保存评估历史。API 密钥从服务端环境变量读取。
