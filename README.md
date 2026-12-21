# 基于 LLM 的智能测试用例生成与管理平台

一个由大语言模型驱动的测试用例生成与管理工具。上传需求文档即可自动生成测试用例，并可针对登录/注册等场景生成 Selenium 自动化脚本，在界面中直接运行。

## 功能

- **需求文档解析**：读取 Markdown / 文本格式的需求文档，提炼功能点
- **测试用例生成**：基于 DeepSeek 自动生成测试用例，覆盖正常 / 异常 / 边界场景，支持配置数量与格式（单份需求可生成 50+ 条）
- **接口文档 & 脚本生成**：针对登录 / 注册场景，自动生成接口说明与 Selenium 自动化脚本；URL、元素 id、成功/失败关键词均可界面化配置
- **脚本直接运行**：生成后可在 Gradio 界面内一键运行 / 停止，失败自动截图便于排错
- **结果导出**：测试用例保存为 Excel，便于管理与执行

## 技术栈

Python 3 · Gradio · OpenAI SDK（对接 DeepSeek API）· Pandas · Selenium · python-dotenv

## 本地运行

```bash
pip install gradio openai pandas python-dotenv selenium openpyxl
```

在项目根目录创建 `.env`（**不要提交到仓库**）：

```
DEEPSEEK_API_KEY=你的密钥
```

然后运行：

```bash
python Testing_Assitant_v2.py
```

浏览器打开 Gradio 给出的本地地址即可使用。

## 目录说明

- `Testing_Assitant_v2.py` — 主程序（v2 增强版）
- `README-需求规格说明书.md` — 完整需求规格说明
- `需求文档_*.md` — 示例需求文档（图书借阅、充电桩预约计费）

## 许可

仅供学习与个人项目使用。
