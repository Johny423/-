# 小说阅读助手

基于 DeepSeek API 的智能小说阅读分析工具，上传小说文件即可自动提炼梗概、梳理人物关系、追踪伏笔线索。

## 功能特性

- 一键生成故事梗概（含核心冲突、人物档案、事件时间线）
- 自定义信息梳理（按任意角度深度分析，如人物成长、CP感情线、伏笔追踪等）
- 回答内容自动排版（表格、图表、分段文本）
- 人物关系图 / 剧情结构图自动生成（Mermaid 图表）
- 导出 Word / Markdown 阅读笔记
- 19 个快捷分析标签（人物拆解、CP情感线、关系纠葛、剧情深度、作者主题、细节彩蛋）
- 分析历史记录

## 技术栈

| 层级 | 技术 |
|:------|:------|
| 后端框架 | FastAPI + Uvicorn |
| AI 接口 | DeepSeek Chat API（OpenAI 兼容） |
| 前端 | 原生 HTML/CSS/JS（无框架依赖） |
| 图表 | Mermaid.js |
| 文档解析 | PyPDF2 / python-docx / python-multipart |
| 文档导出 | python-docx 生成 .docx |

## 快速开始

### 1. 安装依赖

```bash
pip install -r requirements.txt
```

### 2. 配置 API Key

**方式一**（推荐）：直接启动，app.py 已内置默认 Key。

**方式二**：通过环境变量设置：

```bash
# Windows PowerShell
$env:DEEPSEEK_API_KEY = "你的DeepSeek API Key"
python app.py

# 或直接双击 run.bat
```

**方式三**：编辑 `run.bat`，修改第 4 行：

```bat
set DEEPSEEK_API_KEY=你的Key
```

### 3. 启动服务

```bash
python app.py
# 或双击 run.bat
```

浏览器访问 http://localhost:8000

## 项目结构

```
小说阅读助手/
├── app.py              # FastAPI 后端服务
├── index.html          # 主页面（含全部 CSS/JS）
├── history.html        # 分析历史页面
├── requirements.txt    # Python 依赖
├── run.bat             # Windows 一键启动脚本
├── 产品PRD.html         # 产品需求文档
└── 用户流程图.svg        # 用户流程设计图
```

## API 端点

| 端点 | 方法 | 说明 |
|:------|:------|:------|
| `/` | GET | 主页面 |
| `/history.html` | GET | 历史记录页面 |
| `/api/upload` | POST | 上传小说文件（txt/pdf/docx/doc） |
| `/api/summarize` | POST | 生成故事梗概（SSE 流式） |
| `/api/chat` | POST | 自定义梳理分析（SSE 流式） |
| `/api/export-docx` | POST | 导出 Word 阅读笔记 |

## 支持的文件格式

- TXT（UTF-8 / GBK）
- PDF
- DOCX
- DOC（有限支持，建议转为 DOCX）

文件大小限制：≤ 20MB

## 注意事项

- 内置 API Key 仅供个人使用，请勿分享
- Python 路径默认为 `C:\ProgramData\miniconda3\python.exe`，如使用其他环境请修改 `run.bat`
