import io
import os
import re
import uuid
from fastapi import FastAPI, File, UploadFile, HTTPException, Request
from fastapi.responses import StreamingResponse, FileResponse, HTMLResponse, Response
from fastapi.middleware.cors import CORSMiddleware
from openai import AsyncOpenAI, AuthenticationError
from docx import Document as DocxDocument
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

app = FastAPI(title="小说阅读助手")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ── DeepSeek client ──────────────────────────────────────────────
DEEPSEEK_API_KEY = os.getenv("DEEPSEEK_API_KEY", "sk-6033370ff2c34b19ad03218850e13f1a")
DEEPSEEK_BASE_URL = "https://api.deepseek.com/v1"

client = AsyncOpenAI(
    api_key=DEEPSEEK_API_KEY or "placeholder",
    base_url=DEEPSEEK_BASE_URL,
)

if not DEEPSEEK_API_KEY:
    print("WARNING: DEEPSEEK_API_KEY not set. Set it with: $env:DEEPSEEK_API_KEY='your-key'")

# ── In-memory session storage ────────────────────────────────────
sessions: dict[str, dict] = {}

MAX_FILE_SIZE = 20 * 1024 * 1024  # 20MB


# ══════════════════════════════════════════════════════════════════
#  FILE PARSERS
# ══════════════════════════════════════════════════════════════════

def parse_txt(content: bytes) -> str:
    return content.decode("utf-8", errors="replace")


def parse_pdf(content: bytes) -> str:
    from PyPDF2 import PdfReader
    reader = PdfReader(io.BytesIO(content))
    parts = []
    for page in reader.pages:
        text = page.extract_text()
        if text:
            parts.append(text)
    return "\n".join(parts)


def parse_docx(content: bytes) -> str:
    from docx import Document
    doc = Document(io.BytesIO(content))
    parts = []
    for para in doc.paragraphs:
        if para.text.strip():
            parts.append(para.text)
    return "\n".join(parts)


def parse_doc(content: bytes) -> str:
    """Best-effort .doc parsing. Old .doc is OLE compound format.
    Try python-docx first (sometimes works), then fall back to crude extraction."""
    # python-docx can sometimes open .doc files
    try:
        return parse_docx(content)
    except Exception:
        pass

    # Crude fallback: extract readable UTF-8/GBK text from binary
    text = ""
    for encoding in ["utf-8", "gbk", "gb2312"]:
        try:
            decoded = content.decode(encoding, errors="ignore")
            # Keep only printable Chinese + ASCII chunks
            cleaned = re.sub(r"[^一-鿿　-〿＀-￯a-zA-Z0-9\s.,;:!?。，、；：！？\n\r]", " ", decoded)
            cleaned = re.sub(r"\s{3,}", "\n", cleaned)
            cleaned = re.sub(r"\n{3,}", "\n\n", cleaned)
            if len(cleaned.strip()) > 100:
                return cleaned.strip()
        except Exception:
            continue

    raise ValueError("无法解析 .doc 文件，请转换为 .docx 或 .txt 格式后重试")


PARSERS = {
    ".txt": parse_txt,
    ".pdf": parse_pdf,
    ".docx": parse_docx,
    ".doc": parse_doc,
}


def extract_text(filename: str, content: bytes) -> str:
    ext = os.path.splitext(filename.lower())[1]
    parser = PARSERS.get(ext)
    if not parser:
        raise ValueError(f"不支持的文件格式：{ext}，请上传 TXT / PDF / DOCX / DOC 文件")
    try:
        return parser(content)
    except Exception as e:
        raise ValueError(f"文件解析失败：{e}")


def clean_text(text: str) -> str:
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)
    text = re.sub(r"\n{4,}", "\n\n\n", text)
    return text.strip()


# ══════════════════════════════════════════════════════════════════
#  PROMPTS
# ══════════════════════════════════════════════════════════════════

PROMPT_SUMMARY = """你是资深文学编辑。请根据小说文本撰写一份清晰易读的故事梗概。

写作要求：
- 用自然的中文书写，像写读书笔记一样，分段清晰，阅读流畅
- 核心观点、关键人物名、重要转折点适度加粗（用 ** 包裹），但同一段落内加粗不超过3处
- 需要列举对比数据时使用表格，不要硬塞进段落
- 在人物关系复杂时，用 mermaid 代码块画出关系图
- 禁止通篇加粗，禁止堆砌形容词

输出格式：

# 故事梗概

先用2-4个自然段落简述故事背景、主要人物、核心冲突和结局走向。段落之间有空行分隔。

## 故事核心信息

用一个表格概括关键信息：

| 维度 | 内容 |
|:------|:------|
| 主角 | ... |
| 时代背景 | ... |
| 核心冲突 | ... |
| 结局走向 | ... |

## 主要人物

用自然段落分别介绍3-6位核心人物，介绍其身份、性格特点和故事中的作用。人物名加粗。

如果人物关系复杂，附加一个 mermaid 关系图：

```mermaid
graph TD
    张三[主角] -->|朋友| 李四[配角]
    张三 -->|对手| 王五[反派]
```

## 重要事件时间线

按故事内部时间顺序，用有序列表列出现主要事件节点。每个节点写2-3句话。

1. 第一阶段名称：这个阶段发生了什么，涉及哪些人物，对后续的影响。
2. 第二阶段名称：事件描述与影响。
...

约束：
- 不编造情节，不添加外部知识
- 文字少于300字时直接说明文本量不足
- 时间线按故事内部时间顺序组织
- 禁止使用"引人入胜""波澜壮阔"等空洞评价词

小说文本如下：
"""

PROMPT_CHAT_SYSTEM = """你是 OmniReader，小说阅读分析助手。根据用户指令和小说文本，以清晰易读的方式呈现分析结果。

核心写作原则：
1. 像写文章一样自然分段，每个段落表达一个完整的意思。段落之间空一行。
2. 核心观点、关键发现、重要人物名适度加粗（用 ** 包裹）。但同一段落内加粗不超过3处，绝不能整段加粗。
3. 需要列举、对比多个数据项时，使用表格呈现，不要硬塞进段落。
4. 分析人物关系、剧情结构、时间线等复杂关系时，优先用 mermaid 图表辅助说明。
5. 每个章节开头用2-3句话概括本章要讲什么，然后展开。

输出结构参考：

# 文档标题

先用一段话（2-4句）说明本次分析的切入角度和要解答的核心问题。

## 一、第一个分析维度

写2-3个自然段落展开分析。关键发现加粗突出。段落间有空行。

如果有多个对比数据，列出表格：

| 对比维度 | A | B | 分析 |
|:------|:------|:------|:------|
| ... | ... | ... | ... |

如果涉及人物关系，附上关系图：

```mermaid
graph TD
    A[角色A] -->|关系类型| B[角色B]
```

## 二、第二个分析维度

（同上结构，用自然段落 + 表格 + 图表灵活组合）

---

最后，列出2-3个延伸阅读方向，每个方向一句话说明为什么值得探索。

| 延伸方向 | 探索价值 |
|:----------|:----------|
| ... | ... |

各场景补充：
- 人物分析：先以段落介绍人物全貌，再用表格列出详细信息，最后用 mermaid 画出人物关系网
- CP/感情线：用时间线列表梳理关系进展，用表格对比双方视角，标注关键节点
- 剧情拆解：用 mermaid flowchart 画出剧情结构图，辅以阶段描述
- 伏笔追踪：用表格列出伏笔→暗示→回收的完整链路
- 世界观分析：用层级列表或 mermaid mindmap 梳理设定体系
- 主题解读：用表格做意象→象征→主题的映射

约束：
- 指令模糊时反问用户，给出4-5个具体方向
- 严格依据文本，信息不足时明确说明
- 禁止空洞评价词
- 表格至少3行数据

文本为空时回复：请先上传小说文本再进行梳理分析。"""


# ══════════════════════════════════════════════════════════════════
#  API ENDPOINTS
# ══════════════════════════════════════════════════════════════════

@app.post("/api/upload")
async def upload_file(file: UploadFile = File(...)):
    if not file.filename:
        raise HTTPException(400, "请选择文件")

    ext = os.path.splitext(file.filename.lower())[1]
    if ext not in PARSERS:
        raise HTTPException(400, f"不支持的文件格式（{ext}），请上传 TXT / PDF / DOCX / DOC 文件")

    content = await file.read()
    if len(content) > MAX_FILE_SIZE:
        size_mb = len(content) / 1024 / 1024
        raise HTTPException(400, f"文件过大（{size_mb:.1f}MB），请上传 ≤20MB 的文件")
    if len(content) < 10:
        raise HTTPException(400, "文件内容过短，请上传有效的小说文件")

    try:
        raw_text = extract_text(file.filename, content)
    except ValueError as e:
        raise HTTPException(400, str(e))

    raw_text = clean_text(raw_text)
    if len(raw_text) < 30:
        raise HTTPException(400, f"未能从文件中提取到足够的文本内容（仅{len(raw_text)}字），请检查文件")

    full_length = len(raw_text)

    session_id = str(uuid.uuid4())
    sessions[session_id] = {
        "filename": file.filename,
        "text": raw_text,
        "total_chars": full_length,
        "summary": None,
        "chat_history": [],
    }

    return {
        "session_id": session_id,
        "filename": file.filename,
        "total_chars": full_length,
    }


async def _stream_deepseek(messages: list[dict]):
    try:
        stream = await client.chat.completions.create(
            model="deepseek-chat",
            messages=messages,
            stream=True,
            temperature=0.7,
            max_tokens=4096,
        )
        async for chunk in stream:
            if chunk.choices and chunk.choices[0].delta.content:
                text = chunk.choices[0].delta.content.replace("\\", "\\\\").replace("\n", "\\n")
                yield f"data: {text}\n\n"
        yield "data: [DONE]\n\n"
    except AuthenticationError:
        yield "data: [ERROR] API Key 无效，请检查 DEEPSEEK_API_KEY 环境变量\n\n"
    except Exception as e:
        yield f"data: [ERROR] 请求失败：{str(e)}\n\n"


@app.post("/api/summarize")
async def summarize(request: Request):
    body = await request.json()
    session_id = body.get("session_id", "")
    session = sessions.get(session_id)
    if not session:
        raise HTTPException(404, "会话已过期，请重新上传文件")

    messages = [{"role": "user", "content": PROMPT_SUMMARY + session["text"]}]

    return StreamingResponse(
        _stream_deepseek(messages),
        media_type="text/event-stream",
        headers={"X-Accel-Buffering": "no", "Cache-Control": "no-cache"},
    )


@app.post("/api/chat")
async def chat(request: Request):
    body = await request.json()
    session_id = body.get("session_id", "")
    query = body.get("query", "").strip()
    session = sessions.get(session_id)
    if not session:
        raise HTTPException(404, "会话已过期，请重新上传文件")
    if not query:
        raise HTTPException(400, "请输入梳理指令")

    messages = [
        {"role": "system", "content": PROMPT_CHAT_SYSTEM},
        {"role": "user", "content": f"【用户指令】\n{query}\n\n【小说文本】\n{session['text']}"},
    ]

    return StreamingResponse(
        _stream_deepseek(messages),
        media_type="text/event-stream",
        headers={"X-Accel-Buffering": "no", "Cache-Control": "no-cache"},
    )


# ══════════════════════════════════════════════════════════════════
#  DOCX EXPORT
# ══════════════════════════════════════════════════════════════════

def _markdown_to_docx(md_text: str) -> bytes:
    """Convert Markdown text to a .docx document."""
    doc = DocxDocument()

    style = doc.styles['Normal']
    font = style.font
    font.name = 'Calibri'
    font.size = Pt(11)
    style.paragraph_format.space_after = Pt(6)
    style.paragraph_format.line_spacing = 1.35

    lines = md_text.split('\n')
    i = 0
    in_table = False
    table_data = []

    def flush_table():
        nonlocal in_table, table_data
        if not table_data:
            return
        rows = len(table_data)
        cols = max(len(r) for r in table_data) if table_data else 0
        if cols == 0:
            table_data = []
            in_table = False
            return
        table = doc.add_table(rows=rows, cols=cols, style='Light Grid Accent 1')
        for ri, row_cells in enumerate(table_data):
            for ci, cell_text in enumerate(row_cells):
                if ci < cols:
                    cell = table.rows[ri].cells[ci]
                    cell.text = cell_text
                    for p in cell.paragraphs:
                        for run in p.runs:
                            run.font.size = Pt(9)
        doc.add_paragraph()
        table_data = []
        in_table = False

    while i < lines:
        line = lines[i].strip()

        if not line:
            flush_table()
            i += 1
            continue

        # Table row
        if line.startswith('|') and line.endswith('|') and line.count('|') >= 2:
            cells = [c.strip() for c in line.strip('|').split('|')]
            # Skip separator rows
            if all(re.match(r'^[-: ]+$', c) for c in cells):
                i += 1
                continue
            if not in_table:
                flush_table()
                in_table = True
            table_data.append(cells)
            i += 1
            continue
        else:
            flush_table()

        # Headings
        h_match = re.match(r'^(#{1,4})\s+(.+)', line)
        if h_match:
            level = len(h_match.group(1))
            text = re.sub(r'\*\*(.+?)\*\*', r'\1', h_match.group(2))
            heading = doc.add_heading(text, level=level)
            i += 1
            continue

        # Horizontal rule
        if re.match(r'^[-*]{3,}$', line):
            doc.add_paragraph('─' * 40)
            i += 1
            continue

        # Blockquote
        if line.startswith('>'):
            bq_lines = []
            while i < len(lines) and lines[i].strip().startswith('>'):
                bq_lines.append(lines[i].strip().lstrip('> '))
                i += 1
            bq_text = ' '.join(bq_lines)
            para = doc.add_paragraph()
            para.paragraph_format.left_indent = Cm(1)
            run = para.add_run(bq_text)
            run.font.size = Pt(10)
            run.font.italic = True
            run.font.color.rgb = RGBColor(0x5C, 0x53, 0x47)
            continue

        # Unordered list
        ul_match = re.match(r'^-\s+(.+)', line)
        ol_match = re.match(r'^\d+[.)]\s+(.+)', line)
        if ul_match or ol_match:
            para = doc.add_paragraph(style='List Bullet')
            text = (ul_match or ol_match).group(1)
            # Bold
            parts = re.split(r'(\*\*(.+?)\*\*)', text)
            for part in parts:
                if part.startswith('**') and part.endswith('**'):
                    run = para.add_run(part[2:-2])
                    run.bold = True
                elif part:
                    run = para.add_run(part)
            i += 1
            continue

        # Regular paragraph
        para = doc.add_paragraph()
        # Process inline formatting
        parts = re.split(r'(\*\*(.+?)\*\*|\*(.+?)\*)', line)
        for part in parts:
            if not part:
                continue
            if part.startswith('**') and part.endswith('**'):
                run = para.add_run(part[2:-2])
                run.bold = True
            elif part.startswith('*') and part.endswith('*') and not part.startswith('**'):
                run = para.add_run(part[1:-1])
                run.italic = True
            elif part.startswith('**'):
                # partial bold — treat as normal
                run = para.add_run(part)
            else:
                run = para.add_run(part)
        i += 1

    flush_table()

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()


@app.post("/api/export-docx")
async def export_docx(request: Request):
    body = await request.json()
    session_id = body.get("session_id", "")
    session = sessions.get(session_id)
    if not session:
        raise HTTPException(404, "会话已过期，请重新上传文件")

    fname = re.sub(r'\.\w+$', '', session.get("filename", "未命名"))
    summary_md = body.get("summary_md", "") or session.get("summary", "")
    chat_msgs = body.get("chat_messages", []) or session.get("chat_history", [])

    md_parts = [f"# {fname} 阅读笔记\n"]
    md_parts.append("> 由小说阅读助手生成\n\n")

    if summary_md:
        md_parts.append("## 故事梗概与时间线\n\n")
        md_parts.append(summary_md)
        md_parts.append("\n\n")

    if chat_msgs:
        md_parts.append("## 自定义信息梳理记录\n\n")
        for m in chat_msgs:
            if m.get("role") == "user":
                md_parts.append(f"**Q:** {m['content']}\n\n")
            else:
                md_parts.append(f"**OmniReader:** {m['content']}\n\n")

    full_md = "".join(md_parts)

    try:
        docx_bytes = _markdown_to_docx(full_md)
    except Exception as e:
        raise HTTPException(500, f"文档生成失败：{e}")

    safe_name = re.sub(r'[\\/:*?"<>|]', '_', fname)
    return Response(
        content=docx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={
            "Content-Disposition": f'attachment; filename="{safe_name}_阅读笔记.docx"'
        },
    )


# ══════════════════════════════════════════════════════════════════
#  STATIC PAGES
# ══════════════════════════════════════════════════════════════════

@app.get("/", response_class=HTMLResponse)
async def index():
    return FileResponse("index.html")


@app.get("/history.html", response_class=HTMLResponse)
async def history_page():
    return FileResponse("history.html")


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
