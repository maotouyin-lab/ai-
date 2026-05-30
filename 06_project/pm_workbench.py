"""
======================================================================
AI 产品经理工作台 (AI PM Workbench) - Agent 版
======================================================================

面试作品 - 展示 PM 核心能力 x AI Agent 技术。

架构：
  用户输入 - ReAct Agent Loop - 自主选择工具 - 返回结果
              ┌──────────────────┐
              │  Agent 工具箱     │
              │  [1] 反馈分析     │
              │  [2] PRD 撰写     │
              │  [3] 竞品扫描     │
              │  [4] SWOT 分析    │
              │  [5] RICE 排序    │
              │  [6] 行动项提取   │
              │  [7] 报告格式化   │
              └──────────────────┘

Agent 自己决定：用哪个工具、分几步、什么时候结束。
流式输出：每步实时展示给用户。

启动：
    python pm_workbench.py
    - http://localhost:7860
======================================================================
"""

import sys
import os
import json
import math
import uuid
from datetime import datetime
from pathlib import Path
from dotenv import load_dotenv
from openai import OpenAI
import gradio as gr

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

load_dotenv(Path(__file__).parent.parent / ".env")
client = OpenAI(
    api_key=os.getenv("DEEPSEEK_API_KEY"),
    base_url=os.getenv("DEEPSEEK_BASE_URL", "https://api.deepseek.com"),
)

import re
from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import tempfile


def _clean_md(text: str) -> str:
    """去除常见 Markdown 格式标记"""
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)  # bold
    text = re.sub(r"~~(.+?)~~", r"\1", text)       # strikethrough
    text = re.sub(r"`(.+?)`", r"\1", text)          # inline code
    return text.strip()


def _set_cell_bg(cell, color: str):
    """给表格单元格设置背景色"""
    shading = cell._element.get_or_add_tcPr()
    shading_elm = shading.makeelement(qn("w:shd"), {
        qn("w:fill"): color,
        qn("w:val"): "clear",
    })
    shading.append(shading_elm)


def export_to_docx(text: str, tab_name: str = ""):
    """将 Markdown 分析结果导出为格式美观的 Word 文档"""
    if not text or text.strip().startswith("*"):
        return None
    doc = Document()
    style = doc.styles["Normal"]
    style.font.size = Pt(10.5)
    style.font.name = "Microsoft YaHei"
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    style.paragraph_format.space_after = Pt(6)

    # 标题
    title = doc.add_heading(f"AI PM Workbench — {tab_name}", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta = doc.add_paragraph(f"导出时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("")

    lines = text.split("\n")
    i = 0
    while i < len(lines):
        stripped = lines[i].strip()
        if not stripped:
            i += 1
            continue

        # 标题
        m = re.match(r"^(#{1,4})\s+(.+)", stripped)
        if m:
            level = len(m.group(1))
            doc.add_heading(_clean_md(m.group(2)), level=min(level, 3))

        # 表格（检测连续 | 行）
        elif stripped.startswith("|") and stripped.endswith("|"):
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|") and lines[i].strip().endswith("|"):
                raw = lines[i].strip()
                # 跳过分隔行（如 |---|---|）
                if not re.match(r"^\|[\s\-:]+\|[\s\-:\|]+\|$", raw):
                    cells = [_clean_md(c.strip()) for c in raw.split("|")[1:-1]]
                    rows.append(cells)
                i += 1
            if rows:
                table = doc.add_table(rows=len(rows), cols=len(rows[0]))
                table.style = "Light Grid Accent 1"
                for ri, row_cells in enumerate(rows):
                    for ci, val in enumerate(row_cells):
                        cell = table.cell(ri, ci)
                        cell.text = val
                        if ri == 0:
                            _set_cell_bg(cell, "1a3a5c")
                            for p in cell.paragraphs:
                                for run in p.runs:
                                    run.font.color.rgb = RGBColor(255, 255, 255)
                                    run.font.bold = True
                doc.add_paragraph("")
            continue  # 已经 i++ 在循环中了

        # 水平线
        elif stripped == "---":
            doc.add_paragraph("─" * 60)

        # 无序列表
        elif re.match(r"^[\-\*]\s+", stripped):
            doc.add_paragraph(_clean_md(re.sub(r"^[\-\*]\s+", "", stripped)), style="List Bullet")

        # 有序列表
        elif re.match(r"^\d+[\.\)]\s+", stripped):
            doc.add_paragraph(_clean_md(re.sub(r"^\d+[\.\)]\s+", "", stripped)), style="List Number")

        # 引用块
        elif stripped.startswith("> "):
            p = doc.add_paragraph(_clean_md(stripped[2:]))
            p.paragraph_format.left_indent = Cm(1)
            p.runs[0].font.italic = True if p.runs else False

        # 普通段落 — 保留内嵌粗体
        else:
            bold_parts = re.split(r"(\*\*.+?\*\*)", stripped)
            p = doc.add_paragraph()
            for part in bold_parts:
                if part.startswith("**") and part.endswith("**"):
                    run = p.add_run(part[2:-2])
                    run.bold = True
                else:
                    p.add_run(part)

        i += 1

    # 设置页边距
    for section in doc.sections:
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    tmp = Path(tempfile.gettempdir()) / f"PM_Analysis_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    doc.save(str(tmp))
    return str(tmp)


# ============================================================
#  历史记录管理（持久化到 JSON 文件）
# ============================================================

HISTORY_FILE = Path(__file__).parent / "history.json"


def load_history() -> list[dict]:
    if HISTORY_FILE.exists():
        try:
            data = json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
            if isinstance(data, list):
                return data
        except (json.JSONDecodeError, IOError):
            pass
    return []


def save_history_entry(entry: dict):
    history = load_history()
    history.insert(0, entry)
    if len(history) > 100:
        history = history[:100]
    HISTORY_FILE.write_text(
        json.dumps(history, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def delete_history_entry(entry_id: str):
    history = load_history()
    history = [h for h in history if h.get("id") != entry_id]
    HISTORY_FILE.write_text(
        json.dumps(history, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def save_all_history(history: list[dict]):
    HISTORY_FILE.write_text(
        json.dumps(history, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def clear_all_history(tab_filter: str = None):
    if tab_filter:
        history = load_history()
        history = [h for h in history if h.get("tab") != tab_filter]
        save_all_history(history)
    else:
        HISTORY_FILE.write_text("[]", encoding="utf-8")


def save_followup(record_id: str, question: str, answer: str):
    """在指定历史记录下追加追问 Q&A，并同步更新导出缓存"""
    history = load_history()
    for h in history:
        if h.get("id") == record_id:
            h.setdefault("followups", []).append({
                "question": question,
                "answer": answer,
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })
            save_all_history(history)
            # 同步更新导出缓存：原输出 + 所有追问
            full = h.get("output", "")
            for i, fu in enumerate(h["followups"], 1):
                full += f"\n\n---\n\n### 追问 {i}\n**Q ({fu['timestamp']})：** {fu['question']}\n\n**A：** {fu['answer']}"
            (Path(tempfile.gettempdir()) / f"pm_workbench_output_{h['tab']}.md").write_text(full, encoding="utf-8")
            return


def format_dropdown_options(tab_filter: str = None) -> tuple[list[tuple[str, str]], dict]:
    """返回 (choices, id_map)。choices 是 Gradio 6.x 要求的 (label, value) 元组列表。"""
    history = load_history()
    options = []
    filtered = [h for h in history if tab_filter is None or h.get("tab") == tab_filter]
    for h in filtered[:30]:
        ts = h.get("timestamp", "")[5:16]
        preview = h.get("input_preview", "")[:50] or "(空输入)"
        entry_id = h.get("id", "")
        label = f"[{ts}] {preview}"
        options.append((label, entry_id))
    if not options:
        options.append(("（暂无历史记录）", ""))
    return options, {}


# ============================================================
#  Tool 实现（Agent 工具箱 - 7 个工具）
# ============================================================

def tool_feedback_analysis(feedback_text: str) -> str:
    resp = client.chat.completions.create(
        model="deepseek-chat",
        messages=[{
            "role": "user",
            "content": f"""你是资深产品经理。请用 Markdown 格式分析以下用户反馈：

【原始反馈】
{feedback_text}

【分析维度】
1. 情感倾向 + 理由
2. 核心痛点（按严重程度排序）
3. 明确提出的需求
4. 隐含需求
5. 优先级建议（高/中/低）
6. 一句话总结给团队

请简洁专业，控制在 300 字以内。""",
        }],
        temperature=0.3,
    )
    return f"[Tool: 反馈分析]\n{resp.choices[0].message.content}"


def tool_prd_writer(product_idea: str, section: str = "全部") -> str:
    section_guide = {
        "概述": "产品定位（一句话）、目标用户画像、核心价值主张",
        "市场": "行业现状（2-3句）、竞品简析（2-3个竞品及特点）、差异化优势",
        "功能": "核心功能列表（P0/P1/P2分级）、每个功能简要描述、MVP范围定义",
        "用户故事": "3-5个关键用户故事，格式：作为<角色>，我想要<功能>，以便<价值>",
        "流程": "用户主流程描述（可用文字）、关键交互说明",
        "指标": "3-5个可量化产品指标、北极星指标建议",
        "风险": "关键假设、潜在风险和缓解方案",
    }
    section_desc = section_guide.get(section, "完整 PRD，包含所有章节")
    resp = client.chat.completions.create(
        model="deepseek-chat",
        messages=[{
            "role": "user",
            "content": f"""你是资深产品经理。请为以下产品想法撰写 PRD 章节。

【产品想法】{product_idea}
【要撰写的章节】{section} - {section_desc}

要求：语言专业、格式规范、可直接用于团队评审。控制在 300 字以内。""",
        }],
        temperature=0.5,
    )
    return f"[Tool: PRD撰写-{section}]\n{resp.choices[0].message.content}"


def tool_competitor_scan(product_name: str) -> str:
    resp = client.chat.completions.create(
        model="deepseek-chat",
        messages=[{
            "role": "user",
            "content": f"""你是资深产品经理。请为「{product_name}」做竞品扫描。

输出内容：
1. 3-5 个主要竞品（每个一句话定位）
2. 8-10 个功能对比维度建议
3. 市场格局的初步判断

简洁专业，200 字以内。""",
        }],
        temperature=0.5,
    )
    return f"[Tool: 竞品扫描]\n{resp.choices[0].message.content}"


def tool_swot_analysis(product_name: str) -> str:
    resp = client.chat.completions.create(
        model="deepseek-chat",
        messages=[{
            "role": "user",
            "content": f"""你是资深产品经理。请对「{product_name}」做 SWOT 分析：

- 优势（Strengths）- 3-4 条
- 劣势（Weaknesses）- 3-4 条
- 机会（Opportunities）- 3-4 条
- 威胁（Threats）- 3-4 条

最后给出 2-3 条差异化建议。专业简洁，300 字以内。""",
        }],
        temperature=0.5,
    )
    return f"[Tool: SWOT分析]\n{resp.choices[0].message.content}"


def tool_rice_prioritize(features_text: str) -> str:
    resp = client.chat.completions.create(
        model="deepseek-chat",
        messages=[{
            "role": "user",
            "content": f"""你是资深产品经理。请用 RICE 框架对以下需求排序（RICE 是产品优先级方法论缩写：Reach x Impact x Confidence / Effort，不是食物米饭）。

RICE = (Reach x Impact x Confidence) / Effort
- Reach: 1-10（触达用户比例）
- Impact: 0.25/0.5/1/2/3（影响程度）
- Confidence: 20%/50%/80%/100%（把握）
- Effort: 人月数（越小越优先）

【需求列表】
{features_text}

【输出要求】
1. Markdown 表格（需求 | R | I | C | E | 得分 | 梯队）
2. 分成「立即做」「下迭代」「以后再说」
3. 一句话总结建议

专业简洁。""",
        }],
        temperature=0.3,
    )
    return f"[Tool: RICE排序]\n{resp.choices[0].message.content}"


def tool_extract_actions(meeting_notes: str) -> str:
    resp = client.chat.completions.create(
        model="deepseek-chat",
        messages=[{
            "role": "user",
            "content": f"""你是资深产品经理。请从以下会议记录中提取信息。

【会议记录】
{meeting_notes}

【输出】
1. 会议概要（主题 + 3-5 个关键结论）
2. 待办事项表格（任务 | 负责人 | 截止 | 优先级 | 依赖）
3. 关键决议（及否决的方案）
4. 后续跟进建议

请合理推断负责人和优先级，宁可多不要漏。专业简洁。""",
        }],
        temperature=0.3,
    )
    return f"[Tool: 行动项提取]\n{resp.choices[0].message.content}"


def tool_format_report(raw_content: str) -> str:
    resp = client.chat.completions.create(
        model="deepseek-chat",
        messages=[{
            "role": "user",
            "content": f"""你是资深产品经理。请将以下零散的分析结果整合格式化为一份美观完整的 Markdown 报告。

【原始素材】
{raw_content}

【要求】
- 有总标题和清晰的分段
- 用表格、列表增强可读性
- 关键结论加粗突出
- 如果素材缺少某些部分，跳过即可，不要编造
- 格式专业，可直接用于团队评审""",
        }],
        temperature=0.3,
    )
    return f"[Tool: 报告格式化]\n{resp.choices[0].message.content}"


# ============================================================
#  Tool 注册表
# ============================================================

TOOLS = [
    {
        "type": "function",
        "function": {
            "name": "analyze_feedback",
            "description": "分析用户反馈，提取情感倾向、核心痛点、明确/隐含需求、优先级建议",
            "parameters": {
                "type": "object",
                "properties": {
                    "feedback_text": {"type": "string", "description": "原始用户反馈文本"},
                },
                "required": ["feedback_text"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "write_prd",
            "description": "撰写产品需求文档(PRD)的指定章节。可多次调用分别写不同章节。",
            "parameters": {
                "type": "object",
                "properties": {
                    "product_idea": {"type": "string", "description": "产品想法描述"},
                    "section": {
                        "type": "string",
                        "description": "要写的章节：概述、市场、功能、用户故事、流程、指标、风险、全部",
                    },
                },
                "required": ["product_idea", "section"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "competitor_scan",
            "description": "扫描竞品格局，列出主要竞品和功能对比维度",
            "parameters": {
                "type": "object",
                "properties": {
                    "product_name": {"type": "string", "description": "要分析的产品名称"},
                },
                "required": ["product_name"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "swot_analysis",
            "description": "对产品做 SWOT 分析（优势、劣势、机会、威胁）并给出差异化建议",
            "parameters": {
                "type": "object",
                "properties": {
                    "product_name": {"type": "string", "description": "产品名称"},
                },
                "required": ["product_name"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "rice_prioritize",
            "description": "用 RICE 框架（Reach x Impact x Confidence / Effort，产品方法论缩写）对需求列表打分排序",
            "parameters": {
                "type": "object",
                "properties": {
                    "features_text": {"type": "string", "description": "需求列表，每行一个需求"},
                },
                "required": ["features_text"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "extract_actions",
            "description": "从会议纪要中提取会议概要、待办事项、决议和后续跟进事项",
            "parameters": {
                "type": "object",
                "properties": {
                    "meeting_notes": {"type": "string", "description": "原始会议记录文本"},
                },
                "required": ["meeting_notes"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "format_report",
            "description": "将零散的中间分析结果整合格式化为一份美观完整的 Markdown 报告。在拿到所有必要信息后使用。",
            "parameters": {
                "type": "object",
                "properties": {
                    "raw_content": {"type": "string", "description": "需要整合的原始素材内容，把前面工具返回的结果汇总放进来"},
                },
                "required": ["raw_content"],
            },
        },
    },
]

TOOL_MAP = {
    "analyze_feedback": tool_feedback_analysis,
    "write_prd": tool_prd_writer,
    "competitor_scan": tool_competitor_scan,
    "swot_analysis": tool_swot_analysis,
    "rice_prioritize": tool_rice_prioritize,
    "extract_actions": tool_extract_actions,
    "format_report": tool_format_report,
}


# ============================================================
#  System Prompt
# ============================================================

SYSTEM_PROMPT = """你是一个 AI 产品经理助手 Agent，拥有 7 个专业工具。

【可用工具】
1. analyze_feedback - 分析用户反馈（情感、痛点、需求）
2. write_prd - 撰写 PRD 章节（概述/市场/功能/用户故事/流程/指标/风险/全部）
3. competitor_scan - 扫描竞品格局和功能对比维度
4. swot_analysis - SWOT 分析 + 差异化建议
5. rice_prioritize - RICE 框架需求优先级排序（注意：RICE 是产品方法论缩写，不是食物）
6. extract_actions - 从会议纪要提取待办事项
7. format_report - 把所有分析结果整合成完整报告

【工作流程】
1. 理解用户任务，确定需要哪些工具
2. 按逻辑顺序逐个调用工具（分析-细化-整合）
3. 在调用完所有需要的工具后，务必调用 format_report 整合成完整报告
4. 如果只需要一个工具就能完成，调用后直接输出即可

【准则】
- 仅基于用户提供的输入进行分析，不要编造或补充你不知道的信息
- 竞品分析任务：先 competitor_scan - 再 swot_analysis - 最后 format_report 整合
- PRD 任务：可调用 write_prd 多次（每次一个章节），最后 format_report 整合
- 优先级排序任务：直接调用 rice_prioritize
- 会议纪要任务：直接调用 extract_actions
- 简单任务：调用一个对应工具即可，不需要 format_report"""


# ============================================================
#  流式 Agent（生成器，每步实时 yield 给 Gradio）
# ============================================================

def stream_agent(task: str, tab_name: str, input_preview: str = "", messages: list = None, record_id: str = None):
    """流式 Agent - 只输出最终结果，工具调用静默执行。
    messages=None 表示全新对话；传入已有 messages 则在之前基础上继续。
    record_id 用于追问模式，指向原历史记录。"""
    if messages is None:
        messages = [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": task},
        ]
    else:
        messages.append({"role": "user", "content": task})

    partial = ""
    last_tool_call = ""

    for step in range(1, 21):
        stream = client.chat.completions.create(
            model="deepseek-chat",
            messages=messages,
            tools=TOOLS,
            temperature=0.0,
            stream=True,
        )

        has_tool_calls = False
        content_parts = []
        tc_by_index: dict[int, dict] = {}

        for chunk in stream:
            delta = chunk.choices[0].delta
            if not delta:
                continue

            if delta.content:
                content_parts.append(delta.content)

            if delta.tool_calls:
                has_tool_calls = True
                for tc_delta in delta.tool_calls:
                    idx = tc_delta.index
                    if idx not in tc_by_index:
                        tc_by_index[idx] = {
                            "id": "",
                            "function": {"name": "", "arguments": ""},
                        }
                    cur = tc_by_index[idx]
                    if tc_delta.id:
                        cur["id"] += tc_delta.id
                    if tc_delta.function:
                        if tc_delta.function.name:
                            cur["function"]["name"] += tc_delta.function.name
                        if tc_delta.function.arguments:
                            cur["function"]["arguments"] += tc_delta.function.arguments

        if not has_tool_calls:
            answer = "".join(content_parts)
            partial += answer
            (Path(tempfile.gettempdir()) / f"pm_workbench_output_{tab_name}.md").write_text(answer, encoding="utf-8")

            if record_id:
                # 追问模式：追加到原记录的 followups
                save_followup(record_id, task, answer)
            else:
                # 首次分析：创建新记录
                record_id = uuid.uuid4().hex[:8]
                entry = {
                    "id": record_id,
                    "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "tab": tab_name,
                    "input_preview": input_preview if input_preview.strip() else "(空输入)",
                    "input_full": task,
                    "output": answer,
                }
                save_history_entry(entry)

            conv_state = {"record_id": record_id, "messages": messages}
            options, _ = format_dropdown_options(tab_name)
            first_val = options[0][1] if options and options[0][0] != "（暂无历史记录）" else None
            yield partial, gr.update(choices=options, value=first_val), {}, conv_state
            return

        # 工具调用：静默执行，只把结果加入对话
        collected = [tc_by_index[i] for i in sorted(tc_by_index.keys())]

        # 死循环检测：同一工具+参数连调两次则中断
        this_call = json.dumps([(t["function"]["name"], t["function"]["arguments"]) for t in collected], sort_keys=True)
        if this_call == last_tool_call:
            partial += "\n\n**[检测到重复调用，已中断]**"
            conv_state = {"record_id": record_id or "", "messages": messages}
            yield partial, gr.skip(), {}, conv_state
            return
        last_tool_call = this_call

        for tc_data in collected:
            name = tc_data["function"]["name"]
            try:
                args = json.loads(tc_data["function"]["arguments"])
            except json.JSONDecodeError:
                continue

            result = TOOL_MAP[name](**args)

            messages.append({
                "role": "assistant",
                "content": "".join(content_parts) or None,
                "tool_calls": [{
                    "id": tc_data["id"],
                    "type": "function",
                    "function": {
                        "name": name,
                        "arguments": tc_data["function"]["arguments"],
                    },
                }],
            })
            messages.append({
                "role": "tool",
                "tool_call_id": tc_data["id"],
                "content": result,
            })

    partial += "\n\n**[达到步数上限]**"
    conv_state = {"record_id": record_id or "", "messages": messages}
    options, _ = format_dropdown_options(tab_name)
    first_val = options[0][1] if options and options[0][0] != "（暂无历史记录）" else None
    yield partial, gr.update(choices=options, value=first_val), {}, conv_state


# ============================================================
#  历史记录交互函数
# ============================================================

def view_history(selected: str):
    if not selected:
        return "*请先选择一条记录*"
    history = load_history()
    for h in history:
        if h.get("id") == selected:
            output = h.get("output", "")
            tab = h.get("tab", "")
            # 拼接追问记录
            followups = h.get("followups", [])
            if followups:
                fu_lines = ["\n\n---\n\n### 追问记录"]
                for i, fu in enumerate(followups, 1):
                    fu_lines.append(f"\n**Q{i} ({fu.get('timestamp', '')})：** {fu.get('question', '')}")
                    fu_lines.append(f"\n**A{i}：** {fu.get('answer', '')}")
                output += "".join(fu_lines)
            # 同步更新对应模块的导出缓存
            (Path(tempfile.gettempdir()) / f"pm_workbench_output_{tab}.md").write_text(output, encoding="utf-8")
            return f"**{h.get('timestamp', '')} | {h.get('tab', '')}**\n\n---\n\n{output}"
    return "*记录已不存在*"


def preview_history(selected: str):
    """选中记录时自动显示简短信息（仅输入内容）"""
    if not selected:
        return "*选择模块和记录后点击「查看」*"
    history = load_history()
    for h in history:
        if h.get("id") == selected:
            return h.get("input_preview", "")
    return "*记录已不存在*"


def delete_history(selected: str, tab_filter: str = None):
    if not selected:
        return "*请先选择一条记录*", gr.update(choices=[], value=None), {}
    delete_history_entry(selected)
    options, _ = format_dropdown_options(tab_filter)
    first_val = options[0][1] if options else None
    if options and options[0][0] == "（暂无历史记录）":
        first_val = None
    return "*已删除*", gr.update(choices=options, value=first_val), {}


def clear_and_refresh(tab_filter: str = None):
    clear_all_history(tab_filter)
    options, _ = format_dropdown_options(tab_filter)
    return gr.update(choices=options, value=None), {}


# ============================================================
#  Gradio Web UI
# ============================================================

CUSTOM_CSS = """
:root {
    --primary: #1a3a5c;
    --accent: #c9a84c;
    --bg: #f5f0e8;
}
body {
    font-family: 'Inter', 'Microsoft YaHei', sans-serif;
    background:
        linear-gradient(135deg, #f5f0e8 0%, #ede4d3 30%, #f0e8d8 60%, #f5f0e8 100%),
        repeating-linear-gradient(45deg, transparent, transparent 20px, rgba(26,58,92,0.03) 20px, rgba(26,58,92,0.03) 40px),
        repeating-linear-gradient(-45deg, transparent, transparent 20px, rgba(26,58,92,0.03) 20px, rgba(26,58,92,0.03) 40px),
        radial-gradient(ellipse at 50% 0%, rgba(201,168,76,0.08) 0%, transparent 60%),
        radial-gradient(ellipse at 80% 100%, rgba(26,58,92,0.05) 0%, transparent 50%);
    background-attachment: fixed;
}
.gradio-container {
    max-width: 1100px !important;
    margin: 20px auto !important;
    background: rgba(255,255,255,0.92);
    border-radius: 12px;
    box-shadow: 0 4px 24px rgba(26,58,92,0.10), 0 1px 3px rgba(0,0,0,0.06);
    backdrop-filter: blur(6px);
    padding: 8px 16px 12px !important;
}
.main-header {
    text-align: center; padding: 28px 0 12px;
    background: linear-gradient(135deg, #1a3a5c 0%, #1f4d7a 50%, #1a3a5c 100%);
    color: #f5f0e8;
    border-radius: 8px; margin-bottom: 20px;
    border-bottom: 3px solid #c9a84c;
    box-shadow: 0 2px 8px rgba(26,58,92,0.2);
}
.main-header h1 {
    font-size: 26px; margin: 0; font-weight: 700;
    letter-spacing: 2px;
}
.main-header p { font-size: 13px; opacity: 0.85; margin: 4px 0 0; letter-spacing: 1px; }
.history-accordion {
    border: 1px solid #d4c9b0 !important;
    border-radius: 6px !important;
    background: #fdfcf8 !important;
}
.tab-nav button {
    font-size: 14px !important; font-weight: 600 !important;
    border-radius: 6px 6px 0 0 !important;
    border: 1px solid #d4c9b0 !important;
    border-bottom: none !important;
    margin-right: 2px !important;
    color: #5a4e3c !important;
    background: #faf7f0 !important;
    transition: all 0.2s;
}
.tab-nav button.selected {
    background: #1a3a5c !important;
    color: #c9a84c !important;
    border-color: #1a3a5c !important;
}
.tab-nav button:hover:not(.selected) {
    background: #ede4d3 !important;
    border-color: #c9a84c !important;
}
button.primary, .gr-button-primary {
    background: linear-gradient(135deg, #1a3a5c, #1f4d7a) !important;
    border: 1px solid #c9a84c !important;
    font-weight: 600 !important;
    letter-spacing: 1px !important;
    transition: all 0.2s;
}
button.primary:hover, .gr-button-primary:hover {
    background: linear-gradient(135deg, #1f4d7a, #256399) !important;
    box-shadow: 0 2px 12px rgba(26,58,92,0.25);
}
textarea, input[type="text"] {
    background: #fdfcf8 !important;
    border: 1px solid #d4c9b0 !important;
    border-radius: 6px !important;
}
textarea:focus, input[type="text"]:focus {
    border-color: #c9a84c !important;
    box-shadow: 0 0 0 2px rgba(201,168,76,0.2) !important;
    outline: none !important;
}
.output-box textarea {
    font-size: 14px !important; line-height: 1.8 !important;
    font-family: 'JetBrains Mono', 'Microsoft YaHei', monospace !important;
}
.gr-markdown { font-family: 'Inter', 'Noto Serif SC', 'Microsoft YaHei', serif !important; }
.gr-markdown h2 { color: #1a3a5c; border-bottom: 2px solid #c9a84c; padding-bottom: 4px; }
.gr-markdown h3 { color: #1f4d7a; }
.gr-markdown table { border-collapse: collapse; width: 100%; }
.gr-markdown th { background: #1a3a5c; color: #f5f0e8; padding: 8px 12px; font-weight: 600; }
.gr-markdown td { border: 1px solid #d4c9b0; padding: 6px 12px; }
.gr-markdown tr:nth-child(even) td { background: #fdfcf8; }
footer, .built-with-gradio, .api-docs, [class*="footer"], [class*="Footer"] { display: none !important; }
/* 加载进度条 */
.pending, .generating { min-height: 80px !important; }
.progress-bar, .eta-bar {
    height: 6px !important;
    border-radius: 3px !important;
    background: linear-gradient(90deg, #1a3a5c, #c9a84c) !important;
}
.wrap[style*="border"] {
    border: 2px solid #d4c9b0 !important;
    border-radius: 8px !important;
    background: #fdfcf8 !important;
}
"""

HEADER = """
<div class="main-header">
    <h1>AI 产品经理工作台</h1>
    <p>AI 驱动的产品分析 · 反馈分析 · PRD · 竞品 · 需求排序 · 会议纪要</p>
</div>
"""



def build_ui():
    with gr.Blocks(title="AI 产品经理工作台") as app:
        gr.HTML(HEADER)

        TAB_KEYS = {
            "tab1": "用户反馈分析",
            "tab2": "PRD生成",
            "tab3": "竞品分析",
            "tab4": "RICE排序",
            "tab5": "会议纪要",
        }
        TAB_LABELS = list(TAB_KEYS.values())

        # ═══════════════════════════════════════════════════════════════
        #  历史记录（页面顶部，Tabs 上方）
        # ═══════════════════════════════════════════════════════════════
        with gr.Accordion("历史记录", open=False, elem_classes="history-accordion"):
            with gr.Row():
                hist_module = gr.Radio(
                    choices=TAB_LABELS,
                    value=TAB_LABELS[0],
                    label="模块",
                    interactive=True,
                    scale=2,
                )
                hist_dropdown = gr.Dropdown(
                    choices=[],
                    value=None,
                    label="记录",
                    interactive=True,
                    scale=5,
                )
            hist_state = gr.State({})
            with gr.Row():
                view_btn = gr.Button("查看", size="sm")
                del_btn = gr.Button("删除", size="sm", variant="stop")
                clear_btn = gr.Button("清空本模块", size="sm")
                export_btn = gr.Button("导出 Word", size="sm", variant="secondary")
            export_file = gr.File(visible=False)
            hist_detail = gr.Markdown("*选择模块和记录后点击「查看」*")

        def on_module_change(module: str):
            opts, _ = format_dropdown_options(module)
            return gr.update(choices=opts, value=opts[0][1] if opts and opts[0][0] != "（暂无历史记录）" else None), {}

        hist_module.change(
            fn=on_module_change,
            inputs=hist_module,
            outputs=[hist_dropdown, hist_state],
        )

        hist_dropdown.change(
            fn=preview_history,
            inputs=hist_dropdown,
            outputs=hist_detail,
        )

        def on_view(selected: str):
            return view_history(selected)

        def on_delete(selected: str, module: str):
            return delete_history(selected, module)

        def on_clear(module: str):
            return clear_and_refresh(module)

        view_btn.click(
            fn=on_view,
            inputs=[hist_dropdown],
            outputs=[hist_detail],
        )
        del_btn.click(
            fn=on_delete,
            inputs=[hist_dropdown, hist_module],
            outputs=[hist_detail, hist_dropdown, hist_state],
        )
        clear_btn.click(
            fn=on_clear,
            inputs=hist_module,
            outputs=[hist_dropdown, hist_state],
        )

        def on_export(module: str):
            tmp = Path(tempfile.gettempdir()) / f"pm_workbench_output_{module}.md"
            if tmp.exists():
                path = export_to_docx(tmp.read_text(encoding="utf-8"), module)
                if path:
                    return gr.File(value=path, visible=True)
            return gr.File(visible=False)

        export_btn.click(
            fn=on_export,
            inputs=hist_module,
            outputs=export_file,
        )

        # 初始加载第一个模块的历史
        init_opts, _ = format_dropdown_options(TAB_LABELS[0])
        hist_dropdown.choices = init_opts

        with gr.Tabs(elem_classes="tab-nav") as tabs:
            # ================================================================
            #  Tab 1: 用户反馈分析
            # ================================================================
            with gr.TabItem("1. 用户反馈分析", id="tab1"):
                gr.Markdown("粘贴用户反馈，自动识别情感倾向、核心痛点、显性及隐性需求，并给出优先级建议。")
                with gr.Row():
                    with gr.Column(scale=1):
                        feedback_input = gr.Textbox(
                            label="用户反馈原文",
                            placeholder='粘贴用户反馈内容...\n\n示例：\n"这个APP的注册流程太复杂了，我填了5分钟还没完成。而且为什么不能微信一键登录？核心功能还不错，但是加载速度太慢了。"',
                            lines=8,
                        )
                        analyze_btn = gr.Button("开始分析", variant="primary", size="lg")
                    with gr.Column(scale=1):
                        feedback_output = gr.Markdown(
                            value="*粘贴用户反馈 → 点击按钮 → AI 自动识别情感倾向、提取核心痛点和改进建议*",
                        )

                conv_state = gr.State({})

                def feedback_task(text):
                    module = TAB_KEYS["tab1"]
                    task = f"【用户反馈分析】请分析以下用户反馈。如果输入是无意义乱码，请简短告知（一句话即可）。\n\n{text}"
                    for a, b, c, state in stream_agent(task, module, text[:80]):
                        yield a, b, c, module, state

                analyze_btn.click(
                    fn=feedback_task,
                    inputs=feedback_input,
                    outputs=[feedback_output, hist_dropdown, hist_state, hist_module, conv_state],
                )

                with gr.Row() as followup_row:
                    fu_input = gr.Textbox(label="追问", placeholder="对结果有疑问？继续提问...", lines=1, scale=5)
                    fu_btn = gr.Button("追问", size="sm", variant="secondary", scale=1)

                def feedback_followup(text, state):
                    if not state.get("messages"):
                        yield "**请先执行一次分析再追问**", state
                        return
                    original = ""
                    for h in load_history():
                        if h.get("id") == state["record_id"]:
                            original = h.get("output", "")
                            break
                    module = TAB_KEYS["tab1"]
                    fu_task = f"【追问】{text}"
                    for a, _b, _c, new_state in stream_agent(fu_task, module, text[:80], messages=state["messages"], record_id=state["record_id"]):
                        yield original + "\n\n---\n\n### 追问\n" + a, new_state

                fu_btn.click(
                    fn=feedback_followup,
                    inputs=[fu_input, conv_state],
                    outputs=[feedback_output, conv_state],
                )

            # ================================================================
            #  Tab 2: PRD 自动生成
            # ================================================================
            with gr.TabItem("2. PRD 自动生成", id="tab2"):
                gr.Markdown("输入产品想法，自动生成完整 PRD：涵盖概述、市场分析、功能列表、用户故事、成功指标与风险评估。")
                idea_input = gr.Textbox(
                    label="产品想法",
                    placeholder="如：做一个帮助小商家 5 分钟搭建外卖小程序的 SaaS 工具",
                    lines=3,
                )
                prd_btn = gr.Button("生成 PRD", variant="primary", size="lg")
                prd_output = gr.Markdown("*输入产品想法 → 点击按钮 → AI 拆解为背景/市场/功能/用户故事/指标/风险等章节*")

                conv_state2 = gr.State({})

                def prd_task(text):
                    module = TAB_KEYS["tab2"]
                    task = f"【PRD 生成】请为以下产品想法撰写 PRD。如果输入是无意义乱码，请简短告知（一句话即可）。\n\n{text}"
                    for a, b, c, state in stream_agent(task, module, text[:80]):
                        yield a, b, c, module, state
                prd_btn.click(
                    fn=prd_task,
                    inputs=idea_input,
                    outputs=[prd_output, hist_dropdown, hist_state, hist_module, conv_state2],
                )

                with gr.Row() as followup_row2:
                    fu_input2 = gr.Textbox(label="追问", placeholder="对结果有疑问？继续提问...", lines=1, scale=5)
                    fu_btn2 = gr.Button("追问", size="sm", variant="secondary", scale=1)

                def prd_followup(text, state):
                    if not state.get("messages"):
                        yield "**请先执行一次分析再追问**", state
                        return
                    original = ""
                    for h in load_history():
                        if h.get("id") == state["record_id"]:
                            original = h.get("output", "")
                            break
                    module = TAB_KEYS["tab2"]
                    fu_task = f"【追问】{text}"
                    for a, _b, _c, new_state in stream_agent(fu_task, module, text[:80], messages=state["messages"], record_id=state["record_id"]):
                        yield original + "\n\n---\n\n### 追问\n" + a, new_state

                fu_btn2.click(
                    fn=prd_followup,
                    inputs=[fu_input2, conv_state2],
                    outputs=[prd_output, conv_state2],
                )

            # ================================================================
            #  Tab 3: 竞品分析
            # ================================================================
            with gr.TabItem("3. 竞品分析", id="tab3"):
                gr.Markdown("输入产品名称，自动扫描竞品格局、完成 SWOT 分析，输出差异化策略与市场定位建议。")
                with gr.Row():
                    product_input = gr.Textbox(label="产品名称", placeholder="如：飞书文档")
                    competitors_hint = gr.Textbox(
                        label="已知竞品（选填，逗号分隔）",
                        placeholder="如：Notion, 语雀, 石墨文档",
                    )
                comp_btn = gr.Button("开始竞品分析", variant="primary", size="lg")
                comp_output = gr.Markdown("*输入产品名称 + 已知竞品 → 点击按钮 → AI 扫描竞品格局 → SWOT 分析 → 输出差异化策略*")

                conv_state3 = gr.State({})

                def comp_task(product, competitors):
                    task = f"【竞品分析】请对「{product}」进行竞品分析"
                    if competitors:
                        task += f"，已知竞品包括：{competitors}"
                    task += "\n\n如果输入是无意义乱码，请简短告知（一句话即可）。"
                    module = TAB_KEYS["tab3"]
                    preview = product[:80] if product else ""
                    for a, b, c, state in stream_agent(task, module, preview):
                        yield a, b, c, module, state
                comp_btn.click(
                    fn=comp_task,
                    inputs=[product_input, competitors_hint],
                    outputs=[comp_output, hist_dropdown, hist_state, hist_module, conv_state3],
                )

                with gr.Row() as followup_row3:
                    fu_input3 = gr.Textbox(label="追问", placeholder="对结果有疑问？继续提问...", lines=1, scale=5)
                    fu_btn3 = gr.Button("追问", size="sm", variant="secondary", scale=1)

                def comp_followup(text, state):
                    if not state.get("messages"):
                        yield "**请先执行一次分析再追问**", state
                        return
                    original = ""
                    for h in load_history():
                        if h.get("id") == state["record_id"]:
                            original = h.get("output", "")
                            break
                    module = TAB_KEYS["tab3"]
                    fu_task = f"【追问】{text}"
                    for a, _b, _c, new_state in stream_agent(fu_task, module, text[:80], messages=state["messages"], record_id=state["record_id"]):
                        yield original + "\n\n---\n\n### 追问\n" + a, new_state

                fu_btn3.click(
                    fn=comp_followup,
                    inputs=[fu_input3, conv_state3],
                    outputs=[comp_output, conv_state3],
                )

            # ================================================================
            #  Tab 4: 需求优先级 (RICE)
            # ================================================================
            with gr.TabItem("4. 需求优先级 (RICE)", id="tab4"):
                gr.Markdown("输入需求列表，用 RICE 框架（触达 x 影响 x 把握 / 工作量）自动打分排序，分梯队输出执行建议。")
                features_input = gr.Textbox(
                    label="需求列表",
                    placeholder="每行一个需求...\n\n示例：\n1. 微信/支付宝一键登录\n2. 订单导出 Excel\n3. 重构管理后台 UI\n4. 接入智能客服\n5. 会员积分体系",
                    lines=10,
                )
                rice_btn = gr.Button("RICE 排序", variant="primary", size="lg")
                rice_output = gr.Markdown("*输入需求列表（每行一个）→ 点击按钮 → AI 按 RICE 框架打分，分梯队输出执行建议*")

                conv_state4 = gr.State({})

                def rice_task(features):
                    task = f"【需求优先级排序】请用 RICE 框架对以下需求排序。如果输入是无意义乱码，请简短告知（一句话即可）。\n\n{features}"
                    module = TAB_KEYS["tab4"]
                    for a, b, c, state in stream_agent(task, module, features[:80]):
                        yield a, b, c, module, state
                rice_btn.click(
                    fn=rice_task,
                    inputs=features_input,
                    outputs=[rice_output, hist_dropdown, hist_state, hist_module, conv_state4],
                )

                with gr.Row() as followup_row4:
                    fu_input4 = gr.Textbox(label="追问", placeholder="对结果有疑问？继续提问...", lines=1, scale=5)
                    fu_btn4 = gr.Button("追问", size="sm", variant="secondary", scale=1)

                def rice_followup(text, state):
                    if not state.get("messages"):
                        yield "**请先执行一次分析再追问**", state
                        return
                    original = ""
                    for h in load_history():
                        if h.get("id") == state["record_id"]:
                            original = h.get("output", "")
                            break
                    module = TAB_KEYS["tab4"]
                    fu_task = f"【追问】{text}"
                    for a, _b, _c, new_state in stream_agent(fu_task, module, text[:80], messages=state["messages"], record_id=state["record_id"]):
                        yield original + "\n\n---\n\n### 追问\n" + a, new_state

                fu_btn4.click(
                    fn=rice_followup,
                    inputs=[fu_input4, conv_state4],
                    outputs=[rice_output, conv_state4],
                )

            # ================================================================
            #  Tab 5: 会议纪要转行动项
            # ================================================================
            with gr.TabItem("5. 会议纪要转行动项", id="tab5"):
                gr.Markdown("粘贴会议记录，自动提取会议概要、待办事项表、关键决议及后续跟进事项，避免遗漏。")
                meeting_input = gr.Textbox(
                    label="会议记录",
                    placeholder="粘贴会议记录...\n\n示例：\n产品周会 2024.1.15\n参会：张三(PM)、李四(开发)、王五(设计)\n1. 讨论了注册优化，张三建议先做微信登录，李四说需要2周\n2. 王五展示了新版首页，大家觉得配色需要调，改红色系为蓝色系\n3. 用户反馈加载慢，李四说需要性能优化，预计3周",
                    lines=10,
                )
                meeting_btn = gr.Button("提取行动项", variant="primary", size="lg")
                meeting_output = gr.Markdown("*粘贴会议原始记录 → 点击按钮 → AI 自动提取待办事项、决议和责任人*")

                conv_state5 = gr.State({})

                def meeting_task(notes):
                    task = f"【会议纪要】请从以下会议记录中提取待办事项。如果输入是无意义乱码，请简短告知（一句话即可）。\n\n{notes}"
                    module = TAB_KEYS["tab5"]
                    for a, b, c, state in stream_agent(task, module, notes[:80]):
                        yield a, b, c, module, state
                meeting_btn.click(
                    fn=meeting_task,
                    inputs=meeting_input,
                    outputs=[meeting_output, hist_dropdown, hist_state, hist_module, conv_state5],
                )

                with gr.Row() as followup_row5:
                    fu_input5 = gr.Textbox(label="追问", placeholder="对结果有疑问？继续提问...", lines=1, scale=5)
                    fu_btn5 = gr.Button("追问", size="sm", variant="secondary", scale=1)

                def meeting_followup(text, state):
                    if not state.get("messages"):
                        yield "**请先执行一次分析再追问**", state
                        return
                    original = ""
                    for h in load_history():
                        if h.get("id") == state["record_id"]:
                            original = h.get("output", "")
                            break
                    module = TAB_KEYS["tab5"]
                    fu_task = f"【追问】{text}"
                    for a, _b, _c, new_state in stream_agent(fu_task, module, text[:80], messages=state["messages"], record_id=state["record_id"]):
                        yield original + "\n\n---\n\n### 追问\n" + a, new_state

                fu_btn5.click(
                    fn=meeting_followup,
                    inputs=[fu_input5, conv_state5],
                    outputs=[meeting_output, conv_state5],
                )

    return app


# ============================================================
#  启动入口
# ============================================================

if __name__ == "__main__":
    app = build_ui()
    print("=" * 60)
    print("  AI 产品经理工作台 (Agent 模式)")
    print("  7 个 PM 工具 | ReAct Agent 自主调度 | 流式输出 | 历史记录")
    print("  http://localhost:7860")
    print("=" * 60)
    app.launch(
        server_name="127.0.0.1",
        server_port=7860,
        share=False,
        css=CUSTOM_CSS,
    )
