from __future__ import annotations

import argparse
import os
import queue
import re
import sys
import threading
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph
from dotenv import load_dotenv
from openai import OpenAI


DEEPSEEK_BASE_URL = "https://api.deepseek.com"
DEFAULT_MODEL = "deepseek-chat"
TRANSLATION_SEPARATOR = "\n---SEGMENT---\n"
MINCHO_FONT = "Yu Mincho"
LATIN_FONT = "Times New Roman"
MAIN_TITLE_SIZE = 12
SUBTITLE_SIZE = 11
BODY_SIZE = 10.5
MAIN_TITLE_LINE_SPACING = 14
SUBTITLE_LINE_SPACING = 13
BODY_LINE_SPACING = 12.5
COMMON_SUBTITLE_KEYWORDS = {
    "研究背景",
    "先行研究",
    "研究の背景",
    "先行研究の検討",
    "研究目的",
    "研究の目的",
    "研究内容",
    "研究の内容",
    "研究方法",
    "研究の方法",
    "研究計画",
    "研究计划",
    "研究計画書",
    "研究计划书",
    "研究意義",
    "研究意义",
    "研究の意義",
    "研究課題",
    "研究课题",
    "研究の課題",
    "期待される成果",
    "予想される成果",
    "今後の課題",
    "研究スケジュール",
    "問題意識",
    "本研究の目的",
    "研究対象",
    "研究の対象",
    "研究特色",
    "研究の特色",
    "研究概要",
    "研究の概要",
    "研究動機",
    "研究の動機",
    "研究現状",
    "研究の現状",
}
CIRCLED_NUMBERS = {
    1: "①",
    2: "②",
    3: "③",
    4: "④",
    5: "⑤",
    6: "⑥",
    7: "⑦",
    8: "⑧",
    9: "⑨",
    10: "⑩",
    11: "⑪",
    12: "⑫",
    13: "⑬",
    14: "⑭",
    15: "⑮",
    16: "⑯",
    17: "⑰",
    18: "⑱",
    19: "⑲",
    20: "⑳",
}


def configure_console_encoding() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")


@dataclass
class TextBlock:
    index: int
    text: str


def iter_paragraphs(document: Document) -> Iterable:
    seen: set[int] = set()
    roots = [document.element.body]

    for section in document.sections:
        roots.extend(
            [
                section.header._element,
                section.footer._element,
                section.first_page_header._element,
                section.first_page_footer._element,
                section.even_page_header._element,
                section.even_page_footer._element,
            ]
        )

    for root in roots:
        for paragraph_element in root.iter(qn("w:p")):
            element_id = id(paragraph_element)
            if element_id in seen:
                continue
            seen.add(element_id)
            yield Paragraph(paragraph_element, document)


def paragraph_text(paragraph) -> str:
    return "".join(run.text for run in paragraph.runs) if paragraph.runs else paragraph.text


def set_paragraph_text(paragraph, text: str) -> None:
    if paragraph.runs:
        paragraph.runs[0].text = text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(text)


def set_run_font(run, font_name: str, size_pt: float, bold: bool = False) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold

    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    r_fonts.set(qn("w:ascii"), font_name)
    r_fonts.set(qn("w:hAnsi"), font_name)
    r_fonts.set(qn("w:eastAsia"), font_name)


def set_paragraph_format(
    paragraph,
    font_name: str,
    size_pt: float,
    bold: bool = False,
    line_spacing_pt: float = BODY_LINE_SPACING,
    space_after_pt: float = 0,
) -> None:
    if not paragraph.runs:
        paragraph.add_run("")

    for run in paragraph.runs:
        set_run_font(run, font_name, size_pt, bold)

    paragraph_format = paragraph.paragraph_format
    paragraph_format.line_spacing = Pt(line_spacing_pt)
    paragraph_format.space_before = Pt(0)
    paragraph_format.space_after = Pt(space_after_pt)


def insert_blank_paragraph_before(paragraph) -> Paragraph:
    blank_element = OxmlElement("w:p")
    paragraph._p.addprevious(blank_element)
    blank_paragraph = Paragraph(blank_element, paragraph._parent)
    set_paragraph_format(
        blank_paragraph,
        MINCHO_FONT,
        BODY_SIZE,
        bold=False,
        line_spacing_pt=BODY_LINE_SPACING,
        space_after_pt=0,
    )
    return blank_paragraph


def previous_paragraph_is_blank(paragraph) -> bool:
    previous = paragraph._p.getprevious()
    if previous is None:
        return False
    return not "".join(previous.itertext()).strip()


def ensure_blank_paragraph_before(paragraph) -> None:
    if not previous_paragraph_is_blank(paragraph):
        insert_blank_paragraph_before(paragraph)


def convert_leading_number_to_circled(text: str) -> str:
    stripped = text.lstrip()
    leading_spaces = text[: len(text) - len(stripped)]
    patterns = [
        r"^[\(（](\d+)[\)）]\s*(.+)$",
        r"^(\d+)[\)）]\s*(.+)$",
    ]

    for pattern in patterns:
        match = re.match(pattern, stripped)
        if not match:
            continue

        number = int(match.group(1))
        circled = CIRCLED_NUMBERS.get(number)
        if not circled:
            return text
        return f"{leading_spaces}{circled} {match.group(2)}"

    return text


def strip_top_level_heading_number(text: str) -> str:
    stripped = text.strip()
    patterns = [
        r"^\d+[\.\．、]\s*(.+)$",
        r"^[一二三四五六七八九十]+[、\.．]\s*(.+)$",
        r"^第[一二三四五六七八九十百\d]+[章節节]\s*(.+)$",
        r"^[IVXLCDM]+[\.\)]\s*(.+)$",
    ]
    for pattern in patterns:
        match = re.match(pattern, stripped, flags=re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return stripped


def normalize_common_japanese_terms(text: str) -> str:
    replacements = {
        "研究计划书": "研究計画書",
        "研究計画书": "研究計画書",
        "计划书": "計画書",
        "计划": "計画",
        "课题": "課題",
        "问题": "問題",
        "现状": "現状",
        "意义": "意義",
        "目标": "目標",
        "申请": "申請",
        "大学院": "大学院",
    }
    normalized = text
    for source, target in replacements.items():
        normalized = normalized.replace(source, target)
    return normalized


def is_reference_heading(text: str) -> bool:
    normalized = re.sub(r"^[\d①-⑳\.\．、\s\(\)（）]+", "", text.strip().lower())
    exact_headings = {
        "参考文献",
        "參考文獻",
        "引用文献",
        "引用・参考文献",
        "参考資料",
        "主要参考文献",
        "参考文献一覧",
        "参考・引用文献",
        "文献",
        "references",
        "reference",
        "bibliography",
    }
    if normalized in exact_headings:
        return True

    return any(
        keyword in normalized
        for keyword in ("参考文献", "引用文献", "参考資料", "bibliography", "references")
    ) and len(normalized) <= 30


def is_top_level_subtitle(text: str) -> bool:
    stripped = text.strip()
    if not stripped or len(stripped) > 45:
        return False

    if is_body_point_heading(stripped):
        return False

    unnumbered = strip_top_level_heading_number(stripped)
    if unnumbered != stripped and is_body_point_heading(stripped):
        return False

    normalized = re.sub(r"[\s　:：]", "", unnumbered)
    if normalized in COMMON_SUBTITLE_KEYWORDS:
        return True

    return any(keyword in normalized for keyword in COMMON_SUBTITLE_KEYWORDS)


def is_body_point_heading(text: str) -> bool:
    stripped = text.strip()
    if len(stripped) > 80:
        return False

    patterns = [
        r"^[\(（]\d+[\)）]\s*\S+",
        r"^\d+[\)）]\s*\S+",
        r"^\d+\-\d+[\.\．、]?\s*\S+",
    ]
    return any(re.match(pattern, stripped, flags=re.IGNORECASE) for pattern in patterns)


def is_subtitle(paragraph, text: str) -> bool:
    stripped = text.strip()
    if not stripped or len(stripped) > 60:
        return False

    style_name = (paragraph.style.name or "").lower() if paragraph.style else ""
    if "heading" in style_name or "标题" in style_name or "見出し" in style_name:
        return True

    return is_top_level_subtitle(stripped)


def apply_document_formatting(document: Document) -> None:
    paragraphs = list(iter_paragraphs(document))
    first_content_seen = False
    first_subtitle_seen = False
    in_references = False

    for paragraph in paragraphs:
        text = paragraph_text(paragraph).strip()
        if not text:
            continue

        if not first_content_seen:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_paragraph_format(
                paragraph,
                MINCHO_FONT,
                MAIN_TITLE_SIZE,
                bold=True,
                line_spacing_pt=MAIN_TITLE_LINE_SPACING,
                space_after_pt=3,
            )
            first_content_seen = True
            continue

        if is_reference_heading(text):
            in_references = True
            ensure_blank_paragraph_before(paragraph)
            set_paragraph_format(
                paragraph,
                MINCHO_FONT,
                SUBTITLE_SIZE,
                bold=True,
                line_spacing_pt=SUBTITLE_LINE_SPACING,
                space_after_pt=2,
            )
            continue

        if in_references:
            set_paragraph_format(
                paragraph,
                LATIN_FONT,
                BODY_SIZE,
                bold=False,
                line_spacing_pt=BODY_LINE_SPACING,
                space_after_pt=0,
            )
            continue

        if is_subtitle(paragraph, text):
            if first_subtitle_seen:
                ensure_blank_paragraph_before(paragraph)
            first_subtitle_seen = True
            set_paragraph_format(
                paragraph,
                MINCHO_FONT,
                SUBTITLE_SIZE,
                bold=True,
                line_spacing_pt=SUBTITLE_LINE_SPACING,
                space_after_pt=2,
            )
        elif is_body_point_heading(text):
            circled_text = convert_leading_number_to_circled(paragraph_text(paragraph))
            if circled_text != paragraph_text(paragraph):
                set_paragraph_text(paragraph, circled_text)
            set_paragraph_format(
                paragraph,
                MINCHO_FONT,
                BODY_SIZE,
                bold=True,
                line_spacing_pt=BODY_LINE_SPACING,
                space_after_pt=0,
            )
        else:
            set_paragraph_format(
                paragraph,
                MINCHO_FONT,
                BODY_SIZE,
                bold=False,
                line_spacing_pt=BODY_LINE_SPACING,
                space_after_pt=0,
            )


def collect_text_blocks(document: Document) -> list[TextBlock]:
    blocks: list[TextBlock] = []
    for index, paragraph in enumerate(iter_paragraphs(document)):
        text = paragraph_text(paragraph)
        if text.strip():
            blocks.append(TextBlock(index=index, text=text))
    return blocks


def chunk_blocks(blocks: list[TextBlock], max_chars: int = 4500) -> Iterable[list[TextBlock]]:
    chunk: list[TextBlock] = []
    length = 0

    for block in blocks:
        projected = length + len(block.text) + len(TRANSLATION_SEPARATOR)
        if chunk and projected > max_chars:
            yield chunk
            chunk = []
            length = 0

        chunk.append(block)
        length += len(block.text) + len(TRANSLATION_SEPARATOR)

    if chunk:
        yield chunk


def build_client() -> OpenAI:
    load_dotenv()
    api_key = os.getenv("DEEPSEEK_API_KEY")
    if not api_key:
        raise RuntimeError("缺少 DEEPSEEK_API_KEY。请在 .env 或环境变量中设置 DeepSeek API Key。")

    return OpenAI(api_key=api_key, base_url=DEEPSEEK_BASE_URL)


def translate_chunk(client: OpenAI, model: str, texts: list[str]) -> list[str]:
    joined = TRANSLATION_SEPARATOR.join(texts)
    system_prompt = (
        "你是专业的中日学术文档翻译员。请把用户提供的中文研究计划书内容翻译成自然、正式、"
        "适合提交给日本大学或研究机构的日语。保留原意、数字、专有名词、引用标号和段落数量。"
        "标题也必须使用日语用字和表达，例如“研究计划书”应译为“研究計画書”。"
        "中文正文句子必须翻译成日语表达，不要原样保留中文语序；只有已经完全符合日语写法的短标题或专有名词可以保持不变。"
        "不要添加解释，不要省略内容。"
    )
    user_prompt = (
        "请逐段翻译以下文本。每段之间用完全相同的分隔符 ---SEGMENT--- 分隔，"
        "输出也必须使用相同数量的分隔符。\n\n"
        f"{joined}"
    )

    response = client.chat.completions.create(
        model=model,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        temperature=0.2,
    )

    content = response.choices[0].message.content or ""
    translated = [part.strip() for part in content.split("---SEGMENT---")]

    if len(translated) != len(texts):
        fallback_prompt = (
            "上一次输出段落数不一致。请严格逐行翻译下面的 JSON 数组，返回 JSON 字符串数组，"
            "数组长度必须完全相同，不要输出任何额外文本。\n\n"
            f"{texts}"
        )
        retry = client.chat.completions.create(
            model=model,
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": fallback_prompt},
            ],
            temperature=0.1,
        )
        retry_content = retry.choices[0].message.content or ""
        translated = _parse_json_string_array(retry_content)

    if len(translated) != len(texts):
        raise RuntimeError(
            f"DeepSeek 返回段落数不一致：输入 {len(texts)} 段，输出 {len(translated)} 段。"
        )

    return translated


def _parse_json_string_array(raw: str) -> list[str]:
    import json
    import re

    cleaned = raw.strip()
    fenced = re.search(r"```(?:json)?\s*(.*?)```", cleaned, flags=re.DOTALL)
    if fenced:
        cleaned = fenced.group(1).strip()

    parsed = json.loads(cleaned)
    if not isinstance(parsed, list) or not all(isinstance(item, str) for item in parsed):
        raise ValueError("DeepSeek 返回内容不是 JSON 字符串数组。")
    return parsed


def translate_docx(input_path: Path, output_path: Path, progress=None) -> None:
    if input_path.suffix.lower() != ".docx":
        raise ValueError("目前只支持 .docx 文件。请先把 Word 文档另存为 .docx。")

    document = Document(str(input_path))
    paragraphs = list(iter_paragraphs(document))
    blocks = collect_text_blocks(document)

    if not blocks:
        raise ValueError("没有找到可翻译的正文或表格文字。")

    if progress:
        progress(f"已找到 {len(blocks)} 个可翻译段落。")

    client = build_client()
    model = os.getenv("DEEPSEEK_MODEL", DEFAULT_MODEL)
    translated_by_index: dict[int, str] = {}
    chunks = list(chunk_blocks(blocks))

    for chunk_number, chunk in enumerate(chunks, start=1):
        if progress:
            progress(f"正在翻译第 {chunk_number}/{len(chunks)} 批，共 {len(chunk)} 段...")
        translations = translate_chunk(client, model, [block.text for block in chunk])
        for block, translated_text in zip(chunk, translations):
            translated_by_index[block.index] = normalize_common_japanese_terms(translated_text)

    for index, translated_text in translated_by_index.items():
        set_paragraph_text(paragraphs[index], translated_text)

    if progress:
        progress("正在整理字体和标题格式...")
    apply_document_formatting(document)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(output_path))


def run_cli(args: argparse.Namespace) -> int:
    input_path = Path(args.input).expanduser().resolve()
    output_path = (
        Path(args.output).expanduser().resolve()
        if args.output
        else input_path.with_name(f"{input_path.stem}_ja.docx")
    )

    translate_docx(input_path, output_path, progress=print)
    print(f"完成：{output_path}")
    return 0


def run_gui() -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Word 翻译(青藤陈个人使用，勿外传)")
    root.geometry("620x260")
    root.minsize(560, 240)

    input_var = tk.StringVar()
    output_var = tk.StringVar()
    status_var = tk.StringVar(value="请选择中文 .docx 文件")
    events: queue.Queue[tuple[str, str]] = queue.Queue()

    def choose_input() -> None:
        filename = filedialog.askopenfilename(
            title="选择中文 Word 文档",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")],
        )
        if not filename:
            return
        input_var.set(filename)
        path = Path(filename)
        output_var.set(str(path.with_name(f"{path.stem}_ja.docx")))

    def choose_output() -> None:
        filename = filedialog.asksaveasfilename(
            title="选择输出 Word 文档",
            defaultextension=".docx",
            filetypes=[("Word 文档", "*.docx")],
        )
        if filename:
            output_var.set(filename)

    def poll_events() -> None:
        try:
            while True:
                kind, payload = events.get_nowait()
                if kind == "status":
                    status_var.set(payload)
                elif kind == "done":
                    status_var.set("翻译完成")
                    start_button.configure(state="normal")
                    messagebox.showinfo("完成", f"已输出：\n{payload}")
                elif kind == "error":
                    status_var.set("翻译失败")
                    start_button.configure(state="normal")
                    messagebox.showerror("错误", payload)
        except queue.Empty:
            pass
        root.after(150, poll_events)

    def start_translation() -> None:
        input_path = input_var.get().strip()
        output_path = output_var.get().strip()
        if not input_path or not output_path:
            messagebox.showwarning("缺少文件", "请先选择输入和输出 Word 文档。")
            return

        start_button.configure(state="disabled")
        status_var.set("准备翻译...")

        def worker() -> None:
            try:
                translate_docx(
                    Path(input_path),
                    Path(output_path),
                    progress=lambda message: events.put(("status", message)),
                )
                events.put(("done", output_path))
            except Exception as exc:
                events.put(("error", str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    frame = ttk.Frame(root, padding=18)
    frame.pack(fill="both", expand=True)
    frame.columnconfigure(1, weight=1)

    ttk.Label(frame, text="输入文档").grid(row=0, column=0, sticky="w", pady=8)
    ttk.Entry(frame, textvariable=input_var).grid(row=0, column=1, sticky="ew", padx=8)
    ttk.Button(frame, text="选择", command=choose_input).grid(row=0, column=2)

    ttk.Label(frame, text="输出文档").grid(row=1, column=0, sticky="w", pady=8)
    ttk.Entry(frame, textvariable=output_var).grid(row=1, column=1, sticky="ew", padx=8)
    ttk.Button(frame, text="选择", command=choose_output).grid(row=1, column=2)

    ttk.Label(frame, textvariable=status_var).grid(row=2, column=0, columnspan=3, sticky="w", pady=16)

    start_button = ttk.Button(frame, text="开始翻译", command=start_translation)
    start_button.grid(row=3, column=0, columnspan=3, sticky="ew", pady=8)

    poll_events()
    root.mainloop()


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="把中文 .docx 研究计划书翻译成日语 .docx。")
    parser.add_argument("input", nargs="?", help="输入 .docx 文件路径；不填则打开图形界面。")
    parser.add_argument("-o", "--output", help="输出 .docx 文件路径。")
    return parser.parse_args()


def main() -> int:
    configure_console_encoding()
    args = parse_args()
    if args.input:
        return run_cli(args)

    run_gui()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
