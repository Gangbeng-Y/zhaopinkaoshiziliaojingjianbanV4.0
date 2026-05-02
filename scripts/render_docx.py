from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Any


EXAM_SUFFIX = "真题试卷解析版"
HOT_SUFFIX = "时事热点押题资料"
EXAM_TITLE_FONT = "方正小标宋_GBK"
EXAM_BODY_FONT = "方正仿宋_GB18030"
HOT_TITLE_FONT = "方正小标宋简体"
HOT_BODY_FONT = "方正仿宋_GB18030"
EXAM_SECTION_TYPES = (
    "单选题",
    "多选题",
    "不定项选择题",
    "判断题",
    "填空题",
    "选择题",
    "简答题",
    "论述题",
    "案例分析题",
    "应用题",
    "公文写作",
    "作文题",
)


def project_root() -> Path:
    return Path(__file__).resolve().parents[1]


def load_manifest(root: Path, manifest_path: str | None) -> dict[str, Any]:
    path = Path(manifest_path) if manifest_path else root / "batch_work" / "latest_manifest.json"
    if not path.is_absolute():
        path = root / path
    return json.loads(path.read_text(encoding="utf-8"))


def safe_filename(value: str) -> str:
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", value).strip()
    value = re.sub(r"\s+", "", value)
    return value or "未命名学校"


def output_name(task: dict[str, Any], suffix: str) -> str:
    school = safe_filename(str(task.get("school_name") or task.get("original_image_stem") or "未命名学校"))
    year = safe_filename(str(task.get("exam_year") or ""))
    if year:
        return f"{school}-{year}-{suffix}.docx"
    return f"{school}-{suffix}.docx"


def document_title(task: dict[str, Any], doc_key: str) -> str:
    school = str(task.get("school_name") or task.get("original_image_stem") or "未命名学校").strip()
    year = str(task.get("exam_year") or "2025").strip()
    position = str(task.get("position_name") or "辅导员").strip()
    if doc_key == "exam_analysis":
        return f"{year}年{school}{position}笔试真题"
    return f"2026年{school}{position}招聘笔试主观题热点押题"


def clean_markdown(text: str) -> str:
    text = text.strip().lstrip("\ufeff")
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    text = re.sub(r"__(.+?)__", r"\1", text)
    text = text.replace("*", "")
    return text.strip()


def set_rfonts(rpr: Any, font_name: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for key in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(key), font_name)


def set_run_font(run: Any, font_name: str, size_pt: int, bold: bool | None = None) -> None:
    from docx.shared import Pt

    run.font.name = font_name
    run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    set_rfonts(run._element.get_or_add_rPr(), font_name)


def set_style_font(style: Any, font_name: str, size_pt: int, bold: bool | None = None) -> None:
    from docx.shared import Pt

    style.font.name = font_name
    style.font.size = Pt(size_pt)
    if bold is not None:
        style.font.bold = bold
    set_rfonts(style._element.get_or_add_rPr(), font_name)


def configure_document(document: Any, doc_key: str) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt

    section = document.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(1.91)
    section.right_margin = Cm(1.91)

    styles = document.styles
    body_font = EXAM_BODY_FONT if doc_key == "exam_analysis" else HOT_BODY_FONT
    set_style_font(styles["Normal"], body_font, 14)
    styles["Normal"].paragraph_format.line_spacing = Pt(17)
    styles["Normal"].paragraph_format.space_before = Pt(0)
    styles["Normal"].paragraph_format.space_after = Pt(3 if doc_key == "exam_analysis" else 0)

    for style_name in ("Heading 1", "Heading 2", "Heading 3"):
        set_style_font(styles[style_name], body_font, 14, True)
        styles[style_name].paragraph_format.line_spacing = Pt(17)
        styles[style_name].paragraph_format.space_before = Pt(6)
        styles[style_name].paragraph_format.space_after = Pt(2)

    if doc_key == "exam_analysis":
        styles["Heading 1"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        styles["Heading 2"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        styles["Heading 1"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT


def add_title(document: Any, title: str, doc_key: str) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.line_spacing = Pt(31)
    paragraph.paragraph_format.space_after = Pt(8)
    run = paragraph.add_run(title)
    font = EXAM_TITLE_FONT if doc_key == "exam_analysis" else HOT_TITLE_FONT
    set_run_font(run, font, 26)


def add_manual_toc(document: Any, title: str, entries: list[tuple[int, str]] | list[str]) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    toc_title = document.add_paragraph()
    toc_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    toc_title.paragraph_format.space_before = Pt(4)
    toc_title.paragraph_format.space_after = Pt(4)
    run = toc_title.add_run(title)
    set_run_font(run, EXAM_BODY_FONT, 14, True)

    for entry in entries:
        if isinstance(entry, tuple):
            level, text = entry
            prefix = "    " if level > 1 else ""
        else:
            prefix = ""
            text = entry
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.left_indent = Pt(18 if prefix else 0)
        paragraph.paragraph_format.line_spacing = Pt(17)
        run = paragraph.add_run(f"{prefix}{text}")
        set_run_font(run, EXAM_BODY_FONT, 14)


def exam_toc_level(text: str) -> int | None:
    if re.match(r"^20\d{2}年?.{0,50}笔试真题", text):
        return 1
    section_pattern = "|".join(re.escape(item) for item in EXAM_SECTION_TYPES)
    if re.match(rf"^[一二三四五六七八九十]+、(?:{section_pattern})(?:（[^）]+）)?$", text):
        return 2
    return None


def collect_exam_toc(markdown: str, title: str) -> list[tuple[int, str]]:
    entries: list[tuple[int, str]] = []
    seen: set[tuple[int, str]] = set()
    for raw in markdown.splitlines():
        line = clean_markdown(re.sub(r"^#{1,4}\s+", "", raw.strip()))
        if not line or line == title:
            continue
        level = exam_toc_level(line)
        if level and (level, line) not in seen:
            entries.append((level, line))
            seen.add((level, line))
    return entries


def collect_hot_toc(markdown: str, title: str) -> list[str]:
    entries: list[str] = []
    seen: set[str] = set()
    for raw in markdown.splitlines():
        stripped = raw.strip()
        heading = re.match(r"^(?:#{2,4}\s+)?([一二三四五六七八九十]+、.+)$", stripped)
        if not heading:
            continue
        text = clean_markdown(heading.group(1))
        if text == title or re.match(r"^\d+[.)、．]\s*", text):
            continue
        if text not in seen:
            entries.append(text)
            seen.add(text)
    return entries


def add_exam_paragraph(document: Any, text: str, *, bold: bool = False, size: int = 14) -> None:
    from docx.shared import Pt

    paragraph = document.add_paragraph()
    paragraph.paragraph_format.line_spacing = Pt(17)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(3)
    paragraph.paragraph_format.first_line_indent = Pt(0)
    for label in ("【答案】", "【解析】", "【参考答案】", "【作答思路】"):
        if text.startswith(label):
            label_run = paragraph.add_run(label)
            set_run_font(label_run, EXAM_BODY_FONT, size, True)
            rest = text[len(label) :]
            if rest:
                rest_run = paragraph.add_run(rest)
                set_run_font(rest_run, EXAM_BODY_FONT, size)
            return
    run = paragraph.add_run(text)
    set_run_font(run, EXAM_BODY_FONT, size, bold)


def add_exam_heading(document: Any, text: str, level: int) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    paragraph = document.add_paragraph(style="Heading 1" if level == 1 else "Heading 2")
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Pt(0)
    run = paragraph.add_run(text)
    set_run_font(run, EXAM_TITLE_FONT if level == 1 else EXAM_BODY_FONT, 26 if level == 1 else 18, True)


def add_hot_paragraph(document: Any, text: str, *, question: bool = False) -> None:
    from docx.shared import Pt

    paragraph = document.add_paragraph()
    paragraph.paragraph_format.line_spacing = Pt(17)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(2 if question else 0)
    paragraph.paragraph_format.first_line_indent = Pt(0 if question else 28)
    run = paragraph.add_run(text)
    set_run_font(run, HOT_BODY_FONT, 15 if question else 14, True if question else None)


def add_hot_heading(document: Any, text: str) -> None:
    from docx.shared import Pt

    paragraph = document.add_paragraph(style="Heading 1")
    paragraph.paragraph_format.first_line_indent = Pt(0)
    run = paragraph.add_run(text)
    set_run_font(run, HOT_BODY_FONT, 16, True)


def render_exam(markdown: str, output_path: Path, title: str) -> None:
    from docx import Document

    document = Document()
    configure_document(document, "exam_analysis")
    add_title(document, title, "exam_analysis")
    add_manual_toc(document, "笔试真题目录", collect_exam_toc(markdown, title))

    for raw in markdown.splitlines():
        stripped = raw.strip()
        if not stripped:
            continue
        text = clean_markdown(re.sub(r"^#{1,4}\s+", "", stripped))
        if not text or text == title or text == "目录":
            continue
        if text == "（考生回忆版·解析版）":
            add_title(document, text, "exam_analysis")
            continue
        level = exam_toc_level(text)
        if level:
            add_exam_heading(document, text, level)
        elif re.match(r"^\d+[.)、．]\s*", text):
            add_exam_paragraph(document, text, bold=True, size=15)
        else:
            add_exam_paragraph(document, text)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(output_path))


def render_hot(markdown: str, output_path: Path, title: str) -> None:
    from docx import Document

    document = Document()
    configure_document(document, "hot_topics")
    add_title(document, title, "hot_topics")
    add_manual_toc(document, "主观题热点押题目录", collect_hot_toc(markdown, title))

    for raw in markdown.splitlines():
        stripped = raw.strip()
        if not stripped:
            continue
        text = clean_markdown(re.sub(r"^#{1,4}\s+", "", stripped))
        if not text or text in {title, "目录", "主观题热点押题目录"}:
            continue
        if re.match(r"^[一二三四五六七八九十]+、", text):
            add_hot_heading(document, text)
        elif re.match(r"^\d+[.)、．]\s*", text):
            add_hot_paragraph(document, text, question=True)
        else:
            add_hot_paragraph(document, text)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(output_path))


def render_batch(root: Path, manifest: dict[str, Any]) -> dict[str, Any]:
    output_dir = root / manifest["output_dir"]
    for task in manifest.get("tasks", []):
        for doc_key, suffix in (("exam_analysis", EXAM_SUFFIX), ("hot_topics", HOT_SUFFIX)):
            draft_path = root / task["drafts"][doc_key]
            if not draft_path.exists() or not draft_path.read_text(encoding="utf-8").strip():
                print(f"跳过：缺少草稿 {draft_path}")
                continue
            output_path = output_dir / output_name(task, suffix)
            markdown = draft_path.read_text(encoding="utf-8")
            title = document_title(task, doc_key)
            if doc_key == "exam_analysis":
                render_exam(markdown, output_path, title)
            else:
                render_hot(markdown, output_path, title)
            task["outputs"][doc_key] = output_path.relative_to(root).as_posix()
            print(f"生成：{output_path}")

    latest = root / "batch_work" / "latest_manifest.json"
    batch_manifest = root / manifest["work_dir"] / "manifest.json"
    text = json.dumps(manifest, ensure_ascii=False, indent=2)
    latest.write_text(text + "\n", encoding="utf-8")
    batch_manifest.write_text(text + "\n", encoding="utf-8")
    return manifest


def main() -> int:
    parser = argparse.ArgumentParser(description="V4.0 将两份 Markdown 草稿渲染为 Word")
    parser.add_argument("--manifest", default=None)
    args = parser.parse_args()

    root = project_root()
    manifest = load_manifest(root, args.manifest)
    render_batch(root, manifest)
    print(f"Word 渲染完成：{root / manifest['output_dir']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
