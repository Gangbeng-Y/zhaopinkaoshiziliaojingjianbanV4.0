"""Shared constants and utilities for V4.0 pipeline scripts."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

# ── Image discovery ────────────────────────────────────────────────────────────
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
YEAR_PATTERN = re.compile(r"(20\d{2})")

# ── Output identifiers ─────────────────────────────────────────────────────────
EXAM_SUFFIX = "真题试卷解析版"
HOT_SUFFIX = "时事热点押题资料"

# ── Font names ─────────────────────────────────────────────────────────────────
EXAM_TITLE_FONT = "方正小标宋_GBK"
EXAM_BODY_FONT = "方正仿宋_GB18030"
HOT_TITLE_FONT = "方正小标宋简体"
HOT_BODY_FONT = "方正仿宋_GB18030"

# ── Exam section types (for TOC heading detection) ─────────────────────────────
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
    """Return the repository root (one level above the scripts/ directory)."""
    return Path(__file__).resolve().parents[1]


def safe_filename(value: str) -> str:
    """Strip characters illegal in Windows/POSIX filenames and collapse whitespace."""
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", value).strip()
    value = re.sub(r"\s+", "", value)
    return value or "未命名学校"


def clean_markdown(text: str) -> str:
    """Strip Markdown bold/italic markers and leading BOM."""
    text = text.strip().lstrip("\ufeff")
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    text = re.sub(r"__(.+?)__", r"\1", text)
    text = text.replace("*", "")
    return text.strip()


# ── python-docx font helpers ───────────────────────────────────────────────────

def set_rfonts(rpr: Any, font_name: str) -> None:
    """Set all four w:rFonts attributes so CJK characters render in the right font."""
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
