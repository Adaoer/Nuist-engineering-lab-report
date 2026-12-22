from __future__ import annotations

import re
from datetime import date

# ── python-docx 模块级导入 ──────────────────────
try:
    from docx import Document as DocxDocument
    from docx.enum.text import WD_ALIGN_PARAGRAPH as _Align
    from docx.enum.text import WD_BREAK as _Break
    from docx.oxml import OxmlElement as _OxmlEl
    from docx.oxml.ns import qn as _qn
    from docx.shared import Cm as _Cm
    from docx.shared import Pt as _Pt

    Document = DocxDocument
    WD_ALIGN_PARAGRAPH = _Align
    WD_BREAK = _Break
    qn = _qn
    OxmlElement = _OxmlEl
    Cm = _Cm
    Pt = _Pt
    _docx_ok = True
except ModuleNotFoundError as _exc:
    if not (_exc.name or "").startswith("docx"):
        raise
    Document = None
    WD_ALIGN_PARAGRAPH = None
    WD_BREAK = None
    qn = None
    OxmlElement = None
    Cm = None
    Pt = None
    _docx_ok = False


def require_python_docx():
    if not _docx_ok:
        raise SystemExit(
            "Missing dependency: python-docx. Activate the current virtual environment, "
            "then run: python -m pip install python-docx"
        )


# ── 字体映射表 ──────────────────────────────────

FONT_MAP = {
    "cover_title":    ("黑体",            "Times New Roman", 18, True),
    "cover_subtitle": ("宋体",            "Times New Roman", 18, True),
    "cover_date":     ("宋体",            "Times New Roman", 18, False),
    "body":           ("宋体",            "Times New Roman", 10.5, False),
    "heading_h2":     ("黑体",            "Times New Roman", 14, True),
    "heading_h3+":    ("黑体",            "Times New Roman", 10.5, True),
    "list_item":      ("宋体",            "Times New Roman", 10.5, False),
    "caption":        ("宋体",            "Times New Roman", 9, False),
    "cover_fillin":   ("宋体",            "Times New Roman", 16, False),
    "inline_code":    ("Consolas",        "Consolas",      9, False),
    "code":           ("Consolas",        "Consolas",      9, False),
}
_western_all = {v[1] for v in FONT_MAP.values()}
_cn_all = {v[0] for v in FONT_MAP.values()}


def _font(role: str) -> tuple:
    return FONT_MAP[role]


# ── 常量 ─────────────────────────────────────────

DEFAULT_COVER_TITLE = "（）实验报告"
DEFAULT_EXPERIMENT_TITLE = "实验报告"
BODY_HEADINGS = {
    "实验目的":       "一、实验目的",
    "实验过程":       "二、实验过程",
    "实验结果":       "三、实验结果",
    "实验结果分析":   "四、实验结果分析",
}


def today_cn() -> str:
    today = date.today()
    digits = [chr(0x3007 + i) if i == 0 else chr(0x4E00 + i - 1) for i in range(10)]
    # Actually use proper Chinese number characters
    cn_digits = "〇一二三四五六七八九"
    year = "".join(cn_digits[int(ch)] for ch in str(today.year))
    return f"{year}年 {today.month}月 {today.day}日"


def strip_inline_code_marks(text: str) -> str:
    text = re.sub(r"`([^`]*)`", r"\1", text)
    return text.replace("`", "")