from __future__ import annotations

import re
from pathlib import Path

from .config import Cm, WD_ALIGN_PARAGRAPH, strip_inline_code_marks
from .helpers import set_run_font_by_role, set_paragraph
from .math_utils import convert_math_text


def add_mixed_paragraph(document, text: str, role: str = "body"):
    """创建段落，行内代码（`...`）、公式（$...$ / \\(...\\)）和粗体（**...**）特殊处理"""
    p = document.add_paragraph()
    set_paragraph(p)
    for seg in re.split(r"(`[^`]*`)", text):
        if not seg:
            continue
        if seg.startswith("`") and seg.endswith("`"):
            run = p.add_run(seg[1:-1])
            set_run_font_by_role(run, "inline_code")
            continue
        math_parts = re.split(r"(\$[^$]*\$|\\\(.*?\\\)|\\\[.*?\\\])", seg)
        for part in math_parts:
            if not part:
                continue
            is_inline_math = (
                (part.startswith("$") and part.endswith("$"))
                or (part.startswith("\\(") and part.endswith("\\)"))
                or (part.startswith("\\[") and part.endswith("\\]"))
            )
            if is_inline_math:
                if part.startswith("$"):
                    body = part[1:-1]
                else:
                    body = part[2:-2]
                run = p.add_run(convert_math_text(body))
                set_run_font_by_role(run, role)
            else:
                bold_parts = re.split(r"(\*\*[^*]+\*\*)", part)
                for bp in bold_parts:
                    if not bp:
                        continue
                    if bp.startswith("**") and bp.endswith("**"):
                        run = p.add_run(bp[2:-2])
                        set_run_font_by_role(run, role)
                        run.bold = True
                    else:
                        run = p.add_run(bp)
                        set_run_font_by_role(run, role)
    return p


def add_display_math_paragraph(document, text: str, role: str = "body", omml=None):
    """创建显示公式段落。

    当提供了 ``omml`` 元素时，将其注入为 Word 公式对象（OMML）；
    否则以纯 Unicode 文本居中显示。
    """
    p = document.add_paragraph()
    if omml is not None:
        # 注入 OMML XML
        set_paragraph(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0)
        p._element.append(omml)
    else:
        set_paragraph(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0)
        run = p.add_run(text)
        set_run_font_by_role(run, role)
    return p


def add_code_paragraph(document, text: str):
    p = document.add_paragraph()
    set_paragraph(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0)
    run = p.add_run(text)
    set_run_font_by_role(run, "code")


def add_heading(document, text: str, level: int):
    role = "heading_h2" if level == 2 else "heading_h3+"
    p = document.add_paragraph()
    set_paragraph(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0)
    run = p.add_run(strip_inline_code_marks(text))
    set_run_font_by_role(run, role)


def add_list_item(document, text: str):
    p = document.add_paragraph()
    set_paragraph(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0)
    # 处理行内公式 $...$ 和行内代码 `...`
    for seg in re.split(r"(`[^`]*`)", text):
        if not seg:
            continue
        if seg.startswith("`") and seg.endswith("`"):
            run = p.add_run(seg[1:-1])
            set_run_font_by_role(run, "inline_code")
            continue
        math_parts = re.split(r"(\$[^$]*\$|\\\(.*?\\\)|\\\[.*?\\\])", seg)
        for part in math_parts:
            if not part:
                continue
            is_inline_math = (
                (part.startswith("$") and part.endswith("$"))
                or (part.startswith("\\(") and part.endswith("\\)"))
                or (part.startswith("\\[") and part.endswith("\\]"))
            )
            if is_inline_math:
                body = part[1:-1] if part.startswith("$") else part[2:-2]
                run = p.add_run(convert_math_text(body))
                set_run_font_by_role(run, "list_item")
            else:
                # 处理 **bold** 标记
                bold_parts = re.split(r"(\*\*[^*]+\*\*)", part)
                for bp in bold_parts:
                    if not bp:
                        continue
                    if bp.startswith("**") and bp.endswith("**"):
                        run = p.add_run(bp[2:-2])
                        set_run_font_by_role(run, "list_item")
                        run.bold = True
                    else:
                        run = p.add_run(bp)
                        set_run_font_by_role(run, "list_item")


def add_image_with_caption(document, image_path: Path, caption: str):
    p = document.add_paragraph()
    set_paragraph(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0)
    run = p.add_run()
    run.add_picture(str(image_path), width=Cm(14.5))
    cap = document.add_paragraph()
    set_paragraph(cap, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0)
    r = cap.add_run(strip_inline_code_marks(caption))
    set_run_font_by_role(r, "caption")