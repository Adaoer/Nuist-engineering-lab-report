from __future__ import annotations

import sys
from pathlib import Path

from .config import (
    Cm,
    OxmlElement,
    WD_BREAK,
    _western_all,
    qn,
    today_cn,
)
from .helpers import replace_paragraph_text, set_experiment_line


def configure_document(document):
    section = document.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)


def prepare_cover_from_template(document, experiment_title: str):
    """利用模板中的占位段落填充封面信息。

    查找策略（不依赖段落顺序，适配模板改动）：
    1. 实验标题行 —— 第一个包含“实验”且不以“实”开头的非空段落
       （跳过“实验目的”等正文标题）
    2. 日期行 —— 最后一条非空段落
    3. 个人信息行 —— 按字段名匹配
    """
    # 收集所有非空段落及索引
    indexed = [(i, p) for i, p in enumerate(document.paragraphs) if p.text.strip()]

    # ── 实验标题行 ──
    title_para = None
    for idx, p in indexed:
        text = p.text.strip()
        # 找第一个包含“实验”且不是“实验目的”等正文标题的段落
        if "实验" in text and not text.startswith(
            ("实验目的", "实验过程", "实验结果", "实验步骤", "实验环境", "实验方法")
        ):
            title_para = p
            break

    if title_para is not None:
        set_experiment_line(title_para, experiment_title)

    # ── 日期行（最后一条非空段落） ──
    if indexed:
        last_p = indexed[-1][1]
        replace_paragraph_text(last_p, today_cn(), "cover_date")

    # ── 分页符 ──
    document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def center_and_resize_images(doc):
    page_h = doc.sections[0].page_height
    max_h = int(page_h * 0.5)
    for shape in doc.inline_shapes:
        if shape.height is not None and shape.height > max_h:
            ratio = max_h / shape.height
            shape.height = max_h
            if shape.width is not None:
                shape.width = int(shape.width * ratio)
        inline = shape._inline
        drawing = inline.getparent()
        run_el = drawing.getparent()
        para = run_el.getparent()
        ppr = para.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            para.insert(0, ppr)
        jc = ppr.find(qn("w:jc"))
        if jc is None:
            jc = OxmlElement("w:jc")
            ppr.append(jc)
        jc.set(qn("w:val"), "center")


def validate_fonts(doc_path: Path):
    try:
        from docx import Document

        doc = Document(str(doc_path))
    except Exception:
        return
    mismatches = []
    for s in doc.styles:
        if s.type is None or not hasattr(s, "font") or s.font is None or s.font.name is None:
            continue
        fn = s.font.name
        if fn not in _western_all:
            mismatches.append((s.name, fn))
    if not mismatches:
        return
    print(f"[验证] 字体不一致 ({doc_path.name})", file=sys.stderr)
    print(f"  预期西文字体: {sorted(_western_all)}", file=sys.stderr)
    print(f"  以下 {len(mismatches)} 个样式的西文字体与预期不同:", file=sys.stderr)
    for style_name, found in sorted(mismatches):
        print(f"    - \"{style_name}\" → {found}", file=sys.stderr)
    print(f"  原因: 模板中这些样式的西文字体与 FONT_MAP 定义不一致。可在 Word 中修改模板样式解决。", file=sys.stderr)