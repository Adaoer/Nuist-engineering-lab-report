from __future__ import annotations

from .config import Cm, Pt, WD_ALIGN_PARAGRAPH, _font, qn


def set_run_font(run, chinese_font: str, western_font: str, size_pt: float, bold: bool = False):
    run.bold = bold
    run.font.size = Pt(size_pt)
    run.font.name = western_font
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    rfonts.set(qn("w:eastAsia"), chinese_font)
    rfonts.set(qn("w:ascii"), western_font)
    rfonts.set(qn("w:hAnsi"), western_font)


def set_run_font_by_role(run, role: str):
    cn, en, sz, b = _font(role)
    set_run_font(run, cn, en, sz, b)


def set_paragraph(paragraph, align=None, first_line_cm: float | None = 0.74):
    if align is None:
        align = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.alignment = align
    fmt = paragraph.paragraph_format
    fmt.line_spacing = 1.25
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.first_line_indent = None if first_line_cm is None else Cm(first_line_cm)


def replace_paragraph_text(paragraph, text: str, role: str):
    for run in paragraph.runs:
        run.text = ""
    run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
    run.text = text
    set_run_font_by_role(run, role)


def set_experiment_line(paragraph, experiment_title: str):
    for run in paragraph.runs:
        run.text = ""
    run1 = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
    run1.text = experiment_title
    set_run_font_by_role(run1, "cover_subtitle")
    run1.font.underline = True
    run2 = paragraph.add_run("        ")
    set_run_font_by_role(run2, "cover_subtitle")
    run2.font.underline = True