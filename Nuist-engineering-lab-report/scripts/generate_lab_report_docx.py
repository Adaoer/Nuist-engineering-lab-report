from __future__ import annotations

import argparse
import re
import sys
from datetime import date
from pathlib import Path

Document = None
WD_ALIGN_PARAGRAPH = None
WD_BREAK = None
qn = None
OxmlElement = None
Cm = None
Pt = None


def require_python_docx():
    global Document, WD_ALIGN_PARAGRAPH, WD_BREAK, qn, OxmlElement, Cm, Pt
    if Document is not None:
        return
    try:
        from docx import Document as DocxDocument
        from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
        from docx.enum.text import WD_BREAK as Break
        from docx.oxml import OxmlElement as OxmlEl
        from docx.oxml.ns import qn as qualify_name
        from docx.shared import Cm as centimeters
        from docx.shared import Pt as points
    except ModuleNotFoundError as exc:
        if not (exc.name or "").startswith("docx"):
            raise
        raise SystemExit(
            "Missing dependency: python-docx. Activate the current virtual environment, "
            "then run: python -m pip install python-docx"
        ) from exc
    Document = DocxDocument
    WD_ALIGN_PARAGRAPH = Align
    WD_BREAK = Break
    qn = qualify_name
    OxmlElement = OxmlEl
    Cm = centimeters
    Pt = points


def u(text: str) -> str:
    return text.encode("ascii").decode("unicode_escape")


# ── 字体映射表：单一真源 ──────────────────────────
# 每条记录：(中文字体, 西文字体, 字号_pt, 加粗)
# 规范字体：黑体(封面标题), 宋体(字段/正文/图注), Times New Roman(西文), Consolas(代码)
FONT_MAP = {
    "cover_title":    (u("\\u9ed1\\u4f53"),         "Times New Roman", 18, True),
    "cover_subtitle": (u("\\u5b8b\\u4f53"),         "Times New Roman", 18, True),
    "cover_date":     (u("\\u5b8b\\u4f53"),         "Times New Roman", 18, False),
    "body":           (u("\\u5b8b\\u4f53"),         "Times New Roman", 10.5, False),
    "heading_h2":     (u("\\u9ed1\\u4f53"),         "Times New Roman", 14, True),
    "heading_h3+":    (u("\\u9ed1\\u4f53"),         "Times New Roman", 10.5, True),
    "list_item":      (u("\\u5b8b\\u4f53"),         "Times New Roman", 10.5, False),
    "caption":        (u("\\u5b8b\\u4f53"),         "Times New Roman", 9, False),
    "cover_fillin":   (u("\\u5b8b\\u4f53"),         "Times New Roman", 16, False),
    "inline_code":    ("Consolas",                   "Consolas",     9, False),
    "code":           ("Consolas",                   "Consolas",     9, False),
}
_western_all = {v[1] for v in FONT_MAP.values()}
_cn_all = {v[0] for v in FONT_MAP.values()}


def _font(role: str) -> tuple:
    return FONT_MAP[role]


DEFAULT_COVER_TITLE = u("\\uff08\\uff09\\u5b9e\\u9a8c\\u62a5\\u544a")
DEFAULT_EXPERIMENT_TITLE = u("\\u5b9e\\u9a8c\\u62a5\\u544a")
BODY_HEADINGS = {
    u("\\u5b9e\\u9a8c\\u76ee\\u7684"): u("\\u4e00\\u3001\\u5b9e\\u9a8c\\u76ee\\u7684"),
    u("\\u5b9e\\u9a8c\\u8fc7\\u7a0b"): u("\\u4e8c\\u3001\\u5b9e\\u9a8c\\u8fc7\\u7a0b"),
    u("\\u5b9e\\u9a8c\\u7ed3\\u679c"): u("\\u4e09\\u3001\\u5b9e\\u9a8c\\u7ed3\\u679c"),
    u("\\u5b9e\\u9a8c\\u7ed3\\u679c\\u5206\\u6790"): u("\\u56db\\u3001\\u5b9e\\u9a8c\\u7ed3\\u679c\\u5206\\u6790"),
}


def strip_inline_code_marks(text: str) -> str:
    text = re.sub(r"`([^`]*)`", r"\1", text)
    return text.replace("`", "")


def today_cn() -> str:
    today = date.today()
    digits = {str(i): c for i, c in enumerate(u("\\u3007\\u4e00\\u4e8c\\u4e09\\u56db\\u4e94\\u516d\\u4e03\\u516b\\u4e5d"))}
    year = "".join(digits[ch] for ch in str(today.year))
    return f"{year}{u('\\u5e74')} {today.month} {u('\\u6708')} {today.day} {u('\\u65e5')}"


# ── 字体辅助函数 ──────────────────────────────────────────────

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


# ── 段落辅助函数 ──────────────────────────────────────────────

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


# ── 正文构建函数 ──────────────────────────────────────────────

def add_mixed_paragraph(document: Document, text: str, role: str = "body"):
    """创建段落，行内代码（`...`）部分使用 Consolas 字体"""
    p = document.add_paragraph()
    set_paragraph(p)
    for seg in re.split(r'(`[^`]*`)', text):
        if not seg:
            continue
        if seg.startswith('`') and seg.endswith('`'):
            run = p.add_run(seg[1:-1])
            set_run_font_by_role(run, "inline_code")
        else:
            run = p.add_run(seg)
            set_run_font_by_role(run, role)
    return p


def add_code_paragraph(document: Document, text: str):
    """代码块段落，使用 Consolas 字体"""
    p = document.add_paragraph()
    set_paragraph(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0)
    run = p.add_run(text)
    set_run_font_by_role(run, "code")


def add_heading(document: Document, text: str, level: int):
    role = "heading_h2" if level == 2 else "heading_h3+"
    p = document.add_paragraph()
    set_paragraph(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0)
    run = p.add_run(strip_inline_code_marks(text))
    set_run_font_by_role(run, role)


def add_list_item(document: Document, text: str):
    p = document.add_paragraph()
    set_paragraph(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0)
    run = p.add_run(strip_inline_code_marks(text))
    set_run_font_by_role(run, "list_item")


def add_image_with_caption(document: Document, image_path: Path, caption: str):
    p = document.add_paragraph()
    set_paragraph(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0)
    run = p.add_run()
    run.add_picture(str(image_path), width=Cm(14.5))
    cap = document.add_paragraph()
    set_paragraph(cap, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0)
    r = cap.add_run(strip_inline_code_marks(caption))
    set_run_font_by_role(r, "caption")


def center_and_resize_images(doc: Document):
    """图片居中 + 高度限制 ≤ 50% 页面高度（借鉴 md2word）"""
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


# ── 工具函数 ──────────────────────────────────────────────────

def parse_image(line: str, base_dir: Path | None = None):
    match = re.match(r"!\[(.*?)\]\((.*?)\)", line)
    if not match:
        return None
    image_path = Path(match.group(2))
    if not image_path.is_absolute():
        image_path = (base_dir or Path(".")) / image_path
    return match.group(1), image_path


def resolve_output_path(markdown_path: Path, custom_output: str | None, conflict: str) -> Path | None:
    """输出冲突处理（借鉴 md2word 的 handle_file_conflict）"""
    base = Path(custom_output) if custom_output else markdown_path.with_suffix(".docx")
    if not base.exists() or conflict == "replace":
        return base
    if conflict == "error":
        raise FileExistsError(f"输出文件已存在: {base}  (使用 --conflict replace 覆盖，或 --conflict rename 自动重命名)")
    if conflict == "skip":
        print(f"跳过已存在的文件: {base}")
        return None
    # rename: append _1, _2, ...
    counter = 1
    while True:
        new = base.parent / f"{base.stem}_{counter}{base.suffix}"
        if not new.exists():
            return new
        counter += 1


def guess_experiment_title(markdown_text: str, markdown_path: Path) -> str:
    for line in markdown_text.splitlines():
        text = line.strip()
        if text.startswith("# ") and text[2:].strip():
            return text[2:].strip()
    stem = markdown_path.parent.name.strip()
    return stem if stem else DEFAULT_EXPERIMENT_TITLE


# ── 文档构建函数 ──────────────────────────────────────────────

def prepare_cover_from_template(document: Document, experiment_title: str):
    nonempty = [p for p in document.paragraphs if p.text.strip()]
    if len(nonempty) >= 2:
        replace_paragraph_text(nonempty[0], DEFAULT_COVER_TITLE, "cover_title")
        set_experiment_line(nonempty[1], experiment_title)
        replace_paragraph_text(nonempty[-1], today_cn(), "cover_date")
    document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def configure_document(document: Document):
    section = document.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)


def build_body(document: Document, markdown_text: str, base_dir: Path | None = None):
    paragraph_lines: list[str] = []
    in_code_block = False
    code_lines: list[str] = []

    def flush_paragraph():
        nonlocal paragraph_lines
        if paragraph_lines:
            add_mixed_paragraph(document, " ".join(paragraph_lines))
            paragraph_lines = []

    def flush_code_block():
        nonlocal code_lines
        if code_lines:
            for cl in code_lines:
                add_code_paragraph(document, cl)
            code_lines = []

    for raw_line in markdown_text.splitlines():
        stripped = raw_line.strip()

        # 代码块分隔符
        if stripped.startswith("```"):
            if in_code_block:
                in_code_block = False
                flush_code_block()
            else:
                flush_paragraph()
                in_code_block = True
            continue

        if in_code_block:
            code_lines.append(raw_line)
            continue

        if not stripped:
            flush_paragraph()
            continue

        if stripped.startswith("## "):
            flush_paragraph()
            add_heading(document, BODY_HEADINGS.get(stripped[3:], stripped[3:]), 2)
            continue
        if stripped.startswith("### "):
            flush_paragraph()
            add_heading(document, stripped[4:], 3)
            continue
        if re.match(r"^\d+\.\s+", stripped):
            flush_paragraph()
            add_list_item(document, stripped)
            continue
        parsed = parse_image(stripped, base_dir)
        if parsed:
            flush_paragraph()
            caption, image_path = parsed
            if image_path.exists():
                add_image_with_caption(document, image_path, caption)
            continue
        paragraph_lines.append(stripped)
    flush_paragraph()
    flush_code_block()


# ── 验证 ──────────────────────────────────────────────────────

def validate_fonts(doc_path: Path):
    """转后字体校验（借鉴 md2word 的 _validate_output）"""
    try:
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


# ── 命令行入口 ────────────────────────────────────────────────

def resolve_template(markdown_path: Path, template_arg: str | None) -> Path:
    if template_arg:
        return Path(template_arg)
    sibling_template = markdown_path.parent / u("\\u5b9e\\u9a8c\\u6a21\\u677f") / u("\\u5b9e\\u9a8c\\u6a21\\u677f.docx")
    if sibling_template.exists():
        return sibling_template
    return Path(__file__).resolve().parent.parent / "templates" / u("\\u5b9e\\u9a8c\\u6a21\\u677f.docx")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("markdown_path")
    parser.add_argument("--output")
    parser.add_argument("--template")
    parser.add_argument("--title")
    parser.add_argument("--conflict", choices=["error", "replace", "rename"], default="error",
                        help="输出已存在时的处理方式 (默认: error)")
    args = parser.parse_args()
    require_python_docx()

    markdown_path = Path(args.markdown_path)
    markdown_text = markdown_path.read_text(encoding="utf-8")
    output_path = resolve_output_path(markdown_path, args.output, args.conflict)
    if output_path is None:
        return
    template_path = resolve_template(markdown_path, args.template)
    experiment_title = args.title or guess_experiment_title(markdown_text, markdown_path)

    document = Document(str(template_path))
    configure_document(document)
    prepare_cover_from_template(document, experiment_title)
    build_body(document, markdown_text, markdown_path.parent)
    center_and_resize_images(document)
    document.save(str(output_path))
    validate_fonts(output_path)
    print(output_path)


if __name__ == "__main__":
    main()