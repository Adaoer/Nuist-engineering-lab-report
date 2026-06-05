from __future__ import annotations

import re
from pathlib import Path

from .config import BODY_HEADINGS
from .elements import (
    add_code_paragraph,
    add_display_math_paragraph,
    add_heading,
    add_image_with_caption,
    add_list_item,
    add_mixed_paragraph,
)
from .math_utils import convert_math_text, latex_to_omml, omml_available
from .table_utils import (
    add_table,
    is_table_line,
    is_table_separator,
    split_table_row,
    try_split_concatenated_table,
)


def parse_image(line: str, base_dir: Path | None = None):
    match = re.match(r"!\[(.*?)\]\((.*?)\)", line)
    if not match:
        return None
    image_path = Path(match.group(2))
    if not image_path.is_absolute():
        image_path = (base_dir or Path(".")) / image_path
    return match.group(1), image_path


def is_display_math_line(stripped: str) -> bool:
    """检测是否为显示公式起始行（支持 $ / \\[ / \\\\[ 三种格式）。"""
    return (
        stripped.startswith("$$")
        or stripped.startswith(r"\[")
        or stripped.startswith(r"\\[")  # 兼容 AI 双重转义
    )


def is_display_math_end(stripped: str) -> bool:
    """检测是否为显示公式结束行。"""
    return (
        stripped.endswith("$$")
        or stripped.endswith(r"\]")
        or stripped.endswith(r"\\]")  # 兼容 AI 双重转义
    )


def build_body(document, markdown_text: str, base_dir: Path | None = None):
    paragraph_lines: list[str] = []
    in_code_block = False
    code_lines: list[str] = []
    in_table = False
    table_header: list[str] | None = None
    table_rows: list[list[str]] = []
    in_display_math = False
    display_math_lines: list[str] = []

    def flush_paragraph():
        nonlocal paragraph_lines
        if paragraph_lines:
            add_mixed_paragraph(document, " ".join(paragraph_lines))
            paragraph_lines = []

    def flush_table():
        nonlocal in_table, table_header, table_rows
        if table_header and table_rows:
            add_table(document, table_header, table_rows)
        in_table = False
        table_header = None
        table_rows = []

    def flush_code_block():
        nonlocal code_lines
        if code_lines:
            for cl in code_lines:
                add_code_paragraph(document, cl)
            code_lines = []

    def flush_display_math():
        nonlocal in_display_math, display_math_lines
        if display_math_lines:
            raw = " ".join(display_math_lines)
            # 提取纯 LaTeX 代码（去除定界符 $ / \[ / \\[）
            latex = raw.strip()
            for prefix in ("$$", r"\[", r"\\["):
                if latex.startswith(prefix):
                    latex = latex[len(prefix) :]
            for suffix in ("$$", r"\]", r"\\]"):
                if latex.endswith(suffix):
                    latex = latex[: -len(suffix)]
            latex = latex.strip()

            # 优先生成 OMML（Word 公式对象）
            omml = latex_to_omml(latex) if omml_available() else None
            if omml is not None:
                add_display_math_paragraph(document, "", omml=omml)
            else:
                # 后备：Unicode 文本
                converted = convert_math_text(raw)
                add_display_math_paragraph(document, converted)
            display_math_lines = []
        in_display_math = False

    for raw_line in markdown_text.splitlines():
        stripped = raw_line.strip()

        if stripped.startswith("```"):
            if in_code_block:
                in_code_block = False
                flush_code_block()
            else:
                flush_paragraph()
                flush_table()
                flush_display_math()
                in_code_block = True
            continue

        if in_code_block:
            code_lines.append(raw_line)
            continue

        if not stripped:
            if in_display_math:
                flush_display_math()
            elif in_table:
                flush_table()
            else:
                flush_paragraph()
            continue

        if is_display_math_line(stripped):
            flush_paragraph()
            flush_table()
            if not in_display_math:
                in_display_math = True
                display_math_lines = [stripped]
            else:
                display_math_lines.append(stripped)
            if is_display_math_end(stripped):
                flush_display_math()
            continue

        if in_display_math:
            display_math_lines.append(stripped)
            if is_display_math_end(stripped):
                flush_display_math()
            continue

        if is_table_line(stripped):
            flush_paragraph()
            flush_display_math()
            if is_table_separator(stripped):
                continue
            cells = split_table_row(stripped)
            if not in_table:
                # 尝试检测是否为整表拼接在一行的情形
                concat_result = try_split_concatenated_table(cells)
                if concat_result is not None:
                    in_table = True
                    table_header, table_rows = concat_result
                else:
                    in_table = True
                    table_header = cells
                    table_rows = []
            else:
                table_rows.append(cells)
            continue
        else:
            if in_table:
                flush_table()

        if stripped.startswith("# "):
            flush_paragraph()
            # H1 heading — cover already shows the title, so skip it silently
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
    flush_table()
    flush_code_block()
    flush_display_math()