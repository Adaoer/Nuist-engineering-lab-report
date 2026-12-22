from __future__ import annotations

import re

from .config import Cm, OxmlElement, Pt, WD_ALIGN_PARAGRAPH, qn, strip_inline_code_marks
from .helpers import set_run_font_by_role, set_paragraph


def is_table_line(stripped: str) -> bool:
    return stripped.startswith("|") and stripped.endswith("|")


def is_table_separator(stripped: str) -> bool:
    return stripped.startswith("|") and all(ch in "| -:" for ch in stripped)


def split_table_row(stripped: str) -> list[str]:
    parts = [c.strip() for c in stripped.split("|")]
    if parts and parts[0] == "":
        parts = parts[1:]
    if parts and parts[-1] == "":
        parts = parts[:-1]
    return parts


def try_split_concatenated_table(
    cells: list[str],
) -> tuple[list[str], list[list[str]]] | None:
    """检测并拆分拼接在一行的多行表格。

    AI 有时会将整个表格（表头+分隔行+多行数据）写在一行，
    按 ``|`` 分割后得到的列表包含所有行。本函数检测其中的
    分隔符列并将它们拆分为表头和数据行。

    返回 ``(header, data_rows)`` 或 ``None``（不是拼接表格）。
    """
    # 找出看起来像分隔行的列（全是 - : 或空）
    sep_indices = [
        i
        for i, c in enumerate(cells)
        if len(c) >= 1 and re.match(r"^[-:\s]+$", c) is not None
    ]
    if not sep_indices:
        return None

    # 用第一个分隔符的位置推断列数。
    # 跳过分隔符前面的空字符串（| | 边界产生的空白列）。
    first_sep = sep_indices[0]
    col_count = first_sep
    while col_count > 0 and cells[col_count - 1] == "":
        col_count -= 1
    if col_count < 2:
        return None

    # 按列数分组：跳过空行边界，取 col_count 个单元格为一行
    all_rows: list[list[str]] = []
    i = 0
    while i < len(cells):
        if cells[i] == "":
            i += 1
            continue
        if i + col_count <= len(cells):
            all_rows.append(cells[i : i + col_count])
            i += col_count
        else:
            break

    if len(all_rows) < 2:
        return None

    header = all_rows[0]

    # 跳过分隔行，找到第一条数据行
    data_start = 1
    for i in range(1, len(all_rows)):
        is_sep = all(
            re.match(r"^[-:\s]+$", cell) is not None for cell in all_rows[i] if cell
        )
        if is_sep:
            data_start = i + 1
        else:
            break

    data_rows = all_rows[data_start:]
    if not data_rows:
        return None

    return header, data_rows


def _calc_table_width(document) -> int:
    """计算可用表格宽度（页面宽度减去左右边距），单位为 EMU。"""
    section = document.sections[0]
    pw = section.page_width
    lm = section.left_margin
    rm = section.right_margin
    return int(pw - lm - rm)


def _calc_col_weights(header: list[str]) -> list[float]:
    """根据表头文本长度和语义，为每列分配宽度权重。

    数值/短文本列权重偏小，长文本列权重偏大。
    """
    total_len = sum(max(len(h), 1) for h in header)
    n = len(header)
    if total_len == 0:
        return [1.0 / n] * n
    # 基础权重：文本长度占比
    weights = [max(len(h), 1) / total_len for h in header]
    # 对常见的"窄"列关键词缩小权重
    narrow_keywords = {"样本数量", "序号", "#", "No.", "组", "次数"}
    for i, h in enumerate(header):
        if any(kw in h for kw in narrow_keywords):
            weights[i] *= 0.6
    # 对常见的"宽"列关键词增大权重
    wide_keywords = {"估计值", "绝对误差", "相对误差", "描述", "说明", "备注"}
    for i, h in enumerate(header):
        if any(kw in h for kw in wide_keywords):
            weights[i] *= 1.3
    # 归一化
    total = sum(weights)
    return [w / total for w in weights]


def _set_cell_shading(cell, color_hex: str):
    """为单元格设置背景色。"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shading = tcPr.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        tcPr.append(shading)
    shading.set(qn("w:fill"), color_hex)
    shading.set(qn("w:val"), "clear")


def add_table(document, header: list[str], rows: list[list[str]]):
    if not rows:
        return
    table = document.add_table(rows=1 + len(rows), cols=len(header))
    table.style = "Table Grid"

    table_width = _calc_table_width(document)
    col_weights = _calc_col_weights(header)
    col_widths = [int(table_width * w) for w in col_weights]
    # 确保所有列宽之和不超过 table_width
    diff = table_width - sum(col_widths)
    if diff != 0:
        col_widths[-1] += diff

    # ── 表头行 ──
    for j, h in enumerate(header):
        cell = table.cell(0, j)
        cell.text = ""
        cell.width = col_widths[j]
        # 表头背景色（深蓝）
        _set_cell_shading(cell, "2F5496")
        p = cell.paragraphs[0]
        run = p.add_run(strip_inline_code_marks(h))
        set_run_font_by_role(run, "body")
        run.bold = True
        run.font.color.rgb = None  # will set below
        # 设置字体颜色为白色
        from docx.shared import RGBColor
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        set_paragraph(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0)

    # ── 数据行 ──
    for i, row in enumerate(rows):
        for j, cell_text in enumerate(row):
            if j >= len(header):
                break
            cell = table.cell(1 + i, j)
            cell.text = ""
            cell.width = col_widths[j]
            # 交替行背景色（极浅灰）
            if i % 2 == 1:
                _set_cell_shading(cell, "F2F2F2")
            p = cell.paragraphs[0]
            run = p.add_run(strip_inline_code_marks(cell_text))
            is_bold = cell_text.startswith("**") and cell_text.endswith("**")
            set_run_font_by_role(run, "body")
            run.bold = is_bold
            set_paragraph(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0)

    # 设置各列最小宽度
    for row_obj in table.rows:
        for j, cell in enumerate(row_obj.cells):
            cell.width = col_widths[j]

    # 表后空行
    document.add_paragraph()