"""将 EPLAN BX 部件汇总表转换为 PLM BOM。"""

import argparse
import math
import re
from decimal import Decimal, InvalidOperation
from pathlib import Path
from unicodedata import east_asian_width
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException


BX_REQUIRED_HEADERS = {"物料编码", "名称", "部件编号", "数量"}
BX_HEADERS = ("序号", "物料编码", "名称", "部件编号", "数量", "单位", "制造商")
PLM_HEADERS = ("层次号", "物料编码", "代号", "名称", "规格", "数量", "备注")
PLM_WIDTHS = (11, 19, 25, 26, 38, 9, 16)


def _text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _find_bx_header(rows):
    for index, row in enumerate(rows):
        columns = {_text(value): column for column, value in enumerate(row)}
        if BX_REQUIRED_HEADERS <= columns.keys():
            return index, columns
    return None


def is_bx_excel_file(xlsx_path):
    """只检查各工作表的前八行。"""
    try:
        workbook = load_workbook(xlsx_path, read_only=True, data_only=True)
        try:
            return any(
                _find_bx_header(sheet.iter_rows(max_row=8, values_only=True)) is not None
                for sheet in workbook.worksheets
            )
        finally:
            workbook.close()
    except (BadZipFile, InvalidFileException, OSError, ValueError, KeyError, SyntaxError, EOFError, TypeError):
        return False


def _bx_row_has_data(row):
    return any(_text(row.get(header)) for header in BX_REQUIRED_HEADERS)


def load_bx_excel(xlsx_path):
    """读取 BX 工作表，返回与 parse_bx_pdf 相同的项目和工艺段结构。"""
    workbook = load_workbook(xlsx_path, read_only=True, data_only=True)
    project_meta = {}
    sections = {}
    try:
        for sheet in workbook.worksheets:
            preview = list(sheet.iter_rows(max_row=8, values_only=True))
            header = _find_bx_header(preview)
            if header is None:
                continue
            header_index, columns = header
            title = _text(preview[0][0]) if header_index > 0 and preview and preview[0] else ""
            title_match = re.fullmatch(r"(.*?)\s*部件汇总表(?:\s*[-－—]\s*(.*))?", title)
            project_name = title_match.group(1).strip() if title_match else title
            section_name = (title_match.group(2) if title_match else None) or sheet.title
            metadata = {}
            for metadata_row in preview[:header_index]:
                cells = iter(metadata_row)
                for cell in cells:
                    label = _text(cell).rstrip(" :：")
                    if label in {"图号", "设计", "版本"}:
                        value = _text(next(cells, None))
                        if value:
                            metadata.setdefault(label, value)
            drawing_no = metadata.get("图号", "")
            designer = metadata.get("设计", "")
            version = metadata.get("版本", "")
            for key, value in (
                ("项目名称", project_name), ("图号", drawing_no),
                ("设计", designer), ("版本", version), ("功能文本", section_name),
            ):
                if value:
                    project_meta.setdefault(key, value)

            # 标题行可保留超出 Excel 工作表名称长度限制的完整段名。
            if section_name in sections:
                section_name = sheet.title
                suffix = 2
                while section_name in sections:
                    section_name = f"{sheet.title} ({suffix})"
                    suffix += 1
            rows = []
            for values in sheet.iter_rows(min_row=header_index + 2, values_only=True):
                row = {}
                for key in BX_HEADERS:
                    column = columns.get(key)
                    value = values[column] if column is not None and column < len(values) else None
                    row[key] = value if key in {"序号", "数量"} and value is not None else _text(value)
                if _bx_row_has_data(row):
                    rows.append(row)
            sections[section_name] = {"图号": drawing_no, "rows": rows}
    finally:
        workbook.close()
    if not sections:
        raise ValueError("Excel 未找到 BX 表头（物料编码、名称、部件编号、数量）")
    return project_meta, sections


def strip_bx_mx_suffix(code):
    text = _text(code)
    return re.sub(
        r"(?:(?:[\s_\-－]+(?:BX|MX))|(?:[\s_\-－]*部件汇总表))+$",
        "", text, flags=re.IGNORECASE,
    ).strip()


def derive_root_code(section_base_codes, fallback_name):
    codes = [strip_bx_mx_suffix(code) for code in section_base_codes]
    codes = [code for code in codes if code]
    if codes:
        common_parts = []
        for parts in zip(*(code.split(".") for code in codes)):
            if not parts[0] or any(part != parts[0] for part in parts[1:]):
                break
            common_parts.append(parts[0])
        if common_parts:
            return ".".join(common_parts)
    return strip_bx_mx_suffix(fallback_name)


def _numeric_quantity(value):
    try:
        number = Decimal(_text(value))
    except InvalidOperation:
        return None
    return number if number.is_finite() and math.isfinite(float(number)) else None


def _excel_quantity(number, original):
    if number is None:
        return _text(original)
    if number == number.to_integral_value():
        return int(number)
    return float(number)


def _standard_parts(rows, merge_duplicates):
    parts = []
    numeric_parts_by_code = {}
    for row in rows:
        code = _text(row.get("物料编码"))
        quantity = _numeric_quantity(row.get("数量"))
        if merge_duplicates and code and quantity is not None:
            index = numeric_parts_by_code.get(code)
            if index is not None:
                first_row, previous_quantity = parts[index]
                parts[index] = (first_row, previous_quantity + quantity)
                continue
            numeric_parts_by_code[code] = len(parts)
        parts.append((row, quantity))
    return parts


def _wrapped_line_count(text, column_width):
    # 预留单元格边距，按全角字符约占两列估算换行。
    usable_width = column_width - 2
    line_count = 0
    for line in text.splitlines() or [""]:
        visual_width = sum(2 if east_asian_width(char) in {"W", "F"} else 1 for char in line)
        line_count += max(1, math.ceil(visual_width / usable_width))
    return line_count


def save_plm_bom_excel(
    project_meta, all_rows_by_section, output_path, *, root_code="",
    structure_mode="auto", include_manufacturer=False, include_mx_node=True,
    leaf_numbering="flat", merge_duplicates=False, fallback_name="",
):
    """写入 PLM 工作簿，返回顶层代号、标准件条数和待补 D01 数。"""
    if structure_mode not in {"auto", "single", "multi"}:
        raise ValueError(f"未知 BOM 结构模式：{structure_mode}")
    if leaf_numbering not in {"flat", "sequential"}:
        raise ValueError(f"未知标准件编号模式：{leaf_numbering}")

    sections = []
    for name, section in all_rows_by_section.items():
        rows = [row for row in section.get("rows", ()) if _bx_row_has_data(row)]
        if rows:
            sections.append((_text(name), strip_bx_mx_suffix(section.get("图号")), rows))
    if not sections:
        raise ValueError("BX 部件汇总表没有可导出的标准件")
    multi = structure_mode == "multi" or (structure_mode == "auto" and len(sections) > 1)
    fallback = project_meta.get("项目名称") or fallback_name
    if len(sections) == 1:
        fallback = project_meta.get("图号") or fallback
    resolved_root = _text(root_code) or derive_root_code(
        [code for _, code, _ in sections], fallback,
    )

    workbook = Workbook()
    sheet = workbook.active
    title = re.sub(r"[\\/*?:\[\]\x00-\x1f]", "_", resolved_root)
    sheet.title = title[:31].strip(" '") or "PLM_BOM"
    sheet.freeze_panes = "A2"
    for index, width in enumerate(PLM_WIDTHS, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width

    thin = Side(style="thin", color="CFD6DF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="DCE6F1")
    parent_fill = PatternFill("solid", fgColor="EEF3F8")
    d01_fill = PatternFill("solid", fgColor="FFF2CC")
    regular_font = Font(name="微软雅黑", size=10)
    bold_font = Font(name="微软雅黑", size=10, bold=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    row_index = 0

    def write_row(values, *, header=False, parent=False):
        nonlocal row_index
        row_index += 1
        if header:
            height = 22
        elif parent:
            height = 20
        else:
            name_lines = _wrapped_line_count(values[3], PLM_WIDTHS[3])
            spec_lines = _wrapped_line_count(values[4], PLM_WIDTHS[4])
            height = min(409, 6 + 14 * max(name_lines, spec_lines))
        sheet.row_dimensions[row_index].height = height
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row_index, column, value)
            if isinstance(value, str):
                cell.data_type = "s"
            if column in (1, 2):
                cell.number_format = "@"
            cell.border = border
            cell.font = bold_font if header or parent else regular_font
            cell.alignment = center if header or column in (1, 6) else left
            if header:
                cell.fill = header_fill
            elif parent:
                cell.fill = d01_fill if column == 2 else parent_fill

    stats = {"root_code": resolved_root, "leaf_count": 0, "blank_d01_count": 0}

    def write_parent(level, code, name):
        write_row((level, "", code, name, "", 1, ""), parent=True)
        stats["blank_d01_count"] += 1

    def write_parts(level, base_code, name, rows):
        bx_level = f"{level}.1"
        write_parent(bx_level, f"{base_code}-BX" if base_code else "", f"{name}标准件")
        for index, (row, quantity) in enumerate(_standard_parts(rows, merge_duplicates), start=1):
            leaf_level = f"{bx_level}.{index if leaf_numbering == 'sequential' else 1}"
            write_row((
                leaf_level, _text(row.get("物料编码")), "", _text(row.get("名称")),
                _text(row.get("部件编号")), _excel_quantity(quantity, row.get("数量")),
                _text(row.get("制造商")) if include_manufacturer else "",
            ))
            stats["leaf_count"] += 1
        if include_mx_node:
            write_parent(f"{level}.2", f"{base_code}-MX" if base_code else "", f"{name}零件")

    write_row(PLM_HEADERS, header=True)
    write_parent("1", resolved_root, "电气部件")
    if multi:
        for index, (section_name, code, rows) in enumerate(sections, start=1):
            level = f"1.{index}"
            section_name = re.sub(r"(?:电气部件)+$", "", section_name).rstrip()
            name = f"{section_name}电气部件"
            section_code = code or strip_bx_mx_suffix(section_name) or resolved_root
            write_parent(level, section_code, name)
            write_parts(level, section_code, name, rows)
    else:
        rows = [row for _, _, section_rows in sections for row in section_rows]
        write_parts("1", resolved_root, "电气部件", rows)

    workbook.save(output_path)
    return stats


def export_plm_bom_from_source(source_path, output_path="", **options):
    """从 BX PDF 或 Excel 导出，返回输出路径及统计。"""
    source = Path(source_path)
    extension = source.suffix.lower()
    if extension == ".pdf":
        from bx_to_excel import parse_bx_pdf

        project_meta, sections = parse_bx_pdf(str(source))
    elif extension == ".xlsx":
        project_meta, sections = load_bx_excel(source)
    else:
        raise ValueError("PLM BOM 仅支持 BX PDF 或 .xlsx 文件")
    output = Path(output_path) if output_path else source.with_name(f"{source.stem}_PLM_BOM.xlsx")
    if output.resolve() == source.resolve():
        raise ValueError("PLM BOM 输出路径不能与源文件相同")
    options.setdefault("fallback_name", source.stem)
    stats = save_plm_bom_excel(project_meta, sections, output, **options)
    return str(output), stats


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", help="BX PDF 或部件汇总表 Excel")
    parser.add_argument("-o", "--output", default="", help="输出文件路径")
    parser.add_argument("--root-code", default="", help="顶层代号（默认自动推导）")
    parser.add_argument("--structure-mode", choices=("auto", "single", "multi"), default="auto")
    parser.add_argument("--leaf-numbering", choices=("flat", "sequential"), default="flat")
    parser.add_argument("--include-manufacturer", action="store_true")
    parser.add_argument("--no-mx-node", action="store_true")
    parser.add_argument("--merge-duplicates", action="store_true")
    args = parser.parse_args()
    output, stats = export_plm_bom_from_source(
        args.source, args.output, root_code=args.root_code, structure_mode=args.structure_mode,
        leaf_numbering=args.leaf_numbering, include_manufacturer=args.include_manufacturer,
        include_mx_node=not args.no_mx_node, merge_duplicates=args.merge_duplicates,
    )
    print(f"顶层代号 {stats['root_code']}，标准件 {stats['leaf_count']} 条，"
          f"待补 D01 编码 {stats['blank_d01_count']} 个")
    print(output)


if __name__ == "__main__":
    main()
