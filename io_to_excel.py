import sys, os, re, fitz, openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl import utils

KNOWN_LABELS = {"项目名称","图号","设计","审核","标准化","版本","版本日期","发布日期","校对","批准","状态","页描述","页类型","文件名称","比例","图幅","页码","页数","项目编号","部件汇总表","目录","PLC输入输出表","PLC 卡总览","输入输出表"}
SKIP_TEXTS = {"目录","页码","页数","比例","图幅","A3","1 : 1","=","==","+","下一页","上一页","A","B","C","D","E","F","1","2","3","4","5","6","7","8","页类型","文件名称","项目编号","部件汇总表","PLC输入输出表","PLC 卡总览","输入输出表"}
IO_COLUMNS = {"DI": "DI", "DQ": "DQ", "AI": "AI", "AQ": "AQ", "OTHER": "其他"}
IO_ADDRESS_PATTERNS = {
    "AI": re.compile(r"^AI(?=\d|[A-Z]*\d|\+|\-|$)|^(?:IW|PIW|EW|PEW|ID|PID)\d"),
    "AQ": re.compile(r"^AQ(?=\d|[A-Z]*\d|\+|\-|$)|^(?:AO|QW|PQW|AW|PAW|QD|PQD)\d"),
    "DI": re.compile(r"^E(?=\d|\.|[XBWD]\d)|^DI(?=\d|\.|[XB]?\d|$)|^(?:IX|I(?=\d|\.)|X(?=\d))"),
    "DQ": re.compile(r"^Q(?=\d|\.|[XBWD]\d)|^D[QO](?=\d|\.|[XB]?\d|$)|^(?:QX|A(?=\d|\.)|Y(?=\d))"),
}

def extract_title_block(page):
    dicts = page.get_text("dict")
    spans = []
    for block in dicts["blocks"]:
        if "lines" in block:
            for line in block["lines"]:
                for span in line["spans"]:
                    t = span["text"].strip()
                    if t:
                        spans.append({"text": t, "x": span["bbox"][0], "y": span["bbox"][1], "x2": span["bbox"][2], "y2": span["bbox"][3]})
    page_height = page.rect.height
    page_width = page.rect.width
    footer_spans = [s for s in spans if s["y"] > page_height * 0.7]
    meta = {}
    same_row_fields = {"项目名称": ("项目名称", 300), "图号": ("图号", 200), "设计": ("设计", 150)}
    for label_text, (meta_key, max_dx) in same_row_fields.items():
        label_spans = [s for s in footer_spans if s["text"] == label_text]
        for lbl in label_spans:
            candidates = [f for f in footer_spans
                          if abs(f["y"] - lbl["y"]) < 5
                          and lbl["x"] < f["x"] < lbl["x"] + max_dx
                          and f is not lbl
                          and f["text"] not in KNOWN_LABELS]
            if candidates:
                meta[meta_key] = min(candidates, key=lambda f: f["x"])["text"]
    above_row_labels = {"版本": "版本", "标准化": "标准化", "发布日期": "发布日期", "版本日期": "版本日期"}
    for label_text, meta_key in above_row_labels.items():
        label_spans = [s for s in footer_spans if s["text"] == label_text]
        for lbl in label_spans:
            candidates = [f for f in footer_spans
                          if 0 < lbl["y"] - f["y"] < 25
                          and abs(f["x"] - lbl["x"]) < 50
                          and f is not lbl
                          and f["text"] not in KNOWN_LABELS]
            if candidates:
                meta[meta_key] = min(candidates, key=lambda f: abs(f["x"] - lbl["x"]))["text"]
    section_name = None
    for s in footer_spans:
        if s["x"] > page_width * 0.8 and s["y"] > page_height * 0.9:
            t = s["text"]
            if t in SKIP_TEXTS:
                continue
            if t in KNOWN_LABELS:
                continue
            if re.match(r'^\d+$', t):
                continue
            if t.startswith("==") or t.startswith("="):
                continue
            if len(t) <= 1:
                continue
            section_name = t
            break
    meta["功能文本"] = section_name
    return meta

def extract_section_from_table1(page):
    tabs = page.find_tables()
    if len(tabs.tables) < 2:
        return None
    tab1_data = tabs.tables[1].extract()
    if tab1_data and tab1_data[0]:
        cell_text = str(tab1_data[0][0]) if tab1_data[0][0] else ""
        m = re.search(r'==(\S+)', cell_text)
        if m:
            return m.group(1).strip()
    return None

def normalize_section(name):
    if not name:
        return name
    m = re.match(r'^(\d+)\s+(.+)$', name)
    if m:
        return m.group(2)
    return name

def sanitize_sheet_name(name):
    for ch in ["\\", "/", "*", "?", ":", "[", "]"]:
        name = name.replace(ch, "_")
    return name[:31]

def classify_io_address(addr: str) -> str:
    address = addr.strip().upper().removeprefix("%")
    for io_type, pattern in IO_ADDRESS_PATTERNS.items():
        if pattern.match(address):
            return io_type
    return "OTHER"


def _pick_io_data_table(tabs):
    candidates = []
    for table in tabs.tables:
        if table.col_count < 4:
            continue
        data = table.extract()
        has_io_title = any(
            "输入输出表" in (cell or "") for row in data for cell in row
        )
        has_io_address = any(
            classify_io_address(cell or "") != "OTHER"
            for row in data for cell in row[::2]
        )
        candidates.append(((has_io_title or has_io_address, len(data)), table))
    if candidates:
        return max(candidates, key=lambda candidate: candidate[0])[1]
    if len(tabs.tables) >= 3:
        return tabs.tables[2]
    return None


def _is_header_or_banner_row(row):
    if any(classify_io_address(cell or "") != "OTHER" for cell in row[::2]):
        return False
    cells = [cell.strip() for cell in row if cell and cell.strip()]
    return all(
        "输入输出表" in cell or re.fullmatch(r"(?:DI|DQ|AI|AQ|其他)?\s*(?:地址|描述)", cell)
        for cell in cells
    )


def pack_points_to_rows(points_by_type, section_name):
    rows = []
    row_count = max((len(points_by_type.get(io_type, ())) for io_type in IO_COLUMNS), default=0)
    for index in range(row_count):
        row = {}
        for io_type, prefix in IO_COLUMNS.items():
            points = points_by_type.get(io_type, ())
            address, description = points[index] if index < len(points) else ("", "")
            row[f"{prefix}地址"] = address
            row[f"{prefix}描述"] = description
        row["工艺段"] = section_name
        rows.append(row)
    return rows


def _unpack_io_points(rows):
    points_by_type = {io_type: [] for io_type in IO_COLUMNS}
    for row in rows:
        for io_type, prefix in IO_COLUMNS.items():
            address = row.get(f"{prefix}地址", "")
            description = row.get(f"{prefix}描述", "")
            if address or description:
                points_by_type[io_type].append((address, description))
    return points_by_type


def count_io_points(rows):
    counts = {io_type: len(points) for io_type, points in _unpack_io_points(rows).items()}
    counts["TOTAL"] = sum(counts.values())
    return counts


def parse_io_pdf(pdf_path):
    points_by_section = {}
    project_meta = {}
    current_section = None
    with fitz.open(pdf_path) as doc:
        for page in doc:
            tabs = page.find_tables()
            data_table = _pick_io_data_table(tabs)
            if data_table is None:
                continue
            meta = extract_title_block(page)
            if not project_meta:
                project_meta = meta
            section_from_table = extract_section_from_table1(page)
            if section_from_table:
                current_section = normalize_section(section_from_table)
            elif not current_section:
                current_section = meta.get("功能文本") or project_meta.get("项目名称", "")

            data = data_table.extract()
            if data and _is_header_or_banner_row(data[0]):
                data = data[1:]
            max_cols = max((len(row) for row in data), default=0)
            points = points_by_section.setdefault(
                current_section or "", {io_type: [] for io_type in IO_COLUMNS}
            )
            for col in range(0, max_cols - 1, 2):
                for row in data:
                    address = (row[col] or "").strip() if col < len(row) else ""
                    description = (row[col + 1] or "").strip() if col + 1 < len(row) else ""
                    if address or description:
                        points[classify_io_address(address)].append((address, description))
    all_rows = []
    for section_name, points in points_by_section.items():
        all_rows.extend(pack_points_to_rows(points, section_name))
    return project_meta, all_rows

def categorize_rows(all_rows):
    sections = {}
    for row in all_rows:
        section = row["工艺段"] or "未分类"
        if section not in sections:
            sections[section] = []
        sections[section].append(row)
    return sections


def _format_io_counts(counts):
    parts = [f"{io_type}: {counts[io_type]}" for io_type in ("DI", "DQ", "AI", "AQ")]
    if counts["OTHER"]:
        parts.append(f"其他: {counts['OTHER']}")
    parts.append(f"合计: {counts['TOTAL']}")
    return "  |  ".join(parts)


def save_to_excel(project_meta, sections, output_path):
    wb = openpyxl.Workbook()
    header_font_white = Font(name="微软雅黑", bold=True, size=11, color="FFFFFF")
    data_font = Font(name="微软雅黑", size=10)
    label_font = Font(name="微软雅黑", bold=True, size=10)
    title_font = Font(name="微软雅黑", bold=True, size=14)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin_border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    header_fills = {
        prefix: PatternFill(start_color=color, end_color=color, fill_type="solid")
        for prefix, color in zip(IO_COLUMNS.values(), ("4472C4", "548235", "BF8F00", "C00000", "64748B"))
    }
    col_widths = [10, 20, 10, 20, 10, 22, 10, 22, 10, 22]
    project_name = project_meta.get("项目名称", "")
    designer = project_meta.get("设计", "")
    version = project_meta.get("版本", "")
    def write_sheet(ws, title, source_rows, section_name):
        points = _unpack_io_points(source_rows)
        counts = {io_type: len(values) for io_type, values in points.items()}
        counts["TOTAL"] = sum(counts.values())
        rows = pack_points_to_rows(points, section_name)
        prefixes = list(IO_COLUMNS.values())
        if not counts["OTHER"]:
            prefixes.pop()
        columns = [(prefix, field) for prefix in prefixes for field in ("地址", "描述")]
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(columns))
        ws["A1"] = title
        ws["A1"].font = title_font
        ws["A1"].alignment = center_align
        ws.row_dimensions[1].height = 30
        for idx, (label, value) in enumerate([("设计", designer), ("版本", version)]):
            ws.cell(row=2, column=1 + idx * 2, value=label).font = label_font
            ws.cell(row=2, column=2 + idx * 2, value=value).font = data_font
        ws["E2"] = "点位统计"
        ws["E2"].font = label_font
        ws.merge_cells("F2:H2")
        ws["F2"] = _format_io_counts(counts)
        ws["F2"].font = data_font
        ws["F2"].alignment = left_align
        ws.row_dimensions[2].height = 30
        ws.freeze_panes = "A5"
        header_row = 4
        for c, (prefix, field) in enumerate(columns, start=1):
            cell = ws.cell(row=header_row, column=c, value=f"{prefix} {field}")
            cell.font = header_font_white
            cell.alignment = center_align
            cell.border = thin_border
            cell.fill = header_fills[prefix]
        ws.row_dimensions[header_row].height = 25
        for ri, row_data in enumerate(rows, start=header_row + 1):
            for c, (prefix, field) in enumerate(columns, start=1):
                cell = ws.cell(row=ri, column=c, value=row_data[f"{prefix}{field}"])
                cell.font = data_font
                cell.border = thin_border
                if field == "地址":
                    cell.alignment = center_align
                    cell.number_format = "@"
                    if cell.value is not None:
                        cell.data_type = "s"
                else:
                    cell.alignment = left_align
        for i, w in enumerate(col_widths[:len(columns)], start=1):
            ws.column_dimensions[utils.get_column_letter(i)].width = w
        return counts["TOTAL"]

    ws_all = wb.active
    ws_all.title = "全部IO"
    project_prefix = f"{project_name} " if project_name else ""
    all_rows = (row for rows in sections.values() for row in rows)
    write_sheet(ws_all, f"{project_prefix}PLC输入输出表", all_rows, "")
    for section_name, rows in sections.items():
        ws = wb.create_sheet(title=sanitize_sheet_name(section_name))
        total = write_sheet(ws, f"{project_prefix}IO表 - {section_name}", rows, section_name)
        print(f"  工作表 [{section_name}]: {total} 个点位")
    wb.save(output_path)

def main():
    if len(sys.argv) < 2:
        print("=" * 60 + "\nIO 转 Excel - EPLAN PLC输入输出表转换工具\n" + "=" * 60)
        print("\n用法:\n  拖放 IO.pdf 到此 EXE 文件上\n  或命令行：io_to_excel.exe <IO.pdf 路径> [输出路径]")
        print("\n功能:\n  - 自动识别 EPLAN 标题栏信息\n  - 按工艺段自动分类到不同工作表\n  - 提取 DI/DQ/AI/AQ 四组输入输出\n  - 生成带颜色标识的 Excel 文件")
        print("=" * 60)
        input("\n按回车键退出...")
        sys.exit(0)
    pdf_path = sys.argv[1]
    if not os.path.isfile(pdf_path):
        print(f"错误：文件不存在 - {pdf_path}")
        input("\n按回车键退出...")
        sys.exit(1)
    output_path = sys.argv[2] if len(sys.argv) >= 3 else os.path.splitext(pdf_path)[0] + "_IO表.xlsx"
    print(f"正在解析：{pdf_path}")
    project_meta, all_rows = parse_io_pdf(pdf_path)
    sections = categorize_rows(all_rows)
    print(f"项目名称：{project_meta.get('项目名称', '未知')}\n设计：{project_meta.get('设计', '未知')}\n版本：{project_meta.get('版本', '未知')}")
    print(f"IO点位统计  {_format_io_counts(count_io_points(all_rows))}，{len(sections)} 个分类")
    for sn, rows in sections.items():
        print(f"  - {sn}: {_format_io_counts(count_io_points(rows))}")
    print(f"\n正在写入：{output_path}")
    save_to_excel(project_meta, sections, output_path)
    print(f"完成!\n\nExcel 文件已保存到：{output_path}")
    input("\n按回车键退出...")

if __name__ == "__main__":
    main()
