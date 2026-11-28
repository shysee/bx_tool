import sys, os, re, fitz, openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl import utils

KNOWN_LABELS = {"项目名称","图号","设计","审核","标准化","版本","版本日期","发布日期","校对","批准","状态","页描述","页类型","文件名称","比例","图幅","页码","页数","项目编号","部件汇总表","目录"}
SKIP_TEXTS = {"目录","页码","页数","比例","图幅","A3","1 : 1","=","==","+","下一页","上一页","A","B","C","D","E","F","1","2","3","4","5","6","7","8","页类型","文件名称","项目编号","部件汇总表"}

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
        # 格式1: "==工艺段 01 加热履带机" (编号+名称在同一行)
        m = re.search(r'==工艺段\s+(\d+\s+\S+)', cell_text)
        if m:
            return m.group(1).strip()
        # 格式2: "==工艺段" 后换行，名称在标题栏 "==加热履带机 =目录" 中
        # 尝试从表格1的其他行中提取
        for row in tab1_data:
            for cell in row:
                if cell:
                    cell_str = str(cell)
                    # 从标题栏格式 "==XXX =目录" 中提取工艺段名
                    m2 = re.search(r'==(\S+)\s+=目录', cell_str)
                    if m2:
                        return m2.group(1).strip()
        # 格式3: "==工艺段" 后换行(无编号)，工艺段名独立位于前一行(如 "目录\n==工艺段")
        m3 = re.search(r'(\S+)\n==工艺段', cell_text)
        if m3:
            return m3.group(1).strip()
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

def parse_mx_pdf(pdf_path):
    doc = fitz.open(pdf_path)
    all_rows = []
    project_meta = {}
    current_high_code = None
    current_section = None
    for pi in range(doc.page_count):
        page = doc[pi]
        tabs = page.find_tables()
        if len(tabs.tables) < 3:
            continue
        meta = extract_title_block(page)
        if not project_meta:
            project_meta = meta
        section_from_table = extract_section_from_table1(page)
        if section_from_table:
            current_section = normalize_section(section_from_table)
        elif not current_section:
            current_section = meta.get("功能文本") or project_meta.get("项目名称", "")
        data_table = tabs.tables[2]
        data = data_table.extract()
        for ri, row in enumerate(data):
            if ri == 0:
                continue
            high_code = row[0] if row[0] and row[0].strip() else None
            if high_code:
                current_high_code = high_code.strip().lstrip("=")
            loc_code = row[1].strip() if row[1] else ""
            page_no = row[2].strip() if row[2] else ""
            drawing_no = row[3].strip() if row[3] else ""
            # 修复下划线被extract误拆: "DEMO01 00.00-001\n_" -> "DEMO01_00.00-001"
            if drawing_no.endswith("\n_"):
                drawing_no = drawing_no[:-2].replace(" ", "_", 1)
            desc = row[4].strip() if row[4] else ""
            date = row[5].strip() if row[5] else ""
            remark = row[6].strip() if row[6] else ""
            if not page_no and not desc:
                continue
            all_rows.append({"高层代号": current_high_code or "", "位置代号": loc_code, "页码": int(page_no) if page_no.isdigit() else page_no, "图号": drawing_no, "页描述": desc, "日期": date, "页备注": remark, "工艺段": current_section or ""})
    doc.close()
    return project_meta, all_rows

def categorize_rows(all_rows):
    sections = {}
    for row in all_rows:
        section = row["工艺段"] or "未分类"
        if section not in sections:
            sections[section] = []
        sections[section].append(row)
    return sections

def save_to_excel(project_meta, sections, output_path):
    wb = openpyxl.Workbook()
    header_font_white = Font(name="微软雅黑", bold=True, size=11, color="FFFFFF")
    data_font = Font(name="微软雅黑", size=10)
    label_font = Font(name="微软雅黑", bold=True, size=10)
    title_font = Font(name="微软雅黑", bold=True, size=14)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin_border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    headers = ["序号", "高层代号", "位置代号", "页码", "图号", "页描述", "日期", "页备注"]
    col_widths = [6, 10, 10, 6, 18, 24, 12, 12]
    project_name = project_meta.get("项目名称", "")
    designer = project_meta.get("设计", "")
    version = project_meta.get("版本", "")
    ws_all = wb.active
    ws_all.title = "全部目录"
    ws_all.merge_cells("A1:H1")
    ws_all["A1"] = (project_name + " 电气原理图 目录") if project_name else "电气原理图 目录"
    ws_all["A1"].font = title_font
    ws_all["A1"].alignment = center_align
    ws_all.row_dimensions[1].height = 30
    for idx, (label, value) in enumerate([("设计", designer), ("版本", version)]):
        ws_all.cell(row=2, column=1 + idx * 2, value=label).font = label_font
        ws_all.cell(row=2, column=2 + idx * 2, value=value).font = data_font
    header_row = 4
    for c, h in enumerate(headers, start=1):
        cell = ws_all.cell(row=header_row, column=c, value=h)
        cell.font = header_font_white
        cell.alignment = center_align
        cell.border = thin_border
        cell.fill = header_fill
    ws_all.row_dimensions[header_row].height = 25
    all_flat = []
    for section_name, rows in sections.items():
        all_flat.extend(rows)
    for ri, row_data in enumerate(all_flat, start=header_row + 1):
        vals = [ri - header_row, row_data["高层代号"], row_data["位置代号"], row_data["页码"], row_data["图号"], row_data["页描述"], row_data["日期"], row_data["页备注"]]
        for c, val in enumerate(vals, start=1):
            cell = ws_all.cell(row=ri, column=c, value=val)
            cell.font = data_font
            cell.border = thin_border
            cell.alignment = center_align if c in [1, 2, 3, 4, 7] else left_align
    for i, w in enumerate(col_widths, start=1):
        ws_all.column_dimensions[utils.get_column_letter(i)].width = w
    for section_name, rows in sections.items():
        sheet_title = sanitize_sheet_name(section_name)
        ws = wb.create_sheet(title=sheet_title)
        ws.merge_cells("A1:H1")
        ws["A1"] = (project_name + " 目录 - " + section_name) if project_name else ("目录 - " + section_name)
        ws["A1"].font = title_font
        ws["A1"].alignment = center_align
        ws.row_dimensions[1].height = 30
        for idx, (label, value) in enumerate([("设计", designer), ("版本", version)]):
            ws.cell(row=2, column=1 + idx * 2, value=label).font = label_font
            ws.cell(row=2, column=2 + idx * 2, value=value).font = data_font
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(row=header_row, column=c, value=h)
            cell.font = header_font_white
            cell.alignment = center_align
            cell.border = thin_border
            cell.fill = header_fill
        ws.row_dimensions[header_row].height = 25
        for ri, row_data in enumerate(rows, start=header_row + 1):
            vals = [ri - header_row, row_data["高层代号"], row_data["位置代号"], row_data["页码"], row_data["图号"], row_data["页描述"], row_data["日期"], row_data["页备注"]]
            for c, val in enumerate(vals, start=1):
                cell = ws.cell(row=ri, column=c, value=val)
                cell.font = data_font
                cell.border = thin_border
                cell.alignment = center_align if c in [1, 2, 3, 4, 7] else left_align
        for i, w in enumerate(col_widths, start=1):
            ws.column_dimensions[utils.get_column_letter(i)].width = w
        print(f"  工作表 [{section_name}]: {len(rows)} 条记录")
    wb.save(output_path)

def main():
    if len(sys.argv) < 2:
        print("=" * 60 + "\nMX 转 Excel - EPLAN 目录转换工具\n" + "=" * 60)
        print("\n用法:\n  拖放 MX.pdf 到此 EXE 文件上\n  或命令行：mx_to_excel.exe <MX.pdf 路径> [输出路径]")
        print("\n功能:\n  - 自动识别 EPLAN 标题栏信息\n  - 按工艺段自动分类到不同工作表\n  - 提取项目名称、图号、设计、版本等元数据\n  - 生成带格式的 Excel 文件")
        print("=" * 60)
        input("\n按回车键退出...")
        sys.exit(0)
    pdf_path = sys.argv[1]
    if not os.path.isfile(pdf_path):
        print(f"错误：文件不存在 - {pdf_path}")
        input("\n按回车键退出...")
        sys.exit(1)
    output_path = sys.argv[2] if len(sys.argv) >= 3 else os.path.splitext(pdf_path)[0] + "_目录.xlsx"
    print(f"正在解析：{pdf_path}")
    project_meta, all_rows = parse_mx_pdf(pdf_path)
    sections = categorize_rows(all_rows)
    print(f"项目名称：{project_meta.get('项目名称', '未知')}\n设计：{project_meta.get('设计', '未知')}\n版本：{project_meta.get('版本', '未知')}")
    print(f"共发现 {len(all_rows)} 条目录记录，{len(sections)} 个分类:")
    for sn, rows in sections.items():
        print(f"  - {sn}: {len(rows)} 条")
    print(f"\n正在写入：{output_path}")
    save_to_excel(project_meta, sections, output_path)
    print(f"完成!\n\nExcel 文件已保存到：{output_path}")
    input("\n按回车键退出...")

if __name__ == "__main__":
    main()
