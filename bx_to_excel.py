import sys, os, re, fitz, openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl import utils

KNOWN_LABELS = {"项目名称","图号","设计","审核","标准化","版本","版本日期","发布日期","校对","批准","状态","页描述","页类型","文件名称","比例","图幅","页码","页数","项目编号","部件汇总表"}
SKIP_TEXTS = {"部件汇总表","页码","页数","比例","图幅","A3","1 : 1","=","==","+","下一页","上一页","A","B","C","D","E","F","1","2","3","4","5","6","7","8","页类型","文件名称","项目编号"}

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

def sanitize_sheet_name(name):
    for ch in ["\\", "/", "*", "?", ":", "[", "]"]:
        name = name.replace(ch, "_")
    return name[:31]

def get_table_spans_by_position(page, table_bbox):
    """获取表格区域内所有文本块及其位置"""
    dicts = page.get_text("dict")
    spans = []
    for block in dicts["blocks"]:
        if "lines" in block:
            for line in block["lines"]:
                for span in line["spans"]:
                    t = span["text"].strip()
                    if t:
                        spans.append({
                            "text": t, 
                            "x": span["bbox"][0], 
                            "y": span["bbox"][1], 
                            "x2": span["bbox"][2], 
                            "y2": span["bbox"][3]
                        })
    # 只取表格区域内的文本
    table_spans = [s for s in spans 
                   if s["x"] >= table_bbox[0] - 5 
                   and s["x2"] <= table_bbox[2] + 5
                   and s["y"] >= table_bbox[1] - 5
                   and s["y2"] <= table_bbox[3] + 5]
    return table_spans

def match_spans_to_rows(seq_spans, col_spans, tolerance=15):
    """根据y坐标将文本块匹配到对应的行"""
    # 按y坐标排序序号
    seq_spans_sorted = sorted(seq_spans, key=lambda s: s["y"])
    col_spans_sorted = sorted(col_spans, key=lambda s: s["y"])
    
    matched = {}
    for seq in seq_spans_sorted:
        seq_y = seq["y"]
        # 找到y坐标最接近的文本块
        best_match = None
        for col in col_spans_sorted:
            if abs(col["y"] - seq_y) <= tolerance:
                if best_match is None or abs(col["y"] - seq_y) < abs(best_match["y"] - seq_y):
                    best_match = col
        matched[seq["text"]] = best_match["text"] if best_match else ""
    
    return matched

def parse_bx_pdf(pdf_path):
    doc = fitz.open(pdf_path)
    all_rows_by_section = {}
    project_meta = {}
    current_section = None
    for pi in range(doc.page_count):
        page = doc[pi]
        tabs = page.find_tables()
        if len(tabs.tables) < 3:
            continue
        meta = extract_title_block(page)
        section_name = meta.get("功能文本")
        drawing_no = meta.get("图号", "")
        if not project_meta:
            project_meta = meta
        if not section_name:
            section_name = project_meta.get("项目名称", "未分类")
        if section_name not in all_rows_by_section:
            all_rows_by_section[section_name] = {"图号": drawing_no, "rows": []}
        current_section = section_name
        data_table = tabs.tables[2]
        table_bbox = data_table.bbox
        data = data_table.extract()
        
        # 获取表格区域内所有文本块的位置信息
        table_spans = get_table_spans_by_position(page, table_bbox)
        
        # 使用表格cells获取精确列边界（而不是表头文字位置）
        col_boundaries = []
        table_cells = data_table.cells
        col_count = data_table.col_count
        row_count = data_table.row_count
        for ci in range(col_count):
            cell = table_cells[ci * row_count]  # cells按列优先排列
            col_boundaries.append((cell[0], cell[2]))  # (x0, x1)
        
        def match_col(col_bounds, y, tolerance=15):
            """在指定列边界和y坐标附近匹配文本块（按y坐标就近）"""
            x0, x1 = col_bounds
            matches = [s for s in table_spans
                       if s["x"] >= x0 and s["x"] < x1
                       and abs(s["y"] - y) <= tolerance]
            if matches:
                return min(matches, key=lambda s: abs(s["y"] - y))["text"]
            return ""

        seq_col_x1 = col_boundaries[1][0]  # 序号列右边界 = 物料编码列左边界

        for ri, row in enumerate(data):
            if ri == 0:
                continue
            seq = row[0]
            if not seq or seq.strip() == "":
                continue

            seq_parts = [s.strip() for s in seq.split("\n") if s.strip()]

            for seq_text in seq_parts:
                # 在序号列范围内(x < 物料编码列左边界)查找序号文本块，得到精确y坐标
                seq_matches = [s for s in table_spans
                               if s["text"] == seq_text and s["x"] < seq_col_x1]
                seq_y = seq_matches[0]["y"] if seq_matches else None

                if seq_y is not None:
                    code = match_col(col_boundaries[1], seq_y)
                    name = match_col(col_boundaries[2], seq_y)
                    model = match_col(col_boundaries[3], seq_y)
                    qty = match_col(col_boundaries[4], seq_y)
                    unit = match_col(col_boundaries[5], seq_y)
                    mfr = match_col(col_boundaries[6], seq_y)
                else:
                    # 兜底：从extract原始值按索引分割取值
                    idx = seq_parts.index(seq_text)
                    code = (row[1].split("\n")[idx].strip() if row[1] and idx < len(row[1].split("\n")) else "")
                    name = (row[2].split("\n")[idx].strip() if row[2] and idx < len(row[2].split("\n")) else "")
                    model = (row[3].split("\n")[idx].strip() if row[3] and idx < len(row[3].split("\n")) else "")
                    qty = (row[4].split("\n")[idx].strip() if row[4] and idx < len(row[4].split("\n")) else "")
                    unit = (row[5].split("\n")[idx].strip() if row[5] and idx < len(row[5].split("\n")) else "")
                    mfr = (row[6].split("\n")[idx].strip() if row[6] and idx < len(row[6].split("\n")) else "")

                if code == "" and name == "" and model == "" and qty == "":
                    continue

                all_rows_by_section[current_section]["rows"].append({
                    "序号": int(seq_text) if seq_text.isdigit() else seq_text,
                    "物料编码": code,
                    "名称": name,
                    "部件编号": model,
                    "数量": int(qty) if qty.isdigit() else qty,
                    "单位": unit,
                    "制造商": mfr
                })
    doc.close()
    return project_meta, all_rows_by_section

def save_to_excel(project_meta, all_rows_by_section, output_path):
    wb = openpyxl.Workbook()
    header_font_white = Font(name="微软雅黑", bold=True, size=11, color="FFFFFF")
    data_font = Font(name="微软雅黑", size=10)
    label_font = Font(name="微软雅黑", bold=True, size=10)
    title_font = Font(name="微软雅黑", bold=True, size=14)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin_border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    headers = ["序号", "物料编码", "名称", "部件编号", "数量", "单位", "制造商"]
    col_widths = [8, 18, 22, 38, 8, 6, 26]
    project_name = project_meta.get("项目名称", "")
    designer = project_meta.get("设计", "")
    version = project_meta.get("版本", "")
    for section_name, section_data in all_rows_by_section.items():
        sheet_title = sanitize_sheet_name(section_name)
        ws = wb.create_sheet(title=sheet_title)
        ws.merge_cells("A1:G1")
        ws["A1"] = (project_name + " 部件汇总表 - " + section_name) if project_name else ("部件汇总表 - " + section_name)
        ws["A1"].font = title_font
        ws["A1"].alignment = center_align
        ws.row_dimensions[1].height = 30
        for idx, (label, value) in enumerate([("图号", section_data.get("图号", "")), ("设计", designer), ("版本", version)]):
            ws.cell(row=2, column=1 + idx * 2, value=label).font = label_font
            ws.cell(row=2, column=2 + idx * 2, value=value).font = data_font
        header_row = 4
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(row=header_row, column=c, value=h)
            cell.font = header_font_white
            cell.alignment = center_align
            cell.border = thin_border
            cell.fill = header_fill
        ws.row_dimensions[header_row].height = 25
        for ri, row_data in enumerate(section_data["rows"], start=header_row + 1):
            vals = [row_data["序号"], row_data["物料编码"], row_data["名称"], row_data["部件编号"], row_data["数量"], row_data["单位"], row_data["制造商"]]
            for c, val in enumerate(vals, start=1):
                cell = ws.cell(row=ri, column=c, value=val)
                cell.font = data_font
                cell.alignment = center_align if c in [1, 5, 6] else left_align
                cell.border = thin_border
        for i, w in enumerate(col_widths, start=1):
            ws.column_dimensions[utils.get_column_letter(i)].width = w
        print(f"  工作表 [{section_name}]: {len(section_data['rows'])} 条记录")
    if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
        del wb["Sheet"]
    wb.save(output_path)

def main():
    if len(sys.argv) < 2:
        print("=" * 60 + "\nBX 转 Excel - EPLAN 部件汇总表转换工具\n" + "=" * 60)
        print("\n用法:\n  拖放 BX.pdf 到此 EXE 文件上\n  或命令行：bx_to_excel.exe <BX.pdf 路径> [输出路径]")
        print("\n功能:\n  - 自动识别 EPLAN 标题栏信息\n  - 按功能文本（工艺段）自动分类\n  - 提取项目名称、图号、设计、版本等元数据\n  - 生成带格式的 Excel 文件")
        print("=" * 60)
        input("\n按回车键退出...")
        sys.exit(0)
    pdf_path = sys.argv[1]
    if not os.path.isfile(pdf_path):
        print(f"错误：文件不存在 - {pdf_path}")
        input("\n按回车键退出...")
        sys.exit(1)
    output_path = sys.argv[2] if len(sys.argv) >= 3 else os.path.splitext(pdf_path)[0] + "_部件汇总表.xlsx"
    print(f"正在解析：{pdf_path}")
    project_meta, all_rows_by_section = parse_bx_pdf(pdf_path)
    print(f"项目名称：{project_meta.get('项目名称', '未知')}\n设计：{project_meta.get('设计', '未知')}\n版本：{project_meta.get('版本', '未知')}")
    print(f"共发现 {len(all_rows_by_section)} 个分类:")
    for sn, sd in all_rows_by_section.items():
        print(f"  - {sn} (图号：{sd.get('图号', '未知')}, {len(sd['rows'])} 条)")
    print(f"\n正在写入：{output_path}")
    save_to_excel(project_meta, all_rows_by_section, output_path)
    print(f"完成!\n\nExcel 文件已保存到：{output_path}")
    input("\n按回车键退出...")

if __name__ == "__main__":
    main()
