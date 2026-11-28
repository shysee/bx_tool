"""Verify the four Windows executables without using real project files."""

import subprocess
import sys
import tempfile
from pathlib import Path

import fitz
from openpyxl import load_workbook
from PyInstaller.archive.readers import CArchiveReader


TOOLS = {
    "BX": (
        ("No", "Code", "Name", "Model", "Qty", "Unit", "Maker"),
        ("1", "DEMO-001", "Test relay", "R1", "2", "pcs", "Test maker"),
        (1, "DEMO-001", "Test relay", "R1", 2, "pcs", "Test maker"),
    ),
    "IO": (
        ("DI 地址", "DI 描述", "DQ 地址", "DQ 描述"),
        ("I0.0", "Test input", "Q0.0", "Test output"),
        ("I0.0", "Test input", "Q0.0", "Test output"),
    ),
    "MX": (
        ("High code", "Location", "Page", "Drawing", "Description", "Date", "Notes"),
        ("=DEMO", "LOC", "42", "DEMO-DWG", "Test drawing", "2000-01-01", "Synthetic"),
        (1, "DEMO", "LOC", 42, "DEMO-DWG", "Test drawing", "2000-01-01", "Synthetic"),
    ),
}


def draw_grid(page, top, rows):
    left, width, height = 32, 100, 28
    right = left + width * len(rows[0])
    bottom = top + height * len(rows)
    for column in range(len(rows[0]) + 1):
        x = left + column * width
        page.draw_line((x, top), (x, bottom))
    for row in range(len(rows) + 1):
        y = top + row * height
        page.draw_line((left, y), (right, y))
    for row_index, row in enumerate(rows):
        for column_index, text in enumerate(row):
            font = "china-s" if not text.isascii() else "helv"
            page.insert_text(
                (left + column_index * width + 6, top + row_index * height + 17),
                text,
                fontsize=10,
                fontname=font,
            )


def check_cli(dist, work, name, header, values, expected):
    pdf = work / f"{name}.pdf"
    xlsx = work / f"{name}.xlsx"
    with fitz.open() as document:
        page = document.new_page(width=800, height=800)
        draw_grid(page, 35, (("Fixture", "Value"), ("Synthetic", name)))
        draw_grid(page, 130, (("==DEMO", "Value"), ("Section", "A")))
        draw_grid(page, 235, (header, values))
        document.save(pdf)
    subprocess.run(
        [str(dist / f"{name} 转 Excel.exe"), str(pdf), str(xlsx)],
        input=b"\n",
        check=True,
        timeout=120,
    )
    workbook = load_workbook(xlsx, read_only=True, data_only=True)
    try:
        for sheet in workbook.worksheets:
            for row in sheet.values:
                if row[:len(expected)] == expected:
                    print(f"{name}: verified the synthetic data row in the XLSX", flush=True)
                    return
    finally:
        workbook.close()
    raise RuntimeError(f"{name}: synthetic data row missing from {xlsx.name}")


def main():
    dist = Path(sys.argv[1]).resolve(strict=True)
    with tempfile.TemporaryDirectory() as temp:
        for name, (header, values, expected) in TOOLS.items():
            check_cli(dist, Path(temp), name, header, values, expected)
    archive = CArchiveReader(str(dist / "EPLAN PDF 转 Excel.exe"))
    if archive.toc["eplan_converter_gui"][-1] != "s":
        raise RuntimeError("GUI application entry is not a PyInstaller script")
    archive.extract("eplan_converter_gui")
    archive.extract("pyi_rth__tkinter")
    print("GUI: verified the packaged application entry and Tkinter runtime hook")


if __name__ == "__main__":
    main()
