# -*- coding: utf-8 -*-
"""
EPLAN PDF 转 Excel 统一桌面转换工具 (BX 部件汇总表 / IO 输入输出表 / MX 电气目录)
纯本地离线解析，不上传任何图纸数据。
"""

import sys
import os
import re
import time
import queue
import ctypes
from ctypes import wintypes
import threading
import contextlib
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# 确保脚本同目录及 PyInstaller 解压目录在模块搜索路径中
_BASE_DIRS = [os.path.dirname(os.path.abspath(__file__))]
if hasattr(sys, "_MEIPASS"):
    _BASE_DIRS.insert(0, sys._MEIPASS)
for _d in _BASE_DIRS:
    if _d and _d not in sys.path:
        sys.path.insert(0, _d)

import fitz
import bx_to_excel
import io_to_excel
import mx_to_excel
import plm_bom_exporter


# ==============================================================================
# 1. Windows 高 DPI 与 OLE 原生拖放支持
# ==============================================================================

def enable_high_dpi():
    """启用 Windows 高 DPI 缩放感知，防止界面模糊"""
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


S_OK = 0
S_FALSE = 1
E_NOINTERFACE = -2147467262
E_POINTER = -2147467261
E_FAIL = -2147467259
CF_HDROP = 15
DVASPECT_CONTENT = 1
TYMED_HGLOBAL = 1
DROPEFFECT_COPY = 1
IID_IUNKNOWN = b"\x00\x00\x00\x00\x00\x00\x00\x00\xc0\x00\x00\x00\x00\x00\x00\x46"
IID_IDROPTARGET = b"\x22\x01\x00\x00\x00\x00\x00\x00\xc0\x00\x00\x00\x00\x00\x00\x46"


class FORMATETC(ctypes.Structure):
    _fields_ = [
        ("cfFormat", wintypes.WORD),
        ("ptd", ctypes.c_void_p),
        ("dwAspect", wintypes.DWORD),
        ("lindex", wintypes.LONG),
        ("tymed", wintypes.DWORD),
    ]


class STGMEDIUM(ctypes.Structure):
    _fields_ = [
        ("tymed", wintypes.DWORD),
        ("hGlobal", ctypes.c_void_p),
        ("pUnkForRelease", ctypes.c_void_p),
    ]


class Win32DropTarget:
    """通过 Windows OLE 接收资源管理器拖入的文件和文件夹。"""

    def __init__(self, root: tk.Tk, msg_queue: queue.Queue):
        self.root = root
        self.msg_queue = msg_queue
        self.hwnd = None
        self._installed = False
        self._ole_initialized = False
        self._ref_count = 1

    def _create_com_object(self):
        from ctypes import POINTER, WINFUNCTYPE, c_void_p

        hresult = wintypes.LONG
        dword = wintypes.DWORD
        # POINTL 占 8 字节，64 位时使用单个参数，32 位时占两个栈参数。
        point_args = (ctypes.c_int64,) if ctypes.sizeof(c_void_p) == 8 else (wintypes.LONG, wintypes.LONG)
        query_interface = WINFUNCTYPE(hresult, c_void_p, c_void_p, POINTER(c_void_p))
        ref_count = WINFUNCTYPE(wintypes.ULONG, c_void_p)
        enter_or_drop = WINFUNCTYPE(hresult, c_void_p, c_void_p, dword, *point_args, POINTER(dword))
        drag_over = WINFUNCTYPE(hresult, c_void_p, dword, *point_args, POINTER(dword))
        drag_leave = WINFUNCTYPE(hresult, c_void_p)
        self._get_data_type = WINFUNCTYPE(hresult, c_void_p, POINTER(FORMATETC), POINTER(STGMEDIUM))

        class IDropTargetVtbl(ctypes.Structure):
            _fields_ = [
                ("QueryInterface", query_interface),
                ("AddRef", ref_count),
                ("Release", ref_count),
                ("DragEnter", enter_or_drop),
                ("DragOver", drag_over),
                ("DragLeave", drag_leave),
                ("Drop", enter_or_drop),
            ]

        class IDropTarget(ctypes.Structure):
            _fields_ = [("lpVtbl", POINTER(IDropTargetVtbl))]

        self._callbacks = (
            query_interface(self._query_interface),
            ref_count(self._add_ref),
            ref_count(self._release),
            enter_or_drop(self._drag_enter),
            drag_over(self._drag_over),
            drag_leave(self._drag_leave),
            enter_or_drop(self._drop),
        )
        self._vtbl = IDropTargetVtbl(*self._callbacks)
        self._com_obj = IDropTarget(ctypes.pointer(self._vtbl))

    def _query_interface(self, this, riid, ppv):
        try:
            if not ppv:
                return E_POINTER
            ppv[0] = None
            if riid and ctypes.string_at(riid, 16) in (IID_IUNKNOWN, IID_IDROPTARGET):
                ppv[0] = this
                self._ref_count += 1
                return S_OK
            return E_NOINTERFACE
        except Exception:
            return E_FAIL

    def _add_ref(self, this):
        try:
            self._ref_count += 1
            return self._ref_count
        except Exception:
            return 0

    def _release(self, this):
        try:
            self._ref_count = max(0, self._ref_count - 1)
            return self._ref_count
        except Exception:
            return 0

    def _drag_enter(self, this, data_obj, key_state, *point_and_effect):
        try:
            point_and_effect[-1][0] = DROPEFFECT_COPY
            return S_OK
        except Exception:
            return E_FAIL

    def _drag_over(self, this, key_state, *point_and_effect):
        try:
            point_and_effect[-1][0] = DROPEFFECT_COPY
            return S_OK
        except Exception:
            return E_FAIL

    def _drag_leave(self, this):
        try:
            return S_OK
        except Exception:
            return E_FAIL

    def _drop(self, this, data_obj, key_state, *point_and_effect):
        try:
            effect = point_and_effect[-1]
            effect[0] = 0
            if not data_obj:
                return E_POINTER

            vtable_ptr = ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))
            vtable = ctypes.cast(data_obj, vtable_ptr)[0]
            get_data = self._get_data_type(vtable[3])
            fmt = FORMATETC(CF_HDROP, None, DVASPECT_CONTENT, -1, TYMED_HGLOBAL)
            medium = STGMEDIUM()
            hr = get_data(data_obj, ctypes.byref(fmt), ctypes.byref(medium))
            if hr < 0:
                return hr

            try:
                dropped_paths = []
                if medium.tymed == TYMED_HGLOBAL and medium.hGlobal:
                    count = self._drag_query_file(medium.hGlobal, 0xFFFFFFFF, None, 0)
                    for index in range(count):
                        length = self._drag_query_file(medium.hGlobal, index, None, 0)
                        buf = ctypes.create_unicode_buffer(length + 1)
                        if self._drag_query_file(medium.hGlobal, index, buf, len(buf)):
                            dropped_paths.append(buf.value)
            finally:
                self._ole32.ReleaseStgMedium(ctypes.byref(medium))

            if dropped_paths:
                self.msg_queue.put(("drop", dropped_paths))
                effect[0] = DROPEFFECT_COPY
            return S_OK
        except Exception:
            return E_FAIL

    def install(self):
        if sys.platform != "win32" or self._installed:
            return
        try:
            self.root.update_idletasks()
            get_parent = ctypes.windll.user32.GetParent
            get_parent.argtypes = [wintypes.HWND]
            get_parent.restype = wintypes.HWND
            tk_id = self.root.winfo_id()
            self.hwnd = get_parent(tk_id) or tk_id

            self._drag_query_file = ctypes.windll.shell32.DragQueryFileW
            self._drag_query_file.argtypes = [wintypes.HANDLE, wintypes.UINT, wintypes.LPWSTR, wintypes.UINT]
            self._drag_query_file.restype = wintypes.UINT

            self._ole32 = ctypes.windll.ole32
            self._ole32.OleInitialize.argtypes = [ctypes.c_void_p]
            self._ole32.OleInitialize.restype = wintypes.LONG
            self._ole32.OleUninitialize.argtypes = []
            self._ole32.OleUninitialize.restype = None
            self._ole32.RegisterDragDrop.argtypes = [wintypes.HWND, ctypes.c_void_p]
            self._ole32.RegisterDragDrop.restype = wintypes.LONG
            self._ole32.RevokeDragDrop.argtypes = [wintypes.HWND]
            self._ole32.RevokeDragDrop.restype = wintypes.LONG
            self._ole32.ReleaseStgMedium.argtypes = [ctypes.POINTER(STGMEDIUM)]
            self._ole32.ReleaseStgMedium.restype = None

            self._create_com_object()
            hr = self._ole32.OleInitialize(None)
            self._ole_initialized = hr in (S_OK, S_FALSE)
            if self._ole_initialized:
                hr = self._ole32.RegisterDragDrop(self.hwnd, ctypes.byref(self._com_obj))
                self._installed = hr == S_OK
        except Exception:
            pass
        if not self._installed:
            self.uninstall()

    def uninstall(self):
        try:
            if self._installed:
                self._ole32.RevokeDragDrop(self.hwnd)
        finally:
            self._installed = False
            if self._ole_initialized:
                self._ole_initialized = False
                self._ole32.OleUninitialize()


# ==============================================================================
# 2. PDF 类型智能识别、异常版式扫描与字段完整性校验
# ==============================================================================

TYPE_LABELS = {
    "BX": "BX 部件汇总表",
    "IO": "IO 输入输出表",
    "MX": "MX 电气目录",
    "PLM": "PLM BOM",
    "UNKNOWN": "未识别 (需手动指定)",
}

TYPE_SUFFIX = {
    "BX": "_部件汇总表.xlsx",
    "IO": "_IO表.xlsx",
    "MX": "_目录.xlsx",
    "PLM": "_PLM_BOM.xlsx",
}


def detect_pdf_type(pdf_path: str):
    """
    扫描 PDF 前 5 页文本、表头关键词与列结构，自动判定图纸类型 (BX / IO / MX)。
    返回: (doc_type, page_count, reason)
    """
    page_count = 0
    scores = {"BX": 0, "IO": 0, "MX": 0}
    reasons = []

    try:
        doc = fitz.open(pdf_path)
        page_count = doc.page_count
        scan_pages = min(5, page_count)

        for pi in range(scan_pages):
            page = doc[pi]
            text = page.get_text("text") or ""

            # 关键词打分 - BX 部件汇总表
            for kw, weight in [("部件汇总表", 6), ("物料编码", 5), ("部件编号", 5), ("制造商", 4)]:
                if kw in text:
                    scores["BX"] += weight

            # 关键词打分 - IO 输入输出表
            for kw, weight in [("PLC输入输出表", 6), ("PLC 卡总览", 6), ("输入输出表", 5),
                               ("DI地址", 4), ("DI 地址", 4), ("DQ地址", 4), ("DQ 地址", 4),
                               ("AI地址", 4), ("AQ地址", 4)]:
                if kw in text:
                    scores["IO"] += weight
            if re.search(r'\bDI\b.*\bDQ\b', text, re.DOTALL):
                scores["IO"] += 3

            # 关键词打分 - MX 电气目录
            for kw, weight in [("高层代号", 5), ("位置代号", 5), ("页描述", 4),
                               ("页备注", 5), ("=目录", 6), ("==工艺段", 5)]:
                if kw in text:
                    scores["MX"] += weight

            # 表头列结构辅助检测（遇到首个数据表即检查）
            if max(scores.values()) < 10:
                try:
                    tabs = page.find_tables()
                    if len(tabs.tables) >= 3:
                        data_table = tabs.tables[2]
                        header = data_table.extract()[0] if data_table.row_count > 0 else []
                        header_str = " ".join(str(c or "") for c in header)
                        if "物料编码" in header_str or "部件编号" in header_str:
                            scores["BX"] += 10
                        elif "DI" in header_str and "DQ" in header_str:
                            scores["IO"] += 10
                        elif "高层代号" in header_str or "页备注" in header_str:
                            scores["MX"] += 10
                except Exception:
                    pass

        doc.close()
    except Exception as e:
        return "UNKNOWN", 0, f"读取失败: {e}"

    best_type = max(scores, key=lambda k: scores[k])
    if scores[best_type] >= 5:
        reasons.append(f"内容特征匹配({best_type}={scores[best_type]})")
        return best_type, page_count, " / ".join(reasons)

    # 文件名关键词兜底
    fname = os.path.basename(pdf_path).upper()
    if any(k in fname for k in ("BX", "部件", "汇总", "BOM", "清单")):
        return "BX", page_count, "按文件名关键词识别"
    if any(k in fname for k in ("IO", "PLC", "输入输出")):
        return "IO", page_count, "按文件名关键词识别"
    if any(k in fname for k in ("MX", "目录", "CATALOG")):
        return "MX", page_count, "按文件名关键词识别"

    return "UNKNOWN", page_count, "未匹配到明确表头特征"


def is_excel_source(path: str) -> bool:
    return path.lower().endswith(".xlsx")


def detect_source_type(path: str):
    if is_excel_source(path):
        if plm_bom_exporter.is_bx_excel_file(path):
            return "PLM", "-", "BX 部件汇总表 Excel"
        return "UNKNOWN", "-", "Excel 无法读取或缺少 BX 表头（物料编码、名称、部件编号、数量）"
    return detect_pdf_type(path)


def scan_page_layout(pdf_path: str):
    """
    统计 PDF 总页数、有效标准表格页数与被跳过的非标准页码（len(tabs.tables) < 3）。
    返回: (total_pages, valid_pages, skipped_page_numbers)
    """
    doc = fitz.open(pdf_path)
    total_pages = doc.page_count
    skipped_pages = []
    valid_pages = 0
    for pi in range(total_pages):
        page = doc[pi]
        tabs = page.find_tables()
        if len(tabs.tables) < 3:
            skipped_pages.append(pi + 1)
        else:
            valid_pages += 1
    doc.close()
    return total_pages, valid_pages, skipped_pages


def validate_bx_data(all_rows_by_section: dict):
    """
    BX 部件汇总表字段完整性校验：
    - 数量为空或非数字
    - 物料编码为空
    - 同一工艺段内物料编码重复
    """
    warnings = []
    empty_code_count = 0
    invalid_qty_count = 0
    dup_code_details = []

    for sec_name, sec_data in all_rows_by_section.items():
        seen_codes = set()
        dup_in_sec = set()
        for row in sec_data.get("rows", []):
            code = str(row.get("物料编码", "")).strip()
            qty = row.get("数量", "")
            qty_str = str(qty).strip()

            if not code:
                empty_code_count += 1
            else:
                if code in seen_codes:
                    dup_in_sec.add(code)
                seen_codes.add(code)

            if qty_str == "" or not re.match(r'^-?\d+(\.\d+)?$', qty_str):
                invalid_qty_count += 1

        if dup_in_sec:
            sample = ", ".join(sorted(dup_in_sec)[:3])
            suffix = f" 等{len(dup_in_sec)}项" if len(dup_in_sec) > 3 else ""
            dup_code_details.append(f"[{sec_name}]: {sample}{suffix}")

    if empty_code_count:
        warnings.append(f"物料编码为空 {empty_code_count} 条")
    if invalid_qty_count:
        warnings.append(f"数量为空或非数字 {invalid_qty_count} 条")
    if dup_code_details:
        warnings.append(f"同段物料编码重复 ({'; '.join(dup_code_details)})")
    return warnings


def validate_io_data(all_rows: list):
    """
    IO 输入输出表字段完整性校验：
    - 有描述但缺少对应地址
    - 非空地址重复
    - 其他列中有未识别的地址
    """
    warnings = []
    desc_without_addr = 0
    addr_counts = {}
    other_addresses = []

    for row in all_rows:
        for prefix in ("DI", "DQ", "AI", "AQ", "其他"):
            addr = str(row.get(f"{prefix}地址", "")).strip()
            desc = str(row.get(f"{prefix}描述", "")).strip()
            if desc and not addr:
                desc_without_addr += 1
            if addr:
                addr_counts[addr] = addr_counts.get(addr, 0) + 1
                if prefix == "其他":
                    other_addresses.append(addr)

    dup_addrs = [a for a, c in addr_counts.items() if c > 1]
    if desc_without_addr:
        warnings.append(f"有描述缺地址 {desc_without_addr} 处")
    if dup_addrs:
        sample = ", ".join(dup_addrs[:4])
        suffix = f" 等{len(dup_addrs)}个" if len(dup_addrs) > 4 else ""
        warnings.append(f"重复IO地址: {sample}{suffix}")
    if other_addresses:
        sample = ", ".join(other_addresses[:4])
        warnings.append(f"未识别IO地址 {len(other_addresses)} 处（已归入其他列）: {sample}")
    return warnings


def validate_mx_data(all_rows: list):
    """
    MX 电气目录字段完整性校验：
    - 缺图号或页描述
    - 缺高层代号
    """
    warnings = []
    missing_drawing = 0
    missing_desc = 0
    missing_high = 0

    for row in all_rows:
        if not str(row.get("图号", "")).strip():
            missing_drawing += 1
        if not str(row.get("页描述", "")).strip():
            missing_desc += 1
        if not str(row.get("高层代号", "")).strip():
            missing_high += 1

    if missing_drawing:
        warnings.append(f"缺图号 {missing_drawing} 条")
    if missing_desc:
        warnings.append(f"缺页描述 {missing_desc} 条")
    if missing_high:
        warnings.append(f"缺高层代号 {missing_high} 条")
    return warnings


def resolve_output_path(pdf_path: str, doc_type: str, custom_dir: str, avoid_overwrite: bool) -> str:
    """计算输出 Excel 路径，支持自定义目录与防覆盖自动追加序号"""
    base_name = os.path.splitext(os.path.basename(pdf_path))[0]
    if doc_type == "PLM":
        base_name = base_name.removesuffix("_部件汇总表") or base_name
    suffix = TYPE_SUFFIX.get(doc_type, "_转换结果.xlsx")
    target_dir = custom_dir if (custom_dir and os.path.isdir(custom_dir)) else os.path.dirname(os.path.abspath(pdf_path))
    out_path = os.path.join(target_dir, base_name + suffix)

    if avoid_overwrite and os.path.exists(out_path):
        stem, ext = os.path.splitext(out_path)
        idx = 1
        while os.path.exists(f"{stem}_({idx}){ext}"):
            idx += 1
        out_path = f"{stem}_({idx}){ext}"
    if doc_type == "PLM" and os.path.normcase(os.path.realpath(out_path)) == os.path.normcase(os.path.realpath(pdf_path)):
        raise ValueError("PLM BOM 输出路径不能与源文件相同")
    return out_path


class QueueStdoutRedirector:
    """将原解析脚本中的 print 标准输出捕获并转发至 GUI 消息队列"""
    def __init__(self, msg_queue: queue.Queue):
        self.msg_queue = msg_queue
        self._buf = ""

    def write(self, text: str):
        if not text:
            return
        self._buf += text
        while "\n" in self._buf:
            line, self._buf = self._buf.split("\n", 1)
            line_stripped = line.rstrip("\r")
            if line_stripped.strip():
                self.msg_queue.put(("log", "INFO", f"    {line_stripped}"))

    def flush(self):
        if self._buf.strip():
            self.msg_queue.put(("log", "INFO", f"    {self._buf.strip()}"))
        self._buf = ""


# ==============================================================================
# 3. 统一桌面 GUI 主程序 (现代桌面生产力风格)
# ==============================================================================

class EplanConverterApp:
    COLOR_HEADER_BG = "#0F172A"
    COLOR_HEADER_FG = "#F8FAFC"
    COLOR_PRIMARY = "#2563EB"
    COLOR_PRIMARY_HOVER = "#1D4ED8"
    COLOR_EXEC = "#10B981"
    COLOR_EXEC_HOVER = "#059669"
    COLOR_DANGER = "#EF4444"
    COLOR_DANGER_HOVER = "#DC2626"
    COLOR_CANVAS = "#F1F5F9"
    COLOR_CARD = "#FFFFFF"
    COLOR_BORDER = "#E2E8F0"
    COLOR_TEXT = "#0F172A"
    COLOR_MUTED = "#64748B"

    MODE_ITEMS = [
        ("AUTO", "自动识别"),
        ("BX", "BX 部件表"),
        ("IO", "IO 表"),
        ("MX", "MX 目录"),
        ("PLM", "PLM BOM"),
    ]

    def __init__(self, root: tk.Tk, initial_paths=None):
        self.root = root
        self.root.title("EPLAN PDF 转 Excel 转换工具")
        self.root.geometry("1120x780")
        self.root.minsize(960, 660)
        self.root.configure(bg=self.COLOR_CANVAS)

        # 任务数据结构: item_id -> dict(path, name, detected_type, override_type, pages, status, summary, elapsed, output_path, reason)
        self.tasks = {}
        self.task_order = []
        self._task_seq = 0

        # 异步转换控制
        self.msg_queue = queue.Queue()
        self.worker_thread = None
        self.stop_event = threading.Event()
        self.is_running = False

        # 状态变量
        self.var_global_mode = tk.StringVar(value="AUTO")
        self.var_out_mode = tk.StringVar(value="same")  # "same" | "custom"
        self.var_custom_dir = tk.StringVar(value="")
        self.var_avoid_overwrite = tk.BooleanVar(value=False)
        self.var_open_dir_after = tk.BooleanVar(value=False)
        self.var_also_plm_bom = tk.BooleanVar(value=True)
        self.var_plm_include_mfr = tk.BooleanVar(value=False)
        self.var_plm_root_code = tk.StringVar(value="")
        self.var_status_text = tk.StringVar(value="就绪 · 可拖入 EPLAN PDF、BX Excel 或文件夹")
        self.var_stats_text = tk.StringVar(value="队列 0  |  成功 0  |  提示 0  |  失败 0  |  耗时 0.00s")

        self._mode_pill_btns = {}
        self._drop_hover = False
        self._log_collapsed = False
        self._warn_err_count = 0

        self._init_styles()
        self._build_ui()

        # 安装 Windows 原生拖放
        self.drop_target = Win32DropTarget(self.root, self.msg_queue)
        self.root.after(120, self.drop_target.install)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        # 启动队列轮询
        self.root.after(80, self._poll_queue)

        # 处理命令行/图标拖放传入的初始路径
        if initial_paths:
            self.root.after(200, lambda: self.add_paths(initial_paths))

    def _init_styles(self):
        style = ttk.Style(self.root)
        try:
            if "clam" in style.theme_names():
                style.theme_use("clam")
            elif "vista" in style.theme_names():
                style.theme_use("vista")
        except Exception:
            pass

        default_font = ("微软雅黑", 9)
        bold_font = ("微软雅黑", 9, "bold")

        style.configure(".", font=default_font)
        style.configure("Card.TFrame", background=self.COLOR_CARD)
        style.configure("Canvas.TFrame", background=self.COLOR_CANVAS)
        style.configure("Card.TLabel", background=self.COLOR_CARD, foreground=self.COLOR_TEXT)
        style.configure("Muted.TLabel", background=self.COLOR_CARD, foreground=self.COLOR_MUTED)
        style.configure(
            "Card.TRadiobutton",
            background=self.COLOR_CARD,
            foreground=self.COLOR_TEXT,
            focuscolor=self.COLOR_CARD,
        )
        style.map("Card.TRadiobutton", background=[("active", self.COLOR_CARD)])
        style.configure(
            "Card.TCheckbutton",
            background=self.COLOR_CARD,
            foreground=self.COLOR_TEXT,
            focuscolor=self.COLOR_CARD,
        )
        style.map("Card.TCheckbutton", background=[("active", self.COLOR_CARD)])

        style.configure(
            "Treeview",
            font=("微软雅黑", 9),
            rowheight=32,
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            foreground=self.COLOR_TEXT,
            borderwidth=0,
            relief="flat",
        )
        style.map(
            "Treeview",
            background=[("selected", "#DBEAFE")],
            foreground=[("selected", "#1E3A8A")],
        )
        style.configure(
            "Treeview.Heading",
            font=bold_font,
            background="#F8FAFC",
            foreground="#334155",
            borderwidth=0,
            relief="flat",
            padding=(6, 7),
        )
        style.map(
            "Treeview.Heading",
            background=[("active", "#E2E8F0")],
        )
        style.configure(
            "Modern.Horizontal.TProgressbar",
            troughcolor="#E2E8F0",
            background=self.COLOR_PRIMARY,
            bordercolor="#E2E8F0",
            lightcolor=self.COLOR_PRIMARY,
            darkcolor=self.COLOR_PRIMARY,
            thickness=6,
        )

    def _make_btn(
        self,
        parent,
        text,
        command,
        bg="#F8FAFC",
        fg="#0F172A",
        hover_bg="#E2E8F0",
        hover_fg=None,
        font=("微软雅黑", 9),
        padx=12,
        pady=5,
        border_color=None,
    ):
        btn = tk.Button(
            parent,
            text=text,
            font=font,
            bg=bg,
            fg=fg,
            activebackground=hover_bg,
            activeforeground=hover_fg or fg,
            disabledforeground="#94A3B8",
            relief=tk.FLAT,
            bd=0,
            highlightthickness=1 if border_color else 0,
            highlightbackground=border_color or bg,
            highlightcolor=border_color or bg,
            padx=padx,
            pady=pady,
            cursor="hand2",
            command=command,
        )
        btn._normal_bg = bg
        btn._normal_fg = fg
        btn._hover_bg = hover_bg
        btn._hover_fg = hover_fg or fg

        def _on_enter(_e):
            if str(btn.cget("state")) != str(tk.DISABLED):
                btn.configure(bg=btn._hover_bg, fg=btn._hover_fg)

        def _on_leave(_e):
            if str(btn.cget("state")) != str(tk.DISABLED):
                btn.configure(bg=btn._normal_bg, fg=btn._normal_fg)

        btn.bind("<Enter>", _on_enter)
        btn.bind("<Leave>", _on_leave)
        return btn

    def _build_ui(self):
        # 1. 顶部深邃石板蓝顶栏（高度 56px + 底部 2px 品牌蓝细线）
        header_wrap = tk.Frame(self.root, bg=self.COLOR_HEADER_BG)
        header_wrap.pack(side=tk.TOP, fill=tk.X)

        header = tk.Frame(header_wrap, bg=self.COLOR_HEADER_BG, height=54)
        header.pack(side=tk.TOP, fill=tk.X)
        header.pack_propagate(False)

        tk.Frame(header_wrap, bg=self.COLOR_PRIMARY, height=2).pack(side=tk.TOP, fill=tk.X)

        brand_box = tk.Frame(header, bg=self.COLOR_HEADER_BG)
        brand_box.pack(side=tk.LEFT, padx=16, pady=10)

        logo_cv = tk.Canvas(
            brand_box,
            width=34,
            height=34,
            bg=self.COLOR_HEADER_BG,
            highlightthickness=0,
        )
        logo_cv.pack(side=tk.LEFT, padx=(0, 10))
        logo_cv.create_rectangle(1, 1, 33, 33, fill=self.COLOR_PRIMARY, outline="#3B82F6", width=1)
        logo_cv.create_text(17, 17, text="E→X", fill="#FFFFFF", font=("Consolas", 10, "bold"))

        tk.Label(
            brand_box,
            text="EPLAN PDF 转 Excel",
            font=("微软雅黑", 13, "bold"),
            bg=self.COLOR_HEADER_BG,
            fg=self.COLOR_HEADER_FG,
        ).pack(side=tk.LEFT, padx=(0, 10))

        tk.Label(
            brand_box,
            text="BX · IO · MX · PLM",
            font=("Consolas", 9, "bold"),
            bg="#1E293B",
            fg="#93C5FD",
            padx=8,
            pady=2,
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Label(
            brand_box,
            text="v2.0",
            font=("Consolas", 8),
            bg=self.COLOR_HEADER_BG,
            fg="#64748B",
        ).pack(side=tk.LEFT)

        badge_box = tk.Frame(header, bg=self.COLOR_HEADER_BG)
        badge_box.pack(side=tk.RIGHT, padx=16, pady=12)

        tk.Label(
            badge_box,
            text="本地离线运行",
            font=("微软雅黑", 8),
            bg="#1E293B",
            fg="#94A3B8",
            padx=10,
            pady=4,
        ).pack(anchor="e")

        # 2. 底部状态栏（先于 main_frame pack BOTTOM，防止被中间区域挤出）
        status_wrap = tk.Frame(self.root, bg="#F8FAFC")
        status_wrap.pack(side=tk.BOTTOM, fill=tk.X)
        tk.Frame(status_wrap, bg=self.COLOR_BORDER, height=1).pack(side=tk.TOP, fill=tk.X)

        status_bar = tk.Frame(status_wrap, bg="#F8FAFC", height=26, padx=14)
        status_bar.pack(side=tk.TOP, fill=tk.X)
        status_bar.pack_propagate(False)

        tk.Label(
            status_bar,
            textvariable=self.var_status_text,
            font=("微软雅黑", 8),
            bg="#F8FAFC",
            fg="#334155",
        ).pack(side=tk.LEFT)

        tk.Label(
            status_bar,
            text="支持文件/文件夹拖放 · 双击打开 Excel · 右键更多操作",
            font=("微软雅黑", 8),
            bg="#F8FAFC",
            fg="#64748B",
        ).pack(side=tk.RIGHT)

        # 3. 中间主体容器
        main_frame = tk.Frame(self.root, bg=self.COLOR_CANVAS, padx=14, pady=10)
        main_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        # 3.1 顶部操作与模式工具栏卡片（1px 柔和边框）
        top_card = tk.Frame(
            main_frame,
            bg=self.COLOR_CARD,
            bd=0,
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground=self.COLOR_BORDER,
            padx=14,
            pady=10,
        )
        top_card.pack(side=tk.TOP, fill=tk.X, pady=(0, 8))

        # 第一行：先 pack 右侧执行控制，再 pack 左侧队列管理
        btn_bar_row1 = tk.Frame(top_card, bg=self.COLOR_CARD)
        btn_bar_row1.pack(side=tk.TOP, fill=tk.X)

        self.btn_stop = self._make_btn(
            btn_bar_row1,
            text="⏹ 停止",
            command=self.on_stop_conversion,
            bg="#E2E8F0",
            fg="#64748B",
            hover_bg=self.COLOR_DANGER_HOVER,
            hover_fg="#FFFFFF",
            font=("微软雅黑", 9, "bold"),
            padx=12,
            pady=5,
        )
        self.btn_stop.configure(state=tk.DISABLED)
        self.btn_stop.pack(side=tk.RIGHT, padx=(8, 0))

        self.btn_start = self._make_btn(
            btn_bar_row1,
            text="▶ 开始转换",
            command=self.on_start_conversion,
            bg=self.COLOR_EXEC,
            fg="#FFFFFF",
            hover_bg=self.COLOR_EXEC_HOVER,
            hover_fg="#FFFFFF",
            font=("微软雅黑", 10, "bold"),
            padx=18,
            pady=5,
        )
        self.btn_start.pack(side=tk.RIGHT)

        self.btn_add_files = self._make_btn(
            btn_bar_row1,
            text="＋ 添加文件",
            command=self.on_add_files,
            bg=self.COLOR_PRIMARY,
            fg="#FFFFFF",
            hover_bg=self.COLOR_PRIMARY_HOVER,
            hover_fg="#FFFFFF",
            font=("微软雅黑", 9, "bold"),
            padx=14,
            pady=5,
        )
        self.btn_add_files.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_add_dir = self._make_btn(
            btn_bar_row1,
            text="添加文件夹",
            command=self.on_add_folder,
            bg="#F8FAFC",
            fg=self.COLOR_TEXT,
            hover_bg="#E2E8F0",
            font=("微软雅黑", 9),
            padx=12,
            pady=5,
            border_color="#CBD5E1",
        )
        self.btn_add_dir.pack(side=tk.LEFT, padx=(0, 10))

        tk.Frame(btn_bar_row1, bg=self.COLOR_BORDER, width=1, height=22).pack(side=tk.LEFT, padx=(0, 10))

        self.btn_remove = self._make_btn(
            btn_bar_row1,
            text="移除选中",
            command=self.on_remove_selected,
            bg="#FFFFFF",
            fg="#475569",
            hover_bg="#F1F5F9",
            font=("微软雅黑", 9),
            padx=10,
            pady=5,
            border_color=self.COLOR_BORDER,
        )
        self.btn_remove.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_clear = self._make_btn(
            btn_bar_row1,
            text="清空列表",
            command=self.on_clear_tasks,
            bg="#FFFFFF",
            fg="#475569",
            hover_bg="#FEE2E2",
            hover_fg="#B91C1C",
            font=("微软雅黑", 9),
            padx=10,
            pady=5,
            border_color=self.COLOR_BORDER,
        )
        self.btn_clear.pack(side=tk.LEFT)

        tk.Frame(top_card, bg="#F1F5F9", height=1).pack(side=tk.TOP, fill=tk.X, pady=8)

        # 第二行：左侧分段胶囊模式选择器 + 右侧选中项快捷类型覆盖
        btn_bar_row2 = tk.Frame(top_card, bg=self.COLOR_CARD)
        btn_bar_row2.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(btn_bar_row2, text="识别模式", style="Muted.TLabel", font=("微软雅黑", 9)).pack(side=tk.LEFT, padx=(0, 8))

        seg_box = tk.Frame(
            btn_bar_row2,
            bg="#F1F5F9",
            bd=0,
            highlightthickness=1,
            highlightbackground=self.COLOR_BORDER,
            padx=2,
            pady=2,
        )
        seg_box.pack(side=tk.LEFT)

        for m_code, m_label in self.MODE_ITEMS:
            p_btn = tk.Button(
                seg_box,
                text=m_label,
                font=("微软雅黑", 8, "bold" if m_code == "AUTO" else "normal"),
                relief=tk.FLAT,
                bd=0,
                padx=11,
                pady=3,
                cursor="hand2",
                command=lambda c=m_code: self._select_global_mode(c),
            )
            p_btn.pack(side=tk.LEFT, padx=1)
            self._mode_pill_btns[m_code] = p_btn

        self._refresh_mode_pills()

        override_box = tk.Frame(btn_bar_row2, bg=self.COLOR_CARD)
        override_box.pack(side=tk.RIGHT)

        ttk.Label(override_box, text="选中项改为:", style="Muted.TLabel").pack(side=tk.LEFT, padx=(0, 6))
        for t_code, t_short in [("BX", "BX"), ("IO", "IO"), ("MX", "MX"), ("PLM", "PLM"), ("AUTO", "重检")]:
            is_auto = t_code == "AUTO"
            b = self._make_btn(
                override_box,
                text=t_short,
                command=lambda c=t_code: self.set_selected_type(c),
                bg="#F8FAFC" if is_auto else "#EFF6FF",
                fg="#475569" if is_auto else "#1D4ED8",
                hover_bg="#E2E8F0" if is_auto else "#DBEAFE",
                font=("微软雅黑", 8, "bold" if not is_auto else "normal"),
                padx=9,
                pady=2,
                border_color="#CBD5E1" if is_auto else "#BFDBFE",
            )
            b.pack(side=tk.LEFT, padx=2)

        # 3.2 交互式虚线拖放引导条
        self.drop_banner = tk.Canvas(
            main_frame,
            height=40,
            bg="#F8FAFC",
            highlightthickness=0,
            cursor="hand2",
        )
        self.drop_banner.pack(side=tk.TOP, fill=tk.X, pady=(0, 8))

        def _draw_drop_banner(event=None):
            self.drop_banner.delete("all")
            w = event.width if (event and getattr(event, "width", 0) > 10) else self.drop_banner.winfo_width()
            h = 40
            if w < 10:
                w = 1040
            bg_col = "#EFF6FF" if self._drop_hover else "#F8FAFC"
            border_col = self.COLOR_PRIMARY if self._drop_hover else "#94A3B8"
            text_col = "#1D4ED8" if self._drop_hover else "#475569"
            self.drop_banner.configure(bg=bg_col)
            self.drop_banner.create_rectangle(
                2, 2, w - 2, h - 2,
                outline=border_col,
                width=1,
                dash=(6, 4),
            )
            self.drop_banner.create_text(
                w // 2,
                h // 2,
                text="＋ 拖入 EPLAN PDF、BX Excel 或文件夹，也可点击此处选择文件",
                fill=text_col,
                font=("微软雅黑", 9, "bold" if self._drop_hover else "normal"),
            )

        def _on_banner_enter(_e):
            self._drop_hover = True
            _draw_drop_banner()

        def _on_banner_leave(_e):
            self._drop_hover = False
            _draw_drop_banner()

        self.drop_banner.bind("<Configure>", _draw_drop_banner)
        self.drop_banner.bind("<Enter>", _on_banner_enter)
        self.drop_banner.bind("<Leave>", _on_banner_leave)
        self.drop_banner.bind("<Button-1>", lambda _e: self.on_add_files())

        # 3.3 底部输出设置与进度条卡片（在 paned 之前 pack BOTTOM，确保永远不会被垂直裁剪）
        setting_card = tk.Frame(
            main_frame, bg=self.COLOR_CARD, bd=0, relief=tk.FLAT,
            highlightthickness=1, highlightbackground=self.COLOR_BORDER, padx=12, pady=8,
        )
        setting_card.pack(side=tk.BOTTOM, fill=tk.X, pady=(8, 0))

        out_row1 = tk.Frame(setting_card, bg=self.COLOR_CARD)
        out_row1.pack(side=tk.TOP, fill=tk.X, pady=(0, 4))

        ttk.Label(out_row1, text="输出位置:", style="Card.TLabel", font=("微软雅黑", 9, "bold")).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Radiobutton(
            out_row1,
            text="输出到源文件同目录 (默认)",
            variable=self.var_out_mode,
            value="same",
            style="Card.TRadiobutton",
            command=self._update_out_dir_state,
        ).pack(side=tk.LEFT, padx=(0, 14))

        ttk.Radiobutton(
            out_row1,
            text="输出到指定目录:",
            variable=self.var_out_mode,
            value="custom",
            style="Card.TRadiobutton",
            command=self._update_out_dir_state,
        ).pack(side=tk.LEFT, padx=(0, 6))

        self.ent_custom_dir = ttk.Entry(out_row1, textvariable=self.var_custom_dir, width=32, state="disabled")
        self.ent_custom_dir.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))

        self.btn_browse_dir = self._make_btn(
            out_row1,
            "浏览...",
            self.on_browse_output_dir,
            font=("微软雅黑", 8),
            padx=8,
            pady=2,
            border_color=self.COLOR_BORDER,
        )
        self.btn_browse_dir.pack(side=tk.LEFT, padx=(0, 4))

        self.btn_open_out_dir = self._make_btn(
            out_row1,
            "打开目录",
            self.on_open_output_dir,
            font=("微软雅黑", 8),
            padx=8,
            pady=2,
            border_color=self.COLOR_BORDER,
        )
        self.btn_open_out_dir.pack(side=tk.LEFT)

        out_row2 = tk.Frame(setting_card, bg=self.COLOR_CARD)
        out_row2.pack(side=tk.TOP, fill=tk.X, pady=(2, 4))

        ttk.Checkbutton(
            out_row2,
            text="避免覆盖同名文件 (自动追加序号)",
            variable=self.var_avoid_overwrite,
            style="Card.TCheckbutton",
        ).pack(side=tk.LEFT, padx=(0, 16))

        ttk.Checkbutton(
            out_row2,
            text="转换完成后打开输出目录",
            variable=self.var_open_dir_after,
            style="Card.TCheckbutton",
        ).pack(side=tk.LEFT)

        ttk.Label(
            out_row2,
            textvariable=self.var_stats_text,
            style="Card.TLabel",
            font=("微软雅黑", 9, "bold"),
        ).pack(side=tk.RIGHT)

        plm_row = tk.Frame(setting_card, bg=self.COLOR_CARD)
        plm_row.pack(side=tk.TOP, fill=tk.X, pady=(2, 4))
        ttk.Checkbutton(
            plm_row, text="BX 转换同步生成 PLM BOM", variable=self.var_also_plm_bom,
            style="Card.TCheckbutton",
        ).pack(side=tk.LEFT, padx=(0, 16))
        ttk.Checkbutton(
            plm_row, text="PLM 备注填制造商", variable=self.var_plm_include_mfr,
            style="Card.TCheckbutton",
        ).pack(side=tk.LEFT, padx=(0, 16))
        ttk.Label(plm_row, text="顶层代号(可选):", style="Card.TLabel").pack(side=tk.LEFT, padx=(0, 6))
        ttk.Entry(plm_row, textvariable=self.var_plm_root_code, width=18).pack(side=tk.LEFT)

        prog_row = tk.Frame(setting_card, bg=self.COLOR_CARD)
        prog_row.pack(side=tk.TOP, fill=tk.X, pady=(2, 0))

        self.progress = ttk.Progressbar(prog_row, orient="horizontal", mode="determinate", maximum=100, style="Modern.Horizontal.TProgressbar")
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # 3.4 中部可调节 PanedWindow（最后 pack，自适应填充中间剩余高度）
        paned = ttk.PanedWindow(main_frame, orient=tk.VERTICAL)
        paned.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        # 任务列表卡片
        queue_card = tk.Frame(
            paned, bg=self.COLOR_CARD, bd=0, relief=tk.FLAT,
            highlightthickness=1, highlightbackground=self.COLOR_BORDER, padx=10, pady=8,
        )
        paned.add(queue_card, weight=3)

        queue_header = tk.Frame(queue_card, bg=self.COLOR_CARD)
        queue_header.pack(fill=tk.X, pady=(0, 6))

        tk.Label(
            queue_header,
            text="任务队列",
            font=("微软雅黑", 9, "bold"),
            bg=self.COLOR_CARD,
            fg=self.COLOR_HEADER_BG,
        ).pack(side=tk.LEFT)

        tk.Label(
            queue_header,
            text="双击已完成行打开 Excel · 右键更多操作",
            font=("微软雅黑", 8),
            bg=self.COLOR_CARD,
            fg="#64748B",
        ).pack(side=tk.LEFT, padx=(10, 0))

        tree_container = tk.Frame(queue_card, bg=self.COLOR_CARD)
        tree_container.pack(fill=tk.BOTH, expand=True)

        columns = ("name", "type", "pages", "status", "summary", "elapsed")
        self.tree = ttk.Treeview(tree_container, columns=columns, show="headings", selectmode="extended", height=8)
        self.tree.heading("name", text="文件名")
        self.tree.heading("type", text="转换类型")
        self.tree.heading("pages", text="页数")
        self.tree.heading("status", text="状态")
        self.tree.heading("summary", text="解析统计与校验提示")
        self.tree.heading("elapsed", text="耗时")

        self.tree.column("name", width=230, anchor="w")
        self.tree.column("type", width=135, anchor="center")
        self.tree.column("pages", width=60, anchor="center")
        self.tree.column("status", width=105, anchor="center")
        self.tree.column("summary", width=410, anchor="w")
        self.tree.column("elapsed", width=75, anchor="center")

        # 状态行颜色标签
        self.tree.tag_configure("pending", foreground="#334155")
        self.tree.tag_configure("running", foreground="#1D4ED8", background="#EFF6FF")
        self.tree.tag_configure("success", foreground="#15803D")
        self.tree.tag_configure("warn", foreground="#B45309", background="#FFFBEB")
        self.tree.tag_configure("error", foreground="#B91C1C", background="#FEF2F2")

        vsb = ttk.Scrollbar(tree_container, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tree_container.grid_rowconfigure(0, weight=1)
        tree_container.grid_columnconfigure(0, weight=1)

        self.tree.bind("<Double-1>", self._on_tree_double_click)
        self.tree.bind("<Button-3>", self._on_tree_right_click)

        # 右键菜单
        self.ctx_menu = tk.Menu(self.root, tearoff=0, font=("微软雅黑", 9))
        self.ctx_menu.add_command(label="📊 打开生成的 Excel 文件", command=self.open_selected_excel)
        self.ctx_menu.add_command(label="📂 打开所在文件夹", command=self.open_selected_folder)
        self.ctx_menu.add_separator()
        self.ctx_menu.add_command(label="设为 BX 部件汇总表", command=lambda: self.set_selected_type("BX"))
        self.ctx_menu.add_command(label="设为 IO 输入输出表", command=lambda: self.set_selected_type("IO"))
        self.ctx_menu.add_command(label="设为 MX 电气目录", command=lambda: self.set_selected_type("MX"))
        self.ctx_menu.add_command(label="设为 PLM BOM (BX转换)", command=lambda: self.set_selected_type("PLM"))
        self.ctx_menu.add_command(label="🔄 重新自动识别类型", command=lambda: self.set_selected_type("AUTO"))
        self.ctx_menu.add_separator()
        self.ctx_menu.add_command(label="❌ 移除选中任务", command=self.on_remove_selected)
        self.ctx_menu.add_command(label="🗑 清空全部列表", command=self.on_clear_tasks)

        # 日志与校验详情卡片
        log_card = tk.Frame(
            paned, bg=self.COLOR_CARD, bd=0, relief=tk.FLAT,
            highlightthickness=1, highlightbackground=self.COLOR_BORDER, padx=10, pady=8,
        )
        paned.add(log_card, weight=2)

        log_header = tk.Frame(log_card, bg=self.COLOR_CARD)
        log_header.pack(fill=tk.X, pady=(0, 4))

        tk.Label(
            log_header,
            text="转换日志",
            font=("微软雅黑", 9, "bold"),
            bg=self.COLOR_CARD,
            fg=self.COLOR_HEADER_BG,
        ).pack(side=tk.LEFT)

        self._make_btn(
            log_header,
            "清空日志",
            self.on_clear_log,
            font=("微软雅黑", 8),
            padx=8,
            pady=2,
            border_color=self.COLOR_BORDER,
        ).pack(side=tk.RIGHT)

        self._make_btn(
            log_header,
            "导出日志...",
            self.on_export_log,
            font=("微软雅黑", 8),
            padx=8,
            pady=2,
            border_color=self.COLOR_BORDER,
        ).pack(side=tk.RIGHT, padx=(0, 6))

        log_box = tk.Frame(log_card, bg=self.COLOR_CARD)
        log_box.pack(fill=tk.BOTH, expand=True)

        self.txt_log = tk.Text(
            log_box,
            height=6,
            font=("Consolas", 9),
            bg="#0F172A",
            fg="#E2E8F0",
            insertbackground="#FFFFFF",
            relief=tk.FLAT,
            padx=8,
            pady=6,
            state=tk.DISABLED,
            wrap=tk.WORD,
        )
        log_scroll = ttk.Scrollbar(log_box, orient="vertical", command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=log_scroll.set)

        self.txt_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        log_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        # 彩色日志 Tag
        self.txt_log.tag_configure("INFO", foreground="#E2E8F0")
        self.txt_log.tag_configure("SUCCESS", foreground="#4ADE80")
        self.txt_log.tag_configure("WARN", foreground="#FBBF24")
        self.txt_log.tag_configure("ERROR", foreground="#F87171")
        self.txt_log.tag_configure("HEADER", foreground="#60A5FA", font=("微软雅黑", 9, "bold"))

        self.append_log("HEADER", "系统就绪 · 支持 EPLAN 的 BX、IO、MX PDF 转换，以及 BX PDF、BX Excel 生成 PLM BOM。")

    # ==========================================================================
    # 文件添加、拖放与类型识别管理
    # ==========================================================================

    def _on_files_dropped(self, paths):
        if self.is_running:
            messagebox.showwarning("正在转换", "当前正在执行批量转换，请等待完成或停止后再添加文件。")
            return
        self.add_paths(paths)

    def on_add_files(self):
        if self.is_running:
            return
        files = filedialog.askopenfilenames(
            title="选择 EPLAN PDF 或 BX Excel",
            filetypes=[("支持的文件", ("*.pdf", "*.xlsx")), ("PDF 文件", "*.pdf"),
                       ("Excel 文件", "*.xlsx"), ("所有文件", "*.*")],
        )
        if files:
            self.add_paths(list(files))

    def on_add_folder(self):
        if self.is_running:
            return
        folder = filedialog.askdirectory(title="选择包含 EPLAN PDF 或 BX Excel 的文件夹")
        if folder:
            self.add_paths([folder])

    def add_paths(self, paths):
        """解析传入的文件或文件夹路径列表，去重加入任务队列并自动识别类型"""
        supported_extensions = (".pdf", ".xlsx")
        source_files = []
        for p in paths:
            if not p:
                continue
            p_abs = os.path.abspath(p)
            if os.path.isfile(p_abs) and p_abs.lower().endswith(supported_extensions):
                source_files.append(p_abs)
            elif os.path.isdir(p_abs):
                for root_dir, _, files in os.walk(p_abs):
                    for fn in sorted(files):
                        if fn.lower().endswith(supported_extensions):
                            source_files.append(os.path.join(root_dir, fn))

        if not source_files:
            self.append_log("WARN", "未在所选路径中找到 .pdf 或 .xlsx 文件。")
            return

        existing_paths = {os.path.normcase(t["path"]) for t in self.tasks.values()}
        added_count = 0

        for source_path in source_files:
            norm_p = os.path.normcase(source_path)
            if norm_p in existing_paths:
                continue
            existing_paths.add(norm_p)

            self._task_seq += 1
            item_id = f"task_{self._task_seq}"
            detected_type, page_count, reason = detect_source_type(source_path)

            task = {
                "id": item_id,
                "path": source_path,
                "name": os.path.basename(source_path),
                "detected_type": detected_type,
                "override_type": None,
                "pages": page_count,
                "status": "待转换",
                "summary": f"自动识别: {TYPE_LABELS.get(detected_type, detected_type)} ({reason})",
                "elapsed": "-",
                "output_path": "",
                "reason": reason,
                "project_name": "",
                "designer": "",
                "version": "",
                "section_count": 0,
                "record_count": 0,
                "doc_type": detected_type,
                "total_pages": page_count,
                "valid_pages": 0,
                "skipped_pages": [],
                "warnings": [],
            }
            self.tasks[item_id] = task
            self.task_order.append(item_id)

            eff_type = self._get_effective_type(task)
            tag = "warn" if eff_type == "UNKNOWN" else "pending"
            self.tree.insert(
                "",
                tk.END,
                iid=item_id,
                values=(
                    task["name"],
                    self._format_type_display(task),
                    task["pages"],
                    task["status"],
                    task["summary"],
                    task["elapsed"],
                ),
                tags=(tag,),
            )
            added_count += 1

        self._update_stats_bar()
        self.var_status_text.set(f"已添加 {added_count} 个文件，共 {len(self.task_order)} 个任务待处理")
        self.append_log("INFO", f"已导入 {added_count} 个文件到队列。")

    def _get_effective_type(self, task: dict) -> str:
        """获取任务当前生效的转换类型（单文件手动指定 > 全局模式 > 自动识别）"""
        if is_excel_source(task["path"]):
            return task.get("detected_type", "UNKNOWN")
        if task.get("override_type"):
            return task["override_type"]
        g_mode = self.var_global_mode.get()
        if g_mode.startswith("BX"):
            return "BX"
        if g_mode.startswith("IO"):
            return "IO"
        if g_mode.startswith("MX"):
            return "MX"
        if g_mode.startswith("PLM"):
            return "PLM"
        return task.get("detected_type", "UNKNOWN")

    def _format_type_display(self, task: dict) -> str:
        eff = self._get_effective_type(task)
        label = TYPE_LABELS.get(eff, eff)
        if is_excel_source(task["path"]):
            return "未识别 BX Excel" if eff == "UNKNOWN" else label
        if task.get("override_type"):
            return f"{label} [手动]"
        if self.var_global_mode.get() != "AUTO":
            return f"{label} [全局]"
        return label

    def _refresh_tree_item(self, item_id: str, tag: str = None):
        task = self.tasks.get(item_id)
        if not task or not self.tree.exists(item_id):
            return
        if tag is None:
            st = task["status"]
            if st == "转换中...":
                tag = "running"
            elif st == "成功":
                tag = "success"
            elif st in ("完成(有提示)",):
                tag = "warn"
            elif st in ("失败", "已取消"):
                tag = "error"
            else:
                tag = "warn" if self._get_effective_type(task) == "UNKNOWN" else "pending"

        self.tree.item(
            item_id,
            values=(
                task["name"],
                self._format_type_display(task),
                task["pages"],
                task["status"],
                task["summary"],
                task["elapsed"],
            ),
            tags=(tag,),
        )

    def _refresh_mode_pills(self):
        mode = self.var_global_mode.get()
        for code, button in self._mode_pill_btns.items():
            selected = code == mode
            fg = "#FFFFFF" if selected else self.COLOR_TEXT
            button.configure(
                bg=self.COLOR_PRIMARY if selected else self.COLOR_CANVAS,
                fg=fg,
                activebackground=self.COLOR_PRIMARY_HOVER if selected else self.COLOR_BORDER,
                activeforeground=fg,
                font=("微软雅黑", 8, "bold" if selected else "normal"),
            )

    def _select_global_mode(self, mode: str):
        if self.is_running or mode not in self._mode_pill_btns:
            return
        self.var_global_mode.set(mode)
        self._refresh_mode_pills()
        self._on_global_mode_changed()

    def _on_global_mode_changed(self, _event=None):
        for item_id in self.task_order:
            self._refresh_tree_item(item_id)

    def set_selected_type(self, type_code: str):
        if self.is_running:
            return
        selected = self.tree.selection()
        if not selected:
            messagebox.showinfo("提示", "请先在列表中选中一个或多个文件。")
            return
        for item_id in selected:
            task = self.tasks.get(item_id)
            if not task:
                continue
            if type_code == "AUTO":
                det_type, pages, reason = detect_source_type(task["path"])
                task["detected_type"] = det_type
                task["pages"] = pages
                task["reason"] = reason
                task["override_type"] = None
                task["summary"] = f"重新识别: {TYPE_LABELS.get(det_type, det_type)} ({reason})"
            elif is_excel_source(task["path"]):
                if task["detected_type"] == "UNKNOWN":
                    task["summary"] = task["reason"]
                else:
                    task["summary"] = "BX Excel 仅通过 PLM BOM 模式转换"
            else:
                task["override_type"] = type_code
                task["summary"] = f"已手动指定为: {TYPE_LABELS.get(type_code, type_code)}"
            if task["status"] != "待转换":
                task["status"] = "待转换"
            self._refresh_tree_item(item_id)
        self._update_stats_bar()

    def on_remove_selected(self):
        if self.is_running:
            return
        selected = self.tree.selection()
        if not selected:
            return
        for item_id in selected:
            if item_id in self.tasks:
                del self.tasks[item_id]
            if item_id in self.task_order:
                self.task_order.remove(item_id)
            if self.tree.exists(item_id):
                self.tree.delete(item_id)
        self._update_stats_bar()

    def on_clear_tasks(self):
        if self.is_running:
            return
        self.tasks.clear()
        self.task_order.clear()
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.progress["value"] = 0
        self._update_stats_bar()
        self.var_status_text.set("队列已清空")

    # ==========================================================================
    # 输出目录与文件打开操作
    # ==========================================================================

    def _update_out_dir_state(self):
        if self.var_out_mode.get() == "custom":
            self.ent_custom_dir.configure(state="normal")
            if not self.var_custom_dir.get():
                self.on_browse_output_dir()
        else:
            self.ent_custom_dir.configure(state="disabled")

    def on_browse_output_dir(self):
        d = filedialog.askdirectory(title="选择 Excel 输出目录")
        if d:
            self.var_custom_dir.set(os.path.abspath(d))
            self.var_out_mode.set("custom")
            self.ent_custom_dir.configure(state="normal")

    def on_open_output_dir(self):
        if self.var_out_mode.get() == "custom" and os.path.isdir(self.var_custom_dir.get()):
            os.startfile(self.var_custom_dir.get())
            return
        selected = self.tree.selection()
        if selected:
            task = self.tasks.get(selected[0])
            if task:
                folder = os.path.dirname(task["output_path"] or task["path"])
                if os.path.isdir(folder):
                    os.startfile(folder)
                    return
        if self.task_order:
            first_task = self.tasks[self.task_order[0]]
            folder = os.path.dirname(first_task["output_path"] or first_task["path"])
            if os.path.isdir(folder):
                os.startfile(folder)
                return
        messagebox.showinfo("提示", "请先添加文件或指定输出目录。")

    def _on_tree_double_click(self, _event=None):
        self.open_selected_excel()

    def _on_tree_right_click(self, event):
        row_id = self.tree.identify_row(event.y)
        if row_id:
            if row_id not in self.tree.selection():
                self.tree.selection_set(row_id)
            self.ctx_menu.tk_popup(event.x_root, event.y_root)

    def open_selected_excel(self):
        selected = self.tree.selection()
        if not selected:
            return
        task = self.tasks.get(selected[0])
        if not task:
            return
        out_path = task.get("output_path")
        if out_path and os.path.isfile(out_path):
            try:
                os.startfile(out_path)
            except Exception as e:
                messagebox.showerror("打开失败", f"无法打开文件:\n{out_path}\n\n原因: {e}")
        else:
            messagebox.showinfo("提示", "该任务尚未生成 Excel 文件，请先执行转换。")

    def open_selected_folder(self):
        selected = self.tree.selection()
        if not selected:
            return
        task = self.tasks.get(selected[0])
        if not task:
            return
        target = task.get("output_path") if (task.get("output_path") and os.path.exists(task.get("output_path"))) else task["path"]
        folder = os.path.dirname(os.path.abspath(target))
        if os.path.isdir(folder):
            os.startfile(folder)

    # ==========================================================================
    # 异步后台转换线程与核心执行逻辑
    # ==========================================================================

    def on_start_conversion(self):
        if self.is_running:
            return
        if not self.task_order:
            messagebox.showinfo("提示", "请先添加或拖入需要转换的 EPLAN PDF 或 BX Excel。")
            return

        if self.var_out_mode.get() == "custom":
            cdir = self.var_custom_dir.get().strip()
            if not cdir or not os.path.isdir(cdir):
                messagebox.showwarning("目录无效", "请选择有效的自定义输出目录，或切换回“输出到源文件同目录”。")
                return

        # 检查是否有未识别类型的任务
        unknown_names = [
            self.tasks[iid]["name"]
            for iid in self.task_order
            if (self._get_effective_type(self.tasks[iid]) == "UNKNOWN"
                and not is_excel_source(self.tasks[iid]["path"]))
        ]
        if unknown_names:
            sample = "\n".join(f"  • {n}" for n in unknown_names[:5])
            messagebox.showwarning(
                "存在未识别类型的文件",
                f"以下文件未能自动识别出 EPLAN 表头类型，请选中后在上方或右键菜单手动指定类型 (BX/IO/MX/PLM)：\n\n{sample}",
            )
            return

        # 启动后台工作线程
        self.is_running = True
        self.stop_event.clear()
        self.btn_start.configure(state=tk.DISABLED, bg="#CBD5E1", fg="#64748B")
        self.btn_stop.configure(state=tk.NORMAL, bg=self.COLOR_DANGER, fg="#FFFFFF")
        self.btn_add_files.configure(state=tk.DISABLED)
        self.btn_add_dir.configure(state=tk.DISABLED)
        self.btn_remove.configure(state=tk.DISABLED)
        self.btn_clear.configure(state=tk.DISABLED)
        self.progress["value"] = 0

        run_config = {
            "custom_dir": self.var_custom_dir.get().strip() if self.var_out_mode.get() == "custom" else "",
            "avoid_overwrite": self.var_avoid_overwrite.get(),
            "open_dir_after": self.var_open_dir_after.get(),
            "also_plm_bom": self.var_also_plm_bom.get(),
            "plm_include_mfr": self.var_plm_include_mfr.get(),
            "plm_root_code": self.var_plm_root_code.get().strip(),
            "items": [(iid, self.tasks[iid]["path"], self._get_effective_type(self.tasks[iid])) for iid in self.task_order],
        }

        self.worker_thread = threading.Thread(target=self._worker_run, args=(run_config,), daemon=True)
        self.worker_thread.start()

    def on_stop_conversion(self):
        if self.is_running:
            self.stop_event.set()
            self.var_status_text.set("正在请求停止转换，请稍候...")
            self.append_log("WARN", "用户请求停止批量转换，将在当前文件处理完毕后中止。")

    def _worker_run(self, config: dict):
        items = config["items"]
        total = len(items)
        custom_dir = config["custom_dir"]
        avoid_overwrite = config["avoid_overwrite"]
        batch_t0 = time.perf_counter()

        self.msg_queue.put(("log", "HEADER", f"========== 开始批量转换 (共 {total} 个文件) =========="))

        redirector = QueueStdoutRedirector(self.msg_queue)
        last_out_dir = ""

        for idx, (item_id, source_path, doc_type) in enumerate(items, start=1):
            if self.stop_event.is_set():
                self.msg_queue.put(("task_update", item_id, "已取消", "用户中止转换", "-", "", None))
                continue

            file_t0 = time.perf_counter()
            fname = os.path.basename(source_path)
            self.msg_queue.put(("task_update", item_id, "转换中...", f"正在解析 ({idx}/{total})...", "...", "", None))
            self.msg_queue.put(("status", f"正在转换 ({idx}/{total}): {fname}"))
            self.msg_queue.put(("log", "INFO", f"[{idx}/{total}] 正在解析: {fname}  (类型: {TYPE_LABELS.get(doc_type, doc_type)})"))

            try:
                excel_source = is_excel_source(source_path)
                if excel_source and doc_type != "PLM":
                    raise ValueError("Excel 输入必须是包含 BX 表头的部件汇总表")
                out_path = resolve_output_path(source_path, doc_type, custom_dir, avoid_overwrite)
                last_out_dir = os.path.dirname(out_path)

                # 1. PDF 版式与非标准页检测
                if excel_source:
                    total_pages, valid_pages, skipped_pages = "-", 0, []
                else:
                    total_pages, valid_pages, skipped_pages = scan_page_layout(source_path)
                layout_warnings = []
                if skipped_pages:
                    page_preview = ", ".join(str(p) for p in skipped_pages[:8])
                    if len(skipped_pages) > 8:
                        page_preview += f" 等共{len(skipped_pages)}页"
                    layout_warnings.append(f"跳过非标准表格页(第 {page_preview} 页)")
                    self.msg_queue.put(
                        ("log", "WARN", f"  [版式提示] 共 {total_pages} 页，有效数据表 {valid_pages} 页，跳过非标准页(tables<3): 第 {page_preview} 页")
                    )

                # 2. 调用原有解析与导出脚本（捕获 print 输出）
                field_warnings = []
                record_count = 0
                section_count = 0
                project_meta = {}

                plm_generated = False
                with contextlib.redirect_stdout(redirector):
                    if doc_type in {"BX", "PLM"}:
                        if excel_source:
                            project_meta, all_rows_by_section = plm_bom_exporter.load_bx_excel(source_path)
                        else:
                            project_meta, all_rows_by_section = bx_to_excel.parse_bx_pdf(source_path)
                        section_count = len(all_rows_by_section)
                        record_count = sum(len(sd.get("rows", [])) for sd in all_rows_by_section.values())
                        field_warnings = validate_bx_data(all_rows_by_section)
                        if doc_type == "BX":
                            bx_to_excel.save_to_excel(project_meta, all_rows_by_section, out_path)

                        sync_plm = doc_type == "BX" and config["also_plm_bom"] and record_count > 0
                        if doc_type == "PLM" or sync_plm:
                            plm_path = out_path
                            try:
                                if sync_plm:
                                    plm_path = resolve_output_path(source_path, "PLM", custom_dir, avoid_overwrite)
                                stats = plm_bom_exporter.save_plm_bom_excel(
                                    project_meta, all_rows_by_section, plm_path,
                                    root_code=config["plm_root_code"],
                                    include_manufacturer=config["plm_include_mfr"],
                                    fallback_name=os.path.splitext(fname)[0],
                                )
                            except Exception as exc:
                                if not sync_plm:
                                    raise
                                field_warnings.append(f"同步生成 PLM BOM 失败：{exc}")
                            else:
                                plm_generated = sync_plm
                                label = "同步生成 PLM BOM" if sync_plm else "PLM BOM"
                                self.msg_queue.put((
                                    "log", "SUCCESS",
                                    f"  [{label}] 顶层代号 {stats['root_code'] or '（空）'}，"
                                    f"标准件 {stats['leaf_count']} 条，待补 D01 编码 {stats['blank_d01_count']} 个 → {plm_path}",
                                ))

                    elif doc_type == "IO":
                        project_meta, all_rows = io_to_excel.parse_io_pdf(source_path)
                        sections = io_to_excel.categorize_rows(all_rows)
                        section_count = len(sections)
                        io_counts = io_to_excel.count_io_points(all_rows)
                        record_count = io_counts["TOTAL"]
                        breakdown = " | ".join(
                            f"{io_type}: {io_counts[io_type]}" for io_type in ("DI", "DQ", "AI", "AQ")
                        )
                        if io_counts["OTHER"]:
                            breakdown += f" | 其他: {io_counts['OTHER']}"
                        self.msg_queue.put((
                            "log", "INFO", f"  [IO点位统计] {breakdown} (合计 {record_count} 点)",
                        ))
                        field_warnings = validate_io_data(all_rows)
                        io_to_excel.save_to_excel(project_meta, sections, out_path)

                    elif doc_type == "MX":
                        project_meta, all_rows = mx_to_excel.parse_mx_pdf(source_path)
                        sections = mx_to_excel.categorize_rows(all_rows)
                        section_count = len(sections)
                        record_count = len(all_rows)
                        field_warnings = validate_mx_data(all_rows)
                        mx_to_excel.save_to_excel(project_meta, sections, out_path)
                    else:
                        raise ValueError(f"不支持的转换类型: {doc_type}")

                redirector.flush()

                elapsed_s = time.perf_counter() - file_t0
                elapsed_str = f"{elapsed_s:.2f}s"

                all_warnings = []
                if record_count == 0:
                    all_warnings.append("未提取到有效数据行(0条)")
                all_warnings.extend(layout_warnings)
                all_warnings.extend(field_warnings)

                base_stat = f"共 {section_count} 个工艺段 / {record_count} 条记录 → {os.path.basename(out_path)}"
                if plm_generated:
                    base_stat += " + PLM BOM"
                if all_warnings:
                    warn_text = "；".join(all_warnings)
                    summary_str = f"{base_stat}  [提示: {warn_text}]"
                    status_str = "完成(有提示)"
                    self.msg_queue.put(("log", "WARN", f"  [校验提示] {fname}: {warn_text}"))
                    self.msg_queue.put(("log", "SUCCESS", f"  [已生成] {out_path} (耗时 {elapsed_str})"))
                else:
                    summary_str = f"{base_stat}  [校验通过]"
                    status_str = "成功"
                    self.msg_queue.put(("log", "SUCCESS", f"  [转换成功] {base_stat} (耗时 {elapsed_str})"))

                meta_info = {
                    "project_name": (project_meta or {}).get("项目名称", ""),
                    "designer": (project_meta or {}).get("设计", ""),
                    "version": (project_meta or {}).get("版本", ""),
                    "section_count": section_count,
                    "record_count": record_count,
                    "doc_type": doc_type,
                    "total_pages": total_pages,
                    "valid_pages": valid_pages,
                    "skipped_pages": skipped_pages,
                    "warnings": all_warnings,
                }
                self.msg_queue.put(("task_update", item_id, status_str, summary_str, elapsed_str, out_path, meta_info))

            except PermissionError:
                redirector.flush()
                elapsed_str = f"{time.perf_counter() - file_t0:.2f}s"
                err_msg = "目标 Excel 文件正被占用，请先关闭已打开的同名 Excel 后重试"
                self.msg_queue.put(("log", "ERROR", f"  [转换失败] {fname}: {err_msg}"))
                self.msg_queue.put(("task_update", item_id, "失败", err_msg, elapsed_str, "", None))
            except Exception as e:
                redirector.flush()
                elapsed_str = f"{time.perf_counter() - file_t0:.2f}s"
                err_msg = f"解析异常: {e}"
                self.msg_queue.put(("log", "ERROR", f"  [转换失败] {fname}: {err_msg}\n{traceback.format_exc()}"))
                self.msg_queue.put(("task_update", item_id, "失败", err_msg, elapsed_str, "", None))

            self.msg_queue.put(("progress", int(idx * 100 / total)))

        total_elapsed = time.perf_counter() - batch_t0
        self.msg_queue.put(("batch_done", total_elapsed, last_out_dir, config["open_dir_after"]))

    def _poll_queue(self):
        try:
            while True:
                msg = self.msg_queue.get_nowait()
                mtype = msg[0]

                if mtype == "log":
                    _, level, text = msg
                    self.append_log(level, text)

                elif mtype == "drop":
                    _, paths = msg
                    self._on_files_dropped(paths)

                elif mtype == "status":
                    _, text = msg
                    self.var_status_text.set(text)

                elif mtype == "progress":
                    _, val = msg
                    self.progress["value"] = val

                elif mtype == "task_update":
                    _, item_id, status, summary, elapsed, out_path, meta_info = msg
                    task = self.tasks.get(item_id)
                    if task:
                        task["status"] = status
                        task["summary"] = summary
                        task["elapsed"] = elapsed
                        if out_path:
                            task["output_path"] = out_path
                        if meta_info:
                            task.update(meta_info)
                        self._refresh_tree_item(item_id)
                        self.tree.see(item_id)
                    self._update_stats_bar()

                elif mtype == "batch_done":
                    _, total_elapsed, last_out_dir, open_after = msg
                    self.is_running = False
                    self.btn_start.configure(state=tk.NORMAL, bg="#16A34A", fg="#FFFFFF")
                    self.btn_stop.configure(state=tk.DISABLED, bg="#CBD5E1", fg="#64748B")
                    self.btn_add_files.configure(state=tk.NORMAL)
                    self.btn_add_dir.configure(state=tk.NORMAL)
                    self.btn_remove.configure(state=tk.NORMAL)
                    self.btn_clear.configure(state=tk.NORMAL)

                    self._update_stats_bar(total_elapsed=total_elapsed)
                    summary_line = f"批量转换结束，总耗时 {total_elapsed:.2f}s  |  双击列表行可直接打开对应 Excel"
                    self.var_status_text.set(summary_line)
                    self.append_log("HEADER", f"========== {summary_line} ==========")

                    if open_after and last_out_dir and os.path.isdir(last_out_dir):
                        try:
                            os.startfile(last_out_dir)
                        except Exception:
                            pass
        except queue.Empty:
            pass
        finally:
            self.root.after(80, self._poll_queue)

    def _update_stats_bar(self, total_elapsed: float = None):
        total = len(self.task_order)
        succ = sum(1 for iid in self.task_order if self.tasks[iid]["status"] == "成功")
        warn = sum(1 for iid in self.task_order if self.tasks[iid]["status"] == "完成(有提示)")
        fail = sum(1 for iid in self.task_order if self.tasks[iid]["status"] == "失败")

        if total_elapsed is None:
            total_elapsed = 0.0
            for iid in self.task_order:
                el = self.tasks[iid].get("elapsed", "")
                if el.endswith("s"):
                    try:
                        total_elapsed += float(el[:-1])
                    except ValueError:
                        pass

        self.var_stats_text.set(
            f"队列: {total} 个文件  |  成功: {succ}  |  提示: {warn}  |  失败: {fail}  |  总耗时: {total_elapsed:.2f}s"
        )

    # ==========================================================================
    # 日志面板管理与窗口销毁清理
    # ==========================================================================

    def append_log(self, level: str, text: str):
        ts = time.strftime("%H:%M:%S")
        self.txt_log.configure(state=tk.NORMAL)
        self.txt_log.insert(tk.END, f"[{ts}] {text}\n", (level,))
        self.txt_log.see(tk.END)
        self.txt_log.configure(state=tk.DISABLED)

    def on_clear_log(self):
        self.txt_log.configure(state=tk.NORMAL)
        self.txt_log.delete("1.0", tk.END)
        self.txt_log.configure(state=tk.DISABLED)

    def on_export_log(self):
        content = self.txt_log.get("1.0", tk.END).strip()
        if not content:
            messagebox.showinfo("提示", "当前没有可导出的日志内容。")
            return
        default_name = f"EPLAN转换日志_{time.strftime('%Y%m%d_%H%M%S')}.txt"
        save_path = filedialog.asksaveasfilename(
            title="导出转换与校验日志",
            initialfile=default_name,
            defaultextension=".txt",
            filetypes=[("文本文件", "*.txt"), ("所有文件", "*.*")],
        )
        if save_path:
            try:
                with open(save_path, "w", encoding="utf-8") as f:
                    f.write(content + "\n")
                messagebox.showinfo("导出成功", f"日志已保存至:\n{save_path}")
            except Exception as e:
                messagebox.showerror("导出失败", f"保存日志失败: {e}")

    def _on_close(self):
        if self.is_running:
            if not messagebox.askyesno("确认退出", "当前正在执行批量转换，确定要中止并退出程序吗？"):
                return
            self.stop_event.set()
        try:
            self.drop_target.uninstall()
        except Exception:
            pass
        self.root.destroy()


def main():
    enable_high_dpi()
    root = tk.Tk()
    initial_paths = [p for p in sys.argv[1:] if p and not p.startswith("-")]
    app = EplanConverterApp(root, initial_paths=initial_paths)
    root.mainloop()


if __name__ == "__main__":
    main()
