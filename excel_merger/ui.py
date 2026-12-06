"""Excel 合并助手 — 桌面界面（tkinter / 标准库，无需任何第三方安装）。"""

from __future__ import annotations

import datetime as dt
import ctypes
import json
import os
import queue
import subprocess
import sys
import threading
import traceback
from dataclasses import replace
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog
from tkinter import font as tkfont
from tkinter import ttk
import tkinter as tk
from typing import Any, Callable

from . import APP_NAME, __version__
from . import engine, payroll
from .offline import enforce_offline, is_offline
from .profile import (
    COLUMN_TYPES,
    TYPE_LABELS,
    ColumnSpec,
    DedupeRule,
    MergeProfile,
    SubtotalRule,
)

def _app_dir() -> Path:
    """源码运行时用项目根目录；打包成 exe 后用 exe 所在目录，配置和输出都跟着走。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


APP_DIR = _app_dir()
TEMPLATE_DIR = APP_DIR / "templates"
OUTPUT_DIR = APP_DIR / "output"

# ------------------------------------------------------------------ 配色

BG = "#F2F4F8"
CARD = "#FFFFFF"
BORDER = "#E3E7EE"
TEXT = "#1F2937"
MUTED = "#4B5563"
PRIMARY = "#2563EB"
PRIMARY_DARK = "#1D4ED8"
PRIMARY_LIGHT = "#DBEAFE"
OK_COLOR = "#059669"
WARN_COLOR = "#B45309"
ERR_COLOR = "#DC2626"

FONT_FAMILY = "Microsoft YaHei UI"
FONT = (FONT_FAMILY, 11)
FONT_SMALL = (FONT_FAMILY, 10)
FONT_BOLD = (FONT_FAMILY, 11, "bold")
FONT_TITLE = (FONT_FAMILY, 16, "bold")
FONT_BTN = (FONT_FAMILY, 11, "bold")

LEVEL_COLORS = {"ok": OK_COLOR, "warn": WARN_COLOR, "error": ERR_COLOR, "info": MUTED}
LEVEL_LABELS = {"ok": "成功", "warn": "提示", "error": "错误", "info": "信息"}

TEMPLATE_INTRO = "先核对从哪张表、哪一行读取，再预览结果。自动识别后通常只需检查列名和类型。"
TEMPLATE_HELP = {
    "模板操作": (
        ("模板名称", "给这组规则起个便于识别的名字，例如「月度工资台账」。文件名里的 {name} 也会使用它。"),
        ("打开 / 保存 / 另存为", "打开已有的 JSON 模板。保存会更新当前模板；另存为会写入新的模板文件。"),
        ("按文件生成", "从已添加的文件识别列名和数据类型。请在弹窗里确认表头行或连续范围，例如 3-6。"),
        ("查找历史模板", "按当前批次的工作表和表头查找保存过的模板。如果有多份匹配，可以选择一份。"),
        ("工资表四年度汇总", "从「选择文件」选表四后，程序使用年度汇总规则，按单位、姓名和年月核对重复。此页的通用参数用于手动模板，表四自动模式按自己的规则运行。"),
    ),
    "读取设置": (
        ("表头行 / 表头行数", "表头是写列名的那几行。若第 3 到第 6 行是表头，表头行填 3，行数填 4。报表大标题和单位行不要计入。"),
        ("工作表", "填源文件底部的页签名，可填多个，用逗号分隔。all 会读取所有符合条件的页签，*月表 可匹配以「月表」结尾的页签。"),
        ("跳过行", "按 Excel 左侧行号填写。例如 7,10 会跳过这两行，其余数据继续读取。留空表示不单独跳行。"),
        ("结束列", "填源表的列名，例如「序号」。遇到这一列为空或不是数字时，会停止读取当前工作表后续行。有中间空行的表可留空。"),
        ("包含隐藏工作表", "勾选后，符合「工作表」条件的隐藏页签也会参与读取。"),
    ),
    "数据清洗": (
        ("去掉首尾空格", "清理文字开头和结尾的空格，文字中间的空格会保留。"),
        ("删除空行", "跳过整行为空或合并后的业务列全为空的行。数字 0 会保留。"),
        ("跨文件去重", "按输出列名填写去重依据，多个列用逗号分隔，例如「工号,年月」。留空时比较整行业务列。重复可出现在同一文件或不同文件。"),
        ("保留第一条 / 保留最后一条", "遇到相同的去重键，按文件列表、工作表及行的读取顺序，保留最早或最后读到的一条。需要保留不同月份时，请把年月也放进去重键。"),
        ("跳过小计行", "检查原表每行前六列的文字。如果以填写的关键词开头，就跳过该行。多个关键词用逗号分隔，例如「合计,小计」。"),
        ("整数列遇到小数时取整", "只对「类型」设为整数的列生效。勾选后例如 3.6 会写为 4，默认保留 3.6 并提示。"),
    ),
    "输出设置": (
        ("文件名 / 变量", "设置导出的 Excel 文件名。例如 {name}_{yyyyMMdd}.xlsx 可以得到「工资台账_20261206.xlsx」。yyyy、MM、dd 是年、月、日，HH、mm、ss 是时、分、秒。"),
        ("工作表名", "导出的 Excel 内部页签名，例如「汇总」。读取设置里的「工作表」控制从源文件读哪个页签。"),
        ("表头底色", "导出表头使用的颜色，例如 #DCE6F1 是浅蓝色。留空时不填充。"),
        ("附加来源列", "文件名和工作表记录每行从哪里读取；路径记录源文件完整位置；合并时间记录程序读入该行的时间。可按需勾选。"),
        ("冻结首行 / 自动筛选 / 自动列宽", "冻结首行让表头在滚动时保持可见；自动筛选给表头加筛选按钮；自动列宽按内容设置列宽。"),
    ),
    "列定义": (
        ("输出列名", "在导出表里看到的列名，可双击修改，例如把「实付」改成「实发工资」。"),
        ("源表列名 / 别名", "程序用这些名称在源表找列。可填「实付;实发额」匹配不同写法，* 是通配符，多层表头用界面显示的完整名称，例如「基本工资 / 岗位工资」。"),
        ("类型", "决定怎样读取这一列。姓名、工号、带前导零的编号用文本，工资金额用数字。还可以选整数、百分比、日期、日期时间或是／否。"),
        ("必需", "点击打勾后，如果某张工作表找不到对应的列，就跳过该表并在日志里提示。"),
        ("↑ / ↓ / 删除列 / 新增列", "选中一行后可以调整导出的列顺序或移除该列。新增列后双击填写列名、别名和类型。"),
    ),
}

ALIAS_HINT = "别名用分号隔开，支持 * 通配"


def human_size(size: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            return f"{size:.0f} {unit}" if unit == "B" else f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} GB"


def shorten(text: str, limit: int = 46) -> str:
    return text if len(text) <= limit else text[: limit - 1] + "…"


# ------------------------------------------------------------------ 拖拽支持


class DropSupport:
    """用 Win32 DragAcceptFiles 实现零依赖的窗口拖放。失败时静默禁用。"""

    WM_DROPFILES = 0x0233
    GWLP_WNDPROC = -4

    def __init__(self, root: tk.Misc, callback: Callable[[list[str]], None]) -> None:
        self.enabled = False
        self._uninstalled = False
        if sys.platform != "win32":
            return
        try:
            import ctypes
            from ctypes import wintypes

            self._ctypes = ctypes
            self._wintypes = wintypes
            self._callback = callback
            self._hwnd = root.winfo_id()

            self._proto = ctypes.WINFUNCTYPE(
                ctypes.c_ssize_t, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
            )

            self._user32 = ctypes.windll.user32
            self._shell32 = ctypes.windll.shell32
            self._user32.CallWindowProcW.argtypes = [
                ctypes.c_void_p, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
            ]
            self._user32.CallWindowProcW.restype = ctypes.c_ssize_t

            if ctypes.sizeof(ctypes.c_void_p) == 8:
                self._set_wndproc = self._user32.SetWindowLongPtrW
                self._get_wndproc = self._user32.GetWindowLongPtrW
            else:
                self._set_wndproc = self._user32.SetWindowLongW
                self._get_wndproc = self._user32.GetWindowLongW
            self._set_wndproc.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
            self._set_wndproc.restype = ctypes.c_void_p
            self._get_wndproc.argtypes = [wintypes.HWND, ctypes.c_int]
            self._get_wndproc.restype = ctypes.c_void_p

            old = self._get_wndproc(wintypes.HWND(self._hwnd), self.GWLP_WNDPROC)
            if not old:
                return
            self._old_proc = ctypes.c_void_p(old)
            self._new_proc = self._proto(self._on_message)
            if not self._set_wndproc(wintypes.HWND(self._hwnd), self.GWLP_WNDPROC, self._new_proc):
                return
            self._shell32.DragAcceptFiles(wintypes.HWND(self._hwnd), True)
            self.enabled = True
        except Exception:
            self.enabled = False

    def uninstall(self) -> None:
        if not self.enabled or self._uninstalled:
            return
        try:
            self._set_wndproc(self._wintypes.HWND(self._hwnd), self.GWLP_WNDPROC, self._old_proc)
        except Exception:
            pass
        self._uninstalled = True
        self.enabled = False

    def _on_message(self, hwnd, msg, wparam, lparam):  # noqa: ANN001
        ctypes = self._ctypes
        if msg == self.WM_DROPFILES:
            try:
                shell32 = self._shell32
                count = shell32.DragQueryFileW(wparam, 0xFFFFFFFF, None, 0)
                paths: list[str] = []
                for index in range(count):
                    length = shell32.DragQueryFileW(wparam, index, None, 0)
                    buffer = ctypes.create_unicode_buffer(length + 1)
                    shell32.DragQueryFileW(wparam, index, buffer, length + 1)
                    paths.append(buffer.value)
                shell32.DragFinish(wparam)
                if paths:
                    self._callback(paths)
            except Exception:
                traceback.print_exc()
            return 0
        return self._user32.CallWindowProcW(self._old_proc, hwnd, msg, wparam, lparam)


# ------------------------------------------------------------------ 单元格编辑


class CellEditor:
    """Treeview 双击就地编辑：文字用 Entry，类型用 Combobox，必需用勾选切换。"""

    def __init__(self, tree: ttk.Treeview, on_commit: Callable[[str, str, str], None],
                 options: dict[str, list[str]] | None = None, skip: set[str] | None = None) -> None:
        self.tree = tree
        self.on_commit = on_commit
        self.options = options or {}
        self.skip = skip or set()
        self._editor: tk.Widget | None = None
        tree.bind("<Double-1>", self._begin)

    def _begin(self, event: tk.Event) -> None:
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        row_id = self.tree.identify_row(event.y)
        column = self.tree.identify_column(event.x)
        if not row_id or not column:
            return
        index = int(column.replace("#", "")) - 1
        columns = self.tree["columns"]
        if index >= len(columns):
            return
        key = str(columns[index])
        if key in self.skip:
            return
        x, y, width, height = self.tree.bbox(row_id, column)
        if not width:
            return
        current = self.tree.set(row_id, key)
        self._destroy()

        if key in self.options:
            editor = ttk.Combobox(self.tree, values=self.options[key], state="readonly")
            editor.set(current)
        else:
            editor = ttk.Entry(self.tree)
            editor.insert(0, current)
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()
        if isinstance(editor, ttk.Entry):
            editor.select_range(0, "end")
        self._editor = editor

        def commit(_event=None):
            value = editor.get().strip()
            self._destroy()
            if value != current:
                self.on_commit(row_id, key, value)

        editor.bind("<Return>", commit)
        editor.bind("<FocusOut>", commit)
        editor.bind("<Escape>", lambda _e: self._destroy())

    def _destroy(self) -> None:
        if self._editor is not None:
            self._editor.destroy()
            self._editor = None


# ------------------------------------------------------------------ 主窗口


def enable_system_dpi_awareness() -> None:
    """让 Windows 按原生像素绘制 Tk 窗口，须在创建窗口之前调用。"""
    if sys.platform == "win32":
        ctypes.windll.user32.SetProcessDPIAware()


class MergeApp(tk.Tk):
    def __init__(self) -> None:
        enable_system_dpi_awareness()
        super().__init__()
        self.title(f"{APP_NAME} v{__version__}")
        scale = float(self.tk.call("tk", "scaling")) / (96 / 72)
        width = min(round(1280 * scale), self.winfo_screenwidth() - 32)
        height = min(round(900 * scale), self.winfo_screenheight() - 100)
        self.geometry(f"{width}x{height}")
        self.minsize(min(round(1060 * scale), width), min(round(720 * scale), height))
        self.configure(bg=BG)
        self._set_window_icon()

        self.files: list[Path] = []
        self.profile: MergeProfile = MergeProfile()
        self.column_specs: list[ColumnSpec] = []
        self.result: engine.MergeResult | None = None
        self.payroll_mode = False
        self.payroll_sheet: str | None = None
        self.preview_rows: list[list[Any]] = []
        self.preview_columns: list[str] = []
        self.source_preview_files: tuple[Path, ...] = ()
        self.source_preview_scope: tuple | None = None
        self.source_preview_override = ""
        self.source_preview_task: tuple | None = None
        self.source_preview_loaded: tuple | None = None

        self.queue: queue.Queue = queue.Queue()
        self.worker: threading.Thread | None = None
        self.cancel_event = threading.Event()
        self.last_output: Path | None = None
        self.settings = self._load_settings()

        self._build_style()
        self._build_ui()
        self._apply_profile(self._initial_profile())
        self.template_path = None
        last_template = self.settings.get("last_template")
        if last_template and self.column_specs:
            self.template_path = Path(last_template)
            self.template_path_label.configure(text=self.template_path.name)
        self.update_idletasks()
        self.drop = DropSupport(self, self._on_drop)
        self._poll_queue()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.log("info", f"{APP_NAME} 已启动。把 Excel 文件拖进窗口，或点「添加文件」。")
        if is_offline():
            self.log("info", "离线模式：已关闭网络，所有数据只在本机处理，不会上传。")
        if not self.drop.enabled:
            self.log("info", "（当前环境不支持拖放，请用按钮添加文件）")

    # -------------------------------------------------------------- 样式

    def _set_window_icon(self) -> None:
        base = Path(getattr(sys, "_MEIPASS", APP_DIR))
        icon = base / "assets" / "app.ico"
        if not icon.exists():
            return
        try:
            self.iconbitmap(default=str(icon))
        except Exception:
            pass

    def _build_style(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(".", font=FONT, background=BG, foreground=TEXT)
        style.configure("TFrame", background=BG)
        style.configure("Card.TFrame", background=CARD)
        style.configure("TLabel", background=BG, foreground=TEXT)
        style.configure("Card.TLabel", background=CARD, foreground=TEXT)
        style.configure("Muted.TLabel", background=BG, foreground=MUTED, font=FONT_SMALL)
        style.configure("CardMuted.TLabel", background=CARD, foreground=MUTED, font=FONT_SMALL)
        style.configure("Section.TLabel", background=CARD, foreground=TEXT, font=FONT_BOLD)
        style.configure("TButton", padding=(12, 6), font=FONT)
        style.configure("Small.TButton", padding=(8, 4), font=FONT_SMALL)
        style.configure("Accent.TButton", background=PRIMARY, foreground="white",
                        padding=(20, 9), borderwidth=0, font=FONT_BTN)
        style.map("Accent.TButton",
                  background=[("active", PRIMARY_DARK), ("disabled", "#9CB6F5")],
                  foreground=[("disabled", "#F1F5FF")])
        style.configure("Ghost.TButton", background=CARD, foreground=TEXT, padding=(14, 8))
        style.map("Ghost.TButton", background=[("active", PRIMARY_LIGHT)])
        style.configure("TNotebook", background=BG, borderwidth=0, tabmargins=(12, 8, 12, 0))
        style.configure("TNotebook.Tab", padding=(20, 9), font=FONT, background="#E8ECF3")
        style.map("TNotebook.Tab",
                  background=[("selected", CARD)],
                  foreground=[("selected", PRIMARY)])
        row_height = tkfont.Font(root=self, font=FONT).metrics("linespace") + round(self.winfo_fpixels("7p"))
        style.configure("Treeview", background=CARD, fieldbackground=CARD, rowheight=row_height,
                        borderwidth=0, font=FONT)
        style.configure("Treeview.Heading", font=FONT_BOLD,
                        background="#EDF1F7", foreground=TEXT, relief="flat", padding=(6, 6))
        style.map("Treeview", background=[("selected", PRIMARY_LIGHT)],
                  foreground=[("selected", TEXT)])
        style.configure("TLabelframe", background=CARD, borderwidth=1, relief="solid")
        style.configure("TLabelframe.Label", background=CARD, foreground=MUTED, font=FONT_BOLD)
        style.configure("TCheckbutton", background=CARD, font=FONT)
        style.configure("TRadiobutton", background=CARD, font=FONT)
        style.configure("TEntry", padding=4, fieldbackground="white")
        style.configure("TCombobox", padding=3)
        style.configure("TSpinbox", padding=4)
        style.configure("Horizontal.TProgressbar", troughcolor="#E5E9F0",
                        background=PRIMARY, borderwidth=0, thickness=8)
        style.configure("TSeparator", background=BORDER)

    # -------------------------------------------------------------- 布局

    def _build_ui(self) -> None:
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self._build_header()

        self.notebook = ttk.Notebook(self)
        self.notebook.grid(row=1, column=0, sticky="nsew", padx=14, pady=(6, 0))
        self.tab_files = tk.Frame(self.notebook, bg=CARD)
        self.tab_template = tk.Frame(self.notebook, bg=CARD)
        self.tab_source_preview = tk.Frame(self.notebook, bg=CARD)
        self.tab_preview = tk.Frame(self.notebook, bg=CARD)
        self.tab_log = tk.Frame(self.notebook, bg=CARD)
        self.tab_guide = tk.Frame(self.notebook, bg=CARD)
        self.notebook.add(self.tab_files, text="  ① 选择文件  ")
        self.notebook.add(self.tab_template, text="  ② 格式模板  ")
        self.notebook.add(self.tab_source_preview, text="  ③ 原表预览  ")
        self.notebook.add(self.tab_preview, text="  ④ 预览结果  ")
        self.notebook.add(self.tab_log, text="  ⑤ 运行日志  ")
        self.notebook.add(self.tab_guide, text="  使用指南  ")

        self._build_files_tab()
        self._build_template_tab()
        self._build_source_preview_tab()
        self._build_preview_tab()
        self._build_log_tab()
        self._build_guide_tab()
        self._build_statusbar()
        self.notebook.bind("<<NotebookTabChanged>>", lambda _event: self._request_source_preview())

    def _build_header(self) -> None:
        header = tk.Frame(self, bg=CARD)
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(1, weight=1)

        badge = tk.Label(header, text="XLSX", bg=PRIMARY, fg="white",
                         font=(FONT_FAMILY, 11, "bold"), padx=10, pady=6)
        badge.grid(row=0, column=0, rowspan=2, padx=(18, 12), pady=18)

        tk.Label(header, text=APP_NAME, bg=CARD, fg=TEXT, font=FONT_TITLE).grid(
            row=0, column=1, sticky="sw", pady=(14, 0))
        tk.Label(header, text="按模板批量合并 Excel 和 CSV", bg=CARD, fg=MUTED,
                 font=FONT_SMALL).grid(row=1, column=1, sticky="nw", pady=(0, 12))

        self.btn_preview = ttk.Button(header, text="预览前 50 行", style="Ghost.TButton",
                                      command=self.start_preview)
        self.btn_preview.grid(row=0, column=2, rowspan=2, padx=(0, 10), pady=18)
        self.btn_merge = ttk.Button(header, text="合并并导出", style="Accent.TButton",
                                    command=self.start_export)
        self.btn_merge.grid(row=0, column=3, rowspan=2, padx=(0, 18), pady=18)

        tk.Frame(header, bg=BORDER, height=1).place(relx=0, rely=1, relwidth=1, y=-1)

    # ------------------------------------------------------------ 文件页

    def _build_files_tab(self) -> None:
        frame = self.tab_files
        frame.grid_rowconfigure(2, weight=1)
        frame.grid_columnconfigure(0, weight=1)

        bar = tk.Frame(frame, bg=CARD)
        bar.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 10))
        ttk.Button(bar, text="＋ 添加文件", style="Small.TButton",
                   command=self.pick_files).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="＋ 添加文件夹", style="Small.TButton",
                   command=self.pick_folder).pack(side="left", padx=6)
        ttk.Button(bar, text="移除所选", style="Small.TButton",
                   command=self.remove_selected).pack(side="left", padx=6)
        ttk.Button(bar, text="清空", style="Small.TButton",
                   command=self.clear_files).pack(side="left", padx=6)
        tk.Frame(bar, bg=BORDER, width=1, height=20).pack(side="left", padx=10, fill="y")
        ttk.Button(bar, text="↑ 上移", style="Small.TButton",
                   command=lambda: self.move_selected(-1)).pack(side="left", padx=6)
        ttk.Button(bar, text="↓ 下移", style="Small.TButton",
                   command=lambda: self.move_selected(1)).pack(side="left", padx=6)

        self.file_count_label = tk.Label(bar, text="0 个文件", bg=CARD, fg=MUTED, font=FONT_SMALL)
        self.file_count_label.pack(side="right")

        self.sheet_picker = tk.Frame(frame, bg=CARD)
        self.sheet_picker.grid(row=1, column=0, sticky="ew", padx=16, pady=(0, 10))
        tk.Label(self.sheet_picker, text="选择工作表", bg=CARD, fg=TEXT, font=FONT).pack(side="left")
        self.sheet_selector = ttk.Combobox(self.sheet_picker, state="readonly", width=40)
        self.sheet_selector.pack(side="left", padx=(8, 0))
        self.sheet_selector.bind("<<ComboboxSelected>>",
                                 lambda _event: self._select_payroll_sheet(self.sheet_selector.get()))
        self.sheet_picker.grid_remove()

        wrapper = tk.Frame(frame, bg=CARD)
        wrapper.grid(row=2, column=0, sticky="nsew", padx=16)
        wrapper.grid_rowconfigure(0, weight=1)
        wrapper.grid_columnconfigure(0, weight=1)

        columns = ("idx", "name", "dir", "size", "mtime")
        self.file_tree = ttk.Treeview(wrapper, columns=columns, show="headings", selectmode="extended")
        headings = {"idx": ("#", 44), "name": ("文件名", 300), "dir": ("所在目录", 340),
                    "size": ("大小", 82), "mtime": ("修改时间", 150)}
        for key, (label, width) in headings.items():
            self.file_tree.heading(key, text=label)
            anchor = "center" if key in ("idx", "size", "mtime") else "w"
            self.file_tree.column(key, width=width, anchor=anchor,
                                  stretch=(key == "dir"))
        scroll = ttk.Scrollbar(wrapper, orient="vertical", command=self.file_tree.yview)
        self.file_tree.configure(yscrollcommand=scroll.set)
        self.file_tree.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        self.file_tree.bind("<Delete>", lambda _e: self.remove_selected())

        hint = tk.Frame(frame, bg=CARD)
        hint.grid(row=3, column=0, sticky="ew", padx=16, pady=(8, 14))
        self.drop_hint = tk.Label(
            hint, text="提示：直接把 Excel 文件（或文件夹）拖到这个窗口里；合并顺序 = 列表顺序。",
            bg=CARD, fg=MUTED, font=FONT_SMALL)
        self.drop_hint.pack(side="left")

    # ------------------------------------------------------------ 模板页

    def _build_template_tab(self) -> None:
        frame = self.tab_template
        frame.grid_rowconfigure(1, weight=1)
        frame.grid_columnconfigure(0, weight=1)

        bar = tk.Frame(frame, bg=CARD)
        bar.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 10))
        tk.Label(bar, text="模板名称", bg=CARD, fg=MUTED, font=FONT_SMALL).pack(side="left")
        self.var_profile_name = tk.StringVar(value="默认模板")
        ttk.Entry(bar, textvariable=self.var_profile_name, width=24).pack(side="left", padx=(6, 14))
        ttk.Button(bar, text="打开", style="Small.TButton",
                   command=self.open_template).pack(side="left", padx=3)
        ttk.Button(bar, text="保存", style="Small.TButton",
                   command=self.save_template).pack(side="left", padx=3)
        ttk.Button(bar, text="另存为", style="Small.TButton",
                   command=self.save_template_as).pack(side="left", padx=3)
        ttk.Button(bar, text="按文件生成", style="Small.TButton",
                   command=self.autodetect_columns).pack(side="left", padx=(12, 3))
        ttk.Button(bar, text="查找历史模板", style="Small.TButton",
                   command=self.find_history_template).pack(side="left", padx=3)
        self.template_path_label = tk.Label(bar, text="（未保存）", bg=CARD, fg=MUTED, font=FONT_SMALL)
        self.template_path_label.pack(side="right")

        body = tk.Frame(frame, bg=CARD)
        body.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 12))
        body.grid_rowconfigure(2, weight=1)
        body.grid_columnconfigure(0, weight=1)

        intro = tk.Frame(body, bg=BG)
        intro.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ttk.Button(intro, text="参数说明", style="Small.TButton",
                   command=self._show_template_help).pack(side="right", padx=8, pady=4)
        self.template_intro = tk.Label(intro, text=TEMPLATE_INTRO, bg=BG, fg=MUTED,
                                       font=FONT_SMALL, anchor="w")
        self.template_intro.pack(side="left", fill="x", expand=True, padx=10)

        cards = tk.Frame(body, bg=CARD)
        cards.grid(row=1, column=0, sticky="ew")
        for column in range(3):
            cards.grid_columnconfigure(column, weight=1)

        source_card = tk.Frame(cards, bg=CARD)
        source_card.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        clean_card = tk.Frame(cards, bg=CARD)
        clean_card.grid(row=0, column=1, sticky="nsew", padx=(0, 10))
        output_card = tk.Frame(cards, bg=CARD)
        output_card.grid(row=0, column=2, sticky="nsew")

        self._build_source_settings(source_card)
        self._build_clean_settings(clean_card)
        self._build_output_settings(output_card)

        editor = tk.Frame(body, bg=CARD)
        editor.grid(row=2, column=0, sticky="nsew", pady=(10, 0))
        editor.grid_rowconfigure(1, weight=1)
        editor.grid_columnconfigure(0, weight=1)
        self._build_column_editor(editor)

    def _show_template_help(self, section: str = "模板操作") -> None:
        dialog = tk.Toplevel(self)
        dialog.title("格式模板参数说明")
        dialog.transient(self)
        dialog.geometry(f"{min(760, self.winfo_screenwidth() - 40)}x{min(500, self.winfo_screenheight() - 100)}")
        dialog.configure(bg=CARD)
        book = ttk.Notebook(dialog)
        book.pack(fill="both", expand=True, padx=12, pady=(12, 6))
        for title, fields in TEMPLATE_HELP.items():
            pane = ttk.Frame(book)
            book.add(pane, text=title)
            text = tk.Text(pane, wrap="word", bg=CARD, fg=TEXT, font=FONT,
                           relief="flat", padx=14, pady=10, spacing3=4,
                           takefocus=True)
            scroll = ttk.Scrollbar(pane, command=text.yview)
            text.configure(yscrollcommand=scroll.set)
            scroll.pack(side="right", fill="y")
            text.pack(side="left", fill="both", expand=True)
            text.tag_configure("field", font=FONT_BOLD)
            for label, description in fields:
                text.insert("end", f"{label}\n", "field")
                text.insert("end", f"{description}\n\n")
            text.configure(state="disabled")
            if title == section:
                book.select(pane)
        ttk.Button(dialog, text="关闭", command=dialog.destroy).pack(anchor="e", padx=12, pady=(0, 10))
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.grab_set()
        book.focus_set()

    def _card(self, parent: tk.Misc, title: str) -> tk.Frame:
        outer = tk.Frame(parent, bg=CARD, highlightbackground=BORDER,
                         highlightthickness=1, bd=0)
        outer.pack(fill="x", pady=(0, 8))
        header = tk.Frame(outer, bg=CARD)
        header.pack(fill="x", padx=11, pady=(6, 1))
        tk.Label(header, text=title, bg=CARD, fg=TEXT, font=FONT_BOLD).pack(side="left")
        ttk.Button(header, text="说明", style="Small.TButton",
                   command=lambda: self._show_template_help(title)).pack(side="right")
        inner = tk.Frame(outer, bg=CARD)
        inner.pack(fill="x", padx=11, pady=(0, 7))
        return inner

    def _card_field(self, inner: tk.Frame, row: int, col: int, label: str,
                    widget: tk.Widget, width: int = 8, stretch: bool = False) -> None:
        tk.Label(inner, text=label, bg=CARD, fg=MUTED, font=FONT_SMALL,
                 width=width, anchor="w").grid(row=row, column=col * 2, sticky="w", pady=2)
        widget.grid(row=row, column=col * 2 + 1, sticky="ew" if stretch else "w",
                    padx=(4, 0) if col else 0, pady=2)

    def _build_source_settings(self, parent: tk.Misc) -> None:
        inner = self._card(parent, "读取设置")
        inner.grid_columnconfigure(1, weight=1)
        inner.grid_columnconfigure(3, weight=1)

        self.var_header_row = tk.StringVar(value="1")
        self._card_field(inner, 0, 0, "表头行",
                         ttk.Spinbox(inner, from_=1, to=50, width=5, textvariable=self.var_header_row), width=6)
        self.var_sheets = tk.StringVar(value="all")
        self._card_field(inner, 0, 1, "工作表",
                         ttk.Entry(inner, textvariable=self.var_sheets, width=11), width=6)

        self.var_skip_rows = tk.StringVar(value="")
        self._card_field(inner, 1, 0, "跳过行",
                         ttk.Entry(inner, textvariable=self.var_skip_rows, width=5), width=6)
        self.var_stop_column = tk.StringVar(value="")
        self._card_field(inner, 1, 1, "结束列",
                         ttk.Entry(inner, textvariable=self.var_stop_column, width=6), width=6)

        self.var_include_hidden = tk.BooleanVar(value=False)
        self.var_header_depth = tk.StringVar(value="1")
        self._card_field(inner, 2, 0, "表头行数",
                         ttk.Spinbox(inner, from_=1, to=50, width=5, textvariable=self.var_header_depth))
        ttk.Checkbutton(inner, text="包含隐藏工作表", variable=self.var_include_hidden).grid(
            row=2, column=2, columnspan=2, sticky="w", pady=(4, 0))

        tk.Label(inner, text="第 3 到第 6 行是表头时，表头行填 3，行数填 4。",
                 bg=CARD, fg=MUTED, font=FONT_SMALL, anchor="w", justify="left",
                 wraplength=330).grid(row=3, column=0, columnspan=4, sticky="w", pady=(2, 0))

    def _build_clean_settings(self, parent: tk.Misc) -> None:
        inner = self._card(parent, "数据清洗")
        inner.grid_columnconfigure(1, weight=1)
        inner.grid_columnconfigure(3, weight=1)

        self.var_trim = tk.BooleanVar(value=True)
        self.var_round_integers = tk.BooleanVar(value=False)
        self.var_drop_empty = tk.BooleanVar(value=True)
        self.var_dedupe = tk.BooleanVar(value=False)
        self.var_subtotal = tk.BooleanVar(value=False)

        trim_row = tk.Frame(inner, bg=CARD)
        trim_row.grid(row=0, column=0, columnspan=4, sticky="w", pady=2)
        ttk.Checkbutton(trim_row, text="去掉首尾空格", variable=self.var_trim).pack(side="left", padx=(0, 12))
        ttk.Checkbutton(trim_row, text="删除空行", variable=self.var_drop_empty).pack(side="left")

        ttk.Checkbutton(inner, text="跨文件去重", variable=self.var_dedupe).grid(
            row=1, column=0, sticky="w", pady=2)
        dedupe_tail = tk.Frame(inner, bg=CARD)
        dedupe_tail.grid(row=1, column=1, columnspan=3, sticky="w", padx=(6, 0), pady=2)
        self.var_dedupe_keys = tk.StringVar(value="")
        ttk.Entry(dedupe_tail, textvariable=self.var_dedupe_keys, width=7).pack(side="left")
        self.var_dedupe_keep = tk.StringVar(value="保留第一条")
        ttk.Combobox(dedupe_tail, textvariable=self.var_dedupe_keep, width=9, state="readonly",
                     values=["保留第一条", "保留最后一条"]).pack(side="left", padx=(4, 0))

        ttk.Checkbutton(inner, text="跳过小计行", variable=self.var_subtotal).grid(
            row=2, column=0, sticky="w", pady=2)
        self.var_subtotal_words = tk.StringVar(value="合计,小计,总计")
        ttk.Entry(inner, textvariable=self.var_subtotal_words, width=24).grid(
            row=2, column=1, columnspan=3, sticky="w", padx=(6, 0), pady=2)

        ttk.Checkbutton(inner, text="整数列遇到小数时取整（默认保留原值）",
                        variable=self.var_round_integers).grid(row=3, column=0, columnspan=4, sticky="w")
        tk.Label(inner, text="去重列要能唯一识别记录，例如「工号,年月」。",
                 bg=CARD, fg=MUTED, font=FONT_SMALL, justify="left", wraplength=300).grid(
                     row=4, column=0, columnspan=4, sticky="w", pady=(2, 0))

    def _build_output_settings(self, parent: tk.Misc) -> None:
        inner = self._card(parent, "输出设置")
        inner.grid_columnconfigure(1, weight=1)
        inner.grid_columnconfigure(3, weight=1)

        tk.Label(inner, text="文件名", bg=CARD, fg=MUTED, font=FONT_SMALL, width=6, anchor="w").grid(
            row=0, column=0, sticky="w", pady=2)
        self.var_out_name = tk.StringVar(value="合并结果_{yyyyMMdd_HHmmss}.xlsx")
        ttk.Entry(inner, textvariable=self.var_out_name).grid(
            row=0, column=1, columnspan=3, sticky="ew", pady=2)

        self.var_out_sheet = tk.StringVar(value="汇总")
        self._card_field(inner, 1, 0, "工作表名",
                         ttk.Entry(inner, textvariable=self.var_out_sheet, width=9), width=6)
        self.var_header_fill = tk.StringVar(value="#DCE6F1")
        self._card_field(inner, 1, 1, "表头底色",
                         ttk.Entry(inner, textvariable=self.var_header_fill, width=10), width=6)

        tk.Label(inner, text="附加来源列", bg=CARD, fg=MUTED, font=FONT_SMALL,
                 width=8, anchor="w").grid(row=2, column=0, sticky="nw", pady=2)
        source_row = tk.Frame(inner, bg=CARD)
        source_row.grid(row=2, column=1, columnspan=3, sticky="w", padx=(6, 0), pady=2)
        self.var_src_file = tk.BooleanVar(value=True)
        self.var_src_sheet = tk.BooleanVar(value=False)
        self.var_src_path = tk.BooleanVar(value=False)
        self.var_src_time = tk.BooleanVar(value=False)
        for index, (var, text) in enumerate((
                (self.var_src_file, "文件名"), (self.var_src_sheet, "工作表"),
                (self.var_src_path, "路径"), (self.var_src_time, "合并时间"))):
            ttk.Checkbutton(source_row, text=text, variable=var).grid(
                row=index // 2, column=index % 2, sticky="w")

        tk.Label(inner, text="排版", bg=CARD, fg=MUTED, font=FONT_SMALL,
                 width=8, anchor="w").grid(row=3, column=0, sticky="nw", pady=2)
        layout_row = tk.Frame(inner, bg=CARD)
        layout_row.grid(row=3, column=1, columnspan=3, sticky="w", padx=(6, 0), pady=2)
        self.var_freeze = tk.BooleanVar(value=True)
        self.var_filter = tk.BooleanVar(value=True)
        self.var_autofit = tk.BooleanVar(value=True)
        for index, (var, text) in enumerate(((self.var_freeze, "冻结首行"),
                                             (self.var_filter, "自动筛选"),
                                             (self.var_autofit, "自动列宽"))):
            ttk.Checkbutton(layout_row, text=text, variable=var).grid(
                row=index // 2, column=index % 2, sticky="w")

        tk.Label(inner, text="文件名中的 {name} 是模板名，{yyyyMMdd} 是导出日期。",
                 bg=CARD, fg=MUTED, font=FONT_SMALL, anchor="w", justify="left",
                 wraplength=330).grid(row=4, column=0, columnspan=4, sticky="w", pady=(2, 0))

    def _build_column_editor(self, parent: tk.Misc) -> None:
        bar = tk.Frame(parent, bg=CARD)
        bar.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        tk.Label(bar, text="列定义", bg=CARD, fg=TEXT, font=FONT_BOLD).pack(side="left")
        ttk.Button(bar, text="列定义说明", style="Small.TButton",
                   command=lambda: self._show_template_help("列定义")).pack(side="left", padx=8)
        ttk.Button(bar, text="＋ 新增列", style="Small.TButton",
                   command=self.add_column).pack(side="right", padx=3)
        ttk.Button(bar, text="删除列", style="Small.TButton",
                   command=self.remove_column).pack(side="right", padx=3)
        ttk.Button(bar, text="↓", style="Small.TButton",
                   command=lambda: self.move_column(1)).pack(side="right", padx=3)
        ttk.Button(bar, text="↑", style="Small.TButton",
                   command=lambda: self.move_column(-1)).pack(side="right", padx=3)

        wrapper = tk.Frame(parent, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        wrapper.grid(row=1, column=0, sticky="nsew")
        wrapper.grid_rowconfigure(0, weight=1)
        wrapper.grid_columnconfigure(0, weight=1)

        columns = ("field", "match", "type", "required")
        self.column_tree = ttk.Treeview(wrapper, columns=columns, show="headings", selectmode="browse")
        for key, label, width in (("field", "输出列名", 160), ("match", "源表列名 / 别名", 250),
                                  ("type", "类型", 90), ("required", "必需", 60)):
            self.column_tree.heading(key, text=label)
            self.column_tree.column(key, width=width, anchor="center" if key in ("type", "required") else "w")
        scroll = ttk.Scrollbar(wrapper, orient="vertical", command=self.column_tree.yview)
        self.column_tree.configure(yscrollcommand=scroll.set)
        self.column_tree.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")

        CellEditor(self.column_tree, self._on_column_edit,
                   options={"type": [TYPE_LABELS[t] for t in COLUMN_TYPES]},
                   skip={"required"})
        self.column_tree.bind("<Button-1>", self._toggle_required_on_click, add="+")

        tk.Label(parent, text="双击单元格可直接改；别名用分号分隔，支持 * 通配。",
                 bg=CARD, fg=MUTED, font=FONT_SMALL, anchor="w", justify="left",
                 wraplength=680).grid(row=2, column=0, sticky="w", pady=(6, 0))

    def _toggle_required_on_click(self, event: tk.Event) -> None:
        if self.column_tree.identify("region", event.x, event.y) != "cell":
            return
        if self.column_tree.identify_column(event.x) != "#4":
            return
        row_id = self.column_tree.identify_row(event.y)
        if not row_id:
            return
        index = self.column_tree.index(row_id)
        if index < len(self.column_specs):
            spec = self.column_specs[index]
            spec.required = not spec.required
            self._refresh_column_tree()

    # ------------------------------------------------------------ 预览页

    def _build_source_preview_tab(self) -> None:
        frame = self.tab_source_preview
        frame.grid_rowconfigure(2, weight=1)
        frame.grid_columnconfigure(0, weight=1)

        bar = ttk.Frame(frame, style="Card.TFrame")
        bar.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 6))
        ttk.Label(bar, text="源文件", style="Card.TLabel").pack(side="left")
        self.source_preview_file = ttk.Combobox(bar, state="disabled", width=29)
        self.source_preview_file.pack(side="left", padx=(8, 16))
        self.source_preview_file.bind("<<ComboboxSelected>>", lambda _event: self._source_preview_file_changed())
        ttk.Label(bar, text="工作表", style="Card.TLabel").pack(side="left")
        self.source_preview_sheet = ttk.Combobox(bar, state="disabled", width=28)
        self.source_preview_sheet.pack(side="left", padx=8)
        self.source_preview_sheet.bind("<<ComboboxSelected>>", lambda _event: self._source_preview_sheet_changed())
        self.source_preview_refresh = ttk.Button(bar, text="刷新原表", style="Small.TButton", state="disabled",
                                                 command=lambda: self._request_source_preview(force=True))
        self.source_preview_refresh.pack(side="left", padx=(4, 0))
        self.source_preview_info = ttk.Label(frame, text="请先添加要预览的文件。", style="CardMuted.TLabel")
        self.source_preview_info.grid(row=1, column=0, sticky="w", padx=16, pady=(0, 8))

        wrapper = ttk.Frame(frame, style="Card.TFrame")
        wrapper.grid(row=2, column=0, sticky="nsew", padx=16, pady=(0, 14))
        wrapper.grid_rowconfigure(0, weight=1)
        wrapper.grid_columnconfigure(0, weight=1)
        self.source_preview_tree = ttk.Treeview(wrapper, show="tree headings", selectmode="none")
        self.source_preview_tree.heading("#0", text="行号")
        self.source_preview_tree.column("#0", width=round(self.winfo_fpixels("38p")), stretch=False, anchor="center")
        yscroll = ttk.Scrollbar(wrapper, orient="vertical", command=self.source_preview_tree.yview)
        xscroll = ttk.Scrollbar(wrapper, orient="horizontal", command=self.source_preview_tree.xview)
        self.source_preview_tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.source_preview_tree.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")

    def _source_preview_file_changed(self) -> None:
        self.source_preview_override = ""
        self._request_source_preview()

    def _source_preview_sheet_changed(self) -> None:
        self.source_preview_override = self.source_preview_sheet.get()
        self._request_source_preview()

    def _request_source_preview(self, *, force: bool = False) -> None:
        if self.notebook.select() != str(self.tab_source_preview) or self.source_preview_task is not None:
            return
        if self.worker and self.worker.is_alive():
            self.source_preview_info.configure(text="等待当前任务完成后读取原表。")
            return
        files = tuple(self.files)
        if files != self.source_preview_files:
            old_index = self.source_preview_file.current()
            old_file = self.source_preview_files[old_index] if old_index >= 0 else None
            self.source_preview_files = files
            self.source_preview_override = ""
            self.source_preview_file.configure(values=[f"{i}. {p.name}" for i, p in enumerate(files, 1)])
            self.source_preview_file.set("")
            if files:
                self.source_preview_file.current(files.index(old_file) if old_file in files else 0)
        if not files:
            self.source_preview_loaded = None
            self._clear_source_preview()
            self.source_preview_file.configure(state="disabled")
            self.source_preview_refresh.configure(state="disabled")
            self.source_preview_info.configure(text="请先添加要预览的文件。")
            return

        rule = self._collect_profile().source
        if self.payroll_sheet:
            patterns = (self.payroll_sheet,)
        else:
            patterns = tuple(rule.sheets) if isinstance(rule.sheets, list) else ()
        scope = (patterns, rule.include_hidden_sheets)
        if scope != self.source_preview_scope:
            self.source_preview_scope = scope
            self.source_preview_override = ""
        path = files[self.source_preview_file.current()]
        request = (path, patterns, self.source_preview_override, rule.include_hidden_sheets)
        if not force and request == self.source_preview_loaded:
            return
        self.source_preview_task = request
        self._clear_source_preview()
        self._busy(True)
        self.source_preview_file.configure(state="disabled")
        self.source_preview_refresh.configure(state="disabled")
        self.source_preview_info.configure(text=f"正在读取原表 · {path.name}")

        def work():
            try:
                preview = engine.read_source_preview(*request)
                self.queue.put(("source_preview_done", request, preview, ""))
            except Exception as exc:
                self.queue.put(("source_preview_done", request, None, str(exc)))

        threading.Thread(target=work, daemon=True).start()

    def _clear_source_preview(self) -> None:
        self.source_preview_tree.delete(*self.source_preview_tree.get_children())
        self.source_preview_tree.configure(columns=())
        self.source_preview_sheet.configure(values=(), state="disabled")
        self.source_preview_sheet.set("")

    def _finish_source_preview(self, request: tuple, preview: engine.SourcePreview | None, error: str) -> None:
        self.source_preview_task = None
        self.source_preview_loaded = request
        self._busy(False)
        self._request_source_preview()
        if self.source_preview_task is not None or self.source_preview_loaded != request:
            return
        self.source_preview_file.configure(state="readonly")
        self.source_preview_refresh.configure(state="normal")
        if preview is None:
            self.source_preview_info.configure(text=f"无法预览原表 · {error}")
            return
        self.source_preview_sheet.configure(values=preview.sheets,
                                            state="readonly" if len(preview.sheets) > 1 else "disabled")
        self.source_preview_sheet.set(preview.sheet)
        width = max(map(len, preview.rows), default=0)
        columns = [engine.column_letter(i) for i in range(width)]
        self.source_preview_tree.configure(columns=columns)
        column_width = round(self.winfo_fpixels("92p"))
        for column in columns:
            self.source_preview_tree.heading(column, text=column)
            self.source_preview_tree.column(column, width=column_width, stretch=False, anchor="w")
        for i, row in enumerate(preview.rows, 1):
            self.source_preview_tree.insert("", "end", text=str(i), values=row)
        self.source_preview_tree.xview_moveto(0)
        self.source_preview_info.configure(
            text=f"显示 {len(preview.rows)} 行 · {width} 列"
                 f"   原始表格范围最多 {engine.SOURCE_PREVIEW_ROWS} 行 × {engine.SOURCE_PREVIEW_COLUMNS} 列")

    def _build_preview_tab(self) -> None:
        frame = self.tab_preview
        frame.grid_rowconfigure(1, weight=1)
        frame.grid_columnconfigure(0, weight=1)

        bar = tk.Frame(frame, bg=CARD)
        bar.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 8))
        ttk.Button(bar, text="刷新预览", style="Small.TButton",
                   command=self.start_preview).pack(side="left")
        self.preview_info = tk.Label(bar, text="每个文件只读取前 50 行用于预览，不影响导出。",
                                     bg=CARD, fg=MUTED, font=FONT_SMALL)
        self.preview_info.pack(side="left", padx=12)

        wrapper = tk.Frame(frame, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        wrapper.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 14))
        wrapper.grid_rowconfigure(0, weight=1)
        wrapper.grid_columnconfigure(0, weight=1)

        self.preview_tree = ttk.Treeview(wrapper, show="headings")
        yscroll = ttk.Scrollbar(wrapper, orient="vertical", command=self.preview_tree.yview)
        xscroll = ttk.Scrollbar(wrapper, orient="horizontal", command=self.preview_tree.xview)
        self.preview_tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.preview_tree.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")

    # ------------------------------------------------------------ 日志页

    def _build_log_tab(self) -> None:
        frame = self.tab_log
        frame.grid_rowconfigure(1, weight=1)
        frame.grid_columnconfigure(0, weight=1)

        bar = tk.Frame(frame, bg=CARD)
        bar.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 8))
        tk.Label(bar, text="运行日志", bg=CARD, fg=TEXT, font=FONT_BOLD).pack(side="left")
        ttk.Button(bar, text="清空", style="Small.TButton",
                   command=lambda: self.log_text.delete("1.0", "end")).pack(side="right", padx=4)
        ttk.Button(bar, text="打开输出文件夹", style="Small.TButton",
                   command=self.open_output_dir).pack(side="right", padx=4)

        wrapper = tk.Frame(frame, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        wrapper.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 14))
        wrapper.grid_rowconfigure(0, weight=1)
        wrapper.grid_columnconfigure(0, weight=1)

        self.log_text = tk.Text(wrapper, wrap="word", bg=CARD, fg=TEXT, font=FONT_SMALL,
                                bd=0, padx=12, pady=10, spacing1=2, spacing3=2)
        scroll = ttk.Scrollbar(wrapper, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scroll.set, state="disabled")
        self.log_text.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        for level, color in LEVEL_COLORS.items():
            self.log_text.tag_configure(level, foreground=color)

    # ------------------------------------------------------------ 状态栏

    def _build_guide_tab(self) -> None:
        frame = self.tab_guide
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)
        bar = tk.Frame(frame, bg=CARD)
        bar.grid(row=0, column=0, columnspan=2, sticky="ew", padx=20, pady=(14, 6))
        ttk.Button(bar, text="添加文件", command=self.pick_files).pack(side="left")
        ttk.Button(bar, text="查看格式模板", command=lambda: self.notebook.select(self.tab_template)).pack(
            side="left", padx=8)
        text = tk.Text(frame, wrap="word", bg=CARD, fg=TEXT, font=FONT, relief="flat",
                       padx=10, pady=8, spacing1=4, spacing3=4)
        scroll = ttk.Scrollbar(frame, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        text.grid(row=1, column=0, sticky="nsew", padx=(20, 0), pady=(0, 14))
        scroll.grid(row=1, column=1, sticky="ns", padx=(0, 14), pady=(0, 14))
        text.tag_configure("section", font=FONT_BOLD, foreground=TEXT, spacing1=9)
        sections = (
            ("第一次合并", "添加两份或更多同格式表格，条数可以不同。程序先找历史模板，再尝试生成。到「格式模板」核对表头、列类型和结束列。识别不准确时，点「按文件生成」手动确认表头行。"),
            ("选择工资工作表", "添加原版工资工作簿后，可在文件列表上方选择要处理的工作表。表四按单位、姓名和年份汇总，并检查同月重复。"),
            ("多行表头", "例如第 1 行是「收入、支出」，第 2 行各有「金额」。在「按文件生成」中输入 1-2，预览将分别显示「收入 / 金额」与「支出 / 金额」。范围不含报表标题和数据行。"),
            ("查看原表", "点「原表预览」查看当前所选工作表。每次只读取一个文件的一张表，最多显示 30 行和 48 列。可以切换源文件或页签查看排版和表头行号。"),
            ("换一批文件", "先在「选择文件」点「清空」，再添加下一批。旧格式会自动找回已保存的模板。匹配到多份模板时，按提示选择。也可以点「格式模板 → 查找历史模板」手动搜索当前批次。"),
            ("预览并导出", "点「预览前 50 行」，核对数据后点「合并并导出」。普通表格每份预览最多 50 条；工资年度汇总先核对整批数据，再显示前 50 条汇总结果。"),
            ("课时费表单示例", "标题和单位占前两行时，表头选第 3 行，结束列选「序号」。身份证号、银行账号选文本。可以用自带的课时费模板，或从样表生成后保存。"),
            ("遇到错误", "到「运行日志」查看失败的文件、工作表和原因。表格结构不一致时，按格式分批处理。常用模板点「保存」后，下次便可自动匹配。"),
        )
        for title, body in sections:
            text.insert("end", title + "\n", "section")
            text.insert("end", body + "\n\n")
        text.configure(state="disabled")

    def _build_statusbar(self) -> None:
        tk.Frame(self, bg=BORDER, height=1).grid(row=2, column=0, sticky="ew")
        bar = tk.Frame(self, bg=CARD)
        bar.grid(row=3, column=0, sticky="ew")
        bar.grid_columnconfigure(1, weight=1)

        self.status_label = tk.Label(bar, text="就绪", bg=CARD, fg=TEXT, font=FONT_SMALL)
        self.status_label.grid(row=0, column=0, padx=(16, 12), pady=12, sticky="w")

        self.progress = ttk.Progressbar(bar, mode="determinate", style="Horizontal.TProgressbar",
                                        length=260, maximum=100)
        self.progress.grid(row=0, column=1, sticky="w")

        self.summary_label = tk.Label(bar, text="", bg=CARD, fg=MUTED, font=FONT_SMALL)
        self.summary_label.grid(row=0, column=2, padx=16, sticky="e")

    # -------------------------------------------------------------- 状态

    def _initial_profile(self) -> MergeProfile:
        """启动时：优先用上次的模板；没有就留空，等第一个文件拖进来后按表头自动生成。"""
        last = self.settings.get("last_template")
        if last and Path(last).exists():
            try:
                return MergeProfile.load(last)
            except Exception:
                pass
        return MergeProfile(profile_name="新建模板")

    def _load_settings(self) -> dict:
        path = APP_DIR / "settings.json"
        try:
            settings = json.loads(path.read_text(encoding="utf-8"))
            return settings if isinstance(settings, dict) else {}
        except Exception:
            return {}

    def _save_settings(self) -> None:
        data = dict(self.settings)
        data["last_template"] = self.settings.get("last_template")
        data["last_export_dir"] = self.settings.get("last_export_dir")
        try:
            (APP_DIR / "settings.json").write_text(
                json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass

    def log(self, level: str, message: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"[{LEVEL_LABELS.get(level, level)}] {message}\n", level)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def set_status(self, text: str, busy: bool = False) -> None:
        self.status_label.configure(text=text, fg=PRIMARY if busy else TEXT)

    def _busy(self, busy: bool) -> None:
        state = "disabled" if busy else "normal"
        self.btn_merge.configure(state=state)
        self.btn_preview.configure(state=state)
        self.sheet_selector.configure(state="disabled" if busy else "readonly")

    # -------------------------------------------------------------- 文件

    def pick_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="选择要合并的表格",
            filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.xls *.csv"), ("所有文件", "*.*")],
        )
        if paths:
            self.add_paths(list(paths))

    def pick_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择包含表格的文件夹")
        if not folder:
            return
        found: list[str] = []
        for pattern in ("*.xlsx", "*.xlsm", "*.xls", "*.csv"):
            found.extend(str(p) for p in sorted(Path(folder).glob(pattern)))
        if not found:
            messagebox.showinfo("没有找到表格", "这个文件夹里没有 .xlsx / .csv 文件。")
            return
        self.add_paths(found)

    def _on_drop(self, paths: list[str]) -> None:
        expanded: list[str] = []
        for raw in paths:
            path = Path(raw)
            if path.is_dir():
                for pattern in ("*.xlsx", "*.xlsm", "*.xls", "*.csv"):
                    expanded.extend(str(p) for p in sorted(path.glob(pattern)))
            else:
                expanded.append(raw)
        self.add_paths(expanded)

    def add_paths(self, paths: list[str]) -> None:
        existing = {p.resolve() for p in self.files}
        added = 0
        for raw in paths:
            path = Path(raw)
            if not path.is_file():
                continue
            if path.suffix.lower() not in engine.SUPPORTED_SUFFIXES:
                self.log("warn", f"跳过不支持的文件：{path.name}")
                continue
            if path.name.startswith("~$"):
                continue
            resolved = path.resolve()
            if resolved in existing:
                continue
            self.files.append(path)
            existing.add(resolved)
            added += 1
        if added:
            self.refresh_file_tree()
            self.log("info", f"添加了 {added} 个文件，共 {len(self.files)} 个")
            self._prepare_batch_template()

    def refresh_file_tree(self) -> None:
        self.file_tree.delete(*self.file_tree.get_children())
        for index, path in enumerate(self.files, start=1):
            try:
                stat = path.stat()
                size = human_size(stat.st_size)
                mtime = dt.datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M")
            except OSError:
                size, mtime = "-", "-"
            self.file_tree.insert("", "end", iid=str(index - 1), values=(
                index, path.name, str(path.parent), size, mtime))
        self.file_count_label.configure(text=f"{len(self.files)} 个文件")
        if self.notebook.select() == str(self.tab_source_preview):
            self.after_idle(self._request_source_preview)

    def _selected_indices(self) -> list[int]:
        return sorted(int(iid) for iid in self.file_tree.selection())

    def remove_selected(self) -> None:
        for index in reversed(self._selected_indices()):
            if 0 <= index < len(self.files):
                del self.files[index]
        self.refresh_file_tree()
        if self.files:
            self._prepare_batch_template()
        else:
            self._hide_sheet_selector()

    def clear_files(self) -> None:
        self.files.clear()
        self._hide_sheet_selector()
        self.refresh_file_tree()

    def _hide_sheet_selector(self) -> None:
        self.payroll_mode = False
        self.template_intro.configure(text=TEMPLATE_INTRO)
        self.payroll_sheet = None
        self.sheet_selector.set("")
        self.sheet_picker.grid_remove()

    def move_selected(self, delta: int) -> None:
        indices = self._selected_indices()
        if not indices:
            return
        target = indices[0] + delta
        if target < 0 or target >= len(self.files):
            return
        self.files[target], self.files[indices[0]] = self.files[indices[0]], self.files[target]
        self.refresh_file_tree()
        self.file_tree.selection_set(str(target))

    # -------------------------------------------------------------- 模板

    def _apply_profile(self, profile: MergeProfile) -> None:
        self.payroll_mode = False
        self.source_preview_override = ""
        self.template_intro.configure(text=TEMPLATE_INTRO)
        self.payroll_sheet = None
        self.sheet_selector.set("")
        self.profile = profile
        self.column_specs = [ColumnSpec.from_dict(c.to_dict()) for c in profile.columns]
        self.var_profile_name.set(profile.profile_name)
        self.var_header_row.set(str(profile.source.header_row))
        self.var_header_depth.set(str(profile.source.header_depth))
        sheets = profile.source.sheets
        if isinstance(sheets, list):
            self.var_sheets.set(",".join(str(s) for s in sheets))
        else:
            self.var_sheets.set(str(sheets))
        self.var_skip_rows.set(",".join(str(r) for r in profile.source.skip_rows))
        self.var_stop_column.set(profile.source.stop_column)
        self.var_include_hidden.set(profile.source.include_hidden_sheets)
        self.var_trim.set(profile.trim_text)
        self.var_round_integers.set(profile.round_integers)
        self.var_drop_empty.set(profile.drop_empty_rows)
        self.var_dedupe.set(profile.dedupe.enabled)
        self.var_dedupe_keys.set("，".join(profile.dedupe.keys) if profile.dedupe.keys else "")
        self.var_dedupe_keep.set("保留最后一条" if profile.dedupe.keep == "last" else "保留第一条")
        self.var_subtotal.set(profile.subtotal.enabled)
        self.var_subtotal_words.set("，".join(profile.subtotal.patterns))

        out = profile.output
        self.var_out_name.set(out.file_name_template)
        self.var_out_sheet.set(out.sheet_name)
        self.var_src_file.set("来源文件名" in out.add_source_columns)
        self.var_src_sheet.set("来源工作表" in out.add_source_columns)
        self.var_src_path.set("来源路径" in out.add_source_columns)
        self.var_src_time.set("合并时间" in out.add_source_columns)
        self.var_freeze.set(out.freeze_header)
        self.var_filter.set(out.auto_filter)
        self.var_autofit.set(out.auto_fit_width)
        self.var_header_fill.set("#" + out.header_fill if out.header_fill else "")
        self._refresh_column_tree()
        self._template_snapshot = self._collect_profile().to_dict()

    def _collect_profile(self) -> MergeProfile:
        def as_int(value: str, fallback: int) -> int:
            try:
                return int(str(value).strip())
            except (TypeError, ValueError):
                return fallback

        header_row = max(1, as_int(self.var_header_row.get(), 1))
        depth = max(1, as_int(self.var_header_depth.get(), 1))

        raw_sheets = self.var_sheets.get().strip()
        if not raw_sheets or raw_sheets.lower() == "all":
            sheets: Any = "all"
        else:
            sheets = [s.strip() for s in raw_sheets.replace("，", ",").split(",") if s.strip()]

        skip_rows = [as_int(p, 0) for p in self.var_skip_rows.get().replace("，", ",").split(",") if p.strip()]
        skip_rows = [r for r in skip_rows if r > 0]

        keys = [k.strip() for k in self.var_dedupe_keys.get().replace("，", ",").split(",") if k.strip()]

        source_columns: list[str] = []
        if self.var_src_file.get():
            source_columns.append("来源文件名")
        if self.var_src_sheet.get():
            source_columns.append("来源工作表")
        if self.var_src_path.get():
            source_columns.append("来源路径")
        if self.var_src_time.get():
            source_columns.append("合并时间")

        fill = self.var_header_fill.get().strip().lstrip("#")

        profile = MergeProfile(
            profile_name=self.var_profile_name.get().strip() or "未命名模板",
            source=replace(
                self.profile.source,
                header_row=header_row,
                header_depth=depth,
                skip_rows=skip_rows,
                sheets=sheets,
                include_hidden_sheets=self.var_include_hidden.get(),
                stop_column=self.var_stop_column.get().strip(),
                data_start_row=self.profile.source.data_start_row if
                (header_row, depth) == (self.profile.source.header_row, self.profile.source.header_depth) else None,
                header_signature=self.profile.source.header_signature
                if (header_row, depth, sheets, self.var_include_hidden.get()) ==
                (self.profile.source.header_row, self.profile.source.header_depth,
                 self.profile.source.sheets, self.profile.source.include_hidden_sheets) else [],
            ),
            columns=[ColumnSpec.from_dict(c.to_dict()) for c in self.column_specs],
            dedupe=DedupeRule(
                enabled=self.var_dedupe.get(),
                keys=keys,
                keep="last" if self.var_dedupe_keep.get() == "保留最后一条" else "first",
            ),
            subtotal=SubtotalRule(
                enabled=self.var_subtotal.get(),
                patterns=[p.strip() for p in self.var_subtotal_words.get().replace("，", ",").split(",") if p.strip()],
            ),
            trim_text=self.var_trim.get(),
            round_integers=self.var_round_integers.get(),
            drop_empty_rows=self.var_drop_empty.get(),
            output=replace(
                self.profile.output,
                file_name_template=self.var_out_name.get().strip() or "合并结果.xlsx",
                sheet_name=self.var_out_sheet.get().strip() or "汇总",
                add_source_columns=source_columns,
                freeze_header=self.var_freeze.get(),
                auto_filter=self.var_filter.get(),
                auto_fit_width=self.var_autofit.get(),
                header_fill=fill,
            ),
        )
        return profile

    def _refresh_column_tree(self) -> None:
        self.column_tree.delete(*self.column_tree.get_children())
        for index, spec in enumerate(self.column_specs):
            self.column_tree.insert(
                "", "end", iid=str(index),
                values=(
                    spec.field,
                    "; ".join(spec.match),
                    TYPE_LABELS.get(spec.type, spec.type),
                    "✔" if spec.required else "",
                ),
            )

    def _on_column_edit(self, row_id: str, key: str, value: str) -> None:
        index = int(row_id)
        if not 0 <= index < len(self.column_specs):
            return
        spec = self.column_specs[index]
        if key == "field":
            spec.field = value
            if not spec.match:
                spec.match = [value]
        elif key == "match":
            spec.match = [part.strip() for part in value.replace("；", ";").split(";") if part.strip()]
        elif key == "type":
            reverse = {v: k for k, v in TYPE_LABELS.items()}
            spec.type = reverse.get(value, "text")
            spec.preserve_clock = False
            if spec.type == "datetime" and spec.date_format == "%Y-%m-%d":
                spec.date_format = "%Y-%m-%d %H:%M:%S"
        elif key == "required":
            spec.required = value.strip() in ("✔", "1", "是", "true", "True")
        self._refresh_column_tree()

    def add_column(self) -> None:
        self.column_specs.append(ColumnSpec(field=f"新列{len(self.column_specs) + 1}", match=[]))
        self._refresh_column_tree()
        last = str(len(self.column_specs) - 1)
        self.column_tree.selection_set(last)
        self.column_tree.see(last)

    def remove_column(self) -> None:
        selection = self.column_tree.selection()
        if not selection:
            return
        index = int(selection[0])
        if 0 <= index < len(self.column_specs):
            del self.column_specs[index]
            self._refresh_column_tree()

    def move_column(self, delta: int) -> None:
        selection = self.column_tree.selection()
        if not selection:
            return
        index = int(selection[0])
        target = index + delta
        if 0 <= target < len(self.column_specs):
            self.column_specs[index], self.column_specs[target] = self.column_specs[target], self.column_specs[index]
            self._refresh_column_tree()
            self.column_tree.selection_set(str(target))

    def autodetect_columns(self, quiet: bool = False) -> None:
        if not self.files:
            if not quiet:
                messagebox.showinfo("还没有文件", "先添加至少一个表格文件，再按它的表头生成模板。")
            return
        profile = self._collect_profile()
        try:
            files = list(self.files)
            multi = len(files) > 1
            depth = profile.source.header_depth
            profile.source.header_depth = 1  # show physical rows in the selection dialog
            candidates = (engine.shared_header_candidates(files, profile) if multi
                          else engine.header_candidates(files[0], profile))
            header = profile.source.header_row
            numbered = [
                number for number, labels in candidates.items()
                if any(engine.normalize_header(label).startswith("序号") for label in labels)
            ]
            shared = [number for number, labels in candidates.items() if len(labels) > 1]
            if len(numbered) == 1:
                suggested = numbered[0]
            elif multi and shared:
                suggested = max(shared, key=lambda number: (len(candidates[number]), -number))
            else:
                suggested = header
            grouped = engine.suggest_grouped_header(files[0], profile)
            if depth > 1:
                suggested = header
            elif grouped:
                suggested, depth = grouped
            elif not multi and suggested == header and header == 1 and len(candidates.get(1, [])) <= 1:
                suggested = next((n for n, labels in candidates.items() if len(labels) >= 2), header)
            if quiet:
                header = suggested
                if multi and not shared and not numbered and not grouped:
                    self.log("warn", "未找到明确的共同表头。请点「按文件生成」确认表头行。")
                    return
            else:
                choices = "\n".join(
                    f"第 {number} 行  {' | '.join(labels[:5])[:65]}"
                    for number, labels in candidates.items()
                ) or "前 12 行未找到共享的候选表头。可手动输入行号。"
                sample_info = f"已比较 {len(files)} 份样表" if multi else files[0].name
                selected = simpledialog.askstring(
                    "确认表头行",
                    f"{sample_info}\n\n{choices}\n\n输入表头行号或连续范围，例如 3 或 3-5。",
                    initialvalue=str(suggested) if depth == 1 else f"{suggested}-{suggested + depth - 1}", parent=self,
                )
                if selected is None:
                    return
                bounds = selected.strip().split("-")
                if len(bounds) > 2:
                    raise ValueError("请输入一个行号或一个连续范围。")
                header = int(bounds[0])
                depth = int(bounds[-1]) - header + 1
            generated = engine.build_profile_from_files(
                files, header_row=header, sheet=profile.source.sheets, header_depth=depth,
                include_hidden_sheets=profile.source.include_hidden_sheets)
        except Exception as exc:
            if quiet:
                self.log("warn", f"自动生成模板失败：{exc}")
                self.set_status(f"请核对文件或在「按文件生成」指定表头：{exc}")
            else:
                messagebox.showerror("生成模板失败", str(exc))
            return
        self._apply_profile(generated)
        self.template_path = None
        self.template_path_label.configure(text="（新模板，未保存）")
        self.log("ok", f"已根据 {len(files)} 份样表从第 {header} 行起的 {depth} 行表头生成 {len(generated.columns)} 列模板："
                       f"{'、'.join(c.field for c in generated.columns)}")

    def _history_paths(self) -> list[Path]:
        history = self.settings.get("template_history", [])
        remembered = history if isinstance(history, list) else []
        candidates = [self.settings.get("last_template"), *remembered,
                      *sorted(TEMPLATE_DIR.rglob("*.json"))]
        return list(dict.fromkeys(
            Path(path).resolve() for path in candidates if isinstance(path, (str, Path)) and path
        ))

    def _history_matches(self) -> list[tuple[Path, MergeProfile]]:
        candidates = []
        seen_profiles = set()
        for path in self._history_paths():
            try:
                profile = MergeProfile.load(path)
                key = json.dumps(profile.to_dict(), ensure_ascii=False, sort_keys=True)
                if key not in seen_profiles and not profile.validate():
                    candidates.append((path, profile))
                    seen_profiles.add(key)
            except (OSError, ValueError, AttributeError, TypeError):
                continue
        return engine.match_saved_profiles(self.files, candidates)

    def _choose_history(self, matches: list[tuple[Path, MergeProfile]]) -> None:
        index = 0
        if len(matches) > 1:
            choices = "\n".join(f"{i}. {profile.profile_name}（{path.name}）"
                                for i, (path, profile) in enumerate(matches, start=1))
            selected = simpledialog.askinteger(
                "选择历史模板",
                f"当前表头匹配多份模板，请输入要使用的编号。\n\n{choices}",
                minvalue=1, maxvalue=len(matches), parent=self,
            )
            if selected is None:
                self.set_status("请在「格式模板」选择适用的模板")
                return
            index = selected - 1
        path, profile = matches[index]
        self._activate_template(path, profile)
        self.set_status(f"已复用模板：{profile.profile_name}")
        self.log("ok", f"按表头匹配到历史模板：{path}")

    def _prepare_batch_template(self) -> None:
        current = self._collect_profile()
        previous = self.payroll_sheet
        choices = payroll.sheet_choices(self.files)
        self.sheet_selector.configure(values=choices)
        if choices:
            self.sheet_picker.grid()
        else:
            self._hide_sheet_selector()
        if current.to_dict() != self._template_snapshot:
            self.log("info", "保留了当前未保存的模板修改。可在「格式模板」手动查找历史模板。")
            return
        if previous and previous not in choices:
            self._apply_profile(MergeProfile(profile_name="请选择工作表"))
            self.template_path = None
            self.template_path_label.configure(text="请重新选择工作表")
            self.set_status(f"当前批次中有文件缺少「{previous}」，请重新选择或移除该文件")
            return
        if choices:
            self._select_payroll_sheet(previous or (payroll.SHEET if payroll.SHEET in choices else choices[0]))
            return
        matches = self._history_matches()
        if matches:
            if len(matches) > 1 and not any(path == self.template_path for path, _ in matches):
                self._apply_profile(MergeProfile(profile_name="新建模板"))
                self.template_path = None
                self.template_path_label.configure(text="（请选择模板）")
            self._choose_history(matches)
            return
        if current.columns and engine.match_saved_profiles(self.files, [(Path(), current)]):
            self.set_status(f"继续使用当前模板：{current.profile_name}")
            return
        self._apply_profile(MergeProfile(profile_name="新建模板"))
        self.template_path = None
        self.template_path_label.configure(text="（未保存）")
        self.autodetect_columns(quiet=True)

    def _select_payroll_sheet(self, sheet: str) -> None:
        if not self.files or not sheet:
            return
        try:
            if sheet == payroll.SHEET:
                profile = MergeProfile(profile_name=payroll.TITLE)
            else:
                profile = payroll.sheet_profile(self.files[0], sheet)
        except Exception as exc:
            self.sheet_selector.set(self.payroll_sheet or "")
            messagebox.showerror("无法读取工作表", str(exc))
            return
        self._apply_profile(profile)
        self.payroll_mode = sheet == payroll.SHEET
        if self.payroll_mode:
            self.template_intro.configure(text="当前为表四自动年度汇总，按单位、完整姓名和年月核对重复。")
        self.payroll_sheet = sheet
        self.sheet_selector.set(sheet)
        self.template_path = None
        self.template_path_label.configure(text=f"已选择：{sheet}")
        self.result = None
        self.preview_tree.delete(*self.preview_tree.get_children())
        self.preview_tree.configure(columns=())
        self.preview_rows = []
        self.preview_columns = []
        self.preview_info.configure(text="工作表已切换，请重新预览。")
        self.summary_label.configure(text="")
        self.set_status(f"已选择「{sheet}」，可以预览或导出")
        self.log("ok", f"本批选择「{sheet}」")

    def find_history_template(self) -> None:
        if not self.files:
            messagebox.showinfo("还没有文件", "请先添加要匹配模板的表格。")
            return
        matches = self._history_matches()
        if matches:
            self._choose_history(matches)
        else:
            messagebox.showinfo("无匹配模板", "没有模板匹配当前批次的表头。可以按文件生成，或手动打开现有模板。")

    def _activate_template(self, path: Path, profile: MergeProfile) -> None:
        path = path.resolve()
        previous = self._history_paths()
        self._apply_profile(profile)
        self.template_path = path
        self.template_path_label.configure(text=path.name)
        self.settings["last_template"] = str(path)
        self.settings["template_history"] = [str(p) for p in previous
                                             if p != path and p.is_file()]
        self.settings["template_history"].insert(0, str(path))
        self._save_settings()

    def open_template(self) -> None:
        path = filedialog.askopenfilename(
            title="打开模板", initialdir=str(TEMPLATE_DIR),
            filetypes=[("模板文件", "*.json"), ("所有文件", "*.*")])
        if not path:
            return
        try:
            profile = MergeProfile.load(path)
        except Exception as exc:
            messagebox.showerror("打开失败", f"模板格式不对：\n{exc}")
            return
        self._activate_template(Path(path), profile)
        self.log("ok", f"已载入模板：{Path(path).name}")

    def save_template(self) -> None:
        if self.template_path is not None:
            self._write_template(self.template_path)
        else:
            self.save_template_as()

    def save_template_as(self) -> None:
        TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)
        name = self.var_profile_name.get().strip() or "模板"
        path = filedialog.asksaveasfilename(
            title="保存模板", initialdir=str(TEMPLATE_DIR),
            initialfile=f"{name}.json", defaultextension=".json",
            filetypes=[("模板文件", "*.json")])
        if path:
            self._write_template(Path(path))

    def _write_template(self, path: Path) -> None:
        profile = self._collect_profile()
        problems = profile.validate()
        if problems:
            messagebox.showwarning("模板还有问题", "\n".join(problems))
            return
        if not profile.source.header_signature and self.files:
            try:
                profile.source.header_signature = engine.batch_header_signature(self.files, profile)
            except Exception as exc:
                self.log("warn", f"无法记录当前文件的表头：{exc}")
        try:
            profile.save(path)
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc))
            return
        self._activate_template(path, profile)
        self.log("ok", f"模板已保存：{path}")

    # -------------------------------------------------------------- 任务

    def start_preview(self) -> None:
        if self.source_preview_task or (self.worker and self.worker.is_alive()):
            return
        profile = self._collect_profile()
        problems = [] if self.payroll_mode else profile.validate()
        if problems:
            messagebox.showwarning("模板不完整", "\n".join(problems))
            self.notebook.select(self.tab_template)
            return
        if not self.files:
            messagebox.showinfo("还没有文件", "请先添加要合并的表格文件。")
            return
        self._start_job("preview", profile)

    def start_export(self) -> None:
        if self.source_preview_task or (self.worker and self.worker.is_alive()):
            return
        profile = self._collect_profile()
        problems = [] if self.payroll_mode else profile.validate()
        if problems:
            messagebox.showwarning("模板不完整", "\n".join(problems))
            self.notebook.select(self.tab_template)
            return
        if not self.files:
            messagebox.showinfo("还没有文件", "请先添加要合并的表格文件。")
            return

        initial = self.settings.get("last_export_dir") or str(OUTPUT_DIR)
        folder = filedialog.askdirectory(title="选择输出位置", initialdir=initial)
        if not folder:
            return

        ok, reason = self._folder_writable(Path(folder))
        if not ok:
            messagebox.showerror(
                "这个文件夹不能写入",
                f"无法在下面这个位置创建文件：\n{folder}\n\n"
                f"系统返回：{reason}\n\n"
                "常见原因：\n"
                "· 文件夹或磁盘被设为只读，当前账号没有写权限\n"
                "· 被安全软件拦截（火绒/360 的文档保护、Defender 的受控文件夹访问）\n"
                "· 移动硬盘/网盘挂载的目录不允许新建文件\n\n"
                "请换一个位置再试，比如「桌面」或 D 盘下的文件夹。")
            return

        self.settings["last_export_dir"] = folder
        self._save_settings()
        self._start_job("export", profile, Path(folder))

    @staticmethod
    def _folder_writable(folder: Path) -> tuple[bool, str]:
        """先试着在目标文件夹里建一个临时文件，提前发现"不能写"的问题。"""
        try:
            folder.mkdir(parents=True, exist_ok=True)
            probe = folder / f".合并助手写入测试_{os.getpid()}.tmp"
            with open(probe, "w", encoding="utf-8") as handle:
                handle.write("ok")
            probe.unlink(missing_ok=True)
            return True, ""
        except OSError as exc:
            return False, str(exc)

    def _start_job(self, kind: str, profile: MergeProfile, out_dir: Path | None = None) -> None:
        self._busy(True)
        self.cancel_event.clear()
        self.progress.configure(mode="indeterminate")
        self.progress.start(18)
        self.set_status("正在读取并合并…", busy=True)
        self.summary_label.configure(text="")
        self.log("info", f"———— 开始{'预览' if kind == 'preview' else '合并导出'} ————")
        files = list(self.files)
        profile_label = self.var_profile_name.get()   # Tk 变量只能主线程读，先取出来
        payroll_mode = self.payroll_mode

        def work() -> None:
            try:
                preview_limit = 50 if kind == "preview" else None
                if payroll_mode:
                    payroll_profile, result = payroll.merge(
                        files, preview_limit=preview_limit, log=self._queue_log,
                        progress=self._queue_progress, cancel=self.cancel_event)
                else:
                    result = engine.merge_files(
                        files, profile, on_log=self._queue_log, on_progress=self._queue_progress,
                        cancel=self.cancel_event, max_rows_per_file=preview_limit)
                if kind == "preview" or result.cancelled:
                    self.queue.put(("preview_done", result, payroll_mode))
                elif payroll_mode:
                    self.queue.put(("writing", result.total_rows))
                    target = (out_dir or OUTPUT_DIR) / (payroll.TITLE + ".xlsx")
                    self.queue.put(("export_done", result, payroll.write(payroll_profile, result, target)))
                else:
                    if not result.total_rows:
                        raise engine.MergeError("没有读到可导出的数据，请在运行日志中检查表头和文件错误。")
                    target = engine.resolve_output_name(profile, out_dir or OUTPUT_DIR,
                                                       profile_name=profile_label)
                    if any(stat.review or not stat.ok for stat in result.stats):
                        decision = queue.Queue(maxsize=1)
                        self.queue.put(("review_export", result, decision))
                        if not decision.get():
                            self.queue.put(("export_cancelled",))
                            return
                    self.queue.put(("writing", result.total_rows))
                    written = engine.write_workbook(result.rows, profile, target,
                                                    columns=result.columns)
                    self.queue.put(("export_done", result, written))
            except Exception as exc:
                self.queue.put(("failed", str(exc), traceback.format_exc()))

        self.worker = threading.Thread(target=work, daemon=True)
        self.worker.start()

    def _queue_log(self, level: str, message: str) -> None:
        self.queue.put(("log", level, message))

    def _queue_progress(self, done: int, total: int, name: str) -> None:
        self.queue.put(("progress", done, total, name))

    def _poll_queue(self) -> None:
        try:
            while True:
                item = self.queue.get_nowait()
                kind = item[0]
                if kind == "log":
                    self.log(item[1], item[2])
                elif kind == "progress":
                    _, done, total, _name = item
                    self.set_status(f"正在处理 {done}/{total} 个文件…", busy=True)
                elif kind == "writing":
                    self.set_status(f"正在写出 {item[1]:,} 条数据…", busy=True)
                elif kind == "review_export":
                    item[2].put(self._confirm_export(item[1]))
                elif kind == "export_cancelled":
                    self._stop_progress()
                    self.set_status("已取消导出，可调整模板后再试")
                elif kind == "preview_done":
                    self._finish_preview(item[1], annual=item[2])
                elif kind == "source_preview_done":
                    self._finish_source_preview(item[1], item[2], item[3])
                elif kind == "export_done":
                    self._finish_export(item[1], item[2])
                elif kind == "failed":
                    self._finish_failed(item[1], item[2])
        except queue.Empty:
            pass
        finally:
            self.after(80, self._poll_queue)

    def _confirm_export(self, result: engine.MergeResult) -> bool:
        dialog = tk.Toplevel(self)
        dialog.title("导出前核对")
        dialog.transient(self)
        ttk.Label(dialog, text="请核对以下工作表。可以继续导出，或返回调整模板。").pack(
            anchor="w", padx=12, pady=8)
        body = ttk.Frame(dialog)
        body.pack(fill="both", expand=True, padx=12)
        details = tk.Text(body, wrap="word", width=74, height=15, font=FONT)
        scroll = ttk.Scrollbar(body, command=details.yview)
        details.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        details.pack(fill="both", expand=True)
        for stat in result.stats:
            notes = stat.review if stat.ok else ["跳过工作表：" + stat.error]
            if notes:
                details.insert("end", f"{stat.path}／{stat.sheet}\n" + "\n".join(notes) + "\n\n")
        details.configure(state="disabled")
        confirmed = False

        def accept():
            nonlocal confirmed
            confirmed = True
            dialog.destroy()

        bar = ttk.Frame(dialog)
        bar.pack(fill="x", padx=12, pady=8)
        ttk.Button(bar, text="返回调整", command=dialog.destroy).pack(side="left")
        ttk.Button(bar, text="确认导出", command=accept).pack(side="right")
        dialog.grab_set()
        self.wait_window(dialog)
        return confirmed

    def _stop_progress(self) -> None:
        self.progress.stop()
        self.progress.configure(mode="determinate")
        self.progress["value"] = 0
        self._busy(False)
        self.after_idle(self._request_source_preview)

    def _stats_text(self, result: engine.MergeResult) -> str:
        dropped = result.total_dropped
        tail = f"（去掉空行/小计/重复 {dropped} 行）" if dropped else ""
        failed = f"　{failed_files} 个文件失败" if (failed_files := result.failed_files) else ""
        return f"{result.ok_files + result.failed_files} 个文件 → {result.total_rows} 行{tail}{failed}"

    def _finish_preview(self, result: engine.MergeResult, *, annual: bool = False) -> None:
        self._stop_progress()
        self.result = result
        self.preview_columns = list(result.columns)
        self.preview_rows = result.rows

        self.preview_tree.delete(*self.preview_tree.get_children())
        self.preview_tree["columns"] = self.preview_columns
        self.preview_tree["show"] = "headings"
        for index, name in enumerate(self.preview_columns):
            width = max(96, self._text_px(name) + 34)
            for row in self.preview_rows[:300]:
                if index < len(row):
                    width = max(width, self._text_px(self._format_cell(row[index])) + 30)
            self.preview_tree.heading(name, text=name)
            self.preview_tree.column(name, width=min(width, 340), anchor="w",
                                     stretch=(index == len(self.preview_columns) - 1))

        for index, row in enumerate(self.preview_rows):
            values = [self._format_cell(v) for v in row]
            self.preview_tree.insert("", "end", iid=str(index), values=values)

        limit_label = "整批查重后显示前 50 条年度汇总" if annual else "每文件只读前 50 行"
        self.preview_info.configure(
            text=f"预览 {len(self.preview_rows)} 行 · {len(self.preview_columns)} 列（{limit_label}）")
        self.summary_label.configure(text=self._stats_text(result))
        if result.cancelled:
            self.set_status("已取消")
        else:
            self.set_status(f"预览完成：{len(self.preview_rows)} 行")
        if result.failed_files:
            self.log("warn", f"⚠ {result.failed_files} 个文件处理失败，请查看日志")
        self.notebook.select(self.tab_preview)

    @staticmethod
    def _format_cell(value: Any) -> str:
        if value is None:
            return ""
        if isinstance(value, bool):
            return "是" if value else "否"
        if isinstance(value, dt.datetime):
            return value.strftime("%Y-%m-%d %H:%M:%S")
        if isinstance(value, dt.date):
            return value.strftime("%Y-%m-%d")
        if isinstance(value, int):
            return f"{value:,}"
        if isinstance(value, float):
            return str(value)
        return str(value)

    def _text_px(self, text: str) -> int:
        """用真实字体度量文字像素宽度（不同 DPI 下都准）。"""
        if not hasattr(self, "_measure_font"):
            self._measure_font = tkfont.Font(root=self, font=FONT)
        return int(self._measure_font.measure(str(text)))

    def _finish_export(self, result: engine.MergeResult, written: Path) -> None:
        self._stop_progress()
        self.result = result
        self.last_output = written
        self.summary_label.configure(text=self._stats_text(result))
        self.set_status(f"导出完成：{written.name}")
        self.log("ok", f"已导出 {result.total_rows} 行 → {written}")
        if result.failed_files:
            self.log("warn", f"⚠ {result.failed_files} 个文件处理失败，请查看日志")
        self.progress["value"] = 100

        answer = messagebox.askyesno(
            "合并完成",
            f"已完成合并\n\n"
            f"全部成功的文件：{result.ok_files} 个，含失败工作表的文件：{result.failed_files} 个\n"
            f"结果：{result.total_rows} 行 × {len(result.columns)} 列\n"
            f"输出：{written}\n\n"
            f"现在打开这个文件吗？")
        if answer:
            self._open_path(written)

    def _finish_failed(self, message: str, detail: str) -> None:
        self._stop_progress()
        self.set_status("合并失败")
        self.log("error", f"合并失败：{message}")
        print(detail, file=sys.stderr)
        messagebox.showerror("合并失败", message)

    # -------------------------------------------------------------- 其它

    def _open_path(self, path: Path) -> None:
        try:
            os.startfile(str(path))  # noqa: S606
        except Exception as exc:
            try:
                subprocess.Popen(["explorer", str(path)])
            except Exception:
                messagebox.showinfo("打不开", f"请手动打开：{path}\n({exc})")

    def open_output_dir(self) -> None:
        target = self.last_output.parent if self.last_output else OUTPUT_DIR
        target.mkdir(parents=True, exist_ok=True)
        self._open_path(target)

    def _on_close(self) -> None:
        self.cancel_event.set()
        try:
            self.drop.uninstall()      # 先摘掉拖放钩子，避免窗口销毁后回调野指针
        except Exception:
            pass
        self._save_settings()
        self.destroy()


def run() -> None:
    enforce_offline()
    app = MergeApp()
    app.mainloop()
