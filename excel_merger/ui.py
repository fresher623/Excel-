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
    AGGREGATION_LABELS,
    COLUMN_TYPES,
    TYPE_LABELS,
    ColumnSpec,
    DedupeRule,
    GroupRule,
    MergeProfile,
    SubtotalRule,
    allowed_aggregations,
    column_letter,
    parse_column,
    parse_columns,
    parse_rows,
    format_ranges,
    SourceRule,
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

END_MODES = {"auto": "自动判断", "row": "指定结束行", "text": "遇到指定文字停止",
             "blank": "连续空行停止", "serial": "序号中断停止", "sheet": "读到工作表末尾"}
TEMPLATE_INTRO = "先添加文件，程序会查找历史模板或自动识别表头。"
ALL_SHEETS = "全部工作表"
TEMPLATE_HELP = {
    "模板操作": (
        ("模板名称", "给这组规则起个便于识别的名字，例如「月度工资台账」。文件名里的 {name} 也会使用它。"),
        ("打开 / 保存 / 另存为", "打开已有的 JSON 模板。保存会更新当前模板；另存为会写入新的模板文件。"),
        ("自动识别", "在选定的工作表和列范围内，重新查找表头的位置和行数。单行、两行和三行表头请分批导入。"),
        ("按范围生成", "按你填写的行、列和工作表重新生成列定义。先点「原表框选」可直接选择连续的表头行。重新生成不会写入旧模板文件。"),
        ("查找历史模板", "按当前批次的工作表和表头查找保存过的模板。如果有多份匹配，可以选择一份。"),
        ("工资表四年度汇总", "从「选择文件」选表四后，程序使用年度汇总规则，按单位、姓名和年月核对重复。此页的通用参数用于手动模板，表四自动模式按自己的规则运行。"),
    ),
    "读取设置": (
        ("表头起始行 / 表头结束行", "表头是写列名的那几行。第 3 到第 6 行是表头时，起始行填 3，结束行填 6。报表大标题和单位行不要计入。"),
        ("起始列 / 结束列", "看 Excel 顶部的列字母。只取 C 到 G 列，就填 C 和 G，也可以填 3 和 7。两端都包含，结束列留空读到最右侧。左边有备注、序号等无关内容时，填好范围再生成。"),
        ("工作表", "填源文件底部的页签名，可填多个，用逗号分隔。留空或填 all 会读取全部符合条件的页签，*月表 可匹配以「月表」结尾的页签。"),
        ("数据起始行 / 数据结束行", "起始行留空就从表头下一行开始。填写结束行会固定每张表的末行，含该行。每份文件人数不同时建议选择自动判断。"),
        ("跳过行 / 跳过列", "点「高级读取」，按原表坐标填写。8,12,15-20 跳过指定数据行，D,G,J-M 跳过指定列。剩下的行列保留原编号。"),
        ("隐藏和空白", "可跳过隐藏的行或列。默认删除空行，跳过没有列名的列。需要保留无标题的列时，取消勾选「跳过空白表头列」，再按范围生成。"),
        ("结束方式", "自动判断适合长度不同的表。也可以指定末行、遇到某些文字开头时停止、遇连续空行停止，或一直读到工作表末尾。"),
        ("停止标记列", "选择「序号中断停止」，填写列名，例如「序号」。遇到这一列为空或不是数字时，程序停止读这张表的后续行。有中间空行或编号带字母时请选择其他结束方式。"),
        ("包含隐藏工作表", "勾选后，符合「工作表」条件的隐藏页签也会参与读取。"),
    ),
    "数据清洗": (
        ("去掉首尾空格", "清理文字开头和结尾的空格，文字中间的空格会保留。"),
        ("删除空行", "跳过整行为空或合并后的业务列全为空的行。数字 0 会保留。"),
        ("本次清洗完全相同的数据", "在窗口顶部勾选。比较所选业务列，忽略序号和附加来源列；完全相同就只留一条，不看表头上方的年月。可单独使用，也可先清洗再分组汇总。顶部任一选项开启后，模板的跨文件去重暂停，清空文件后恢复。"),
        ("分组汇总", "在窗口顶部勾选「启用分组汇总」并选择汇总依据列，可在「高级汇总设置」里勾选多列。依据列和各列的聚合方式随模板保存，是否启用属于本次选项。"),
        ("跨文件去重", "按输出列名填写去重依据，多个列用逗号分隔，例如「工号,年月」。留空时比较整行业务列。重复可出现在同一文件或不同文件。"),
        ("保留第一条 / 保留最后一条", "遇到相同的去重键，按文件列表、工作表及行的读取顺序，保留最早或最后读到的一条。需要保留不同月份时，请把年月也放进去重键。"),
        ("跳过小计行", "检查读取范围内每行前六列的文字。如果以填写的关键词开头，就跳过该行。多个关键词用逗号分隔，例如「合计,小计」。"),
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
        self.group_keys: list[str] = []          # 分组汇总的依据列，按输出列顺序
        self.group_aggs: dict[str, str] = {}     # 与默认不同的聚合方式，随模板保存
        self.group_notice = ""                   # 依据列或聚合方式被自动调整时的提示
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
        style.configure("Primary.Small.TButton", background=PRIMARY, foreground="white")
        style.map("Primary.Small.TButton", background=[("active", PRIMARY_DARK)],
                  foreground=[("active", "white")])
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

        options = tk.Frame(header, bg=CARD)
        options.grid(row=0, column=2, rowspan=2, padx=(8, 20))
        self.var_group_enabled = tk.BooleanVar(value=False)
        self.var_remove_identical = tk.BooleanVar(value=False)
        self.var_group_key = tk.StringVar(value="")
        self.group_button = ttk.Checkbutton(
            options, text="启用分组汇总", variable=self.var_group_enabled, command=self._batch_options_changed)
        self.identical_button = ttk.Checkbutton(
            options, text="本次清洗完全相同的数据", variable=self.var_remove_identical,
            command=self._batch_options_changed)
        self.group_button.grid(row=0, column=0, sticky="w", padx=(0, 12))
        self.identical_button.grid(row=0, column=1, sticky="w")
        key_row = tk.Frame(options, bg=CARD)
        key_row.grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))
        tk.Label(key_row, text="汇总依据", bg=CARD, fg=MUTED, font=FONT_SMALL).pack(side="left")
        self.group_key_box = ttk.Combobox(key_row, textvariable=self.var_group_key, state="readonly", width=16)
        self.group_key_box.pack(side="left", padx=(6, 4))
        self.group_key_box.bind("<<ComboboxSelected>>", self._group_key_selected)
        self.group_more = tk.Label(key_row, text="", bg=CARD, fg=MUTED, font=FONT_SMALL)
        self.group_more.pack(side="left", padx=(0, 4))
        self.group_settings_button = ttk.Button(
            key_row, text="高级汇总设置…", style="Small.TButton", command=self._show_group_settings)
        self.group_settings_button.pack(side="left")
        self.batch_hint = tk.Label(options, bg=CARD, fg=MUTED, font=FONT_SMALL, anchor="w", width=40)
        self.batch_hint.grid(row=2, column=0, columnspan=2, sticky="w", pady=(3, 0))

        self.btn_preview = ttk.Button(header, text="预览前 50 行", style="Ghost.TButton",
                                      command=self.start_preview)
        self.btn_preview.grid(row=0, column=3, rowspan=2, padx=(0, 10), pady=18)
        self.btn_merge = ttk.Button(header, text="合并并导出", style="Accent.TButton",
                                    command=self.start_export)
        self.btn_merge.grid(row=0, column=4, rowspan=2, padx=(0, 18), pady=18)

        tk.Frame(header, bg=BORDER, height=1).place(relx=0, rely=1, relwidth=1, y=-1)

    def _sync_batch_options(self) -> None:
        ready = bool(self.files and self.column_specs) and not self.payroll_mode
        has_key = ready and bool(self.group_keys)
        if not ready:
            self.var_remove_identical.set(False)
            self.var_group_enabled.set(False)
        busy = self.btn_preview.instate(["disabled"])
        active = has_key and not busy
        self.group_button.configure(state="normal" if active else "disabled")
        self.group_key_box.configure(
            state="readonly" if active and self.var_group_enabled.get() else "disabled")
        self.group_settings_button.configure(state="normal" if active else "disabled")
        self.identical_button.configure(state="normal" if ready and not busy else "disabled")
        if self.payroll_mode:
            hint = "表四按年度汇总，自动核对同月重复"
        elif not ready:
            hint = "添加文件并确认输出列后可选"
        elif self.var_group_enabled.get():
            keys = "＋".join(f"「{key}」" for key in self.group_keys)
            if self.var_remove_identical.get():
                hint = f"先清洗相同明细，再按{keys}分组"
            elif self.group_aggs:
                hint = f"按{keys}分组，已自定义 {len(self.group_aggs)} 列的聚合方式"
            else:
                hint = f"按{keys}分组：数值相加，文本保留不同内容"
        elif self.var_remove_identical.get():
            hint = "业务列完全相同只留一条，不看标题年月"
        elif self.var_dedupe.get():
            hint = "按模板去重，勾选上方任一项可替代"
        else:
            hint = "逐行保留明细，清空文件后重置选项"
        self.batch_hint.configure(text=shorten(hint, 40))

    def _batch_options_changed(self) -> None:
        refresh = bool(self.preview_columns) and self.notebook.select() == str(self.tab_preview)
        self._sync_batch_options()
        self._clear_result()
        if refresh:
            self.start_preview()
        else:
            self.set_status("本次合并方式已更新，请预览核对。")

    def _group_key_selected(self, _event=None) -> None:
        picked = self.var_group_key.get()
        if picked and picked != (self.group_keys[0] if self.group_keys else ""):
            # 顶部下拉框是单列快捷选择；多列组合在「高级汇总设置」里勾选。
            self.group_keys = [picked]
            self.group_notice = ""
            self._sync_group_controls()
            self._batch_options_changed()

    def _sync_group_controls(self) -> None:
        """列变化后刷新可选字段；失效的依据列和聚合方式恢复默认并提示。"""
        fields = [spec.field for spec in self.column_specs]
        kept = [key for key in self.group_keys if key in fields]
        dropped = [key for key in self.group_keys if key not in fields]
        if not kept and fields:
            kept = [engine.default_group_key(self.column_specs)]
        if dropped:
            self._note_group_change(f"汇总依据列「{'、'.join(dropped)}」已不在输出列里，"
                                    f"已改为「{kept[0] if kept else '无'}」，请检查字段映射。")
        self.group_keys = kept
        allowed = {spec.field: allowed_aggregations(spec.type) for spec in self.column_specs}
        for name in list(self.group_aggs):
            if name not in allowed or self.group_aggs[name] not in allowed[name]:
                del self.group_aggs[name]
                self._note_group_change(f"「{name}」的聚合方式已不可用，已恢复默认。")
        self.group_key_box.configure(values=fields)
        self.var_group_key.set(kept[0] if kept else "")
        self.group_more.configure(text=f"＋{len(kept) - 1} 列" if len(kept) > 1 else "")

    def _note_group_change(self, message: str) -> None:
        """依据列或聚合方式被自动调整时，同时写日志、状态栏和预览说明。"""
        self.group_notice = f"{self.group_notice}；{message}" if self.group_notice else message
        self.log("warn", message)
        self.set_status(message)

    def _show_group_settings(self) -> None:
        dialog = self._open_group_dialog()
        if dialog is not None:
            self.wait_window(dialog)

    def _open_group_dialog(self) -> tk.Toplevel | None:
        """高级汇总设置：勾选一个或多个依据列，并为其余列选择聚合方式。"""
        if not self.column_specs:
            return None
        dialog = tk.Toplevel(self)
        dialog.title("高级汇总设置")
        dialog.transient(self)
        dialog.configure(bg=CARD)
        tk.Label(dialog, bg=CARD, fg=TEXT, font=FONT, justify="left", anchor="w",
                 text="勾选作为汇总依据的列，可多选；只有这些列都相同的明细才合并。\n"
                      "其余列选择聚合方式。默认与旧版一致：数字相加，文本保留不同内容，序号重新编号。").pack(
            fill="x", padx=16, pady=(14, 8))
        body = tk.Frame(dialog, bg=CARD)
        body.pack(fill="both", expand=True, padx=(16, 8), pady=(0, 8))
        canvas = tk.Canvas(body, bg=CARD, highlightthickness=0, height=200)
        canvas.pack(side="left", fill="both", expand=True)
        scroll = ttk.Scrollbar(body, orient="vertical", command=canvas.yview)
        inner = tk.Frame(canvas, bg=CARD)
        canvas.create_window((0, 0), window=inner, anchor="nw")
        inner.bind("<Configure>", lambda _event: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.configure(yscrollcommand=scroll.set)
        dialog.bind("<MouseWheel>", lambda event: canvas.yview_scroll(-int(event.delta / 120), "units"))
        reverse = {label: code for code, label in AGGREGATION_LABELS.items()}
        entries = []
        for row, spec in enumerate(self.column_specs):
            is_key = tk.BooleanVar(value=spec.field in self.group_keys)
            ttk.Checkbutton(inner, text=spec.field, variable=is_key).grid(
                row=row, column=0, sticky="w", pady=3)
            tk.Label(inner, text=TYPE_LABELS.get(spec.type, spec.type), bg=CARD, fg=MUTED,
                     font=FONT_SMALL).grid(row=row, column=1, sticky="w", padx=(12, 0))
            default = engine.default_aggregation(spec)
            methods = allowed_aggregations(spec.type)
            current = self.group_aggs.get(spec.field, default)
            box = ttk.Combobox(inner, state="readonly", width=12,
                               values=[AGGREGATION_LABELS[method] for method in methods])
            box.set(AGGREGATION_LABELS[current if current in methods else default])
            box.grid(row=row, column=2, sticky="w", padx=(12, 0))
            entries.append((spec, is_key, box, default))
        inner.grid_columnconfigure(0, weight=1)

        def refresh(*_args) -> None:
            for spec, is_key, box, default in entries:
                if is_key.get():
                    box.configure(state="disabled")
                    box.set("分组依据")
                elif default == "renumber":
                    box.configure(state="disabled")
                    box.set("重新编号")
                else:
                    box.configure(state="readonly")
                    if box.get() not in reverse:
                        box.set(AGGREGATION_LABELS[default])

        for _spec, is_key, _box, _default in entries:
            is_key.trace_add("write", refresh)
        refresh()

        def reset() -> None:
            for spec, is_key, box, default in entries:
                if not is_key.get() and default != "renumber":
                    box.set(AGGREGATION_LABELS[default])

        def apply() -> None:
            keys = [spec.field for spec, is_key, _box, _default in entries if is_key.get()]
            if not keys:
                messagebox.showwarning("请选择汇总依据", "请至少勾选一列作为汇总依据。", parent=dialog)
                return
            aggregations = {}
            for spec, is_key, box, default in entries:
                if spec.field in keys or default == "renumber":
                    continue
                method = reverse.get(box.get(), default)
                if method != default:
                    aggregations[spec.field] = method
            self.group_keys = keys
            self.group_aggs = aggregations
            self.group_notice = ""
            dialog.destroy()
            self._sync_group_controls()
            self._batch_options_changed()

        bar = tk.Frame(dialog, bg=CARD)
        bar.pack(fill="x", padx=16, pady=(0, 14))
        ttk.Button(bar, text="恢复默认聚合", style="Small.TButton", command=reset).pack(side="left")
        ttk.Button(bar, text="取消", style="Small.TButton", command=dialog.destroy).pack(side="right")
        ttk.Button(bar, text="确定", style="Small.TButton", command=apply).pack(side="right", padx=(0, 8))
        dialog.entries = entries
        dialog.apply = apply
        # 按实际排版后的高度决定是否需要滚动条，避免高分屏下最后几行被裁掉。
        dialog.update_idletasks()
        content_height = inner.winfo_reqheight() + 4
        canvas.configure(width=max(520, inner.winfo_reqwidth() + 4), height=min(430, content_height))
        if content_height > 430:
            scroll.pack(side="right", fill="y")
        dialog.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dialog.winfo_reqwidth()) // 2
        y = self.winfo_rooty() + max(0, (self.winfo_height() - dialog.winfo_reqheight()) // 2)
        dialog.geometry(f"+{max(0, x)}+{max(0, y)}")
        dialog.grab_set()
        return dialog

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
        frame.grid_rowconfigure(2, weight=1)
        frame.grid_columnconfigure(0, weight=1)

        bar = tk.Frame(frame, bg=CARD)
        bar.grid(row=0, column=0, sticky="ew", padx=16, pady=(10, 8))
        tk.Label(bar, text="模板名称", bg=CARD, fg=MUTED, font=FONT_SMALL).pack(side="left")
        self.var_profile_name = tk.StringVar()
        ttk.Entry(bar, textvariable=self.var_profile_name, width=20).pack(side="left", padx=(6, 10))
        for text, command in (("打开", self.open_template), ("保存", self.save_template),
                              ("另存为", self.save_template_as), ("查找历史模板", self.find_history_template)):
            ttk.Button(bar, text=text, width=-5, style="Small.TButton", command=command).pack(side="left", padx=3)
        ttk.Button(bar, text="参数说明", width=-6, style="Small.TButton",
                   command=self._show_template_help).pack(side="right")
        self.template_path_label = tk.Label(bar, text="未保存", bg=CARD, fg=MUTED, font=FONT_SMALL, anchor="e")
        self.template_path_label.pack(side="right", fill="x", expand=True, padx=10)

        self.source_panel = tk.Frame(frame, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        self.source_panel.grid(row=1, column=0, sticky="ew", padx=16)
        self._build_source_settings(self.source_panel)
        self.template_editor = tk.Frame(frame, bg=CARD)
        self.template_editor.grid(row=2, column=0, sticky="nsew", padx=16, pady=(10, 10))
        self.template_editor.grid_rowconfigure(1, weight=1)
        self.template_editor.grid_columnconfigure(0, weight=1)
        self._build_column_editor(self.template_editor)

        self.annual_panel = tk.Frame(frame, bg=BG)
        self.annual_panel.grid(row=1, column=0, rowspan=2, sticky="nsew", padx=16, pady=(0, 12))
        tk.Label(self.annual_panel, text="表四  ·  教师工资年度汇总", bg=BG, fg=PRIMARY_DARK,
                 font=FONT_TITLE).pack(anchor="w", padx=24, pady=(24, 10))
        tk.Label(self.annual_panel, bg=BG, fg=TEXT, font=FONT, justify="left",
                 text="已使用表四的固定格式，无需填写表头行列。请在「原表预览」核对单位、年月和姓名。\n\n"
                      "同单位、同姓名、同年份的工资按月累加。同月明细完全相同只计一次，明细不同会暂停并提示核对。\n\n"
                      "点右上角「预览前 50 行」查看年度结果。如需换表，返回「选择文件」切换工作表。").pack(
                          anchor="w", padx=24, pady=12)
        ttk.Button(self.annual_panel, text="查看原表", command=lambda: self.notebook.select(
            self.tab_source_preview)).pack(anchor="w", padx=24)
        self.annual_panel.grid_remove()

        # Keep the less frequently used settings available without crowding the reading range.
        self.options = tk.Toplevel(self)
        self.options.withdraw()
        self.options.title("合并选项")
        self.options.configure(bg=CARD)
        self.options.protocol("WM_DELETE_WINDOW", self._close_options)
        self.options.bind("<Escape>", lambda _event: self._close_options())
        self.option_pages = ttk.Notebook(self.options, width=min(round(self.winfo_fpixels("360p")),
                                                                 self.winfo_screenwidth() - 80))
        self.option_pages.pack(fill="both", expand=True, padx=12, pady=(8, 0))
        for title, build in (("数据清洗", self._build_clean_settings), ("输出设置", self._build_output_settings),
                             ("高级读取", self._build_advanced_settings)):
            pane = tk.Frame(self.option_pages, bg=CARD)
            self.option_pages.add(pane, text=title)
            build(pane)
        ttk.Button(self.options, text="完成", command=self._close_options).pack(anchor="e", padx=12, pady=10)
        self.var_header_depth.trace_add("write", self._set_header_end)
        self.var_header_row.trace_add("write", self._set_header_end)
        self.var_header_end.trace_add("write", self._set_header_depth)
        self.var_data_end.trace_add("write", self._end_row_changed)
        for var in (self.var_sheets, self.var_header_end, self.var_start_column, self.var_end_column,
                    self.var_skip_rows, self.var_stop_column, self.var_include_hidden, self.var_data_start,
                    self.var_skip_columns, self.var_stop_text, self.var_blank_count, self.var_end_mode,
                    self.var_skip_hidden_rows, self.var_skip_hidden_columns, self.var_skip_empty_columns,
                    self.var_drop_empty):
            var.trace_add("write", self._update_range_hint)

    def _show_options(self, page: int) -> None:
        self.option_pages.select(page)
        self.options.transient(self)
        self.options.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - self.options.winfo_reqwidth()) // 2
        y = self.winfo_rooty() + max(0, (self.winfo_height() - self.options.winfo_reqheight()) // 2)
        y = min(y, self.winfo_screenheight() - self.options.winfo_reqheight() - 82)
        self.options.geometry(f"+{max(0, x)}+{max(0, y)}")
        self.options.deiconify()
        self.options.grab_set()
        self.option_pages.focus_set()

    def _close_options(self) -> None:
        if self.var_end_mode.get() == END_MODES["row"] and not self.var_data_end.get().strip():
            self.var_end_mode.set(END_MODES["auto"])
        self.options.grab_release()
        self.options.withdraw()
        self._update_range_hint()

    def _show_template_help(self, section: str = "模板操作") -> None:
        dialog = tk.Toplevel(self)
        dialog.title("格式模板参数说明")
        dialog.transient(self)
        dialog.geometry(f"{min(round(self.winfo_fpixels('650p')), self.winfo_screenwidth() - 40)}x"
                        f"{min(round(self.winfo_fpixels('375p')), self.winfo_screenheight() - 100)}")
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
        if self.options.winfo_viewable():
            dialog.transient(self.options)
            dialog.bind("<Destroy>", lambda e: self.options.grab_set() if e.widget == dialog else None)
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
                   command=lambda: self._show_template_help(title if title in TEMPLATE_HELP else "读取设置")).pack(side="right")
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
        top = tk.Frame(parent, bg=BG)
        top.pack(fill="x")
        tk.Label(top, text="读取范围", bg=BG, fg=TEXT, font=FONT_BOLD).pack(side="left", padx=(12, 8))
        ttk.Button(top, text="说明", style="Small.TButton", width=-4,
                   command=lambda: self._show_template_help("读取设置")).pack(side="left", pady=5)
        for page, title in ((1, "输出设置…"), (0, "数据清洗…"), (2, "高级读取…")):
            ttk.Button(top, text=title, style="Small.TButton",
                       command=lambda p=page: self._show_options(p)).pack(side="right", padx=(0, 8))
        self.template_intro = tk.Label(top, text=TEMPLATE_INTRO, bg=BG, fg=MUTED,
                                       font=FONT_SMALL, anchor="w")
        self.template_intro.pack(side="left", fill="x", expand=True, padx=12)

        self.var_header_row = tk.StringVar(value="1")
        self.var_header_depth = tk.StringVar(value="1")
        self.var_header_end = tk.StringVar(value="1")
        self.var_data_start = tk.StringVar()
        self.var_data_end = tk.StringVar()
        self.var_end_mode = tk.StringVar(value=END_MODES["auto"])
        self.var_skip_columns = tk.StringVar()
        self.var_skip_hidden_rows = tk.BooleanVar()
        self.var_skip_hidden_columns = tk.BooleanVar()
        self.var_skip_empty_columns = tk.BooleanVar(value=True)
        self.var_stop_text = tk.StringVar(value=SourceRule().stop_text)
        self.var_blank_count = tk.StringVar(value="2")
        self.var_start_column = tk.StringVar(value="A")
        self.var_end_column = tk.StringVar()
        self.var_sheets = tk.StringVar(value=ALL_SHEETS)
        self.var_skip_rows = tk.StringVar()
        self.var_stop_column = tk.StringVar()
        self.var_include_hidden = tk.BooleanVar(value=False)
        inner = tk.Frame(parent, bg=CARD)
        inner.pack(fill="x", padx=12, pady=(8, 6))
        inner.columnconfigure(1, weight=1)
        inner.columnconfigure(3, weight=1)
        inner.columnconfigure(5, weight=1)
        labels = ("工作表", "表头起始行", "表头结束行", "结束方式", "数据起始行", "数据结束行",
                  "起始列", "结束列")
        self.sheet_entry = ttk.Combobox(inner, textvariable=self.var_sheets, width=12, font=FONT_SMALL,
                                        values=[ALL_SHEETS], postcommand=self._list_sheets)
        mode = ttk.Combobox(inner, values=list(END_MODES.values()), textvariable=self.var_end_mode,
                            state="readonly", width=13, font=FONT_SMALL)
        mode.bind("<<ComboboxSelected>>", self._choose_end_mode)
        fields = (self.sheet_entry,
                  ttk.Spinbox(inner, from_=1, to=1048576, width=5, textvariable=self.var_header_row),
                  ttk.Spinbox(inner, from_=1, to=1048576, width=5, textvariable=self.var_header_end),
                  mode, ttk.Entry(inner, width=6, textvariable=self.var_data_start),
                  ttk.Entry(inner, width=6, textvariable=self.var_data_end),
                  ttk.Entry(inner, width=6, textvariable=self.var_start_column),
                  ttk.Entry(inner, width=6, textvariable=self.var_end_column))
        for index, (label, widget) in enumerate(zip(labels, fields)):
            row, col = divmod(index, 3)
            tk.Label(inner, text=label, bg=CARD, fg=MUTED, font=FONT_SMALL).grid(
                row=row, column=col * 2, sticky="w", pady=4)
            widget.grid(row=row, column=col * 2 + 1, sticky="ew", padx=(6, 16), pady=4)
        ttk.Button(inner, text="恢复默认范围", style="Small.TButton", command=self._reset_range).grid(
            row=2, column=4, columnspan=2, sticky="ew", padx=(0, 16))

        actions = tk.Frame(inner, bg="#EFF6FF")
        actions.grid(row=0, column=6, rowspan=3, sticky="nsew", padx=(4, 0))
        self.range_hint = tk.Label(actions, bg="#EFF6FF", fg=PRIMARY_DARK, font=(FONT_FAMILY, 10, "bold"),
                                   anchor="w", justify="left", width=30)
        self.range_hint.pack(fill="x", expand=True, padx=12, pady=(6, 4))
        buttons = tk.Frame(actions, bg="#EFF6FF")
        buttons.pack(fill="x", padx=10, pady=(0, 8))
        ttk.Button(buttons, text="原表框选", width=-8, style="Small.TButton",
                   command=lambda: self.notebook.select(self.tab_source_preview)).pack(side="left")
        ttk.Button(buttons, text="自动识别", width=-7, style="Small.TButton",
                   command=self.autodetect_columns).pack(side="left", padx=6)
        ttk.Button(buttons, text="按范围生成", width=-8, style="Primary.Small.TButton",
                   command=lambda: self.autodetect_columns(manual=True)).pack(side="left")
        self.range_note = tk.Label(parent, bg=CARD, fg=MUTED, anchor="w", font=FONT_SMALL, justify="left")
        self.range_note.bind("<Configure>", lambda e: self.range_note.configure(wraplength=max(80, e.width - 8)))
        self.range_note.pack(fill="x", padx=12, pady=(0, 8))


    def _build_advanced_settings(self, parent: tk.Misc) -> None:
        inner = self._card(parent, "按原表行号和列字母跳过")
        inner.columnconfigure(1, weight=1)
        for row, (label, var) in enumerate((("跳过行", self.var_skip_rows), ("跳过列", self.var_skip_columns))):
            tk.Label(inner, text=label, font=FONT_SMALL, bg=CARD, fg=MUTED).grid(row=row, column=0, sticky="w")
            ttk.Entry(inner, textvariable=var).grid(row=row, column=1, sticky="ew", padx=6, pady=3)
        tk.Label(inner, text="行可填 8,12,15-20，列可填 D,G,J-M。留空则全部保留。",
                 bg=CARD, font=FONT_SMALL, fg=MUTED).grid(row=2, columnspan=2, sticky="w")
        checks = tk.Frame(inner, bg=CARD)
        checks.grid(row=3, columnspan=2, sticky="w", pady=5)
        for i, (label, var) in enumerate((("跳过隐藏行", self.var_skip_hidden_rows),
                                          ("跳过隐藏列", self.var_skip_hidden_columns),
                                          ("跳过空白表头列", self.var_skip_empty_columns),
                                          ("包含隐藏工作表", self.var_include_hidden),
                                          ("删除空行", self.var_drop_empty))):
            ttk.Checkbutton(checks, text=label, variable=var).grid(row=i // 2, column=i % 2, sticky="w", padx=4)
        end = self._card(parent, "每张表分别判断结束位置")
        end.columnconfigure(1, weight=1)
        mode = ttk.Combobox(end, values=list(END_MODES.values()), textvariable=self.var_end_mode, state="readonly")
        mode.grid(row=0, columnspan=2, sticky="ew", pady=4)
        mode.bind("<<ComboboxSelected>>", self._choose_end_mode)
        self.stop_fields = {}
        self.stop_labels = {}
        for i, (key, label, var) in enumerate((("row", "数据结束行（含）", self.var_data_end),
                                                ("text", "行内文字开头", self.var_stop_text),
                                                ("blank", "连续空行数", self.var_blank_count),
                                                ("serial", "序号列的列名", self.var_stop_column)), 1):
            self.stop_labels[key] = tk.Label(end, text=label, bg=CARD, font=FONT_SMALL, fg=MUTED)
            self.stop_labels[key].grid(row=i, column=0, sticky="w")
            entry = ttk.Entry(end, textvariable=var)
            entry.grid(row=i, column=1, sticky="ew", padx=6, pady=2)
            self.stop_fields[key] = entry
        self.end_tip = tk.Label(end, bg=CARD, font=FONT_SMALL, fg=PRIMARY_DARK, justify="left", anchor="w",
                                wraplength=self.winfo_fpixels("280p"))
        self.end_tip.grid(row=5, columnspan=2, sticky="ew", pady=4)

    def _choose_end_mode(self, event) -> None:
        mode = self.var_end_mode.get()
        if mode != END_MODES["row"]:
            self.var_data_end.set("")
        if mode in (END_MODES["text"], END_MODES["blank"], END_MODES["serial"]) and event.widget.winfo_toplevel() == self:
            self._show_options(2)

    def _end_row_changed(self, *_args) -> None:
        if self.var_data_end.get().strip():
            self.var_end_mode.set(END_MODES["row"])
        elif self.var_end_mode.get() == END_MODES["row"] and self.focus_get() != self.stop_fields["row"]:
            self.var_end_mode.set(END_MODES["auto"])
        else:
            self._update_range_hint()

    def _set_header_end(self, *_args) -> None:
        start, depth = self.var_header_row.get(), self.var_header_depth.get()
        if start.isdecimal() and depth.isdecimal() and max(len(start), len(depth)) <= 7:
            self.var_header_end.set(str(int(start) + int(depth) - 1))
        else:
            self._update_range_hint()

    def _set_header_depth(self, *_args) -> None:
        start, end = self.var_header_row.get(), self.var_header_end.get()
        if start.isdecimal() and end.isdecimal() and max(len(start), len(end)) <= 7 and int(end) >= int(start):
            self.var_header_depth.set(str(int(end) - int(start) + 1))

    def _reset_range(self) -> None:
        self._apply_range(SourceRule())
        self.var_drop_empty.set(True)
        self.set_status("已恢复当前工作表的默认范围。点「自动识别」重新生成列定义。")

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

        ttk.Checkbutton(inner, text="跨文件去重", variable=self.var_dedupe, command=self._batch_options_changed).grid(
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
                 bg=CARD, fg=MUTED, font=FONT_SMALL, justify="left", wraplength=self.winfo_fpixels("282p")).grid(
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
                 wraplength=self.winfo_fpixels("282p")).grid(row=4, column=0, columnspan=4, sticky="w", pady=(2, 0))

    def _build_column_editor(self, parent: tk.Misc) -> None:
        bar = tk.Frame(parent, bg=CARD)
        bar.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.column_label = tk.Label(bar, text="输出列", bg=CARD, fg=TEXT, font=FONT_BOLD)
        self.column_label.pack(side="left")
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
        xscroll = ttk.Scrollbar(wrapper, orient="horizontal", command=self.column_tree.xview)
        self.column_tree.configure(yscrollcommand=scroll.set, xscrollcommand=xscroll.set)
        self.column_tree.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")

        CellEditor(self.column_tree, self._on_column_edit,
                   options={"type": [TYPE_LABELS[t] for t in COLUMN_TYPES]},
                   skip={"required"})
        self.column_tree.bind("<Button-1>", self._toggle_required_on_click, add="+")

        tk.Label(parent, text="双击可改列名和类型。多个别名用分号隔开。勾选「必需」后，缺少该列的表会被跳过。",
                 bg=CARD, fg=MUTED, font=FONT_SMALL, anchor="w", justify="left",
                 wraplength=self.winfo_fpixels("630p")).grid(row=2, column=0, sticky="w", pady=(6, 0))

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
        ttk.Button(bar, text="返回格式模板", style="Small.TButton",
                   command=lambda: self.notebook.select(self.tab_template)).pack(side="right")
        guide = ttk.Frame(frame, style="Card.TFrame")
        guide.grid(row=1, column=0, sticky="ew", padx=16, pady=(0, 8))
        self.source_use_data = ttk.Button(guide, text="设为数据区", style="Small.TButton",
                                          command=self._use_source_data, state="disabled")
        self.source_use_data.pack(side="right", padx=(8, 0))
        self.source_use_rows = ttk.Button(guide, text="设为表头", style="Primary.Small.TButton",
                                          command=self._use_source_rows, state="disabled")
        self.source_use_rows.pack(side="right", padx=(10, 0))
        self.source_preview_info = ttk.Label(guide, text="请先添加要预览的文件。", style="CardMuted.TLabel")
        self.source_preview_info.pack(side="left", fill="x", expand=True)

        wrapper = ttk.Frame(frame, style="Card.TFrame")
        wrapper.grid(row=2, column=0, sticky="nsew", padx=16, pady=(0, 14))
        wrapper.grid_rowconfigure(0, weight=1)
        wrapper.grid_columnconfigure(0, weight=1)
        self.source_preview_tree = ttk.Treeview(wrapper, show="tree headings", selectmode="extended")
        self.source_preview_tree.tag_configure("header", background="#E0F2FE", foreground=PRIMARY_DARK,
                                               font=FONT_BOLD)
        self.source_preview_tree.heading("#0", text="行号")
        self.source_preview_tree.column("#0", width=round(self.winfo_fpixels("38p")), stretch=False, anchor="center")
        yscroll = ttk.Scrollbar(wrapper, orient="vertical", command=self.source_preview_tree.yview)
        xscroll = ttk.Scrollbar(wrapper, orient="horizontal", command=self.source_preview_tree.xview)
        tree = self.source_preview_tree
        self._source_anchor: tuple[int, int, int, int] | None = None
        self._source_box: tuple[int, int, int, int] | None = None
        self._source_scroll_job: str | None = None
        # Tk 8.6 只能高亮整行，用四条边线标出单元格范围，保留原表文字和表头底色。
        self._source_edges = [tk.Frame(tree, bg=PRIMARY) for _ in range(4)]

        def scroll(scrollbar, first, last):
            scrollbar.set(first, last)
            self._draw_source_box()

        tree.configure(yscrollcommand=lambda a, b: scroll(yscroll, a, b),
                       xscrollcommand=lambda a, b: scroll(xscroll, a, b))
        tree.bind("<ButtonPress-1>", self._source_press)
        tree.bind("<B1-Motion>", self._source_drag)
        tree.bind("<ButtonRelease-1>", self._source_release)
        for event in ("<Escape>", "<Up>", "<Down>", "<space>", "<Unmap>"):
            tree.bind(event, self._reset_source_box)
        tree.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")

    def _source_hint(self) -> None:
        if self.payroll_mode:
            hint = "表四按固定格式年度汇总，换表请回到「选择文件」。"
        elif self._source_box:
            top, left, bottom, right = self._source_box
            hint = (f"已框选 {column_letter(left - 1)}{top}:{column_letter(right - 1)}{bottom}"
                    f"（{bottom - top + 1} 行 × {right - left + 1} 列）。设为数据区会固定结束行。")
        else:
            hint = "拖动框选单元格。单击选整行，Shift / Ctrl 可多选。浅蓝为表头。"
        self.source_preview_info.configure(
            text=f"最多显示前 {engine.SOURCE_PREVIEW_ROWS} 行 × {engine.SOURCE_PREVIEW_COLUMNS} 列。{hint}")

    def _draw_source_box(self) -> None:
        if not self._source_box:
            return
        tree = self.source_preview_tree
        top, left, bottom, right = self._source_box
        first = max(top, 1 + round(tree.yview()[0] * len(tree.get_children())))
        box = tree.bbox(str(first), f"#{left}") if first <= bottom else None
        if not box:
            for edge in self._source_edges:
                edge.place_forget()
            return
        x, y, _, row_height = box
        last_x, _, width, _ = tree.bbox(str(first), f"#{right}")
        w = last_x + width - x
        h = (bottom - first + 1) * row_height
        for edge, (dx, dy, ew, eh) in zip(self._source_edges, (
                (0, 0, w, 2), (0, h - 2, w, 2), (0, 0, 2, h), (w - 2, 0, 2, h))):
            edge.place(x=x + dx, y=y + dy, width=ew, height=eh)

    def _source_release(self, _event=None) -> None:
        self._source_anchor = None
        if self._source_scroll_job:
            self.after_cancel(self._source_scroll_job)
            self._source_scroll_job = None

    def _reset_source_box(self, _event=None) -> None:
        self._source_release()
        if self._source_box:
            self._source_box = None
            for edge in self._source_edges:
                edge.place_forget()
            self._source_hint()

    def _source_press(self, event) -> None:
        self._reset_source_box()
        tree = self.source_preview_tree
        # 保留 Treeview 自带的单击、Shift 连选和 Ctrl 加选整行。
        if self.payroll_mode or event.state & 0x0005 or tree.identify_region(event.x, event.y) != "cell":
            return
        self._source_anchor = (int(tree.identify_row(event.y)), int(tree.identify_column(event.x)[1:]),
                               event.x, event.y)

    def _source_drag(self, event) -> None:
        if not self._source_anchor:
            return
        tree = self.source_preview_tree
        origin_row, origin_col, x, y = self._source_anchor
        if not self._source_box and max(abs(x - event.x), abs(y - event.y)) < 4:
            return
        if self._source_scroll_job:
            self.after_cancel(self._source_scroll_job)
            self._source_scroll_job = None
        # 拖到边缘时连续滚动，便于框选超出当前窗口的列或行。
        width, height = tree.winfo_width(), tree.winfo_height()
        x1, x2 = tree.xview()
        y1, y2 = tree.yview()
        dx = -1 if event.x <= 2 and x1 > 0 else 1 if event.x >= width - 3 and x2 < 1 else 0
        dy = -1 if event.y <= 2 and y1 > 0 else 1 if event.y >= height - 3 and y2 < 1 else 0
        if dx:
            tree.xview_scroll(dx * round(self.winfo_fpixels("36p")), "units")
        if dy:
            tree.yview_scroll(dy, "units")
        count = len(tree.get_children())
        first = 1 + round(tree.yview()[0] * count)
        row = tree.identify_row(min(event.y, height - 3))
        col = tree.identify_column(max(2, min(event.x, width - 3)))
        end_row = max(first, int(row)) if row else (first if event.y <= tree.bbox(str(first))[1] else count)
        end_col = int(col[1:]) if col else len(tree["columns"])
        top, bottom = sorted((origin_row, end_row))
        left, right = sorted((origin_col, max(1, end_col)))
        if self._source_box != (top, left, bottom, right):
            tree.selection_remove(*tree.selection())
            self._source_box = (top, left, bottom, right)
            self._draw_source_box()
            self._source_hint()
        if dx or dy:
            # 等表格重绘完成再计时，避免大表在慢速设备上积压滚动事件。
            def schedule_scroll():
                self._source_scroll_job = self.after(80, self._source_drag, event)

            self._source_scroll_job = self.after_idle(schedule_scroll)

    def _use_source_rows(self) -> None:
        self._apply_source_selection(data=False)

    def _use_source_data(self) -> None:
        self._apply_source_selection(data=True)

    def _apply_source_selection(self, *, data: bool) -> None:
        if self.payroll_mode:
            return
        if self._source_box:
            top, left, bottom, right = self._source_box
        else:
            rows = sorted(int(item) for item in self.source_preview_tree.selection())
            if not rows or rows[-1] - rows[0] + 1 != len(rows):
                messagebox.showinfo("请选择连续的行", "拖动框选单元格，或单击起始行后按住 Shift 点击结束行。")
                return
            top, bottom = rows[0], rows[-1]
        if data:
            last_header = self.var_header_end.get().strip()
            if not last_header.isdecimal() or len(last_header) > 7 or not 1 <= int(last_header) < top:
                messagebox.showinfo("请检查数据起始行", "数据区需在表头下方。请先设好表头，再框选数据。")
                return
            self.var_data_start.set(str(top))
            self.var_data_end.set(str(bottom))
        else:
            self.var_header_row.set(str(top))
            self.var_header_end.set(str(bottom))
        if self._source_box:
            self.var_start_column.set(column_letter(left - 1))
            self.var_end_column.set(column_letter(right - 1))
        name = self.source_preview_sheet.get()
        if name and name != "(CSV)":
            self.var_sheets.set(name)
        message = f"已设置{'数据区' if data else '表头'}第 {top} 至 {bottom} 行。核对范围后点「按范围生成」。"
        self.template_intro.configure(text=message, fg=PRIMARY_DARK)
        if self._source_box and not data:
            self._reset_source_box()
            self._mark_source_header()
            self.set_status("已设置表头。可继续框选数据区，或返回格式模板按范围生成。")
        else:
            self.notebook.select(self.tab_template)
            self.set_status(message)

    def _mark_source_header(self) -> None:
        tree = self.source_preview_tree
        state = "disabled" if self.payroll_mode or not tree.get_children() else "normal"
        self.source_use_rows.configure(state=state)
        self.source_use_data.configure(state=state)
        try:
            header, depth, start, end, _ = self._read_range()
        except ValueError:
            header, depth, start, end = 0, 0, 1, None
        if self.payroll_mode:
            header, depth = 2, 4
        for item in tree.get_children():
            tree.item(item, tags=("header",) if header <= int(item) < header + depth else ())
        for i, col in enumerate(tree["columns"], 1):
            tree.heading(col, text=col if i >= start and (end is None or i <= end) else f"{col}  ·  范围外")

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

        sheets = self._sheet_filter()
        if self.payroll_mode and self.payroll_sheet:
            patterns = (self.payroll_sheet,)
        else:
            patterns = tuple(sheets) if isinstance(sheets, list) else ()
        scope = (patterns, self.var_include_hidden.get())
        if scope != self.source_preview_scope:
            self.source_preview_scope = scope
            self.source_preview_override = ""
        path = files[self.source_preview_file.current()]
        request = (path, patterns, self.source_preview_override, self.var_include_hidden.get())
        if not force and request == self.source_preview_loaded:
            self._mark_source_header()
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
        self._reset_source_box()
        self.source_use_rows.configure(state="disabled")
        self.source_use_data.configure(state="disabled")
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
            self.source_preview_tree.insert("", "end", iid=str(i), text=str(i), values=row)
        self._mark_source_header()
        self.source_preview_tree.xview_moveto(0)
        self._source_hint()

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
            ("第一次合并", "先添加同格式文件，条数可以不同。程序会先找历史模板，再尝试自动识别。打开「格式模板」，看蓝色区域的行、列范围，再检查输出列。确认第一条数据没有丢失后再导出。"),
            ("把同类明细合并成一行", "在窗口顶部勾选「启用分组汇总」，在「汇总依据」里选一列。模板有「姓名」列时默认选它，否则选第一列。同组的数字和整数项目逐列相加，备注和来源保留不同内容。缺少依据的明细单独列出。"),
            ("多列组合和聚合方式", "点「高级汇总设置」可以勾选多个依据列，只有这些列都相同的明细才合并。还可以为每个数据列选择求和、计数、平均值、最大值、最小值、保留首个值或文本合并。依据列和聚合方式会随模板保存。"),
            ("两笔相同的数值怎么算", "例如同一个人有两行完全相同的 292，勾选「本次清洗完全相同的数据」只计 292，不勾选则汇总为 584。即使两行分别写在标题为 2026年一月 和 2026年二月 的表里，勾选后也只计 292，并在日志和状态栏标明清洗了几条标题年月不同的相同明细。如果两份表确实是两个月的真实记录，请不要勾选。"),
            ("本次选项", "清洗时比较所选业务列，忽略序号和附加来源列。两项都勾选时先清洗再汇总。勾选任一项会暂停模板里的「跨文件去重」。选项不写入模板，清空文件后重置。"),
            ("选择工资工作表", "添加原版工资工作簿后，可在文件列表上方选择要处理的工作表。表四按单位、姓名和年份汇总，并检查同月重复。"),
            ("单行和多行表头", "表头就是写列名的行，不含报表大标题。只有一行列名时，起始和结束填同一个行号。第 3 行是收入和支出，第 4 行各有金额时，起始行填 3，结束行填 4。点「按范围生成」，会得到「收入 / 金额」和「支出 / 金额」。不同层数的文件请分批。"),
            ("原表框选", "点「原表框选」，切换到目标工作表。拖动选中列名所在区域，点「设为表头」，返回格式模板点「按范围生成」。原表最多预览 30 行、48 列，超出时可手动填行号和列字母。"),
            ("各表条数不同", "只框选表头，数据结束行留空，用「自动判断」。点「设为数据区」会固定起止行和列，超出框选末行的记录会被排除。"),
            ("排除无关内容", "点「高级读取」，例如跳过行填 8,12,15-20，跳过列填 D,G,J-M。要排除表尾签字，可选「遇到指定文字停止」，填负责人签字。"),
            ("只取中间几列", "例如 A、B 是备注，H 后面是另一张表，起始列填 C、结束列填 G，再点「自动识别」。它会保留选定的列范围，重新寻找表头。也可以用数字 3 和 7。"),
            ("清洗和排版", "点「数据清洗」调整去重、跳过小计等选项。点「输出设置」调整文件名、来源列和排版。"),
            ("换一批文件", "先在「选择文件」点「清空」，再添加下一批。旧格式会自动找回已保存的模板。匹配到多份模板时，按提示选择。也可以点「格式模板 → 查找历史模板」手动搜索当前批次。"),
            ("预览并导出", "点「预览前 50 行」，核对数据后点「合并并导出」。明细预览每份最多读 50 条。分组汇总或工资年度汇总会先读取整批数据，再显示前 50 条汇总结果。"),
            ("课时费表单示例", "标题和单位占前两行时，表头选第 3 行，在「高级读取」中选「序号中断停止」，列名填「序号」。身份证号、银行账号选文本。可以用自带的课时费模板，或从样表生成后保存。"),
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
        self._sync_batch_options()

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
        self._clear_result()
        self._sync_batch_options()
        self.source_preview_loaded = None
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
        self.annual_panel.grid_remove()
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

    def _clear_result(self) -> None:
        self.result = None
        self.preview_tree.delete(*self.preview_tree.get_children())
        self.preview_tree.configure(columns=())
        self.preview_rows = []
        self.preview_columns = []
        self.preview_info.configure(text="文件或模板已更新，请重新预览。")
        self.summary_label.configure(text="")

    def _apply_profile(self, profile: MergeProfile) -> None:
        self._clear_result()
        self.group_notice = ""
        self.payroll_mode = False
        self.annual_panel.grid_remove()
        self.source_preview_override = ""
        self.template_intro.configure(text="核对下方列名和类型，确认后预览结果。" if profile.columns else TEMPLATE_INTRO,
                                      fg=MUTED)
        self.payroll_sheet = None
        self.sheet_selector.set("")
        self.profile = profile
        self.column_specs = [ColumnSpec.from_dict(c.to_dict()) for c in profile.columns]
        fields = {spec.field for spec in self.column_specs}
        self.group_keys = [key for key in profile.group.keys if key in fields]
        self.group_aggs = {name: method for name, method in profile.group.aggregations.items() if name in fields}
        self.var_profile_name.set(profile.profile_name)
        self._apply_range(profile.source)
        sheets = profile.source.sheets
        if isinstance(sheets, list):
            self.var_sheets.set(",".join(str(s) for s in sheets))
        else:
            self.var_sheets.set(ALL_SHEETS if sheets in ("all", "", None) else str(sheets))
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

    def _apply_range(self, rule: SourceRule) -> None:
        self.var_header_row.set(str(rule.header_row))
        self.var_header_depth.set(str(rule.header_depth))
        self.var_start_column.set(column_letter(rule.start_column - 1))
        self.var_end_column.set(column_letter(rule.end_column - 1) if rule.end_column else "")
        self.var_data_start.set(str(rule.data_start_row or ""))
        self.var_data_end.set(str(rule.data_end_row) if rule.end_mode == "row" else "")
        self.var_skip_rows.set(format_ranges(rule.skip_rows))
        self.var_skip_columns.set(format_ranges(rule.skip_columns, columns=True))
        self.var_stop_column.set(rule.stop_column)
        self.var_stop_text.set(rule.stop_text)
        self.var_blank_count.set(str(rule.blank_count))
        self.var_include_hidden.set(rule.include_hidden_sheets)
        self.var_skip_hidden_rows.set(rule.skip_hidden_rows)
        self.var_skip_hidden_columns.set(rule.skip_hidden_columns)
        self.var_skip_empty_columns.set(rule.skip_empty_columns)
        self.var_end_mode.set(END_MODES[rule.end_mode])

    def _list_sheets(self) -> None:
        names = ()
        for path in self.files:
            if path.suffix.lower() == ".csv":
                continue
            try:
                names = engine.list_sheet_names(path, self.var_include_hidden.get())
            except Exception as exc:
                self.log("warn", f"未读到「{path.name}」的工作表名称。{exc}")
            break
        self.sheet_entry.configure(values=[ALL_SHEETS, *names])

    def _sheet_filter(self) -> str | list[str]:
        names = self.var_sheets.get().strip()
        if not names or names.lower() in ("all", ALL_SHEETS):
            return "all"
        if names in self.sheet_entry.cget("values"):
            return [names]
        return [s.strip() for s in names.replace("，", ",").split(",") if s.strip()]

    def _read_range(self) -> tuple[int, int, int, int | None, list[int]]:
        def row_number(value: str, label: str) -> int:
            text = value.strip()
            if not text.isdecimal() or len(text) > 7 or not 1 <= int(text) <= 1048576:
                raise ValueError(f"「{label}」请填 1 到 1048576 之间的行号。")
            return int(text)

        header = row_number(self.var_header_row.get(), "表头起始行")
        depth = row_number(self.var_header_end.get(), "表头结束行") - header + 1
        if depth < 1:
            raise ValueError("表头结束行应大于或等于起始行。单行表头填相同行号。")
        start = parse_column(self.var_start_column.get().strip() or "A")
        last = self.var_end_column.get().strip()
        end = parse_column(last) if last else None
        if end is not None and start > end:
            raise ValueError("结束列在起始列左侧。请按从左到右的顺序填写，例如 C 到 G。")
        skip = parse_rows(self.var_skip_rows.get())
        if not self._sheet_filter():
            raise ValueError("请填工作表名称，留空可读取全部工作表。")
        return header, depth, start, end, skip

    def _reading_rule(self) -> SourceRule:
        header, depth, start, end, skip = self._read_range()
        mode = next(key for key, title in END_MODES.items() if title == self.var_end_mode.get())

        def number(var: tk.StringVar, label: str) -> int | None:
            value = var.get().strip()
            if not value:
                return None
            if not value.isdecimal() or len(value) > 7 or not 1 <= int(value) <= 1048576:
                raise ValueError(f"{label}应为 1 到 1048576 之间的整数。")
            return int(value)

        try:
            blank_count = number(self.var_blank_count, "连续空行数")
        except ValueError:
            if mode == "blank":
                raise
            blank_count = None
        if blank_count is None and mode != "blank":
            blank_count = SourceRule().blank_count
        rule = replace(self.profile.source, header_row=header, header_depth=depth,
                       start_column=start, end_column=end, skip_rows=skip, sheets=self._sheet_filter(),
                       skip_columns=parse_columns(self.var_skip_columns.get()),
                       include_hidden_sheets=self.var_include_hidden.get(),
                       skip_hidden_rows=self.var_skip_hidden_rows.get(),
                       skip_hidden_columns=self.var_skip_hidden_columns.get(),
                       skip_empty_columns=self.var_skip_empty_columns.get(),
                       data_start_row=number(self.var_data_start, "数据起始行"), end_mode=mode,
                       data_end_row=number(self.var_data_end, "数据结束行") if mode == "row" else None,
                       stop_column=self.var_stop_column.get().strip(), stop_text=self.var_stop_text.get().strip(),
                       blank_count=blank_count or 0)
        if rule.sheets != self.profile.source.sheets and self.profile.source.record_column:
            rule.record_column = ""
            rule.record_values = []
            rule.require_formula_results = False
        rule.validate()
        return rule

    def _update_range_hint(self, *_args) -> None:
        if self.result is not None:
            self._clear_result()
        try:
            mode = self.var_end_mode.get()
            for key, field in self.stop_fields.items():
                if END_MODES[key] == mode:
                    self.stop_labels[key].grid()
                    field.grid()
                else:
                    self.stop_labels[key].grid_remove()
                    field.grid_remove()
            self.end_tip.configure(text={
                "自动判断": "每张表按实际长度读取，适合人数不同的文件。",
                "指定结束行": "每份文件都读到这个行号，后面的数据会被排除。",
                "遇到指定文字停止": "多个词用逗号隔开。匹配到的这一行及以后都跳过。",
                "连续空行停止": "中间偶尔空一行时，可填 2 或更大。",
                "序号中断停止": "填列名，如「序号」。遇到空白或非数字就停止。",
                "读到工作表末尾": "会读入表末的合计和签字，请核对预览。",
            }[mode])
            rule = self._reading_rule()
        except ValueError as exc:
            self.range_hint.configure(text="请检查输入的行号和列号", fg=ERR_COLOR)
            self.range_note.configure(text=str(exc), fg=ERR_COLOR)
            return
        original = self.profile.source
        first = rule.first_data_row
        for row in rule.skip_rows:
            if row == first:
                first += 1
            elif row > first:
                break
        last = f"至第 {rule.data_end_row} 行" if rule.data_end_row else "起读数据"
        data_hint = f"第 {first} 行{last}"
        if rule.data_end_row and first > rule.data_end_row:
            data_hint = "范围内没有可读数据行"
        rows = str(rule.header_row) if rule.header_depth == 1 else f"{rule.header_row}–{rule.header_row + rule.header_depth - 1}"
        columns = column_letter(rule.start_column - 1) + " 至 " + (column_letter(rule.end_column - 1) if rule.end_column else "最后一列")
        self.range_hint.configure(text=f"表头第 {rows} 行   ·   {columns}\n{data_hint}", fg=PRIMARY_DARK)
        tips = []
        if rule.skip_rows:
            tips.append("跳过行 " + shorten(self.var_skip_rows.get(), 20))
        if rule.skip_columns:
            tips.append("跳过列 " + shorten(self.var_skip_columns.get(), 20))
        if rule.skip_hidden_rows or rule.skip_hidden_columns:
            tips.append("已启用隐藏行列过滤")
        if rule.data_end_row and first > rule.data_end_row:
            tips.append("指定范围内的数据行已全部跳过。")
        if rule != original:
            tips.append("范围已修改，点「按范围生成」更新列定义。")
        if not tips:
            tips.append("单行表头起止填同一行。数据起止留空，从表头下一行开始，按结束方式逐表读取。结束列留空读到最右列。")
        self.range_note.configure(text="  ·  ".join(tips), fg=WARN_COLOR if rule != original else MUTED)

    def _checked_profile(self) -> MergeProfile | None:
        try:
            return self._collect_profile()
        except ValueError as exc:
            self.notebook.select(self.tab_template)
            messagebox.showwarning("请检查读取范围", str(exc), parent=self)
            return None

    def _collect_profile(self) -> MergeProfile:
        rule = self._reading_rule()
        original = self.profile.source
        keep_layout = all(getattr(rule, key) == getattr(original, key) for key in (
            "header_row", "header_depth", "start_column", "end_column", "sheets", "include_hidden_sheets",
            "skip_columns", "skip_hidden_columns", "skip_empty_columns"))
        same_aliases = sorted(tuple(c.match) for c in self.column_specs) == sorted(
            tuple(c.match) for c in self.profile.columns)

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
                rule,
                header_signature=original.header_signature if keep_layout and same_aliases else [],
                auto_header=original.auto_header and keep_layout,
            ),
            columns=[ColumnSpec.from_dict(c.to_dict()) for c in self.column_specs],
            dedupe=DedupeRule(
                enabled=self.var_dedupe.get(),
                keys=keys,
                keep="last" if self.var_dedupe_keep.get() == "保留最后一条" else "first",
            ),
            group=GroupRule(keys=list(self.group_keys), aggregations=dict(self.group_aggs)),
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
        self._sync_group_controls()
        self._sync_batch_options()
        if self.result is not None:
            self._clear_result()
        self.column_label.configure(text=f"输出列  ·  {len(self.column_specs)} 列")
        for name, values in (("field", [c.field for c in self.column_specs]),
                             ("match", ["; ".join(c.match) for c in self.column_specs])):
            width = max((self._text_px(v) for v in values), default=0)
            self.column_tree.column(name, width=max(220, min(1200, width + 32)))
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

    def autodetect_columns(self, quiet: bool = False, *, manual: bool = False) -> None:
        if not self.files:
            if not quiet:
                messagebox.showinfo("还没有文件", "先添加一份或多份同格式表格，再生成模板。")
                self.notebook.select(self.tab_files)
            return
        profile = self._checked_profile()
        if profile is None:
            return
        rule = profile.source
        files = list(self.files)
        try:
            if manual:
                suggestions = engine.detect_header_layouts(files[0], profile, from_row=rule.header_row)
                suggested_depth = next(iter(suggestions.values()))[1]
                if suggested_depth != rule.header_depth and not messagebox.askyesno(
                    "请核对表头行数",
                    f"从第 {rule.header_row} 行开始，首张表看起来有 {suggested_depth} 行表头。"
                    f"当前填写了 {rule.header_depth} 行。\n\n选少了会把列名当成数据，选多了会漏掉数据。"
                    "\n确认仍按填写的行数生成吗？", default="no", parent=self,
                ):
                    return
            generated = engine.build_profile_from_files(
                files, sheet=rule.sheets, include_hidden_sheets=rule.include_hidden_sheets,
                header_row=rule.header_row if manual else None,
                header_depth=rule.header_depth if manual else None,
                start_column=rule.start_column, end_column=rule.end_column, source_rule=rule)
        except Exception as exc:
            self.log("warn", f"未生成模板。{exc}")
            self.set_status("未生成模板，请核对「原表预览」或在「运行日志」查看原因。")
            self.template_intro.configure(text="请核对选表和范围，表头不同的文件要分批添加。", fg=WARN_COLOR)
            self.range_note.configure(text=shorten(str(exc), 64) + "  详情见「运行日志」。", fg=ERR_COLOR)
            if not quiet:
                messagebox.showerror("未生成模板", str(exc), parent=self)
            return

        if not quiet:
            if profile.columns and profile.to_dict()["columns"] != self._template_snapshot["columns"]:
                if not messagebox.askyesno("更新列定义", "重新生成会替换你修改过的列定义。继续吗？", parent=self):
                    return
            if profile.profile_name != self.profile.profile_name:
                generated.profile_name = profile.profile_name
            if profile.columns or profile.output != self.profile.output:
                generated.output = profile.output
            generated.trim_text = profile.trim_text
            generated.drop_empty_rows = profile.drop_empty_rows
            generated.round_integers = profile.round_integers
            generated.subtotal = profile.subtotal
            if profile.dedupe.enabled or profile.dedupe != self.profile.dedupe:
                generated.dedupe = profile.dedupe

        # 重新生成列定义时保留当前选择的依据列和聚合方式，仍然有效的部分继续生效。
        generated.group = GroupRule(keys=list(self.group_keys), aggregations=dict(self.group_aggs))
        self._apply_profile(generated)
        self.template_path = None
        self.template_path_label.configure(text="新模板，未保存")
        source = generated.source
        message = (f"已核对 {len(files)} 份文件，表头从第 {source.header_row} 行起，"
                   f"共 {source.header_depth} 行，生成 {len(generated.columns)} 列。")
        self.log("ok", message + "、".join(c.field for c in generated.columns))
        self.set_status(message + "请预览结果。")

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
            labels = []
            for i, (path, profile) in enumerate(matches, start=1):
                rule = profile.source
                end = column_letter(rule.end_column - 1) if rule.end_column else "最右侧"
                labels.append(f"{i}. {profile.profile_name}（{path.name}）\n"
                              f"    第 {rule.header_row} 行起，共 {rule.header_depth} 行，"
                              f"{column_letter(rule.start_column - 1)} 至 {end}")
            choices = "\n".join(labels)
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
        try:
            current = self._collect_profile()
        except ValueError as exc:
            self.set_status(f"请在「格式模板」检查范围。{exc}")
            return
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
        self._sync_batch_options()
        if self.payroll_mode:
            self.annual_panel.grid()
            self.annual_panel.tkraise()
        self.payroll_sheet = sheet
        self.sheet_selector.set(sheet)
        self.template_path = None
        self.template_path_label.configure(text=f"已选择：{sheet}")
        self.set_status(f"已选择「{sheet}」，可以预览或导出")
        self.log("ok", f"本批选择「{sheet}」")

    def find_history_template(self) -> None:
        if not self.files:
            messagebox.showinfo("还没有文件", "请先添加要匹配模板的表格。")
            return
        profile = self._checked_profile()
        if profile is None:
            return
        matches = self._history_matches()
        for key in ("start_column", "end_column", "header_row", "header_depth", "sheets", "skip_rows",
                    "skip_columns", "skip_hidden_rows", "skip_hidden_columns", "skip_empty_columns",
                    "include_hidden_sheets", "data_start_row", "data_end_row", "end_mode", "stop_text",
                    "blank_count", "stop_column"):
            value = getattr(profile.source, key)
            if value != self._template_snapshot["source"][key]:
                matches = [(p, saved) for p, saved in matches if getattr(saved.source, key) == value]
        if matches:
            self._choose_history(matches)
        else:
            messagebox.showinfo("无匹配模板", "没有模板匹配当前批次的表头和指定范围。可点「自动识别」或手动打开已有模板。")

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
        profile = self._checked_profile()
        if profile is None:
            return
        problems = profile.validate()
        if problems:
            messagebox.showwarning("模板还有问题", "\n".join(problems))
            return
        if not profile.source.auto_header and not profile.source.header_signature and self.files:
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

    def _job_profile(self) -> MergeProfile | None:
        profile = self._checked_profile()
        if profile is None or self.payroll_mode:
            return profile
        # 本次操作会暂停按列去重。旧模板的去重键可能已被移除，不应阻止本次预览和导出。
        current = profile
        if self.var_group_enabled.get() or self.var_remove_identical.get():
            current = replace(profile, dedupe=DedupeRule(enabled=False))
        problems = current.validate()
        if problems:
            messagebox.showwarning("模板不完整", "\n".join(problems))
            self.notebook.select(self.tab_template)
            return None
        return profile

    def start_preview(self) -> None:
        if self.source_preview_task or (self.worker and self.worker.is_alive()):
            return
        profile = self._job_profile()
        if profile is None:
            return
        if not self.files:
            messagebox.showinfo("还没有文件", "请先添加要合并的表格文件。")
            return
        self._start_job("preview", profile)

    def start_export(self) -> None:
        if self.source_preview_task or (self.worker and self.worker.is_alive()):
            return
        profile = self._job_profile()
        if profile is None:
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
        remove_identical = self.var_remove_identical.get()
        group = (GroupRule(keys=list(self.group_keys), aggregations=dict(self.group_aggs))
                 if self.var_group_enabled.get() else None)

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
                        cancel=self.cancel_event, max_rows_per_file=preview_limit,
                        remove_identical=remove_identical, group=group)
                if kind == "preview" or result.cancelled:
                    self.queue.put(("preview_done", result, payroll_mode))
                elif payroll_mode:
                    self.queue.put(("writing", result.total_rows))
                    target = (out_dir or OUTPUT_DIR) / (payroll.TITLE + ".xlsx")
                    self.queue.put(("export_done", result, payroll.write(payroll_profile, result, target)))
                else:
                    if profile.source.auto_header and result.failed_files:
                        raise engine.MergeError("有文件未通过自动模板校验，已停止导出。请核对表头或分批处理。\n" +
                                                "\n".join(f"{s.path.name}  {s.error}" for s in result.stats if not s.ok)[:700])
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
            self._poll_timer = self.after(80, self._poll_queue)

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

    @staticmethod
    def _group_label(result: engine.MergeResult) -> str:
        return "＋".join(f"「{key}」" for key in result.group_keys)

    def _stats_text(self, result: engine.MergeResult) -> str:
        failed = f"　{failed_files} 个文件失败" if (failed_files := result.failed_files) else ""
        files = result.ok_files + result.failed_files
        cleaned = ""
        if result.dedup_removed or self.var_remove_identical.get():
            cleaned = f" · 清洗相同明细 {result.dedup_removed} 条"
            if result.cross_period_removed:
                cleaned += f"（{result.cross_period_removed} 条标题年月不同）"
        if result.group_count is not None:
            details = sum(s.rows_out for s in result.stats) + result.dedup_removed
            loose = f" · {result.ungrouped_count} 条缺少依据已逐条保留" if result.ungrouped_count else ""
            return (f"{files} 个文件 · {details} 条明细{cleaned}"
                    f" → 按{self._group_label(result)}分组汇总 {result.group_count} 行{loose}{failed}")
        dropped = result.total_dropped - result.dedup_removed
        tail = f" · 去掉空行/小计 {dropped} 行" if dropped else ""
        return f"{files} 个文件 → {result.total_rows} 行{tail}{cleaned}{failed}"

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
        if result.group_count is not None:
            details = sum(s.rows_out for s in result.stats) + result.dedup_removed
            limit_label = (f"整批按{self._group_label(result)}分组汇总：汇总前 {details} 条明细"
                           f" → 汇总后 {result.group_count} 行，最多显示前 50 行")
        if self.var_remove_identical.get():
            scope = "整批" if result.group_count is not None else "预览样本"
            limit_label += f"，{scope}清洗完全相同的明细 {result.dedup_removed} 条"
            if result.cross_period_removed:
                limit_label += f"（{result.cross_period_removed} 条标题年月不同）"
        if self.group_notice:
            limit_label += f"；{self.group_notice}"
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

        detail = ""
        if result.group_count is not None or self.var_remove_identical.get():
            detail = self._stats_text(result) + "\n"
        answer = messagebox.askyesno(
            "合并完成",
            f"已完成合并\n\n"
            f"全部成功的文件：{result.ok_files} 个，含失败工作表的文件：{result.failed_files} 个\n"
            f"{detail}"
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
        self.after_cancel(self._poll_timer)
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
