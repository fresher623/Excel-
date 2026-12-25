"""合并引擎：读取多个表格 → 按模板对齐列 → 清洗去重 → 输出一个 xlsx。

不依赖界面，可以单独用脚本调用（见 cli.py），也方便以后做定时批量任务。
"""

from __future__ import annotations

import csv
import datetime as dt
import fnmatch
import math
import re
import threading
import unicodedata
from copy import deepcopy
from dataclasses import dataclass, field, replace
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from functools import partial
from itertools import islice
from pathlib import Path
from xml.parsers import expat
from typing import Any, Callable, Iterable, Iterator, Sequence

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.cell.cell import ERROR_CODES
from openpyxl.reader.excel import ExcelReader
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.stylesheet import apply_stylesheet
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet._read_only import ReadOnlyWorksheet
from openpyxl.worksheet._reader import WorkSheetParser

from .profile import (AGGREGATIONS, AGGREGATION_LABELS, TYPE_LABELS, ColumnSpec, DedupeRule, GroupRule,
                       MergeProfile, SourceRule, allowed_aggregations, column_letter)

# ---------------------------------------------------------------- 常量

EXCEL_EPOCH = dt.datetime(1899, 12, 30)
SERIAL_DATE_RANGE = (20000, 80000)      # 落在 1954~2119 区间才当作 Excel 序列日期
DATE_INPUT_FORMATS = (
    "%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d",
    "%Y年%m月%d日", "%d/%m/%Y", "%m/%d/%Y",
    "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M",
)
TRUE_WORDS = {"是", "y", "yes", "true", "1", "√", "对", "有"}
FALSE_WORDS = {"否", "n", "no", "false", "0", "×", "错", "无"}
BLANK_TOKENS = {"", "-", "—", "--", "/", "N/A", "NA", "null", "NULL", "无数据"}

SOURCE_COLUMN_CHOICES = ("来源文件名", "来源工作表", "来源路径", "合并时间")
SUPPORTED_SUFFIXES = (".xlsx", ".xlsm", ".xls", ".csv")
HEADER_SCAN_ROWS = 12
SOURCE_PREVIEW_ROWS = 30
SOURCE_PREVIEW_COLUMNS = 48
SOURCE_PREVIEW_METADATA_BYTES = 16 * 1024 * 1024

LogFn = Callable[[str, str], None]            # (level, message)
ProgressFn = Callable[[int, int, str], None]  # (done, total, current_name)


class MergeError(Exception):
    """可预期的失败，消息直接展示给用户。"""


# ---------------------------------------------------------------- 文本归一化

_HEADER_STRIP_CHARS = " \t\r\n\u3000:：;；,，。.、-_/\\|*\"'`()（）[]【】{}<>《》"


def normalize_header(value: Any) -> str:
    """表头归一化：全角转半角、去空白、去标点、转小写。"""
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    text = re.sub(r"[\s\u3000]+", "", text)
    return text.strip(_HEADER_STRIP_CHARS).lower()


def is_blank(value: Any) -> bool:
    if value is None:
        return True
    return isinstance(value, str) and value.strip() == ""


# ---------------------------------------------------------------- 值转换


class CoercionStats:
    """记录类型转换失败次数，用于最后给用户提示。"""

    def __init__(self) -> None:
        self.failed: dict[str, int] = {}
        self.adjustments = 0
        self.examples: list[str] = []

    def add(self, field_name: str) -> None:
        self.failed[field_name] = self.failed.get(field_name, 0) + 1

    def summary(self) -> str:
        return "、".join(f"{k} {v} 个" for k, v in self.failed.items())


def _to_text(value: Any) -> str | None:
    if isinstance(value, str):
        return value
    if isinstance(value, bool):
        return "是" if value else "否"
    if isinstance(value, float):
        if math.isnan(value):
            return None
        if value.is_integer():
            return str(int(value))          # 订单号常被存成 100001.0
        return repr(value) if abs(value) >= 1e16 else f"{value:g}"
    if isinstance(value, dt.datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S") if value.time() != dt.time() else value.strftime("%Y-%m-%d")
    if isinstance(value, dt.date):
        return value.strftime("%Y-%m-%d")
    return str(value)


def _to_number(value: Any) -> float | None:
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, (int, float)):
        return None if isinstance(value, float) and math.isnan(value) else float(value)
    if isinstance(value, str):
        text = unicodedata.normalize("NFKC", value).strip()
        text = text.replace(",", "").replace(" ", "").replace("\u00a0", "")
        text = re.sub(r"[￥¥$€]|元", "", text)
        percent = text.endswith("%")
        if percent:
            text = text[:-1]
        if text.startswith("(") and text.endswith(")"):   # (123) 表示负数
            text = "-" + text[1:-1]
        if text in BLANK_TOKENS:
            return None
        try:
            number = float(text)
        except ValueError:
            return None
        return number / 100 if percent else number
    return None


def _to_date(value: Any) -> dt.date | None:
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        low, high = SERIAL_DATE_RANGE
        if low <= float(value) <= high:
            return (EXCEL_EPOCH + dt.timedelta(days=float(value))).date()
        return None
    if isinstance(value, str):
        text = unicodedata.normalize("NFKC", value).strip().replace(" 00:00:00", "")
        if not text:
            return None
        for fmt in DATE_INPUT_FORMATS:
            try:
                return dt.datetime.strptime(text, fmt).date()
            except ValueError:
                continue
        match = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", text)
        if match:
            try:
                return dt.date(int(match[1]), int(match[2]), int(match[3]))
            except ValueError:
                return None
    return None


def _to_datetime(value: Any) -> dt.datetime | None:
    if isinstance(value, dt.datetime):
        return value
    if isinstance(value, dt.date):
        return dt.datetime(value.year, value.month, value.day)
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        low, high = SERIAL_DATE_RANGE
        if low <= float(value) <= high:
            return EXCEL_EPOCH + dt.timedelta(days=float(value))
        return None
    if isinstance(value, str):
        text = unicodedata.normalize("NFKC", value).strip()
        for fmt in DATE_INPUT_FORMATS:
            try:
                return dt.datetime.strptime(text, fmt)
            except ValueError:
                continue
    return None


def _to_bool(value: Any) -> bool | None:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return bool(value)
    if isinstance(value, str):
        text = value.strip().lower()
        if text in TRUE_WORDS:
            return True
        if text in FALSE_WORDS:
            return False
    return None


def coerce_value(value: Any, spec: ColumnSpec, stats: CoercionStats, *, trim: bool = True,
                 round_integers: bool = False, location: str = "", preserve_serial: bool = False) -> Any:
    """把源单元格的值转成模板要求的类型，转不了就记一笔并给默认值。"""
    if isinstance(value, str):
        if spec.type != "text" or spec.normalize_text:
            value = unicodedata.normalize("NFKC", value)
        if trim and spec.trim:
            value = value.strip().strip("\u3000").strip()
        if value in BLANK_TOKENS:
            value = None
        elif preserve_serial and not re.fullmatch(r"0|[1-9]\d{0,14}", value):
            # 自动类型仅采样前 200 条，后面批次的 A001、001 等序号也应原样保留。
            return value
    elif isinstance(value, float) and math.isnan(value):
        value = None

    if value is None:
        return spec.default

    if spec.type == "text":
        return _to_text(value)

    if spec.type in ("number", "int", "percent"):
        number = _to_number(value)
        if number is None or not math.isfinite(number):
            stats.add(spec.field)
            return spec.default
        if spec.type == "int":
            if number.is_integer():
                return int(number)
            converted = int(round(number)) if round_integers else number
            stats.adjustments += 1
            if len(stats.examples) < 3:
                stats.examples.append(f"{location}「{spec.field}」{value} → {converted}")
            return converted
        return round(number, spec.decimals) if spec.decimals is not None else number

    if spec.type == "date":
        if spec.preserve_clock:
            stamp = _to_datetime(value)
            if stamp is not None and stamp.time() != dt.time():
                return stamp
        result = _to_date(value)
        if result is None:
            stats.add(spec.field)
            return spec.default
        return result

    if spec.type == "datetime":
        result = _to_datetime(value)
        if result is None:
            stats.add(spec.field)
            return spec.default
        return result

    if spec.type == "bool":
        result = _to_bool(value)
        if result is None:
            stats.add(spec.field)
            return spec.default
        return result

    return value


# ---------------------------------------------------------------- 列匹配


@dataclass
class ColumnPlan:
    """模板列 → 源表列号的映射结果。"""

    spec: ColumnSpec
    source_index: int | None = None
    source_header: str = ""

    @property
    def matched(self) -> bool:
        return self.source_index is not None


def _match_score(spec: ColumnSpec, header_norm: str) -> int:
    if not header_norm:
        return 0
    best = 0
    for order, alias in enumerate(spec.match):
        alias_norm = "".join(part if part in ("*", "?") else normalize_header(part)
                             for part in re.split(r"([*?])", alias))
        if not alias_norm:
            continue
        if alias_norm == header_norm:
            best = max(best, 1000 - order)
            continue
        if "*" in alias_norm or "?" in alias_norm:
            pattern = re.escape(alias_norm).replace(r"\*", ".*").replace(r"\?", ".")
            if re.fullmatch(pattern, header_norm):
                best = max(best, 800 - order)
                continue
    return best


def plan_columns(headers: Sequence[Any], profile: MergeProfile) -> list[ColumnPlan]:
    """按精确别名或显式通配符分配，每个源列只能用一次。"""
    norm_headers = [normalize_header(h) for h in headers]
    candidates: list[tuple[int, int, int]] = []
    for spec_index, spec in enumerate(profile.columns):
        for col_index, header_norm in enumerate(norm_headers):
            score = _match_score(spec, header_norm)
            if score:
                candidates.append((score, spec_index, col_index))
    candidates.sort(reverse=True)

    plans = [ColumnPlan(spec=spec) for spec in profile.columns]
    used: set[int] = set()
    for _, spec_index, col_index in candidates:
        plan = plans[spec_index]
        if plan.matched or col_index in used:
            continue
        plan.source_index = col_index
        plan.source_header = str(headers[col_index] or "")
        used.add(col_index)
    return plans


# ---------------------------------------------------------------- 读文件


def detect_encoding(path: Path) -> str:
    for encoding in ("utf-8-sig", "gb18030", "utf-16", "latin-1"):
        try:
            with path.open("r", encoding=encoding, newline="") as handle:
                handle.read(64 * 1024)
            return encoding
        except (UnicodeDecodeError, LookupError):
            continue
    return "utf-8"


def _iter_csv_rows(path: Path) -> Iterator[tuple[int, Sequence[Any]]]:
    encoding = detect_encoding(path)
    with path.open("r", encoding=encoding, newline="") as handle:
        sample = handle.read(8192)
        handle.seek(0)
        try:
            delimiter = csv.Sniffer().sniff(sample, delimiters=",;\t").delimiter
        except csv.Error:
            # A short sample may end inside a quoted record. Infer from its header.
            try:
                delimiter = csv.Sniffer().sniff(sample.splitlines()[0], delimiters=",;\t").delimiter
            except (IndexError, csv.Error):
                delimiter = ","
        for index, row in enumerate(csv.reader(handle, delimiter=delimiter), start=1):
            yield index, row


def _is_number_like(value: Any) -> bool:
    """判断一个值是不是数字（用于"序号列不是数字就停止"）"""
    if value is None or isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return not (isinstance(value, float) and math.isnan(value))
    if isinstance(value, str):
        text = unicodedata.normalize("NFKC", value).strip().replace(",", "")
        if not text:
            return False
        try:
            float(text)
            return True
        except ValueError:
            return False
    return False


@dataclass
class SheetSource:
    """一个待读取的（文件, 工作表）。"""

    path: Path
    sheet: str
    rows: Iterator[tuple[int, Sequence[Any]]]
    missing_formula_cache: list[str] = field(default_factory=list)
    # 仅在判断表头确有需要时读取。参数为起止行号，结果保留原表绝对坐标。
    header_spans: Callable[[int, int], list[tuple]] | None = None
    omitted_columns: set[int] = field(default_factory=set)


def list_sheet_names(path: Path, include_hidden: bool = False) -> tuple[str, ...]:
    """只读工作簿目录，不加载每张工作表的内容或共享字符串。"""
    if path.suffix.lower() == ".xls":
        import xlrd
        with xlrd.open_workbook(str(path), on_demand=True) as book:
            return tuple(name for name, state in zip(book.sheet_names(), book._sheet_visibility)
                         if include_hidden or state == 0)
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        return ()
    reader = ExcelReader(path, read_only=True, data_only=True, keep_links=False)
    try:
        reader.read_manifest()
        reader.read_workbook()
        return tuple(sheet.name for sheet, rel in reader.parser.find_sheets()
                     if rel.Type.endswith("/worksheet") and rel.target in reader.valid_files
                     and (include_hidden or sheet.state == "visible"))
    finally:
        reader.archive.close()


def _xlsx_sheet_empty(sheet) -> bool:
    """只探测少量实际存储的行，不把选区外的数据或未缓存的公式误判为空。"""
    with sheet._get_source() as stream:
        rows = WorkSheetParser(stream, sheet._shared_strings, data_only=False).parse()
        for count, (_, cells) in enumerate(rows, 1):
            if count > HEADER_SCAN_ROWS or any(not is_blank(cell["value"]) for cell in cells):
                return False
    return True


def _xls_sheet_empty(sheet) -> bool:
    if sheet.nrows > HEADER_SCAN_ROWS:
        return False
    return all(is_blank(value) for i in range(sheet.nrows) for value in sheet.row_values(i))


def _nonempty_sheets(path, sheets, selection, is_empty):
    """全表模式只跳过已确认空白的页签。超出探测范围时仍按原规则校验。"""
    found = False
    for name, sheet in sheets:
        if is_empty(sheet):
            if selection not in (None, "", "all", "*", ["*"], ("*",)):
                raise MergeError(f"{path.name}／{name}：指定的工作表为空，请选择有数据的工作表。")
            continue
        found = True
        yield name, sheet
    if not found:
        raise MergeError(f"{path.name}：所选工作表均为空，请选择有数据的工作表。")


def _select_sheets(path, workbook, rule) -> list[Any]:
    sheets = {ws.title: ws for ws in workbook.worksheets}
    names = _sheet_names([(name, ws.sheet_state != "visible") for name, ws in sheets.items()], rule)
    selected = ((name, sheets[name]) for name in names)
    return [ws for _, ws in _nonempty_sheets(path, selected, rule.sheets, _xlsx_sheet_empty)]


def _sheet_names(available, rule):
    wanted = rule.sheets if rule.sheets not in (None, "") else "all"
    if wanted == "all":
        wanted = ["*"]
    if isinstance(wanted, str):
        wanted = [wanted]

    selected = []
    for pattern in wanted:
        for name, hidden in available:
            if hidden and not rule.include_hidden_sheets:
                continue
            if fnmatch.fnmatch(name, str(pattern)) and name not in selected:
                selected.append(name)
    if not selected:
        raise MergeError(f"没有匹配的工作表（模板指定 {wanted}），文件里现有：{[n for n, _ in available]}")
    return selected


def _header_merges(workbook, sheet, first: int, last: int, *,
                   hidden_rows: set[int] | None = None, hidden_columns: set[int] | None = None,
                   max_row: int | None = None) -> list[tuple]:
    """只读工作表不提供合并、隐藏标记。按需扫描一次 XML，不保存单元格。"""
    ranges = []
    parser = expat.ParserCreate(namespace_separator="}")
    row_no = 0
    read_merges = last >= first

    class Finished(Exception):
        pass

    def start(name, attrs):
        nonlocal row_no
        tag = name.rsplit("}", 1)[-1]
        if tag == "mergeCell" and read_merges:
            left, top, right, bottom = range_boundaries(attrs["ref"])
            if first <= top <= last:
                ranges.append((left, top, right, min(last, bottom)))
        elif tag == "col" and hidden_columns is not None and attrs.get("hidden") in ("1", "true"):
            hidden_columns.update(range(int(attrs["min"]), min(int(attrs["max"]), 16384) + 1))
        elif tag == "sheetData" and not read_merges and hidden_rows is None:
            # 列属性位于表格数据之前。只需跳过隐藏列时不读完整张表。
            raise Finished()
        elif tag == "row" and hidden_rows is not None:
            row_no = int(attrs.get("r", row_no + 1))
            if not read_merges and max_row is not None and row_no > max_row:
                raise Finished()
            if attrs.get("hidden") in ("1", "true"):
                hidden_rows.add(row_no)

    parser.StartElementHandler = start
    with workbook._archive.open(sheet._worksheet_path) as stream:
        try:
            parser.ParseFile(stream)
        except Finished:
            pass
    return ranges


def _fill_header_groups(levels, first, columns, merges):
    """先按 Excel 合并区域还原标题，再在选区内补齐没有合并元数据的分组。"""
    width = max(map(len, levels))
    for level in levels:
        level.extend([None] * (width - len(level)))
    merged = set()
    for left, top, right, bottom in merges or ():
        if left > width or right <= columns.start:
            continue
        # 选区从合并单元格中间开始时，仍可读取左上角真实的组名。
        label = levels[top - first][left - 1]
        for depth in range(top - first, bottom - first + 1):
            for col in range(max(left - 1, columns.start), min(right, width)):
                levels[depth][col] = label
                merged.add((depth, col))
    for depth, level in enumerate(levels[:-1]):
        parent = None
        for col in range(columns.start, width):
            if (depth, col) in merged or not any(
                not is_blank(child[col]) for child in levels[depth + 1:]
            ):
                parent = None
            elif not is_blank(level[col]):
                parent = level[col]
            elif parent is not None:
                # 上层分组已切换时，不把前一组的子标题带过来。
                if any(above[col] != above[col - 1] for above in levels[:depth]):
                    parent = None
                else:
                    level[col] = parent


def _combine_header_rows(rows, rule, merges=None, *, hidden_rows=(), omitted=None, probe=False):
    """将表头和数据切到同一列范围，保留原始行号及表头上方的跨列标题。"""
    columns = rule.column_slice
    bounded = columns.start != 0 or columns.stop is not None
    if omitted is None:
        omitted = set()
    if (probe and rule.header_depth == 1 and not bounded and not omitted and not hidden_rows
            and not rule.skip_rows and rule.end_mode != "row"):
        yield from rows
        return
    first = rule.header_row
    last = first + rule.header_depth - 1
    levels = []
    header_width = None
    skip_probe_rows = set(rule.skip_rows) if probe else set()
    for number, row in rows:
        if rule.end_mode == "row" and number > rule.data_end_row:
            break
        if number in hidden_rows or number in skip_probe_rows:
            if probe:
                # 识别器用原始行号和列号匹配 Excel 合并区域。
                yield number, ()
                continue
            if not first <= number <= last:
                continue
            row = ()
        if number < first and not probe:
            # 标题可能从 A 列合并至最右侧。只选 B 列以后的数据时也要看得到年月。
            yield number, row[:columns.stop]
            continue
        if rule.header_depth > 1 and first <= number <= last:
            levels.append(list(row[:columns.stop]))
            if number < last:
                continue
            _fill_header_groups(levels, first, columns, merges)
            headers = []
            for parts in zip(*(level[columns] for level in levels)):
                labels = []
                for part in parts:
                    if not is_blank(part):
                        label = _clean_header_name(part)
                        if not labels or labels[-1] != label:
                            labels.append(label)
                headers.append(" / ".join(labels))
            number, values = first, headers
        else:
            values = row[columns] if bounded else row
        # 先还原合并表头再去列，避免跳过组首列后子列丢失父标题。
        if number == first and not probe:
            header_width = len(values)
            if rule.skip_empty_columns:
                # 与公式检查共用原始列号，空表头列中的公式、停止文字也一并忽略。
                omitted.update(i for i, v in enumerate(values, rule.start_column) if is_blank(v))
            else:
                values = [v if not is_blank(v) else f"未命名列 {column_letter(i)}"
                          for i, v in enumerate(values, columns.start)]
        elif header_width is not None and len(values) > header_width:
            # CSV 数据行可能比表头多出无标题的尾列。
            values = values[:header_width]
        if omitted:
            indexed = enumerate(values, rule.start_column)
            values = ([None if col in omitted else value for col, value in indexed] if probe
                      else [value for col, value in indexed if col not in omitted])
        yield number, values
    if levels and len(levels) < rule.header_depth:
        raise MergeError(f"表头范围 {first}–{last} 超出工作表。")


def _xls_spans(sheet, first, last):
    return [(lo + 1, top + 1, hi, min(bottom, last)) for top, bottom, lo, hi in sheet.merged_cells
            if first <= top + 1 <= last]


def _xls_cell_value(cell, datemode, xlrd):
    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return None
    if cell.ctype == xlrd.XL_CELL_DATE:
        return xlrd.xldate_as_datetime(cell.value, datemode)
    if cell.ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    if cell.ctype == xlrd.XL_CELL_ERROR:
        return xlrd.error_text_from_code.get(cell.value, "#VALUE!")
    return cell.value


def _open_xls(path, rule, *, probe=False):
    import xlrd

    book = xlrd.open_workbook(str(path), formatting_info=True, on_demand=True)

    def rows(sheet):
        for index in range(sheet.nrows):
            yield index + 1, [_xls_cell_value(cell, book.datemode, xlrd) for cell in sheet.row(index)]

    try:
        # Visibility is recorded in the BIFF directory; reading it does not load other worksheets.
        available = [(name, visibility != 0) for name, visibility in
                     zip(book.sheet_names(), book._sheet_visibility)]
        sources = []
        candidates = ((name, book.sheet_by_name(name)) for name in _sheet_names(available, rule))
        for name, sheet in _nonempty_sheets(path, candidates, rule.sheets, _xls_sheet_empty):
            spans = _xls_spans(sheet, rule.header_row, rule.header_row + rule.header_depth - 1)
            hidden = ({i + 1 for i, info in sheet.rowinfo_map.items() if info.hidden}
                      if rule.skip_hidden_rows else set())
            omitted = set(rule.skip_columns)
            if rule.skip_hidden_columns:
                omitted.update(i + 1 for i, info in sheet.colinfo_map.items() if info.hidden)
            selected = _combine_header_rows(rows(sheet), rule, spans, hidden_rows=hidden, omitted=omitted, probe=probe)
            sources.append(SheetSource(path, name, selected,
                                       header_spans=partial(_xls_spans, sheet), omitted_columns=omitted))
        return sources, book.release_resources
    except Exception:
        book.release_resources()
        raise


def open_sources(path: Path, profile: MergeProfile, *, inspect_formulas: bool = False,
                 probe_limit: int | None = None) -> tuple[list[SheetSource], Callable[[], None]]:
    """打开文件，返回其中每个要处理的工作表 + 一个关闭回调。"""
    suffix = path.suffix.lower()
    rule = profile.source
    probe = probe_limit is not None
    try:
        rule.validate()
        columns = rule.column_slice
    except ValueError as exc:
        raise MergeError(str(exc)) from exc

    if suffix == ".csv":
        rows = _combine_header_rows(_iter_csv_rows(path), rule, omitted=set(rule.skip_columns), probe=probe)
        return [SheetSource(path, "(CSV)", rows)], rows.close

    if suffix == ".xls":
        return _open_xls(path, rule, probe=probe)

    if suffix not in (".xlsx", ".xlsm"):
        raise MergeError(f"不支持的文件类型：{suffix}")

    workbook = load_workbook(path, read_only=True, data_only=True)
    formula_book = None
    try:
        sheets = _select_sheets(path, workbook, rule)
        if inspect_formulas:
            formula_book = load_workbook(path, read_only=True, data_only=False)
    except Exception:
        workbook.close()
        raise

    max_row = rule.data_end_row if rule.end_mode == "row" else None
    if probe_limit is not None:
        max_row = min(max_row, probe_limit) if max_row is not None else probe_limit

    def rows_of(ws, missing, omitted):
        limit = columns.stop
        if limit and ws.max_column:
            limit = min(limit, ws.max_column)
        # 不为超出实际表尾的末行设置补空行，尤其是用户指定 Excel 最大行号时。
        last_row = min(max_row, ws.max_row) if max_row and ws.max_row else max_row
        values = ws.iter_rows(values_only=True, max_col=limit, max_row=last_row)
        if formula_book is None:
            yield from enumerate(values, start=1)
            return
        formulas = formula_book[ws.title].iter_rows(max_col=limit, max_row=last_row)
        for index, (row, cells) in enumerate(zip(values, formulas), start=1):
            missing[:] = [cell.coordinate for value, cell in zip(row, cells)
                          if value is None and cell.data_type == "f" and cell.column > columns.start
                          and cell.column not in omitted]
            yield index, row

    def close():
        workbook.close()
        if formula_book is not None:
            formula_book.close()

    sources = []
    try:
        for ws in sheets:
            missing: list[str] = []
            hidden = set()
            omitted = set(rule.skip_columns)
            merges = []
            if rule.header_depth > 1 or rule.skip_hidden_rows or rule.skip_hidden_columns:
                last = rule.header_row + rule.header_depth - 1 if rule.header_depth > 1 else 0
                merges = _header_merges(
                    workbook, ws, rule.header_row, last,
                    hidden_rows=hidden if rule.skip_hidden_rows else None,
                    hidden_columns=omitted if rule.skip_hidden_columns else None,
                    max_row=max_row)
            rows = _combine_header_rows(rows_of(ws, missing, omitted), rule, merges,
                                        hidden_rows=hidden, omitted=omitted, probe=probe)
            sources.append(SheetSource(path, ws.title, rows, missing,
                                       header_spans=partial(_header_merges, workbook, ws),
                                       omitted_columns=omitted))
    except Exception:
        close()
        raise
    return sources, close


@dataclass
class SourcePreview:
    sheets: tuple[str, ...]
    sheet: str
    rows: list[tuple[str, ...]]


class _PreviewWorksheet(ReadOnlyWorksheet):
    def _get_size(self):
        # ReadOnlyWorksheet normally scans the whole worksheet if dimensions are missing.
        # The preview already sets explicit row and column bounds.
        pass


def read_source_preview(path: Path, patterns: tuple[str, ...] = (), selected: str = "",
                        include_hidden: bool = False) -> SourcePreview:
    """Read the original top-left block of one worksheet, leaving merge rules unapplied."""
    def choose(names, load, is_empty):
        if not names:
            raise MergeError("该文件没有可预览的工作表。")
        if selected in names:
            candidates, selection = (selected,), (selected,)
        else:
            matches = [name for pattern in patterns for name in names if fnmatch.fnmatch(name, pattern)]
            candidates, selection = (matches, patterns) if matches else (names, "all")
        sheets = ((name, load(name)) for name in candidates)
        return next(_nonempty_sheets(path, sheets, selection, is_empty))

    def sample(rows):
        display_rows = []
        for row in islice(rows, SOURCE_PREVIEW_ROWS):
            cells = []
            for value in row[:SOURCE_PREVIEW_COLUMNS]:
                if value is None:
                    cells.append("")
                    continue
                text = str(value)
                short = text[:160].replace("\r\n", " ↵ ").replace("\r", " ↵ ").replace("\n", " ↵ ")
                cells.append(short + ("…" if len(text) > 160 else ""))
            display_rows.append(tuple(cells))
        return display_rows

    suffix = path.suffix.lower()
    if suffix == ".csv":
        rows = _iter_csv_rows(path)
        try:
            return SourcePreview(("(CSV)",), "(CSV)", sample(row for _, row in rows))
        finally:
            rows.close()
    if suffix == ".xls":
        import xlrd

        if path.stat().st_size > SOURCE_PREVIEW_METADATA_BYTES:
            raise MergeError("这个 .xls 文件超过 16 MB，已暂停原表预览以避免加载整个工作表。")
        with xlrd.open_workbook(str(path), on_demand=True, ragged_rows=True) as book:
            names = tuple(name for name, state in zip(book.sheet_names(), book._sheet_visibility)
                          if include_hidden or state == 0)
            name, sheet = choose(names, book.sheet_by_name, _xls_sheet_empty)
            rows = ([_xls_cell_value(cell, book.datemode, xlrd)
                     for cell in sheet.row_slice(i, 0, SOURCE_PREVIEW_COLUMNS)]
                    for i in range(min(sheet.nrows, SOURCE_PREVIEW_ROWS)))
            return SourcePreview(names, name, sample(rows))
    if suffix not in (".xlsx", ".xlsm"):
        raise MergeError(f"不支持预览这种文件：{suffix}")
    reader = ExcelReader(path, read_only=True, data_only=True, keep_links=False)
    try:
        # Shared strings and styles are loaded even for a small range.
        size = sum(info.file_size for info in reader.archive.infolist()
                   if info.filename in ("xl/sharedStrings.xml", "xl/styles.xml"))
        if size > SOURCE_PREVIEW_METADATA_BYTES:
            raise MergeError("这个工作簿的共享文本或样式超过预览上限，已暂停原表预览。")
        reader.read_manifest()
        reader.read_workbook()
        sheets = {sheet.name: rel.target for sheet, rel in reader.parser.find_sheets()
                  if rel.Type.endswith("/worksheet") and rel.target in reader.valid_files
                  and (include_hidden or sheet.state == "visible")}
        names = tuple(sheets)
        reader.read_strings()
        apply_stylesheet(reader.archive, reader.wb)

        def read_preview(name):
            sheet = _PreviewWorksheet(reader.wb, name, sheets[name], reader.shared_strings)
            rows = sheet.iter_rows(max_row=SOURCE_PREVIEW_ROWS, max_col=SOURCE_PREVIEW_COLUMNS,
                                   values_only=True)
            try:
                window = list(islice(rows, SOURCE_PREVIEW_ROWS))
            finally:
                rows.close()
            # 正常预览只读一次。仅当左上角窗口空白时，再核对原始单元格。
            if all(is_blank(value) for row in window for value in row) and _xlsx_sheet_empty(sheet):
                return None
            return sample(window)

        name, display_rows = choose(names, read_preview, lambda rows: rows is None)
        width = max((i for row in display_rows for i, value in enumerate(row, 1) if value), default=0)
        return SourcePreview(names, name, [row[:width] for row in display_rows])
    finally:
        reader.archive.close()


def detect_headers(
    path: str | Path, profile: MergeProfile, *, require_all: bool = False,
) -> list[tuple[str, list[str]]]:
    """只读表头，返回 [(工作表名, 表头列表), ...]，给模板编辑器用。"""
    path = Path(path)
    sources, closer = open_sources(path, profile)
    header_row = profile.source.header_row
    result: list[tuple[str, list[str]]] = []
    try:
        for source in (sources if require_all else sources[:5]):
            for row_no, row in source.rows:
                if row_no == header_row:
                    result.append((source.sheet, [str(v).strip() if not is_blank(v) else "" for v in row]))
                    break
            else:
                if require_all:
                    raise MergeError(f"{path.name}／{source.sheet}：找不到第 {header_row} 行表头。")
    finally:
        closer()
    return result


def header_signature(headers: Sequence[Any]) -> list[str]:
    return sorted(label for value in headers if (label := normalize_header(value)))


def batch_header_signature(files: Sequence[Path], profile: MergeProfile) -> list[str]:
    """Record a common header for custom templates that map a subset of columns."""
    common: list[str] = []
    for file in files:
        for _, headers in detect_headers(file, profile, require_all=True):
            if not all(plan.matched for plan in plan_columns(headers, profile)):
                return []
            signature = header_signature(headers)
            if not signature or (common and common != signature):
                return []
            common = signature
    return common


def _matches_history_header(headers: Sequence[str], profile: MergeProfile) -> bool:
    signature = header_signature(headers)
    if not signature or len(signature) != len(set(signature)):
        return False
    stored = profile.source.header_signature
    plans = plan_columns(headers, profile)
    if not any(plan.matched for plan in plans) or any(
        plan.spec.required and not plan.matched for plan in plans
    ):
        return False
    try:
        if profile.source.end_mode in ("auto", "serial"):
            _locate_stop_column(headers, plans, profile.source.stop_column, "")
    except MergeError:
        return False
    if stored:
        return signature == stored
    # Older templates have no saved input header. Only infer a match when
    # explicit column names or aliases account for the entire header.
    return len(signature) == len(plans) and all(
        plan.matched and normalize_header(plan.source_header) in
        {normalize_header(alias) for alias in plan.spec.match}
        for plan in plans
    )


def _check_header_layouts(layouts: dict[str, tuple[int, int]], profile: MergeProfile) -> None:
    """物理表头的行号、层数也要相同，避免把子标题当成第一条记录。"""
    rule = profile.source
    for sheet, (row, depth) in layouts.items():
        if (row, depth) != (rule.header_row, rule.header_depth):
            raise MergeError(
                f"「{sheet}」的表头从第 {row} 行开始，共 {depth} 行，"
                f"模板从第 {rule.header_row} 行开始，共 {rule.header_depth} 行。"
                "请将不同表头的文件分批处理，或在原表预览中核对后手动指定表头。"
            )


def match_saved_profiles(
    files: Sequence[Path], candidates: Sequence[tuple[Path, MergeProfile]],
) -> list[tuple[Path, MergeProfile]]:
    """Find profiles whose sheet rules and headers match the entire batch."""
    if not files:
        return []
    matches = list(candidates)
    for file in files:
        header_cache: dict[tuple, list[tuple[str, list[str]]]] = {}
        layout_cache: dict[tuple, dict[str, tuple[int, int]]] = {}
        matching_file = []
        for path, profile in matches:
            rule = profile.source
            sheets = rule.sheets
            selection = (tuple(sheets) if isinstance(sheets, list) else sheets,
                         rule.include_hidden_sheets, rule.start_column, rule.end_column,
                         tuple(rule.skip_columns), tuple(rule.skip_rows),
                         rule.skip_hidden_rows, rule.skip_hidden_columns, rule.skip_empty_columns,
                         rule.data_end_row if rule.end_mode == "row" else None)
            # 同首行或同末级标题也可能属于不同布局。先排除层数不符的模板，
            # 避免为普通单行表扫描整张表的合并单元格信息。
            # 固定工资表按业务规则读取。超出自动扫描起点时，从手动指定行检查层数。
            fixed_layout = rule.record_column and rule.require_formula_results
            if rule.auto_header or (not fixed_layout and rule.header_depth <= HEADER_SCAN_ROWS):
                start = rule.header_row if rule.header_row > HEADER_SCAN_ROWS else None
                layout_key = (selection, start)
                if layout_key not in layout_cache:
                    try:
                        layout_cache[layout_key] = detect_header_layouts(Path(file), profile, from_row=start)
                    except Exception:
                        layout_cache[layout_key] = {}
                if not layout_cache[layout_key]:
                    continue
                try:
                    _check_header_layouts(layout_cache[layout_key], profile)
                except MergeError:
                    continue
            key = (rule.header_row, rule.header_depth, selection)
            if key not in header_cache:
                try:
                    header_cache[key] = detect_headers(file, profile, require_all=True)
                except Exception:
                    header_cache[key] = []
            selected = header_cache[key]
            if selected and all(_matches_history_header(headers, profile) for _, headers in selected):
                matching_file.append((path, profile))
        matches = matching_file
        if not matches:
            break
    return matches


# ---------------------------------------------------------------- 结果结构


@dataclass
class FileStat:
    path: Path
    sheet: str = ""
    ok: bool = True
    rows_in: int = 0
    rows_out: int = 0
    dropped_empty: int = 0
    dropped_subtotal: int = 0
    dropped_dup: int = 0
    unmatched: list[str] = field(default_factory=list)
    extra: list[str] = field(default_factory=list)
    review: list[str] = field(default_factory=list)
    error: str = ""

    @property
    def name(self) -> str:
        return self.path.name


@dataclass
class MergeResult:
    rows: list[list[Any]] = field(default_factory=list)
    stats: list[FileStat] = field(default_factory=list)
    logs: list[tuple[str, str]] = field(default_factory=list)
    columns: list[str] = field(default_factory=list)
    dedup_removed: int = 0
    cross_period_removed: int = 0   # 被清洗的相同明细中，标题年月与保留明细不同的条数
    group_keys: list[str] = field(default_factory=list)   # 分组汇总的依据列
    ungrouped_count: int = 0                             # 缺少汇总依据、逐条保留的明细数
    cancelled: bool = False
    coercion: CoercionStats = field(default_factory=CoercionStats)
    group_count: int | None = None

    @property
    def total_rows(self) -> int:
        return len(self.rows)

    @property
    def ok_files(self) -> int:
        return len({s.path for s in self.stats}) - self.failed_files

    @property
    def failed_files(self) -> int:
        return len({s.path for s in self.stats if not s.ok})

    @property
    def total_dropped(self) -> int:
        return sum(s.dropped_empty + s.dropped_subtotal + s.dropped_dup for s in self.stats)


# ---------------------------------------------------------------- 合并主流程


def _leaf_name(spec: ColumnSpec) -> str:
    return normalize_header(spec.field.split(" / ")[-1])


def name_column(columns: Sequence[ColumnSpec]) -> int | None:
    """仅使用一个明确的姓名列，避免混用申请人、审核人等不同角色。"""
    matches = [i for i, spec in enumerate(columns) if _leaf_name(spec) == "姓名"]
    return matches[0] if len(matches) == 1 else None


def _serial_column(spec: ColumnSpec) -> bool:
    return _looks_like_stop_header(spec.field) or _leaf_name(spec) == "行号"


_AMOUNT_LABELS = {"年", "月", "日", "年月", "年份", "年度", "月份", "日期", "批次", "身份证", "手机号"}
_AMOUNT_SUFFIXES = ("编号", "编码", "工号", "学号", "账号", "卡号", "证号", "代码")


def default_aggregation(spec: ColumnSpec) -> str:
    """与旧版一致：序号重新编号，数字相加，其余保留不同内容。"""
    if _serial_column(spec):
        return "renumber"
    leaf = _leaf_name(spec)
    if spec.type in ("int", "number") and leaf not in _AMOUNT_LABELS and not leaf.endswith(_AMOUNT_SUFFIXES):
        return "sum"
    return "merge"


def default_group_key(columns: Sequence[ColumnSpec]) -> str:
    """默认依据列：有唯一「姓名」列时沿用旧版，否则取第一列。"""
    index = name_column(columns)
    if index is not None:
        return columns[index].field
    return columns[0].field if columns else ""


def _key_part(value: Any) -> tuple[str, Any]:
    """分组键的一部分：区分是否、数字、日期和文本，避免 True 与 1 混为一谈。"""
    if isinstance(value, bool):
        return ("bool", value)
    if isinstance(value, (int, float, Decimal)):
        return ("number", value)
    if isinstance(value, dt.datetime):
        return ("datetime", value)
    if isinstance(value, dt.date):
        return ("date", value)
    return ("text", value) if isinstance(value, str) else ("other", _hashable(value))


class _GroupSummary:
    """按首次出现顺序累计，预览只保留前 N 组的值，但会读完全部明细。"""

    def __init__(self, columns: Sequence[ColumnSpec], rule: GroupRule, limit: int | None):
        fields = [spec.field for spec in columns]
        missing = [key for key in rule.keys if key not in fields]
        if missing:
            raise MergeError(f"汇总依据列「{'、'.join(missing)}」不在输出列里，请检查字段映射。")
        if not rule.keys:
            raise MergeError("请至少选择一个汇总依据列。")
        self.columns = list(columns)
        self.keys = list(rule.keys)
        self.key_indices = [fields.index(key) for key in rule.keys]
        self.methods: list[str] = []
        for index, spec in enumerate(columns):
            if index in self.key_indices:
                self.methods.append("key")
                continue
            if _serial_column(spec):
                self.methods.append("renumber")
                continue
            method = rule.aggregations.get(spec.field) or default_aggregation(spec)
            if method not in AGGREGATIONS:
                raise MergeError(f"「{spec.field}」的聚合方式「{method}」无法识别。")
            if method not in allowed_aggregations(spec.type):
                options = "、".join(AGGREGATION_LABELS[m] for m in allowed_aggregations(spec.type))
                raise MergeError(f"「{spec.field}」是{TYPE_LABELS.get(spec.type, spec.type)}列，"
                                 f"不能{AGGREGATION_LABELS[method]}；可选：{options}。")
            self.methods.append(method)
        self.limit = limit
        self.groups: dict[tuple, int] = {}
        self.rows: list[list[Any]] = []
        self.count = 0
        self.ungrouped = 0

    def _decimal(self, index: int, value: Any) -> Decimal:
        try:
            amount = Decimal(str(value))
            if not amount.is_finite():
                raise InvalidOperation
        except InvalidOperation as exc:
            field = self.columns[index].field if index < len(self.columns) else f"第 {index + 1} 列"
            raise MergeError(f"「{field}」含有无法累加的值，请检查数字列的默认值。") from exc
        return amount

    def add(self, row: list[Any]) -> None:
        parts: list[tuple[str, Any]] | None = []
        for column in self.key_indices:
            value = row[column]
            if is_blank(value):
                parts = None
                break
            parts.append(_key_part(value))
        if parts is None:
            # 缺少汇总依据的明细不能认定属于同一组，逐条保留。
            index = self.count
            self.count += 1
            self.ungrouped += 1
            if self.limit is None or index < self.limit:
                self.rows.append([None] * len(row))
        else:
            key = tuple(parts)
            index = self.groups.get(key)
            if index is None:
                index = self.count
                self.count += 1
                self.groups[key] = index
                if self.limit is None or index < self.limit:
                    self.rows.append([None] * len(row))
        if index >= len(self.rows):
            return
        target = self.rows[index]
        for i, value in enumerate(row):
            method = self.methods[i] if i < len(self.methods) else "merge"
            if method == "renumber":
                target[i] = index + 1
            elif method == "count":
                target[i] = (target[i] or 0) + 1
            elif is_blank(value):
                continue
            elif method == "key":
                target[i] = value
            elif method == "sum":
                target[i] = self._decimal(i, value) + (target[i] or 0)
            elif method == "average":
                total, seen = target[i] if isinstance(target[i], list) else [Decimal(0), 0]
                target[i] = [total + self._decimal(i, value), seen + 1]
            elif method in ("max", "min"):
                current = target[i]
                if current is None:
                    target[i] = value
                else:
                    try:
                        better = value > current if method == "max" else value < current
                    except TypeError as exc:
                        field = self.columns[i].field if i < len(self.columns) else f"第 {i + 1} 列"
                        raise MergeError(f"「{field}」含有无法比较的值，请检查这一列的数据类型。") from exc
                    if better:
                        target[i] = value
            elif method == "first":
                if target[i] is None:
                    target[i] = value
            else:
                # 文本、年月和来源按出现顺序保留不同的值。
                if target[i] is None:
                    target[i] = value
                elif target[i] != value:
                    if not isinstance(target[i], dict):
                        target[i] = {target[i]: None}
                    target[i][value] = None

    def _average(self, index: int, total: Decimal, seen: int) -> int | float | None:
        if not seen:
            return None
        spec = self.columns[index] if index < len(self.columns) else None
        places = spec.decimals if spec is not None and spec.decimals is not None else 6
        value = (total / seen).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
        return int(value) if value == value.to_integral_value() else float(value)

    def finish(self, result: MergeResult, log: LogFn) -> None:
        for row in self.rows:
            for i, value in enumerate(row):
                if isinstance(value, Decimal):
                    row[i] = int(value) if value == value.to_integral_value() else float(value)
                elif isinstance(value, list):
                    row[i] = self._average(i, *value)
                elif isinstance(value, dict):
                    row[i] = "；".join(str(v) for v in value)
                    if len(row[i]) > 32767:
                        raise MergeError(f"汇总后「{result.columns[i]}」超过单元格长度上限，请缩小汇总范围。")
        result.rows = self.rows
        result.group_count = self.count
        result.group_keys = list(self.keys)
        result.ungrouped_count = self.ungrouped
        if self.ungrouped:
            log("warn", f"有 {self.ungrouped} 条明细缺少汇总依据（{'、'.join(self.keys)}），已逐条保留。")
        log("ok", f"按「{'」＋「'.join(self.keys)}」分组汇总得到 {self.count} 行，"
                   f"清洗完全相同的明细 {result.dedup_removed} 条。")


def merge_files(
    paths: Iterable[str | Path],
    profile: MergeProfile,
    on_log: LogFn | None = None,
    on_progress: ProgressFn | None = None,
    cancel: threading.Event | None = None,
    max_rows_per_file: int | None = None,
    *,
    summarize_names: bool = False,
    remove_identical: bool = False,
    group: GroupRule | None = None,
) -> MergeResult:
    """按模板合并多个文件。group 优先于 summarize_names；后者是按「姓名」列汇总的旧写法。"""
    file_list = [Path(p) for p in paths]
    result = MergeResult()
    log = on_log or (lambda level, msg: result.logs.append((level, msg)))

    if group is None and summarize_names:
        index = name_column(profile.columns)
        if index is None:
            raise MergeError("按姓名汇总需要唯一的「姓名」输出列，请在格式模板中核对列名。")
        group = GroupRule(keys=[profile.columns[index].field])
    if group is not None:
        for name in group.aggregations:
            if name in group.keys:
                log("warn", f"「{name}」是汇总依据列，已忽略它的聚合方式。")
    summary = _GroupSummary(profile.columns, group, max_rows_per_file) if group is not None else None
    if summary is not None or remove_identical:
        if profile.dedupe.enabled:
            log("info", "本次使用预览栏的处理方式，已暂停模板的按列去重。")
        # 本次选项优先，防止模板先按姓名去重，丢掉同名的不同明细。
        profile = replace(profile, dedupe=DedupeRule(enabled=remove_identical))
        if remove_identical and all(_serial_column(spec) for spec in profile.columns):
            raise MergeError("请至少保留一个序号以外的业务列，再清洗完全相同的数据。")

    field_names = [c.field for c in profile.columns]
    header_fields = field_names + list(profile.output.add_source_columns)
    result.columns = header_fields

    field_index = {name: i for i, name in enumerate(field_names)}
    key_indices = (
        [field_index[k] for k in profile.dedupe.keys if k in field_index]
        if profile.dedupe.enabled else []
    )
    seen: dict[tuple, int] = {}
    kept_periods: dict[tuple, tuple] = {}

    for file_no, path in enumerate(file_list):
        if cancel is not None and cancel.is_set():
            result.cancelled = True
            log("warn", "已取消合并")
            break
        if on_progress:
            on_progress(file_no, len(file_list), path.name)

        if not path.exists():
            log("error", f"✗ {path.name}：文件不存在")
            result.stats.append(FileStat(path=path, ok=False, error="文件不存在"))
            continue

        try:
            if profile.source.auto_header:
                _check_header_layouts(detect_header_layouts(path, profile), profile)
            sources, closer = open_sources(path, profile, inspect_formulas=True)
        except MergeError as exc:
            log("error", f"✗ {path.name}：{exc}")
            result.stats.append(FileStat(path=path, ok=False, error=str(exc)))
            continue
        except Exception as exc:
            log("error", f"✗ {path.name}：无法打开（{exc}）")
            result.stats.append(FileStat(path=path, ok=False, error=f"无法打开：{exc}"))
            continue

        remaining = None if summary else max_rows_per_file
        try:
            for source in sources:
                if cancel is not None and cancel.is_set():
                    result.cancelled = True
                    break
                if remaining is not None and remaining <= 0:
                    break
                stat = _merge_one_sheet(
                    source, profile, result, log,
                    key_indices, seen, remaining, remove_identical=remove_identical,
                    kept_periods=kept_periods,
                )
                result.stats.append(stat)
                if summary:
                    # 只纳入成功读取的工作表。失败表由 _merge_one_sheet 撤销去重键和明细。
                    for row in result.rows:
                        summary.add(row)
                    result.rows.clear()
                if remaining is not None:
                    remaining -= stat.rows_out + stat.dropped_dup
        finally:
            closer()

    if summary and not result.cancelled:
        summary.finish(result, log)
    elif remove_identical:
        log("info", f"已清洗 {result.dedup_removed} 条完全相同的明细。")
    if result.cross_period_removed:
        log("warn", f"⚠ 其中 {result.cross_period_removed} 条与保留明细的标题年月不同，"
                     "已按本次选择只保留先读到的一条。")
    if result.coercion.failed:
        log("warn", f"⚠ 有 {result.coercion.summary()} 的值无法按模板类型识别，已填默认值")
    if on_progress:
        on_progress(len(file_list), len(file_list), "")
    return result


def _data_rows(
    source: SheetSource, profile: MergeProfile, headers: Sequence[Any],
    plans: Sequence[ColumnPlan] = (), *, stat: FileStat | None = None, log: LogFn | None = None,
) -> Iterator[tuple[int, Sequence[Any]]]:
    """表头已读完。样本类型推断、结果预览和导出共用同一套行筛选规则。"""
    rule = profile.source
    mode = rule.end_mode
    label = f"{source.path.name}／{source.sheet}"
    skipped = set(rule.skip_rows)
    stat = stat or FileStat(path=source.path, sheet=source.sheet)
    stop_index = None
    if mode in ("auto", "serial"):
        stop_index = _locate_stop_column(headers, plans, rule.stop_column, label)
    record_index = None
    if rule.record_column:
        record_index = next((p.source_index for p in plans if p.matched and
                             p.spec.field == rule.record_column), None)
        if not plans:
            record_index = next((i for i, h in enumerate(headers)
                                 if normalize_header(h) == normalize_header(rule.record_column)), None)
        if record_index is None:
            raise MergeError(f"{label}：没有找到记录筛选列「{rule.record_column}」")

    def folded(value: str) -> str:
        return unicodedata.normalize("NFKC", value).strip().casefold()

    prefixes = tuple(map(folded, rule.stop_prefixes)) if mode == "text" else ()
    blank_run = 0
    pending_blanks: list[int] = []
    for row_no, values in source.rows:
        if row_no < rule.first_data_row or row_no in skipped:
            continue
        if mode == "blank":
            if all(is_blank(v) for v in values) and not source.missing_formula_cache:
                blank_run += 1
                if blank_run >= rule.blank_count:
                    if log:
                        log("info", f"{label}：第 {row_no} 行已连续空白 {blank_run} 行，读取结束")
                    break
                if profile.drop_empty_rows:
                    stat.dropped_empty += 1
                else:
                    pending_blanks.append(row_no)
                continue
            for number in pending_blanks:
                yield number, ()
            pending_blanks.clear()
            blank_run = 0
        if mode == "text" and any(isinstance(v, str) and folded(v).startswith(prefixes) for v in values):
            if log:
                log("info", f"{label}：第 {row_no} 行遇到停止文字，读取结束")
            break
        if record_index is not None:
            key = values[record_index] if record_index < len(values) else None
            if is_blank(key) or (rule.record_values and str(key).strip() not in rule.record_values):
                stat.dropped_empty += 1
                continue
        if mode == "auto" and record_index is None:
            first = next((v for v in values if not is_blank(v)), None)
            if isinstance(first, str):
                text = "".join(first.split())
                if text.rstrip("：:") in ("小计", "本页小计", "本组小计") or (
                    stop_index is not None and text.rstrip("：:") in ("中途说明", "说明", "备注")
                ):
                    stat.dropped_subtotal += 1
                    continue
                if (text.rstrip("：:") in ("合计", "总计", "签字")
                        or text.startswith(("负责人签字", "制表人签字", "合计（", "总计（", "合计(", "总计("))):
                    if log:
                        log("info", f"{label}：第 {row_no} 行遇到「{text[:20]}」，读取结束")
                    break
        # 空白或字母序号也可能是有效明细。只有用户指定按序号中断时才停止。
        if mode == "serial" and stop_index is not None:
            marker = values[stop_index] if stop_index < len(values) else None
            if not _is_number_like(marker):
                if log:
                    log("info", f"{label}：第 {row_no} 行「{rule.stop_column}」不是数字，数据到此结束")
                break
        if source.missing_formula_cache:
            if rule.require_formula_results:
                raise MergeError(f"{label}：第 {row_no} 行的公式缺少已保存的结果。请重新计算并保存源表。")
            if log:
                addresses = "、".join(source.missing_formula_cache)
                log("warn", f"⚠ {label}：公式单元格 {addresses} 没有已保存的计算结果，按空值读取")
        if profile.drop_empty_rows and all(is_blank(v) for v in values):
            stat.dropped_empty += 1
            continue
        if profile.subtotal.enabled and _is_subtotal_row(values, profile.subtotal.patterns):
            stat.dropped_subtotal += 1
            continue
        yield row_no, values
    else:
        for number in pending_blanks:
            yield number, ()


def _merge_one_sheet(
    source: SheetSource,
    profile: MergeProfile,
    result: MergeResult,
    log: LogFn,
    key_indices: list[int],
    seen: dict[tuple, int],
    max_rows_per_file: int | None,
    *,
    remove_identical: bool = False,
    kept_periods: dict[tuple, tuple] | None = None,
) -> FileStat:
    stat = FileStat(path=source.path, sheet=source.sheet)
    rule = profile.source
    label = f"{source.path.name}／{source.sheet}"
    plans: list[ColumnPlan] | None = None
    started = len(result.rows)
    added_keys: list[tuple] = []
    added_periods: list[tuple] = []
    replaced_rows: dict[int, list[Any]] = {}
    coercion = CoercionStats()
    periods: set[str] = set()
    cross_period = 0

    def rollback() -> None:
        for key in added_keys:
            del seen[key]
        if kept_periods is not None:
            for key in added_periods:
                kept_periods.pop(key, None)
        for index, original in replaced_rows.items():
            result.rows[index] = original
        del result.rows[started:]
        result.dedup_removed -= stat.dropped_dup
        stat.dropped_dup = 0
        stat.rows_out = 0

    try:
        for row_no, row in source.rows:
            if row_no < rule.header_row:
                if remove_identical:
                    periods.update(_title_periods(row))
                continue
            if row_no == rule.header_row:
                if rule.auto_header and rule.header_signature and header_signature(row) != rule.header_signature:
                    raise MergeError(f"{label}：表头与自动生成的模板不一致。请分批处理或重新生成模板。")
                plans = plan_columns(row, profile)
                _check_required(plans, row, rule.header_row, source.path.name)
                _check_any_match(plans, row, rule.header_row)
                _report_column_issues(plans, row, stat, label, log)
                if stat.unmatched:
                    stat.review.append("缺少列：" + "、".join(stat.unmatched))
                if stat.extra and header_signature(row) != rule.header_signature:
                    stat.review.append("未合并列：" + "、".join(stat.extra))
                if stat.review:
                    stat.review.insert(0, "已匹配：" + "、".join(
                        f"{p.source_header}→{p.spec.field}" for p in plans if p.matched))
                break
        if plans is None:
            raise MergeError(f"第 {rule.header_row} 行没有任何表头内容")
        compared = [plan for plan in plans if not _serial_column(plan.spec)] if remove_identical else []
        incomplete = any(not plan.matched for plan in compared)
        if incomplete:
            log("warn", f"{label}：缺少用于比对的业务列，本表保留全部明细，不去重。")
        person = name_column(profile.columns) if remove_identical else None
        period_key = tuple(sorted(periods))
        if period_key:
            log("info", f"{label}：表头上方写有 {'、'.join(period_key)}；"
                           "本次清洗只比较业务列是否完全相同，不区分年月。")
        serial_plan = None
        if rule.end_mode == "auto" and rule.stop_column:
            serial_plan = next((p for p in plans if p.matched and p.spec.type == "int"
                                and normalize_header(p.source_header) == normalize_header(rule.stop_column)), None)
        for row_no, values in _data_rows(source, profile, row, plans, stat=stat, log=log):
            stat.rows_in += 1
            merged = [
                coerce_value(
                    values[plan.source_index] if plan.matched and plan.source_index < len(values) else None,
                    plan.spec,
                    coercion,
                    trim=profile.trim_text, round_integers=profile.round_integers,
                    preserve_serial=plan is serial_plan,
                    location=f"第 {row_no} 行" if plan.spec.type == "int" else "",
                )
                for plan in plans
            ]
            merged.extend(_source_value(name, source.path, source.sheet) for name in profile.output.add_source_columns)

            if profile.drop_empty_rows and all(is_blank(v) for v in merged[: len(profile.columns)]):
                stat.dropped_empty += 1
                continue

            # 缺表头、缺少公式结果或姓名为空时，不能认定两条明细属于同一笔。
            uncertain = remove_identical and (incomplete or source.missing_formula_cache or
                                              (person is not None and is_blank(merged[person])))
            if profile.dedupe.enabled and not uncertain:
                if remove_identical:
                    # 在取整、日期转换、默认值填充前比对。是否清洗由使用者决定，不看表头上方的年月。
                    key = _detail_key(values, compared, profile.trim_text)
                elif key_indices:
                    key = _dedupe_key(merged, key_indices)
                else:
                    key = tuple(map(_hashable, merged[:len(profile.columns)]))
                if key in seen:
                    result.dedup_removed += 1
                    stat.dropped_dup += 1
                    if (remove_identical and kept_periods is not None
                            and kept_periods.get(key, period_key) != period_key):
                        cross_period += 1
                    if profile.dedupe.keep == "last":
                        index = seen[key]
                        if index < started:
                            replaced_rows.setdefault(index, result.rows[index])
                        result.rows[index] = merged
                    if max_rows_per_file is not None and stat.rows_out + stat.dropped_dup >= max_rows_per_file:
                        break
                    continue
                seen[key] = len(result.rows)
                added_keys.append(key)
                if kept_periods is not None:
                    kept_periods[key] = period_key
                    added_periods.append(key)

            result.rows.append(merged)
            stat.rows_out += 1

            if max_rows_per_file is not None and stat.rows_out + stat.dropped_dup >= max_rows_per_file:
                log("info", f"预览模式：{label} 只读取前 {max_rows_per_file} 行")
                break
    except MergeError as exc:
        stat.ok = False
        stat.error = str(exc)
        rollback()
        log("error", f"✗ {source.path.name}：{exc}")
        return stat
    except Exception as exc:
        stat.ok = False
        stat.error = f"读取失败：{exc}"
        rollback()
        log("error", f"✗ {label} 读取失败：{exc}")
        return stat

    for name, count in coercion.failed.items():
        result.coercion.failed[name] = result.coercion.failed.get(name, 0) + count
    if coercion.adjustments:
        action = "按设置取整" if profile.round_integers else "已保留小数"
        note = f"整数列出现 {coercion.adjustments} 个小数，{action}。例：" + "；".join(coercion.examples)
        stat.review.append(note)
        log("warn", f"{label}：{note}")
    if coercion.failed:
        stat.review.append(f"类型转换失败，已填默认值：{coercion.summary()}")
    if cross_period:
        result.cross_period_removed += cross_period
        log("warn", f"⚠ {label}：{cross_period} 条明细与已保留的明细完全相同，"
                     "但表头上方的年月不同，已按本次选择只保留先读到的一条。")
    log("ok", f"✓ {label}：{stat.rows_out} 行入表")
    return stat


def _check_required(plans: Sequence[ColumnPlan], row: Sequence[Any], header_row: int, file_name: str) -> None:
    missing = [p.spec.field for p in plans if p.spec.required and not p.matched]
    if missing:
        shown = "、".join(str(h) for h in row[:12] if not is_blank(h)) or "（空）"
        raise MergeError(
            f"缺少必需列：{'、'.join(missing)}。第 {header_row} 行读到的表头是：{shown}"
        )


def _check_any_match(plans: Sequence[ColumnPlan], row: Sequence[Any], header_row: int) -> None:
    """一行都没匹配上，几乎一定是「表头行号」设错了，直接报错而不是产出空行。"""
    if any(p.matched for p in plans):
        return
    shown = "、".join(str(h).strip() for h in row[:10] if not is_blank(h)) or "（空行）"
    raise MergeError(
        f"第 {header_row} 行没匹配到模板里的任何一列（这一行读到的是：{shown}）。"
        f"请检查「表头所在行」是否设成了这一行。"
    )


def _locate_stop_column(header_row: Sequence[Any], plans: Sequence[ColumnPlan],
                        stop_column: str, label: str) -> int | None:
    """在选区内查找停止标记列。先按模板列的字段名或别名找，再按表头文字找。"""
    if not stop_column:
        return None
    wanted = normalize_header(stop_column)
    for plan in plans:
        if not plan.matched:
            continue
        if normalize_header(plan.spec.field) == wanted:
            return plan.source_index
        if any(normalize_header(alias) == wanted for alias in plan.spec.match):
            return plan.source_index
    for index, header in enumerate(header_row):
        if normalize_header(header) == wanted:
            return index
    raise MergeError(f"{label}：选定范围内没有找到停止标记列「{stop_column}」（旧版称为数据结束列）。")


def _report_column_issues(
    plans: Sequence[ColumnPlan], row: Sequence[Any], stat: FileStat, label: str, log: LogFn
) -> None:
    stat.unmatched = [p.spec.field for p in plans if not p.matched]
    used = {p.source_index for p in plans if p.matched}
    stat.extra = [str(h) for i, h in enumerate(row) if i not in used and not is_blank(h)]
    if stat.unmatched:
        log("warn", f"⚠ {label}：源表里没有 {'、'.join(stat.unmatched)}，这些列留空")
    if stat.extra:
        log("info", f"ℹ {label}：源表多出的列未合并 → {'、'.join(stat.extra[:8])}")


def _hashable(value: Any) -> Any:
    return str(value) if isinstance(value, (list, dict, set)) else value


_MONTHS = "一 二 三 四 五 六 七 八 九 十 十一 十二".split()
_TITLE_PERIOD = re.compile(
    r"(?<!\d)(\d{4})(?:年(0?[1-9]|1[0-2]|十[一二]?|[一二三四五六七八九])月|[-./](0?[1-9]|1[0-2])(?!\d))"
)


def _title_periods(row: Sequence[Any]) -> Iterator[str]:
    """月报可能只在表头上方标注年月。清洗时用于提示本批存在月份标注。"""
    for value in row:
        if isinstance(value, dt.date):
            yield value.strftime("%Y-%m")
        elif isinstance(value, str):
            text = "".join(unicodedata.normalize("NFKC", value).split())
            for year, month, numeric in _TITLE_PERIOD.findall(text):
                number = _MONTHS.index(month) + 1 if month in _MONTHS else int(month or numeric)
                yield f"{year}-{number:02d}"


def _detail_key(values: Sequence[Any], plans: Sequence[ColumnPlan], trim: bool) -> tuple:
    key = []
    for plan in plans:
        index = plan.source_index
        value = values[index] if index is not None and index < len(values) else None
        if isinstance(value, str) and trim and plan.spec.trim:
            value = value.strip()
        if isinstance(value, bool):
            value = (bool, value)  # 区分 True 和 1、False 和 0
        key.append(None if value == "" else value)
    return tuple(key)


def _dedupe_key(row: Sequence[Any], indices: Sequence[int]) -> tuple:
    return tuple(_hashable(row[i]) if i < len(row) else None for i in indices)


def _is_subtotal_row(values: Sequence[Any], patterns: Sequence[str]) -> bool:
    for value in values[:6]:
        if isinstance(value, str):
            text = value.strip()
            if text and any(text == p or text.startswith(p) for p in patterns):
                return True
    return False


def _source_value(name: str, path: Path, sheet: str) -> Any:
    if name == "来源文件名":
        return path.name
    if name == "来源工作表":
        return sheet
    if name == "来源路径":
        return str(path)
    if name == "合并时间":
        return dt.datetime.now().replace(microsecond=0)
    return None


# ---------------------------------------------------------------- 从文件生成模板


TEXT_FORCE_KEYWORDS = ("身份证", "账号", "帐号", "卡号", "电话", "手机", "编号", "编码",
                       "单号", "工号", "邮编", "税号")
MONEY_KEYWORDS = ("金额", "价格", "费用", "税金", "税额", "单价", "工资", "合计")
STOP_COLUMN_NAMES = ("序号", "序", "no", "n", "序号no")


def _clean_header_name(header: Any) -> str:
    """列名清理：中文里的换行直接去掉（"课时标准\\n金额" → "课时标准金额"），英文保留空格。"""
    parts = str(header).split()
    if not parts:
        return ""
    if len(parts) > 1 and all(re.search(r"[\u4e00-\u9fff]", part) for part in parts):
        return "".join(parts)
    if len(parts) > 1 and all(re.search(r"[\u4e00-\u9fff]", part) for part in parts if part):
        return "".join(parts)
    return " ".join(parts)


def _looks_like_stop_header(header: Any) -> bool:
    text = normalize_header(str(header).split(" / ")[-1])
    if not text:
        return False
    return text.startswith("序号") or text in STOP_COLUMN_NAMES


def _has_subheaders(parent: dict[int, Any], child: dict[int, Any], spans: Callable) -> bool:
    """Recognise a subdivision, not merely a second line of text."""
    if len(parent) < 2 or len(child) < 2:
        return False

    # A parent can span blank columns or be repeated in each child column.
    groups = {}
    anchor, previous = None, None
    for index in sorted(parent.keys() | child.keys()):
        if index in parent:
            label = normalize_header(parent[index])
            if label != previous:
                anchor, previous = index, label
        if index in child and anchor in child:
            groups.setdefault(anchor, []).append(index)
    groups = {i: indices for i, indices in groups.items() if len(indices) > 1}
    if not groups:
        return False

    # Protect pure-text records under sparse single-line headers. Parallel
    # groups should repeat the *same* fields, or leave standalone fields empty.
    parts = [tuple(normalize_header(child[i]) for i in indices) for indices in groups.values()]
    repeated = len(set(parts)) < len(parts)
    parallel = len(groups) >= 2 and groups.keys() == parent.keys()
    if (min(parent) not in child or repeated or parallel) and all(
        isinstance(v, str) and _to_number(v) is None
        and not (re.search(r"\d{4}", v) and _looks_like_date(v)) for v in child.values()
    ):
        return True
    # Only ambiguous candidates need Excel's merge metadata. This also
    # supports year/month numbers as headers and a single subdivided group.
    return any(left in groups and groups[left][1] <= right for left, right in spans())


def _header_layout(source: SheetSource, start_column: int, from_row: int | None) -> tuple[int, int]:
    """Inspect at most 12 candidate rows and look ahead only while groups continue."""
    def labels_in(row):
        return {i: v for i, v in enumerate(row) if not is_blank(v)}

    begin = from_row or 1
    merged = None

    def all_spans():
        nonlocal merged
        if merged is None:
            end = (from_row or HEADER_SCAN_ROWS) + HEADER_SCAN_ROWS
            merged = source.header_spans(begin, end) if source.header_spans else []
        return merged

    def clipped_groups(number, width):
        # 跳过分组首列或只剩一个子列时，不能仅按相邻非空格推断表头层数。
        if not source.omitted_columns and start_column == 1:
            return
        for left, top, right, _ in all_spans():
            if top != number or left == right:
                continue
            children = {i - start_column for i in range(max(left, start_column),
                                                         min(right + 1, start_column + width))
                        if i not in source.omitted_columns}
            if children and len(children) < right - left + 1:
                yield children

    single = None
    for first, row in islice(source.rows, begin - 1, from_row or HEADER_SCAN_ROWS):
        labels = labels_in(row)
        if from_row is not None:
            break
        if not labels:
            continue
        if single is None:
            single = first
        if len(labels) == 1 and not any(group.isdisjoint(labels) for group in clipped_groups(first, len(row))):
            continue
        if any(re.match(r"^(单位|填报单位|制表|填表|统计日期|填报日期|负责人).*?[:：]",
                        str(value).strip()) for value in labels.values()):
            continue
        break
    else:
        if single is not None:
            return single, 1
        if from_row is not None:
            raise MergeError(f"找不到第 {from_row} 行表头，请核对表头行。")
        raise MergeError(f"前 {HEADER_SCAN_ROWS} 行未找到表头，请核对起始列、末列和表头行。")

    def spans():
        return ((left - start_column, right - start_column)
                for left, top, right, _ in all_spans() if top == first + depth - 1 and left < right)

    depth = 1
    occupied = set(labels)
    for row_no, row in islice(source.rows, HEADER_SCAN_ROWS):
        child = labels_in(row)
        if not child and occupied and source.header_spans:
            # 有些表的最下一层全部是上方纵向合并的延续。普通空行不计入表头。
            covered = {i for left, top, right, bottom in all_spans() if top < row_no <= bottom
                       for i in range(left - start_column, right - start_column + 1)}
            if occupied <= covered:
                depth += 1
                continue
        if not _has_subheaders(labels, child, spans):
            # 普通完整单行表头不必为了排除列读取整张表的合并信息。
            if (not child or labels.keys() == child.keys()
                    or not any(group.intersection(child) and labels.keys() - group
                               for group in clipped_groups(row_no - 1, len(row)))):
                break
        depth += 1
        labels = child
        occupied.update(child)
    if depth > HEADER_SCAN_ROWS and from_row is None:
        raise MergeError("表头可能超过 12 行，请核对原表后手动指定表头范围。")
    return first, depth


def detect_header_layouts(path: str | Path, profile: MergeProfile, *,
                          from_row: int | None = None) -> dict[str, tuple[int, int]]:
    """按原始行逐表判断 (起始行, 表头行数)，不继承上一个模板的行号或层数。"""
    raw = profile.clone()
    raw.source.header_row = raw.source.header_depth = 1
    raw.source.data_start_row = None
    path = Path(path)
    sources, close = open_sources(path, raw, probe_limit=(from_row or HEADER_SCAN_ROWS) + HEADER_SCAN_ROWS)
    layouts = {}
    try:
        for source in sources:
            try:
                layouts[source.sheet] = _header_layout(source, raw.source.start_column, from_row)
            except MergeError as exc:
                raise MergeError(f"{path.name}／{source.sheet}：{exc}") from exc
    finally:
        close()
    return layouts


def suggest_grouped_header(path: Path, profile: MergeProfile) -> tuple[int, int] | None:
    """保留旧接口，为第一张选中的工作表建议多行表头。"""
    layout = next(iter(detect_header_layouts(path, profile).values()))
    return layout if layout[1] > 1 else None


def header_candidates(
    path: str | Path, profile: MergeProfile, limit: int = HEADER_SCAN_ROWS, *, text_only: bool = False,
) -> dict[int, list[str]]:
    raw = profile.clone()
    raw.source.header_depth = 1
    sources, close = open_sources(Path(path), raw, probe_limit=max(limit, profile.source.header_row))
    candidates: dict[int, list[str]] = {}
    try:
        for number, row in sources[0].rows:
            if number > max(limit, profile.source.header_row):
                break
            if number <= limit or number == profile.source.header_row:
                values = [value for value in row if not is_blank(value)]
                if text_only and not all(isinstance(value, str) for value in values):
                    continue
                labels = [_clean_header_name(value) for value in values]
                if labels:
                    candidates[number] = labels
    finally:
        close()
    return candidates


def shared_header_candidates(
    paths: Sequence[str | Path], profile: MergeProfile,
) -> dict[int, list[str]]:
    """在各样表的相同行号比较表头文字，保留一致的候选行。"""
    common: dict[int, list[str]] | None = None
    for path in paths:
        candidates = header_candidates(path, profile, text_only=True)
        if common is None:
            common = candidates
            continue
        common = {
            number: labels for number, labels in common.items()
            if tuple(map(normalize_header, labels))
            == tuple(map(normalize_header, candidates.get(number, [])))
        }
        if not common:
            break
    return common or {}


def build_profile_from_files(
    paths: Sequence[str | Path],
    header_row: int | None = None,
    sheet: Any = None,
    guess_types: bool = True,
    header_depth: int | None = None,
    include_hidden_sheets: bool | None = None,
    start_column: int | None = None,
    end_column: int | None = None,
    *,
    source_rule: SourceRule | None = None,
) -> MergeProfile:
    """从共同表头和各文件中的数据样本生成一份模板。

    会自动处理常见的坑：
      · 列名去掉换行（"课时标准\\n金额" → "课时标准金额"）
      · 表头里有"序号"时，自动把它设成"停止标记列"，合计/签字行不会被合并
      · 类型采样遵守与合并相同的读取范围、跳过行列和结束方式
      · 身份证号、银行账号、电话这类列强制按文本；金额类按两位小数
    """
    from .profile import DedupeRule, OutputRule

    if not paths:
        raise MergeError("请先添加至少一个表格文件")

    path = Path(paths[0])
    automatic = header_row is None and header_depth is None
    header_row = 1 if header_row is None else header_row
    header_depth = 1 if header_depth is None else header_depth
    rule = deepcopy(source_rule) if source_rule else SourceRule()
    rule.header_row, rule.header_depth = header_row, header_depth
    rule.auto_header, rule.header_signature = automatic, []
    if sheet is not None:
        rule.sheets = sheet
    if start_column is not None:
        rule.start_column = start_column
    if end_column is not None:
        rule.end_column = end_column
    if include_hidden_sheets is not None:
        rule.include_hidden_sheets = include_hidden_sheets
    if rule.end_mode != "serial":
        rule.stop_column = ""
    try:
        rule.validate()
    except ValueError as exc:
        raise MergeError(str(exc)) from exc
    skeleton = MergeProfile(source=rule)

    layout = None
    headers: list[Any] | None = None
    signature: list[str] = []
    evidence: dict[str, set[str]] = {}
    for sample_path in map(Path, paths):
        # Manual selection can override a common suggestion, but must not
        # disguise mixed single- and multi-row inputs with the same top line.
        layouts = detect_header_layouts(sample_path, skeleton, from_row=None if automatic else header_row)
        for name, detected in layouts.items():
            if layout is None:
                layout = detected
                if automatic:
                    rule.header_row, rule.header_depth = layout
            elif detected != layout:
                raise MergeError(
                    f"{sample_path.name}／{name}：表头不一致。该表从第 {detected[0]} 行起识别到 "
                    f"{detected[1]} 行表头，首份样表从第 {layout[0]} 行起有 {layout[1]} 行。"
                    "请核对原表，按表头格式分批添加。"
                )
        sources, closer = open_sources(sample_path, skeleton)
        try:
            for source in sources:
                sample: list[Sequence[Any]] = []
                labels = []
                for row_no, row in source.rows:
                    if row_no < rule.header_row:
                        continue
                    if row_no == rule.header_row:
                        labels = [(index, normalize_header(value)) for index, value in enumerate(row)
                                  if not is_blank(value)]
                        if not labels:
                            break
                        current = sorted(label for _, label in labels)
                        if not all(current) or len(set(current)) != len(current):
                            raise MergeError(
                                f"{sample_path.name}／{source.sheet}：表头有重复列名或仅含标点的列名，"
                                "请核对表头行数、起始列和末列，或改成不同的列名。"
                            )
                        if headers is None:
                            headers = list(row)
                            signature = current
                            if rule.end_mode == "auto" and not rule.record_column:
                                rule.stop_column = next((_clean_header_name(value) for value in row
                                                         if _looks_like_stop_header(value)), "")
                        elif current != signature:
                            raise MergeError(
                                f"{sample_path.name}／{source.sheet}：从第 {rule.header_row} 行起与首份样表的"
                                "表头不一致，请核对列名和表头行数，或按格式分批添加。"
                            )
                        sample = [values for _, values in islice(_data_rows(source, skeleton, row), 200)]
                        break
                if not labels:
                    raise MergeError(f"{sample_path.name}／{source.sheet}：第 {rule.header_row} 行没有表头，请核对行号和列范围。")
                if guess_types:
                    for index, label in labels:
                        values = [row[index] for row in sample if index < len(row) and not is_blank(row[index])]
                        if values:
                            evidence.setdefault(label, set()).add(_guess_type(values))
        finally:
            closer()

    if headers is None:
        raise MergeError(f"第 {rule.header_row} 行没有表头内容，请改成正确的表头行号")

    columns: list[ColumnSpec] = []
    for header in headers:
        if is_blank(header):
            continue
        name = _clean_header_name(header)
        types = evidence.get(normalize_header(header), set())
        leaf = name.split(" / ")[-1]
        if _looks_like_stop_header(header) and rule.end_mode in ("auto", "serial"):
            spec_type, decimals = ("text" if "text" in types or not guess_types else "int"), None
        elif leaf == "培训时间" or any(word in leaf for word in TEXT_FORCE_KEYWORDS):
            spec_type, decimals = "text", None
        elif types == {"percent"}:
            spec_type, decimals = "percent", None
        elif any(word in leaf for word in MONEY_KEYWORDS):
            spec_type, decimals = "number", 2
        elif guess_types:
            if len(types) == 1:
                spec_type = next(iter(types))
            elif types <= {"date", "datetime"} and types:
                spec_type = "datetime"
            elif types <= {"int", "number", "percent"} and types:
                spec_type = "number"
            else:
                spec_type = "text"
            decimals = None
        else:
            spec_type, decimals = "text", None

        columns.append(ColumnSpec(field=name, match=[name],
                                  type=spec_type, decimals=decimals, required=len(paths) > 1,
                                  preserve_clock=spec_type == "date",
                                  date_format="%Y-%m-%d %H:%M:%S" if spec_type == "datetime" else "%Y-%m-%d"))

    rule.header_signature = header_signature(headers)
    profile = MergeProfile(
        profile_name=f"{path.stem} 模板",
        source=rule,
        columns=columns,
        dedupe=DedupeRule(enabled=False, keys=[columns[0].field] if columns else []),
        output=OutputRule(file_name_template=f"{path.stem}_合并_{{yyyyMMdd_HHmmss}}.xlsx"),
    )
    profile.output.add_source_columns = ["来源文件名"]
    return profile


def _guess_type(values: Sequence[Any]) -> str:
    """根据一列的值猜类型：text / int / number / date"""
    if not values:
        return "text"
    if all(_looks_like_date(v) for v in values):
        has_clock = any((isinstance(v, dt.datetime) and v.time() != dt.time())
                        or (isinstance(v, str) and ":" in v) for v in values)
        return "datetime" if has_clock else "date"
    if all(isinstance(v, str) and v.strip().endswith(("%", "％")) and _to_number(v) is not None
           for v in values):
        return "percent"
    numeric: list[float] = []
    for value in values:
        if isinstance(value, bool):
            return "text"
        if isinstance(value, (int, float)):
            numeric.append(float(value))
        elif isinstance(value, str):
            text = value.strip().replace(",", "")
            if re.fullmatch(r"0[0-9]+", text):
                return "text"
            try:
                numeric.append(float(text[:-1]) / 100 if text.endswith("%") else float(text))
            except ValueError:
                return "text"
        else:
            return "text"
    if not numeric or not all(map(math.isfinite, numeric)):
        return "text"
    if all(abs(v - int(v)) < 1e-9 for v in numeric):
        return "int"
    return "number"


def guess_column_types(sample_rows: Sequence[Sequence[Any]], columns: Sequence[str]) -> list[str]:
    """根据前若干行猜列类型（文本/整数/小数/日期）。"""
    guesses: list[str] = []
    for index in range(len(columns)):
        values = [r[index] for r in sample_rows if index < len(r) and not is_blank(r[index])]
        guesses.append(_guess_type(values))
    return guesses


def _looks_like_date(value: Any) -> bool:
    """判断一个值像不像日期：已经是日期，或是能解析的日期文本（纯数字不算，避免误判单号）。"""
    if isinstance(value, (dt.datetime, dt.date)):
        return True
    if isinstance(value, (int, float)):
        return False
    return isinstance(value, str) and _to_date(value) is not None


# ---------------------------------------------------------------- 写文件


_STRFTIME_TO_EXCEL = (
    ("%Y", "yyyy"), ("%y", "yy"), ("%m", "mm"), ("%d", "dd"),
    ("%H", "hh"), ("%M", "mm"), ("%S", "ss"),
)


def excel_date_format(fmt: str, with_time: bool = False) -> str:
    text = fmt
    for token, excel in _STRFTIME_TO_EXCEL:
        text = text.replace(token, excel)
    if text == fmt:
        return "yyyy-mm-dd hh:mm:ss" if with_time else "yyyy-mm-dd"
    return text


def _argb(color: str) -> str:
    color = color.strip().lstrip("#")
    return ("FF" + color.upper()) if len(color) == 6 else color.upper()


def _display_width(value: Any) -> int:
    if value is None:
        return 0
    if isinstance(value, (dt.date, dt.datetime)):
        return 10
    return sum(2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1 for ch in str(value))


def write_workbook(
    rows: Sequence[Sequence[Any]],
    profile: MergeProfile,
    out_path: str | Path,
    columns: Sequence[str] | None = None,
) -> Path:
    """把合并结果写成带统一表头样式的 xlsx。"""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if out_path.exists() and not profile.output.overwrite:
        out_path = unique_path(out_path)
    try:
        workbook = Workbook(write_only=True)
        append_sheet(workbook, rows, profile, columns)
        workbook.save(out_path)
    except PermissionError as exc:
        raise MergeError(
            f"无法写入这个文件：\n{out_path}\n\n"
            f"系统返回：{exc}\n\n"
            "常见原因：\n"
            "· 同名文件正在 Excel 里打开着 → 先关掉它\n"
            "· 文件夹只读 / 当前账号没有写权限 → 换一个文件夹（比如桌面）\n"
            "· 被安全软件拦截（文档保护、受控文件夹访问）→ 换个位置或加白名单"
        ) from exc
    except OSError as exc:
        raise MergeError(f"写入失败：{out_path}\n{exc}") from exc
    return out_path


def append_sheet(workbook, rows, profile, columns):
    header_fields = list(columns or [c.field for c in profile.columns])
    if len(rows) > 1_048_575:
        raise MergeError("数据超过 Excel 单工作表容量（含表头最多 1,048,576 行），请分批导出。")
    out = profile.output

    sheet = workbook.create_sheet((out.sheet_name or "汇总")[:31])

    header_font = Font(bold=out.header_bold, size=11)
    if out.header_font_color:
        header_font = Font(bold=out.header_bold, size=11, color=_argb(out.header_font_color))
    header_fill = None
    if out.header_fill:
        fill_color = _argb(out.header_fill)
        header_fill = PatternFill("solid", start_color=fill_color, end_color=fill_color)
    thin = Side(style="thin", color="FFD9D9D9")
    data_border = Border(left=thin, right=thin, top=thin, bottom=thin) if out.border_data else None

    if out.freeze_header:
        sheet.freeze_panes = "A2"
    if out.auto_filter and header_fields and rows:
        last_column = get_column_letter(len(header_fields))
        sheet.auto_filter.ref = f"A1:{last_column}{len(rows) + 1}"
    # openpyxl's worksheet writer uses this hook to emit the used range ahead
    # of the rows. The range also lets read-only consumers access row counts.
    last_column = get_column_letter(max(len(header_fields), max(map(len, rows), default=0), 1))
    dimension = f"A1:{last_column}{len(rows) + 1}"
    sheet.calculate_dimension = lambda: dimension
    if out.auto_fit_width:
        widths = [_display_width(name) for name in header_fields]
        for row in rows:
            for index, value in enumerate(row[:len(widths)]):
                if widths[index] < 53:
                    widths[index] = max(widths[index], _display_width(value))
        for index, width in enumerate(widths, start=1):
            sheet.column_dimensions[get_column_letter(index)].width = min(max(width + 2, 9), 55)
    sheet.row_dimensions[1].height = 22

    header_alignment = Alignment(horizontal="center", vertical="center")
    headers = []
    for name in header_fields:
        cell = WriteOnlyCell(sheet, value=str(name))
        cell.data_type = "s"
        cell.font = header_font
        cell.alignment = header_alignment
        if header_fill is not None:
            cell.fill = header_fill
        headers.append(cell)

    specs = list(profile.columns)
    date_formats = {
        i: excel_date_format(s.date_format, with_time=(s.type == "datetime"))
        for i, s in enumerate(specs) if s.type in ("date", "datetime")
    }
    number_formats = {
        i: ("0." + "0" * s.decimals) for i, s in enumerate(specs)
        if s.type == "number" and s.decimals
    }
    number_formats.update({i: "0.##%" for i, spec in enumerate(specs) if spec.type == "percent"})

    def formatted_row(row: Sequence[Any]) -> Iterator[Any]:
        for index, value in enumerate(row):
            is_date = isinstance(value, (dt.date, dt.datetime))
            literal_text = isinstance(value, str) and (value.startswith("=") or value in ERROR_CODES)
            if not (literal_text or is_date or index in number_formats or data_border is not None):
                yield value
                continue
            cell = WriteOnlyCell(sheet, value=value)
            if isinstance(value, str):
                cell.data_type = "s"
            if is_date:
                cell.number_format = date_formats.get(index, "yyyy-mm-dd")
                if (index < len(specs) and specs[index].preserve_clock and
                        isinstance(value, dt.datetime) and value.time() != dt.time()
                        and specs[index].type == "date"):
                    cell.number_format = "yyyy-mm-dd hh:mm:ss"
            elif index in number_formats:
                cell.number_format = number_formats[index]
            if data_border is not None:
                cell.border = data_border
            yield cell

    sheet.append(headers)
    for row in rows:
        sheet.append(formatted_row(row))


def unique_path(path: Path) -> Path:
    """避免覆盖：结果.xlsx → 结果_1.xlsx"""
    if not path.exists():
        return path
    for index in range(1, 1000):
        candidate = path.with_name(f"{path.stem}_{index}{path.suffix}")
        if not candidate.exists():
            return candidate
    raise MergeError("同名输出文件太多，请改一下输出文件名")


def resolve_output_name(profile: MergeProfile, out_dir: str | Path, profile_name: str = "") -> Path:
    name = profile.output.file_name_template or "合并结果_{yyyyMMdd_HHmmss}.xlsx"
    now = dt.datetime.now()
    replacements = (
        ("yyyy", f"{now.year:04d}"), ("yy", f"{now.year % 100:02d}"),
        ("MM", f"{now.month:02d}"), ("dd", f"{now.day:02d}"),
        ("HH", f"{now.hour:02d}"), ("mm", f"{now.minute:02d}"), ("ss", f"{now.second:02d}"),
    )

    def _fill(match: re.Match) -> str:
        inner = match.group(1)
        if inner.strip() == "name":
            return profile_name or profile.profile_name
        for token, value in replacements:
            inner = inner.replace(token, value)
        return inner

    name = re.sub(r"\{([^{}]*)\}", _fill, name)
    name = re.sub(r'[\\/:*?"<>|]', "_", name)
    if not name.lower().endswith((".xlsx", ".xlsm")):
        name += ".xlsx"
    return Path(out_dir) / name
