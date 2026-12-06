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
from dataclasses import dataclass, field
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

from .profile import ColumnSpec, MergeProfile, column_letter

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
                 round_integers: bool = False, location: str = "") -> Any:
    """把源单元格的值转成模板要求的类型，转不了就记一笔并给默认值。"""
    if isinstance(value, str):
        if spec.type != "text" or spec.normalize_text:
            value = unicodedata.normalize("NFKC", value)
        if trim and spec.trim:
            value = value.strip().strip("\u3000").strip()
        if value in BLANK_TOKENS:
            value = None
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


def _select_sheets(workbook, rule) -> list[Any]:
    sheets = {ws.title: ws for ws in workbook.worksheets}
    names = _sheet_names([(name, ws.sheet_state != "visible") for name, ws in sheets.items()], rule)
    return [sheets[name] for name in names]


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


def _header_merges(workbook, sheet, first: int, last: int) -> list[tuple]:
    """Read-only worksheets omit merge metadata. Stream the XML without retaining cells."""
    ranges = []
    parser = expat.ParserCreate(namespace_separator="}")

    def start(name, attrs):
        if name.rsplit("}", 1)[-1] == "mergeCell":
            left, top, right, bottom = range_boundaries(attrs["ref"])
            if first <= top <= last:
                ranges.append((left, top, right, min(last, bottom)))

    parser.StartElementHandler = start
    with workbook._archive.open(sheet._worksheet_path) as stream:
        parser.ParseFile(stream)
    return ranges


def _combine_header_rows(rows, rule, merges=None):
    """Emit a single logical header at its starting row, keeping original data row numbers."""
    if rule.header_depth == 1:
        yield from rows
        return
    first = rule.header_row
    last = first + rule.header_depth - 1
    levels = []
    for number, row in rows:
        if first <= number <= last:
            levels.append(list(row))
            if number < last:
                continue
            width = max(map(len, levels))
            for level in levels:
                level.extend([None] * (width - len(level)))
            if merges is None:  # CSV represents repeating parent labels with empty cells.
                for level in levels[:-1]:
                    parent = None
                    for index, value in enumerate(level):
                        if not is_blank(value):
                            parent = value
                        else:
                            level[index] = parent
            else:
                for left, top, right, bottom in merges:
                    if left > width:
                        continue
                    label = levels[top - first][left - 1]
                    for level in levels[top - first:bottom - first + 1]:
                        for col in range(left - 1, min(right, width)):
                            level[col] = label
            headers = []
            for parts in zip(*levels):
                labels = []
                for part in parts:
                    if not is_blank(part):
                        label = _clean_header_name(part)
                        if not labels or labels[-1] != label:
                            labels.append(label)
                headers.append(" / ".join(labels))
            yield first, headers
        else:
            yield number, row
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


def _open_xls(path, rule):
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
        for name in _sheet_names(available, rule):
            sheet = book.sheet_by_name(name)
            spans = _xls_spans(sheet, rule.header_row, rule.header_row + rule.header_depth - 1)
            sources.append(SheetSource(path, name, _combine_header_rows(rows(sheet), rule, spans)))
        return sources, book.release_resources
    except Exception:
        book.release_resources()
        raise


def open_sources(path: Path, profile: MergeProfile, *, inspect_formulas: bool = False) -> tuple[list[SheetSource], Callable[[], None]]:
    """打开文件，返回其中每个要处理的工作表 + 一个关闭回调。"""
    suffix = path.suffix.lower()

    if suffix == ".csv":
        rows = _combine_header_rows(_iter_csv_rows(path), profile.source)
        return [SheetSource(path, "(CSV)", rows)], rows.close

    if suffix == ".xls":
        return _open_xls(path, profile.source)

    if suffix not in (".xlsx", ".xlsm"):
        raise MergeError(f"不支持的文件类型：{suffix}")

    workbook = load_workbook(path, read_only=True, data_only=True)
    formula_book = None
    try:
        sheets = _select_sheets(workbook, profile.source)
        if inspect_formulas:
            formula_book = load_workbook(path, read_only=True, data_only=False)
    except Exception:
        workbook.close()
        raise

    def rows_of(ws, missing):
        values = ws.iter_rows(values_only=True)
        if formula_book is None:
            yield from enumerate(values, start=1)
            return
        formulas = formula_book[ws.title].iter_rows()
        for index, (row, cells) in enumerate(zip(values, formulas), start=1):
            missing[:] = [cell.coordinate for value, cell in zip(row, cells)
                          if value is None and cell.data_type == "f"]
            yield index, row

    def close():
        workbook.close()
        if formula_book is not None:
            formula_book.close()

    sources = []
    try:
        for ws in sheets:
            missing: list[str] = []
            rule = profile.source
            merges = (_header_merges(workbook, ws, rule.header_row, rule.header_row + rule.header_depth - 1)
                      if rule.header_depth > 1 else [])
            rows = _combine_header_rows(rows_of(ws, missing), rule, merges)
            sources.append(SheetSource(path, ws.title, rows, missing))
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
    def choose(names):
        if not names:
            raise MergeError("该文件没有可预览的工作表。")
        if selected in names:
            return selected
        for pattern in patterns:
            for name in names:
                if fnmatch.fnmatch(name, pattern):
                    return name
        return names[0]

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
            name = choose(names)
            sheet = book.sheet_by_name(name)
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
        name = choose(names)
        reader.read_strings()
        apply_stylesheet(reader.archive, reader.wb)
        sheet = _PreviewWorksheet(reader.wb, name, sheets[name], reader.shared_strings)
        rows = sheet.iter_rows(max_row=SOURCE_PREVIEW_ROWS, max_col=SOURCE_PREVIEW_COLUMNS,
                               values_only=True)
        try:
            display_rows = sample(rows)
            width = max((i for row in display_rows for i, value in enumerate(row, 1) if value), default=0)
            return SourcePreview(names, name, [row[:width] for row in display_rows])
        finally:
            rows.close()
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
    if not signature:
        return False
    stored = profile.source.header_signature
    plans = plan_columns(headers, profile)
    if not any(plan.matched for plan in plans) or any(
        plan.spec.required and not plan.matched for plan in plans
    ):
        return False
    try:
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


def match_saved_profiles(
    files: Sequence[Path], candidates: Sequence[tuple[Path, MergeProfile]],
) -> list[tuple[Path, MergeProfile]]:
    """Find profiles whose sheet rules and headers match the entire batch."""
    if not files:
        return []
    matches = list(candidates)
    for file in files:
        header_cache: dict[tuple, list[tuple[str, list[str]]]] = {}
        matching_file = []
        for path, profile in matches:
            rule = profile.source
            sheets = rule.sheets
            key = (rule.header_row, rule.header_depth, tuple(sheets) if isinstance(sheets, list) else sheets,
                   rule.include_hidden_sheets)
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
    cancelled: bool = False
    coercion: CoercionStats = field(default_factory=CoercionStats)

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


def merge_files(
    paths: Iterable[str | Path],
    profile: MergeProfile,
    on_log: LogFn | None = None,
    on_progress: ProgressFn | None = None,
    cancel: threading.Event | None = None,
    max_rows_per_file: int | None = None,
) -> MergeResult:
    """按模板合并多个文件。"""
    file_list = [Path(p) for p in paths]
    result = MergeResult()
    log = on_log or (lambda level, msg: result.logs.append((level, msg)))

    field_names = [c.field for c in profile.columns]
    header_fields = field_names + list(profile.output.add_source_columns)
    result.columns = header_fields

    field_index = {name: i for i, name in enumerate(field_names)}
    key_indices = (
        [field_index[k] for k in profile.dedupe.keys if k in field_index]
        if profile.dedupe.enabled else []
    )
    seen: dict[tuple, int] = {}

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
            sources, closer = open_sources(path, profile, inspect_formulas=True)
        except MergeError as exc:
            log("error", f"✗ {path.name}：{exc}")
            result.stats.append(FileStat(path=path, ok=False, error=str(exc)))
            continue
        except Exception as exc:
            log("error", f"✗ {path.name}：无法打开（{exc}）")
            result.stats.append(FileStat(path=path, ok=False, error=f"无法打开：{exc}"))
            continue

        remaining = max_rows_per_file
        try:
            for source in sources:
                if cancel is not None and cancel.is_set():
                    result.cancelled = True
                    break
                if remaining is not None and remaining <= 0:
                    break
                stat = _merge_one_sheet(
                    source, profile, result, log,
                    key_indices, seen, remaining,
                )
                result.stats.append(stat)
                if remaining is not None:
                    remaining -= stat.rows_out + stat.dropped_dup
        finally:
            closer()

    if result.coercion.failed:
        log("warn", f"⚠ 有 {result.coercion.summary()} 的值无法按模板类型识别，已填默认值")
    if on_progress:
        on_progress(len(file_list), len(file_list), "")
    return result


def _merge_one_sheet(
    source: SheetSource,
    profile: MergeProfile,
    result: MergeResult,
    log: LogFn,
    key_indices: list[int],
    seen: dict[tuple, int],
    max_rows_per_file: int | None,
) -> FileStat:
    stat = FileStat(path=source.path, sheet=source.sheet)
    rule = profile.source
    label = f"{source.path.name}／{source.sheet}"
    plans: list[ColumnPlan] | None = None
    stop_index: int | None = None
    record_index: int | None = None
    started = len(result.rows)
    added_keys: list[tuple] = []
    replaced_rows: dict[int, list[Any]] = {}
    coercion = CoercionStats()

    def rollback() -> None:
        for key in added_keys:
            del seen[key]
        for index, original in replaced_rows.items():
            result.rows[index] = original
        del result.rows[started:]
        result.dedup_removed -= stat.dropped_dup
        stat.dropped_dup = 0
        stat.rows_out = 0

    try:
        for row_no, row in source.rows:
            if row_no < rule.header_row:
                continue
            if source.missing_formula_cache:
                addresses = "、".join(source.missing_formula_cache)
                log("warn", f"⚠ {label}：公式单元格 {addresses} 没有已保存的计算结果，按空值读取")

            if row_no == rule.header_row:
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
                stop_index = _locate_stop_column(row, plans, rule.stop_column, label)
                if rule.record_column:
                    record_index = next((p.source_index for p in plans if p.matched and
                                         p.spec.field == rule.record_column), None)
                    if record_index is None:
                        raise MergeError(f"{label}：没有找到记录筛选列「{rule.record_column}」")
                continue

            if plans is None:
                continue        # 表头行是空的，整表跳过
            if row_no < rule.first_data_row or row_no in rule.skip_rows:
                continue

            values = list(row) + [None] * max(0, len(plans) + 2 - len(row))
            if record_index is not None:
                key = values[record_index] if record_index < len(values) else None
                if is_blank(key) or (rule.record_values and str(key).strip() not in rule.record_values):
                    stat.dropped_empty += 1
                    continue
            if rule.require_formula_results and source.missing_formula_cache:
                raise MergeError(f"{label}：第 {row_no} 行的公式缺少已保存的结果。请重新计算并保存源表。")

            # 数据结束判断：像"序号"这种列一旦不是数字，说明数据区结束（下面是合计/大写/签字）
            if stop_index is not None:
                marker = values[stop_index] if stop_index < len(values) else None
                if not _is_number_like(marker):
                    log("info", f"ℹ {label}：第 {row_no} 行「{rule.stop_column}」不是数字，数据到此结束")
                    break

            if profile.drop_empty_rows and all(is_blank(v) for v in values):
                stat.dropped_empty += 1
                continue
            if profile.subtotal.enabled and _is_subtotal_row(values, profile.subtotal.patterns):
                stat.dropped_subtotal += 1
                continue

            stat.rows_in += 1
            merged = [
                coerce_value(
                    values[plan.source_index] if plan.matched and plan.source_index < len(values) else None,
                    plan.spec,
                    coercion,
                    trim=profile.trim_text, round_integers=profile.round_integers,
                    location=f"第 {row_no} 行" if plan.spec.type == "int" else "",
                )
                for plan in plans
            ]
            merged.extend(_source_value(name, source.path, source.sheet) for name in profile.output.add_source_columns)

            if profile.drop_empty_rows and all(is_blank(v) for v in merged[: len(profile.columns)]):
                stat.dropped_empty += 1
                continue

            if profile.dedupe.enabled:
                key = _dedupe_key(merged, key_indices) if key_indices else tuple(map(_hashable, merged[: len(profile.columns)]))
                if key in seen:
                    result.dedup_removed += 1
                    stat.dropped_dup += 1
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

    if plans is None:
        stat.ok = False
        stat.error = f"第 {rule.header_row} 行没有任何表头内容"
        log("error", f"✗ {source.path.name}：{stat.error}")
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
    """找到"数据结束列"在源表里的列号。先按模板列的字段名/别名找，再按表头文字找。"""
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
    raise MergeError(f"{label}：没有找到数据结束列「{stop_column}」")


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


def suggest_grouped_header(path: Path, profile: MergeProfile) -> tuple[int, int] | None:
    """Suggest consecutive group levels; a plain title spanning the sheet is excluded."""
    from itertools import islice

    raw = profile.clone()
    raw.source.header_depth = 1
    sources, close = open_sources(Path(path), raw)
    try:
        sheet_name = sources[0].sheet
        rows = [list(row) for _, row in islice(sources[0].rows, 12)]
    finally:
        close()
    first = None
    spans = None
    for i, (parent, child) in enumerate(zip(rows, rows[1:])):
        parent_labels = [v for v in parent if not is_blank(v)]
        child_labels = [v for v in child if not is_blank(v)]
        # A group has a named anchor and an empty neighbour above a named child.
        subdivision = any(is_blank(parent[j] if j < len(parent) else None)
                          and not is_blank(child[j]) and any(not is_blank(v) for v in parent[:j])
                          for j in range(1, len(child)))
        possible_group = (len(parent_labels) >= 2 and len(child_labels) >= 2 and subdivision
                          and all(isinstance(v, str) and _to_number(v) is None and not _looks_like_date(v)
                                  for v in parent_labels + child_labels))
        if possible_group and path.suffix.lower() != ".csv":
            if spans is None and path.suffix.lower() == ".xls":
                import xlrd
                with xlrd.open_workbook(str(path), formatting_info=True, on_demand=True) as book:
                    spans = _xls_spans(book.sheet_by_name(sheet_name), 1, len(rows))
            if spans is None:
                book = load_workbook(path, read_only=True)
                try:
                    spans = _header_merges(book, book[sheet_name], 1, len(rows))
                finally:
                    book.close()
            possible_group = any(top == i + 1 and right > left
                                 for left, top, right, _ in spans)
        if possible_group:
            if first is None:
                first = i
        elif first is not None:
            return first + 1, i - first + 1
        elif len(parent_labels) >= 2:
            break  # do not mistake sparse records further down the table for a new header
    if first is not None:
        return first + 1, len(rows) - first
    return None


def header_candidates(
    path: str | Path, profile: MergeProfile, limit: int = 12, *, text_only: bool = False,
) -> dict[int, list[str]]:
    sources, close = open_sources(Path(path), profile)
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
    sheet: Any = "all",
    guess_types: bool = True,
    header_depth: int | None = None,
    include_hidden_sheets: bool = False,
) -> MergeProfile:
    """从共同表头和各文件中的数据样本生成一份模板。

    会自动处理常见的坑：
      · 列名去掉换行（"课时标准\\n金额" → "课时标准金额"）
      · 表头里有"序号"时，自动把它设成"数据结束列"，合计/签字行不会被合并
      · 采样时到"序号不是数字"就停，列类型不会被合计行、大写行带偏
      · 身份证号、银行账号、电话这类列强制按文本；金额类按两位小数
    """
    from .profile import DedupeRule, OutputRule, SourceRule

    if not paths:
        raise MergeError("请先添加至少一个表格文件")

    path = Path(paths[0])
    if header_row is None and header_depth is None:
        probe = MergeProfile(source=SourceRule(sheets=sheet, include_hidden_sheets=include_hidden_sheets))
        header_row, header_depth = suggest_grouped_header(path, probe) or (1, 1)
    header_row = 1 if header_row is None else header_row
    header_depth = 1 if header_depth is None else header_depth
    if header_depth < 1 or header_row < 1:
        raise MergeError("表头起始行和行数必须大于零。")
    rule = SourceRule(header_row=header_row, sheets=sheet, header_depth=header_depth,
                      include_hidden_sheets=include_hidden_sheets)
    skeleton = MergeProfile(source=rule)

    headers: list[Any] | None = None
    stop_index: int | None = None
    signature: list[tuple[int, str]] = []
    evidence: dict[int, set[str]] = {}
    for sample_path in map(Path, paths):
        sources, closer = open_sources(sample_path, skeleton)
        try:
            for source in sources:
                sample: list[Sequence[Any]] = []
                found_header = False
                for row_no, row in source.rows:
                    if row_no < header_row:
                        continue
                    if row_no == header_row:
                        found_header = True
                        labels = [(index, normalize_header(value)) for index, value in enumerate(row)
                                  if not is_blank(value)]
                        if not labels:
                            break
                        if headers is None:
                            headers = list(row)
                            signature = labels
                            stop_index = next(
                                (index for index, value in enumerate(row) if _looks_like_stop_header(value)),
                                None,
                            )
                        elif labels != signature:
                            raise MergeError(f"{sample_path.name}／{source.sheet}：第 {header_row} 行与首份样表的表头不一致。")
                        continue
                    if stop_index is not None:
                        marker = row[stop_index] if stop_index < len(row) else None
                        if not _is_number_like(marker):
                            break
                    sample.append(row)
                    if len(sample) >= 200:
                        break
                if not found_header or not labels:
                    raise MergeError(f"{sample_path.name}／{source.sheet}：第 {header_row} 行没有表头，请确认行号。")
                if guess_types:
                    for index, _ in signature:
                        values = [row[index] for row in sample if index < len(row) and not is_blank(row[index])]
                        if values:
                            evidence.setdefault(index, set()).add(_guess_type(values))
        finally:
            closer()

    if headers is None or all(is_blank(h) for h in headers):
        raise MergeError(f"第 {header_row} 行没有表头内容，请改成正确的表头行号")
    if len({label for _, label in signature}) != len(signature):
        raise MergeError("共同表头有重复列名，无法自动区分。请先为这些列设置不同名称。")

    columns: list[ColumnSpec] = []
    used_names: set[str] = set()
    stop_column = ""
    for index, header in enumerate(headers):
        if is_blank(header):
            continue
        base = _clean_header_name(header)
        if not base:
            continue
        name, suffix = base, 2
        while name in used_names:
            name = f"{base}_{suffix}"
            suffix += 1
        used_names.add(name)
        if index == stop_index:
            stop_column = name

        leaf = name.split(" / ")[-1]
        if index == stop_index:
            spec_type, decimals = "int", None
        elif leaf == "培训时间" or any(word in leaf for word in TEXT_FORCE_KEYWORDS):
            spec_type, decimals = "text", None
        elif evidence.get(index) == {"percent"}:
            spec_type, decimals = "percent", None
        elif any(word in leaf for word in MONEY_KEYWORDS):
            spec_type, decimals = "number", 2
        elif guess_types:
            types = evidence.get(index, set())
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

        columns.append(ColumnSpec(field=name, match=[_clean_header_name(header) or str(header)],
                                  type=spec_type, decimals=decimals, required=len(paths) > 1,
                                  preserve_clock=spec_type == "date",
                                  date_format="%Y-%m-%d %H:%M:%S" if spec_type == "datetime" else "%Y-%m-%d"))

    rule.header_signature = header_signature(headers)
    rule.stop_column = stop_column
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
