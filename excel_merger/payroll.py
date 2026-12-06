"""从工资工作簿的表四生成按教师和年份的工资汇总。"""

import re
import unicodedata
from collections import defaultdict
from dataclasses import replace
from decimal import Decimal
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ERROR_CODES

from . import engine
from .profile import ColumnSpec, MergeProfile, SourceRule


SHEET = "表4（教师月工资发放花名表）"
PAYROLL_SHEETS = (
    "表1（单位绩效工资额度核定表）",
    "表2（教师月工资发放台账）",
    "表3（职级制校正职月发放台账）",
    SHEET,
    "表5（职级制校正职月工资发放花名表）",
)
SUMMARY_SHEET = "表4（教师工资年度汇总）"
TITLE = "表四教师工资年度汇总"
PERIOD = re.compile(r"(?<!\d)(\d{4})\s*年\s*(?:\(\s*(\d{1,2})\s*\)|(\d{1,2}))\s*月")
UNIT = re.compile(r"^单位\s*\(\s*盖章\s*\)\s*:\s*(.*)$")


def _periods(text):
    return {(int(year), int(padded_month or month)) for year, padded_month, month in PERIOD.findall(text)}


def sheet_choices(files):
    """List the payroll worksheets shared by every imported workbook."""
    if not files:
        return ()
    common = set(PAYROLL_SHEETS)
    for file in files:
        path = Path(file)
        try:
            if path.suffix.lower() == ".xls":
                import xlrd
                with xlrd.open_workbook(str(path), on_demand=True) as book:
                    names = [n for n, state in zip(book.sheet_names(), book._sheet_visibility) if state == 0]
            elif path.suffix.lower() in (".xlsx", ".xlsm"):
                book = load_workbook(path, read_only=True)
                try:
                    names = [ws.title for ws in book.worksheets if ws.sheet_state == "visible"]
                finally:
                    book.close()
            else:
                return ()
        except Exception:
            # A damaged or encrypted book goes through normal file diagnostics.
            return ()
        common.intersection_update(names)
        if not common:
            break
    return tuple(sheet for sheet in PAYROLL_SHEETS if sheet in common)


def matches(files):
    return SHEET in sheet_choices(files)


def sheet_profile(file, sheet):
    """Build a profile using the source headers and the known row layout for this sheet."""
    index = PAYROLL_SHEETS.index(sheet)
    roster = index >= 3
    rule = SourceRule(sheets=[sheet], header_row=2 if index == 3 else 3, header_depth=4,
                      record_column="姓名" if roster else "项目", require_formula_results=True)
    if not roster:
        suffix = "额度" if index == 0 else "支出数"
        rule.record_values = [f"{month}月{suffix}" for month in range(1, 13)]
    profile = MergeProfile(profile_name=sheet, source=rule)
    entries = engine.detect_headers(file, profile, require_all=True)
    headers = [v for v in entries[0][1] if v] if entries else []
    required = {"序号", "姓名", "工作岗位", "实发工资额"} if roster else {"项目"}
    if not required.issubset(headers) or len(set(headers)) != len(headers):
        raise engine.MergeError(f"{Path(file).name}／{sheet}：表头缺失、重复或与原版布局不符。")
    for label in headers:
        kind = "text" if label in ("姓名", "工作岗位", "项目") else "number"
        if label == "序号":
            kind = "int"
        profile.columns.append(ColumnSpec(field=label, type=kind, required=True,
                                          normalize_text=label != "姓名"))
    rule.header_signature = engine.header_signature(headers)
    profile.output.sheet_name = sheet
    profile.output.file_name_template = "{name}_{yyyyMMdd_HHmmss}.xlsx"
    profile.output.add_source_columns = ["来源文件名", "来源工作表"]
    return profile


def _read_period(file, profile):
    """The first row of table four holds both the reporting unit and the payroll period."""
    raw = MergeProfile(source=replace(profile.source, header_depth=1))
    sources, close = engine.open_sources(Path(file), raw)
    try:
        _, row = next(sources[0].rows, (0, ()))
    finally:
        close()
    units = set()
    periods = set()
    for value in row:
        if not isinstance(value, str):
            continue
        text = unicodedata.normalize("NFKC", value).strip()
        unit = UNIT.fullmatch(text)
        if unit and unit[1].strip():
            units.add(unit[1].strip())
        periods.update(_periods(text))
    if len(units) != 1:
        raise engine.MergeError(f"{Path(file).name}／{SHEET}：请在表四首行填写唯一的「单位（盖章）」名称。")
    if len(periods) != 1 or not all(1 <= month <= 12 and year > 0 for year, month in periods):
        raise engine.MergeError(f"{Path(file).name}／{SHEET}：请在表四首行标题填写唯一、有效的工资年月。")
    named_periods = _periods(unicodedata.normalize("NFKC", Path(file).stem))
    if named_periods and named_periods != periods:
        year, month = next(iter(periods))
        raise engine.MergeError(f"{Path(file).name}／{SHEET}：文件名的年月与表内 {year}年{month}月 不一致。")
    year, month = periods.pop()
    return units.pop(), year, month


def _annual_summary(profile, result, preview_limit, log):
    source_columns = result.columns
    name_index = source_columns.index("姓名")
    net_index = source_columns.index("实发工资额")
    amount_indices = [i for i, spec in enumerate(profile.columns) if spec.type == "number"]
    detail_indices = [i for i, name in enumerate(source_columns)
                      if name not in {"序号", "姓名", "来源路径"}]
    periods = {}
    months = {}
    stats_by_path = {str(stat.path): stat for stat in result.stats}
    for row in result.rows:
        path = row[-1]
        name = row[name_index]
        if not name or name in ERROR_CODES or row[net_index] is None:
            raise engine.MergeError(f"{path}／{SHEET}：姓名或实发工资额缺失，请核对源表。")
        if path not in periods:
            periods[path] = _read_period(path, profile)
        unit, year, month = periods[path]
        key = unit, name, year, month
        previous = months.get(key)
        if previous is None:
            months[key] = row
            continue
        different = [source_columns[i] for i in detail_indices if previous[i] != row[i]]
        label = f"{unit}／{name}／{year:04d}年{month:02d}月"
        if different:
            raise engine.MergeError(
                f"{label}有多条工资记录，明细不同：{'、'.join(different)}。\n"
                f"来源：{previous[-1]}\n来源：{path}\n请核对两处记录，保留要汇总的版本后重试。")
        result.dedup_removed += 1
        stats_by_path[path].dropped_dup += 1
        if log:
            log("info", f"{label}重复的工资明细已跳过：{path}")

    by_year = defaultdict(list)
    for (unit, name, year, month), row in months.items():
        by_year[unit, name, year].append((month, row))
    shown = []
    for key, records in sorted(by_year.items()):
        records.sort(key=lambda entry: entry[0])
        amounts = []
        for index in amount_indices:
            values = [Decimal(str(row[index])) for _, row in records if row[index] is not None]
            amounts.append(sum(values, Decimal(0)) if values else None)
        month_list = "、".join(f"{month:02d}" for month, _ in records)
        sources = "；".join(f"{month:02d}月：{Path(row[-1]).name}" for month, row in records)
        shown.append([*key, len(records), month_list, *amounts, sources])

    summary = MergeProfile(profile_name=TITLE)
    summary.columns = [
        ColumnSpec(field="单位"), ColumnSpec(field="姓名"),
        ColumnSpec(field="年份", type="int"), ColumnSpec(field="汇总月数", type="int"),
        ColumnSpec(field="已计入月份"),
        *(replace(profile.columns[i], decimals=2) for i in amount_indices),
        ColumnSpec(field="各月来源文件"),
    ]
    summary.output.sheet_name = SUMMARY_SHEET
    result.columns = [spec.field for spec in summary.columns]
    result.rows = shown if preview_limit is None else shown[:preview_limit]
    if log:
        log("info", f"共核对 {len(months)} 条有效月度记录、汇总 {len(shown)} 条教师年度记录，"
                    f"跳过 {result.dedup_removed} 条重复。")
    return summary, result


def merge(files, *, preview_limit=None, log=None, progress=None, cancel=None):
    profile = sheet_profile(files[0], SHEET)
    profile.output.add_source_columns = ["来源路径"]
    for file in files[1:]:
        if not engine.match_saved_profiles([file], [(Path(), profile)]):
            raise engine.MergeError(f"{Path(file).name}／{SHEET}：表头与首份文件不一致。")
    result = engine.merge_files(files, profile, on_log=log, on_progress=progress, cancel=cancel)
    if result.cancelled:
        return profile, result
    if result.failed_files:
        raise engine.MergeError("\n".join(f"{s.path.name}／{SHEET}：{s.error}"
                                           for s in result.stats if not s.ok))
    if result.coercion.failed:
        raise engine.MergeError(f"{SHEET}：{result.coercion.summary()}，请核对源数据。")
    return _annual_summary(profile, result, preview_limit, log)


def write(profile, result, destination):
    destination = engine.unique_path(Path(destination))
    destination.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=destination.parent, suffix=".xlsx", delete=False) as handle:
        temp = Path(handle.name)
    book = Workbook(write_only=True)
    try:
        engine.append_sheet(book, result.rows, profile, result.columns)
        book.save(temp)
        temp.rename(destination)
        return destination
    finally:
        book.close()
        temp.unlink(missing_ok=True)
