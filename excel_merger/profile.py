"""合并模板（固定格式定义）的数据模型与读写。

一份模板 = 源文件怎么读 + 目标列从哪来 + 怎么清洗 + 输出成什么样。
模板保存为普通 JSON，可以直接手改，也可以在界面上编辑。
"""

from __future__ import annotations

import json
import re
import unicodedata
from collections.abc import Iterable
from dataclasses import dataclass, field, asdict
from pathlib import Path
from typing import Any

# ---------------------------------------------------------------- 列定义

COLUMN_TYPES = ("text", "number", "int", "percent", "date", "datetime", "bool")
TYPE_LABELS = {
    "text": "文本",
    "number": "数字",
    "percent": "百分比",
    "int": "整数",
    "date": "日期",
    "datetime": "日期时间",
    "bool": "是/否",
}

_MISSING = object()


@dataclass
class ColumnSpec:
    """一列输出字段的定义。"""

    field: str                                  # 输出列名
    match: list[str] = field(default_factory=list)   # 源表头别名，支持 * 通配
    type: str = "text"
    required: bool = False                      # 源表缺少这一列时是否终止
    decimals: int | None = None                 # 数字保留小数位
    date_format: str = "%Y-%m-%d"               # 日期输出格式（strftime）
    default: Any = None                         # 源列为空时填入的值
    trim: bool = True                           # 去掉首尾空白（含全角空格、换行）
    preserve_clock: bool = False                 # 自动日期列遇到时分秒时保留
    normalize_text: bool = True

    def __post_init__(self) -> None:
        if self.type not in COLUMN_TYPES:
            raise ValueError(f"未知的列类型：{self.type}")
        if isinstance(self.match, str):
            self.match = [self.match]
        if not self.match:
            self.match = [self.field]

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "ColumnSpec":
        known = {f for f in cls.__dataclass_fields__}  # type: ignore[attr-defined]
        return cls(**{k: v for k, v in data.items() if k in known})

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


# ---------------------------------------------------------------- 清洗规则


@dataclass
class DedupeRule:
    enabled: bool = True
    keys: list[str] = field(default_factory=list)   # 为空则整行比对
    keep: str = "first"                              # first | last

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> "DedupeRule":
        data = data or {}
        known = {f for f in cls.__dataclass_fields__}  # type: ignore[attr-defined]
        return cls(**{k: v for k, v in data.items() if k in known})


@dataclass
class SubtotalRule:
    """剔除夹在数据里的小计/合计行。"""

    enabled: bool = False
    patterns: list[str] = field(default_factory=lambda: ["合计", "小计", "总计", "汇总"])

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> "SubtotalRule":
        data = data or {}
        known = {f for f in cls.__dataclass_fields__}  # type: ignore[attr-defined]
        return cls(**{k: v for k, v in data.items() if k in known})


# ---------------------------------------------------------------- 分组汇总

AGGREGATIONS = ("sum", "count", "average", "max", "min", "first", "merge")
AGGREGATION_LABELS = {
    "sum": "求和",
    "count": "计数",
    "average": "平均值",
    "max": "最大值",
    "min": "最小值",
    "first": "保留首个值",
    "merge": "文本合并",
}
NUMERIC_TYPES = ("number", "int", "percent")
TEMPORAL_TYPES = ("date", "datetime")


def allowed_aggregations(column_type: str) -> tuple[str, ...]:
    """按列类型限制聚合方式：文本和是否列不做数值或日期比较。"""
    if column_type in NUMERIC_TYPES:
        return AGGREGATIONS
    if column_type in TEMPORAL_TYPES:
        return ("count", "max", "min", "first", "merge")
    return ("count", "first", "merge")


@dataclass
class GroupRule:
    """分组汇总：按哪些输出列分组，其余列怎么聚合。"""

    keys: list[str] = field(default_factory=list)
    aggregations: dict[str, str] = field(default_factory=dict)   # 输出列名 → AGGREGATIONS 之一

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> "GroupRule":
        if not isinstance(data, dict):
            return cls()
        raw_keys = data.get("keys")
        keys = ([k.strip() for k in raw_keys if isinstance(k, str) and k.strip()]
                if isinstance(raw_keys, (list, tuple)) else [])
        raw_aggs = data.get("aggregations")
        aggregations = ({str(name).strip(): str(method).strip()
                         for name, method in raw_aggs.items()
                         if isinstance(name, str) and isinstance(method, str) and name.strip() and method.strip()}
                        if isinstance(raw_aggs, dict) else {})
        return cls(keys=list(dict.fromkeys(keys)), aggregations=aggregations)


# ---------------------------------------------------------------- 源文件读取


MAX_COLUMN = 16384  # Excel 的 XFD 列
MAX_ROW = 1048576
END_MODES = ("auto", "row", "text", "blank", "serial", "sheet")


def parse_column(text: str) -> int:
    """界面输入的列字母或列号转为从 1 开始的列号。"""
    value = unicodedata.normalize("NFKC", text).strip().upper()
    number = 0
    if value.isascii() and value.isdecimal() and len(value) <= 5:
        number = int(value)
    elif value.isascii() and value.isalpha() and len(value) <= 3:
        for char in value:
            number = number * 26 + ord(char) - ord("A") + 1
    if not 1 <= number <= MAX_COLUMN:
        raise ValueError("列位置请填 A 到 XFD 的列字母，或 1 到 16384 的列号。")
    return number


def _parse_row(text: str) -> int:
    if text.isascii() and text.isdecimal() and len(text) <= 7:
        number = int(text)
        if 1 <= number <= MAX_ROW:
            return number
    raise ValueError(f"行号请填 1 到 {MAX_ROW} 之间的整数。")


def _parse_ranges(text: str, *, columns: bool) -> list[int]:
    parse = parse_column if columns else _parse_row
    label = "跳过列" if columns else "跳过行"
    spans = []
    for part in re.split(r"[,、;\n]", unicodedata.normalize("NFKC", text)):
        part = part.strip()
        if not part:
            continue
        ends = re.split(r"[-–—−]", part)
        if len(ends) > 2 or not all(end.strip() for end in ends):
            raise ValueError(f"{label}中的范围「{part}」格式不正确。")
        first, last = parse(ends[0].strip()), parse(ends[-1].strip())
        if first > last:
            raise ValueError(f"{label}中的范围「{part}」起点不能大于终点。")
        spans.append((first, last))
    # 先排序再展开，重复和交叠的长区间只展开一次。
    values: list[int] = []
    for first, last in sorted(spans):
        if values:
            first = max(first, values[-1] + 1)
        values.extend(range(first, last + 1))
    return values


def parse_rows(text: str) -> list[int]:
    """把 3,5-7 等原表行号转换成升序、无重复的列表。"""
    return _parse_ranges(text, columns=False)


def parse_columns(text: str) -> list[int]:
    """把 A,C-E,27 等原表列位置转换成从 1 开始的列号列表。"""
    return _parse_ranges(text, columns=True)


def format_ranges(values: Iterable[int], *, columns: bool = False) -> str:
    """将连续行号或列号压缩为可直接填回界面的区间。"""
    def label(value: int) -> str:
        return column_letter(value - 1) if columns else str(value)

    numbers = sorted(set(values))
    parts = []
    start = 0
    for i, number in enumerate(numbers):
        if i + 1 < len(numbers) and numbers[i + 1] == number + 1:
            continue
        first = numbers[start]
        parts.append(label(first) if first == number else f"{label(first)}-{label(number)}")
        start = i + 1
    return ",".join(parts)


@dataclass
class SourceRule:
    header_row: int = 1          # 表头在第几行（1 开始）
    data_start_row: int | None = None   # 默认表头行 +1
    skip_rows: list[int] = field(default_factory=list)   # 绝对行号，跳过
    sheets: Any = "all"          # "all" | ["Sheet1"] | ["*月*"]
    include_hidden_sheets: bool = False
    stop_column: str = ""        # 停止标记列的表头名称，如“序号”
    file_types: list[str] = field(
        default_factory=lambda: [".xlsx", ".xlsm", ".xls", ".csv"]
    )
    header_signature: list[str] = field(default_factory=list)
    header_depth: int = 1
    record_column: str = ""  # 此列为空的行跳过，继续读取下一行
    record_values: list[str] = field(default_factory=list)
    require_formula_results: bool = False
    start_column: int = 1            # 原表列号，从 1（A 列）开始，含首尾两列
    end_column: int | None = None    # None 读到最后一列，与 stop_column 无关
    auto_header: bool = False        # 自动识别的模板须在合并前复核表头布局
    data_end_row: int | None = None  # 固定末行模式下包含这一行
    skip_columns: list[int] = field(default_factory=list)  # 原表列号，从 1 开始
    end_mode: str = "auto"
    stop_text: str = "合计,总计,负责人签字"
    blank_count: int = 2
    skip_hidden_rows: bool = False
    skip_hidden_columns: bool = False
    skip_empty_columns: bool = True

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> "SourceRule":
        if data is None:
            return cls()
        if not isinstance(data, dict):
            raise ValueError("模板中的读取设置（source）格式不正确。")
        known = {f for f in cls.__dataclass_fields__}  # type: ignore[attr-defined]
        rule = cls(**{k: v for k, v in data.items() if k in known})
        if "end_mode" not in data and rule.stop_column:
            rule.end_mode = "serial"
        rule.validate()
        return rule

    @property
    def first_data_row(self) -> int:
        return self.data_start_row or (self.header_row + self.header_depth)

    @property
    def stop_prefixes(self) -> tuple[str, ...]:
        return tuple(s.strip() for s in re.split(r"[,，、;；\r\n]", self.stop_text) if s.strip())

    def _validate_columns(self) -> None:
        if type(self.start_column) is not int or not 1 <= self.start_column <= MAX_COLUMN:
            raise ValueError(f"起始列须在 A 到 XFD（1 到 {MAX_COLUMN}）之间。")
        if self.end_column is not None and (
            type(self.end_column) is not int or not 1 <= self.end_column <= MAX_COLUMN
        ):
            raise ValueError(f"末列须在 A 到 XFD（1 到 {MAX_COLUMN}）之间。")
        if self.end_column is not None and self.end_column < self.start_column:
            raise ValueError("末列不能在起始列左边。请检查原表的列字母。")

    @property
    def column_slice(self) -> slice:
        self._validate_columns()
        return slice(self.start_column - 1, self.end_column)

    def validate(self) -> None:
        """在反显列字母、跳过行和工作表之前，先检查手工修改的模板。"""
        def valid_row(number: Any) -> bool:
            return type(number) is int and 1 <= number <= MAX_ROW

        self._validate_columns()
        if not valid_row(self.header_row) or not valid_row(self.header_depth):
            raise ValueError(f"表头起始行和行数须为 1 到 {MAX_ROW} 之间的整数。")
        if self.header_row + self.header_depth - 1 > MAX_ROW:
            raise ValueError("表头超出 Excel 的总行数。")
        if self.data_start_row is not None:
            if not valid_row(self.data_start_row) or self.data_start_row < self.header_row + self.header_depth:
                raise ValueError("数据起始行必须是位于整个表头之后的有效行号。")
        if not isinstance(self.skip_rows, (list, tuple)) or not all(map(valid_row, self.skip_rows)):
            raise ValueError(f"跳过行须为 1 到 {MAX_ROW} 之间的行号列表。")
        if not isinstance(self.skip_columns, (list, tuple)) or not all(
            type(col) is int and 1 <= col <= MAX_COLUMN for col in self.skip_columns
        ):
            raise ValueError(f"跳过列须为 1 到 {MAX_COLUMN} 之间的列号列表。")
        if self.end_mode not in END_MODES:
            raise ValueError(f"数据结束方式须为 {'、'.join(END_MODES)} 之一。")
        if self.data_end_row is not None and not valid_row(self.data_end_row):
            raise ValueError(f"数据末行须为 1 到 {MAX_ROW} 之间的整数。")
        if self.end_mode == "row":
            if self.data_end_row is None:
                raise ValueError("选择固定末行时，请填写数据末行。")
            if self.data_end_row < self.first_data_row:
                raise ValueError("数据末行不能早于数据起始行。")
        if not isinstance(self.stop_text, str) or (self.end_mode == "text" and not self.stop_prefixes):
            raise ValueError("请填写停止文字，多个关键词用逗号分隔。")
        if not valid_row(self.blank_count):
            raise ValueError(f"连续空行数须为 1 到 {MAX_ROW} 之间的整数。")
        if self.sheets is not None and not isinstance(self.sheets, str):
            if not isinstance(self.sheets, (list, tuple)) or not self.sheets or not all(
                isinstance(name, str) and name.strip() for name in self.sheets
            ):
                raise ValueError("工作表须为名称或名称列表。")
        if not isinstance(self.stop_column, str):
            raise ValueError("停止标记列请填写表头中的列名，或留空。")
        if self.end_mode == "serial" and not self.stop_column.strip():
            raise ValueError("按序号停止时，请填写停止标记列的表头名称。")
        if not all(isinstance(flag, bool) for flag in (
            self.skip_hidden_rows, self.skip_hidden_columns, self.skip_empty_columns
        )):
            raise ValueError("跳过隐藏行、隐藏列和空列的开关须为 true 或 false。")
        if not isinstance(self.include_hidden_sheets, bool) or not isinstance(self.auto_header, bool):
            raise ValueError("包含隐藏工作表和自动识别表头的开关须为 true 或 false。")


# ---------------------------------------------------------------- 输出设置


@dataclass
class OutputRule:
    file_name_template: str = "合并结果_{yyyyMMdd_HHmmss}.xlsx"
    sheet_name: str = "汇总"
    add_source_columns: list[str] = field(default_factory=list)  # 允许值见 UI
    freeze_header: bool = True
    auto_filter: bool = True
    auto_fit_width: bool = True
    header_bold: bool = True
    header_fill: str = "DCE6F1"      # ARGB 或 RRGGBB，空串表示不填充
    header_font_color: str = "1F3864"
    border_data: bool = False
    overwrite: bool = False

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> "OutputRule":
        data = data or {}
        known = {f for f in cls.__dataclass_fields__}  # type: ignore[attr-defined]
        return cls(**{k: v for k, v in data.items() if k in known})


# ---------------------------------------------------------------- 模板


@dataclass
class MergeProfile:
    profile_name: str = "未命名模板"
    source: SourceRule = field(default_factory=SourceRule)
    columns: list[ColumnSpec] = field(default_factory=list)
    dedupe: DedupeRule = field(default_factory=lambda: DedupeRule(enabled=False))
    group: GroupRule = field(default_factory=GroupRule)
    subtotal: SubtotalRule = field(default_factory=SubtotalRule)
    trim_text: bool = True
    drop_empty_rows: bool = True
    output: OutputRule = field(default_factory=OutputRule)
    round_integers: bool = False

    # -- 序列化 ------------------------------------------------------
    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "MergeProfile":
        return cls(
            profile_name=data.get("profileName", "未命名模板"),
            source=SourceRule.from_dict(data.get("source")),
            columns=[ColumnSpec.from_dict(c) for c in data.get("columns", [])],
            dedupe=DedupeRule.from_dict(data.get("dedupe")),
            group=GroupRule.from_dict(data.get("group")),
            subtotal=SubtotalRule.from_dict(data.get("subtotal")),
            trim_text=bool(data.get("trimText", True)),
            round_integers=bool(data.get("roundIntegers", False)),
            drop_empty_rows=bool(data.get("dropEmptyRows", True)),
            output=OutputRule.from_dict(data.get("output")),
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "profileName": self.profile_name,
            "source": asdict(self.source),
            "columns": [c.to_dict() for c in self.columns],
            "dedupe": asdict(self.dedupe),
            "group": asdict(self.group),
            "subtotal": asdict(self.subtotal),
            "trimText": self.trim_text,
            "roundIntegers": self.round_integers,
            "dropEmptyRows": self.drop_empty_rows,
            "output": asdict(self.output),
        }

    @classmethod
    def load(cls, path: str | Path) -> "MergeProfile":
        raw = json.loads(Path(path).read_text(encoding="utf-8-sig"))
        return cls.from_dict(raw)

    def save(self, path: str | Path) -> None:
        # 用带 BOM 的 UTF-8：记事本 / VS Code 打开时中文不会乱码
        Path(path).write_text(
            json.dumps(self.to_dict(), ensure_ascii=False, indent=2),
            encoding="utf-8-sig",
        )

    # -- 校验 --------------------------------------------------------
    def validate(self) -> list[str]:
        problems: list[str] = []
        if not self.columns:
            problems.append("模板里还没有任何输出列，请至少添加一列。")
        seen: set[str] = set()
        for col in self.columns:
            if not col.field.strip():
                problems.append("有一列没有填写列名。")
                continue
            if col.field in seen:
                problems.append(f"输出列名重复：{col.field}")
            seen.add(col.field)
        try:
            self.source.validate()
        except ValueError as exc:
            problems.append(str(exc))
        if self.dedupe.enabled and self.dedupe.keys:
            missing = [k for k in self.dedupe.keys if k not in seen]
            if missing:
                problems.append(f"去重用的列不在输出列里：{'、'.join(missing)}")
        return problems

    def clone(self) -> "MergeProfile":
        return MergeProfile.from_dict(self.to_dict())


# ---------------------------------------------------------------- 默认模板

DEFAULT_PROFILE = MergeProfile(
    profile_name="默认模板（按列名对齐）",
    columns=[
        ColumnSpec(field="订单号", match=["订单编号", "单号", "*订单号*"], type="text", required=True),
        ColumnSpec(field="客户名称", match=["客户", "客户名", "客户名称"], type="text"),
        ColumnSpec(field="下单日期", match=["日期", "下单日期", "订单日期"], type="date"),
        ColumnSpec(field="金额", match=["金额", "总金额", "金额(元)"], type="number", decimals=2, default=0),
        ColumnSpec(field="备注", match=["备注", "说明"], type="text"),
    ],
    dedupe=DedupeRule(enabled=False, keys=["订单号"]),
    output=OutputRule(add_source_columns=["来源文件名"]),
)


def column_letter(index: int) -> str:
    """0 -> A, 25 -> Z, 26 -> AA"""
    if type(index) is not int or index < 0:
        raise ValueError("列号须从 1 开始。")
    letters = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        letters = chr(65 + rem) + letters
    return letters
