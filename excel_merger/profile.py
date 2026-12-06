"""合并模板（固定格式定义）的数据模型与读写。

一份模板 = 源文件怎么读 + 目标列从哪来 + 怎么清洗 + 输出成什么样。
模板保存为普通 JSON，可以直接手改，也可以在界面上编辑。
"""

from __future__ import annotations

import json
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


# ---------------------------------------------------------------- 源文件读取


@dataclass
class SourceRule:
    header_row: int = 1          # 表头在第几行（1 开始）
    data_start_row: int | None = None   # 默认表头行 +1
    skip_rows: list[int] = field(default_factory=list)   # 绝对行号，跳过
    sheets: Any = "all"          # "all" | ["Sheet1"] | ["*月*"]
    include_hidden_sheets: bool = False
    stop_column: str = ""        # 这一列一旦不是数字就停止读本表（如"序号"），留空=读到表尾
    file_types: list[str] = field(
        default_factory=lambda: [".xlsx", ".xlsm", ".xls", ".csv"]
    )
    header_signature: list[str] = field(default_factory=list)
    header_depth: int = 1
    record_column: str = ""  # 此列为空的行跳过，继续读取下一行
    record_values: list[str] = field(default_factory=list)
    require_formula_results: bool = False

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> "SourceRule":
        data = data or {}
        known = {f for f in cls.__dataclass_fields__}  # type: ignore[attr-defined]
        return cls(**{k: v for k, v in data.items() if k in known})

    @property
    def first_data_row(self) -> int:
        return self.data_start_row or (self.header_row + self.header_depth)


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
        if self.source.header_row < 1:
            problems.append("表头行号必须 ≥ 1。")
        if self.source.header_depth < 1:
            problems.append("表头行数必须 ≥ 1。")
        if self.source.first_data_row < self.source.header_row + self.source.header_depth:
            problems.append("数据起始行必须在整个表头之后。")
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
    letters = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        letters = chr(65 + rem) + letters
    return letters
