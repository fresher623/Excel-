"""命令行批量合并：适合放进 .bat 或计划任务里定时跑。

示例：
    python -m excel_merger.cli -t templates/销售.json -o output samples/*.xlsx
    python -m excel_merger.cli --make-template samples/01.xlsx -o templates/新模板.json
"""

from __future__ import annotations

import argparse
import glob
import sys
from pathlib import Path

from . import APP_NAME, __version__, engine, payroll
from .offline import enforce_offline
from .profile import (AGGREGATIONS, AGGREGATION_LABELS, END_MODES, GroupRule, MergeProfile, SourceRule,
                       parse_column, parse_columns, parse_rows)

AGGREGATION_CODES = {code: code for code in AGGREGATIONS} | {label: code for code, label in AGGREGATION_LABELS.items()}


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excel-merge",
        description=f"{APP_NAME} 命令行版：按模板把多个表格合并成一个 xlsx",
    )
    parser.add_argument("files", nargs="*", help="要合并的文件（支持通配符展开后的多个路径）")
    parser.add_argument("-t", "--template", help="模板 json 路径")
    parser.add_argument("-o", "--out", default="output", help="输出目录或输出文件路径")
    parser.add_argument("--make-template", metavar="样例文件",
                        help="按这个文件的表头生成一份模板，配合 -o 指定模板路径")
    parser.add_argument("--header-row", type=int, help="表头起始行号")
    parser.add_argument("--header-depth", type=int, help="连续表头行数，例如两层表头填 2")
    parser.add_argument("--data-start-row", "--start-row", type=int, help="数据起始行号，默认从表头下一行开始")
    parser.add_argument("--data-end-row", "--end-row", type=int, help="数据末行，含该行")
    parser.add_argument("--start-column", type=parse_column, help="起始列，含该列，例如 C 或 3")
    parser.add_argument("--end-column", type=parse_column, help="末列，含该列，例如 G 或 7")
    parser.add_argument("--skip-rows", type=parse_rows, metavar="行号", help="跳过原表行，例如 4,6-9")
    parser.add_argument("--skip-columns", type=parse_columns, metavar="列号", help="跳过原表列，例如 B,D-F")
    parser.add_argument("--skip-hidden-rows", action=argparse.BooleanOptionalAction, help="跳过隐藏行")
    parser.add_argument("--skip-hidden-columns", action=argparse.BooleanOptionalAction, help="跳过隐藏列")
    parser.add_argument("--skip-empty-columns", action=argparse.BooleanOptionalAction,
                        help="跳过表头为空的列，关闭时按原列字母补上列名")
    parser.add_argument("--end-mode", choices=END_MODES,
                        help="数据结束方式，auto 自动，row 固定末行，text 指定文字，blank 连续空行，serial 序号，sheet 表尾")
    parser.add_argument("--stop-text", help="遇到以指定文字开头的行停止，多个关键词用逗号分隔")
    parser.add_argument("--blank-count", type=int, help="遇到连续多少个空行时停止")
    parser.add_argument("--stop-column", help="停止标记列的表头名称，例如 序号，该列非数字时停止")
    parser.add_argument("--preview", type=int, default=None, help="每文件取前 N 行，按姓名汇总时取整批汇总的前 N 行")
    parser.add_argument("--summarize-names", action="store_true",
                        help="本次按姓名汇总数值，暂停模板的按列去重（旧写法，等同于按「姓名」列分组）")
    parser.add_argument("--group", action="store_true",
                        help="使用模板保存的分组汇总配置（依据列和各列聚合方式）")
    parser.add_argument("--group-by", metavar="列名", action="append", default=None,
                        help="按指定列分组，多列用逗号分隔，可重复；未指定时沿用模板保存的依据列")
    parser.add_argument("--agg", metavar="列名=方式", action="append", default=None,
                        help="指定某一列的聚合方式：sum、count、average、max、min、first、merge 或中文名，可重复")
    parser.add_argument("--remove-identical", action="store_true",
                        help="本次清洗业务列完全相同的明细（不看表头上方的年月），可先清洗再分组汇总")
    parser.add_argument("--dedupe", metavar="列名", default=None, help="按指定列去重（逗号分隔多列）")
    parser.add_argument("--quiet", action="store_true", help="不打印每条日志")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return parser


def _source_options(args: argparse.Namespace) -> dict:
    """生成和使用模板时共用同一套覆盖规则。未指定的开关保留模板原值。"""
    options = {k: v for k, v in vars(args).items() if k in SourceRule.__dataclass_fields__ and v is not None}
    if "end_mode" not in options:
        modes = {"data_end_row": "row", "stop_text": "text", "blank_count": "blank", "stop_column": "serial"}
        requested = [mode for field, mode in modes.items() if field in options]
        if len(requested) > 1:
            raise ValueError("指定了多个结束条件，请用 --end-mode 选择要使用的方式。")
        if requested:
            options["end_mode"] = requested[0]
    return options


def main(argv: list[str] | None = None) -> int:
    enforce_offline()
    # 中文 Windows 的控制台是 GBK，遇到 ✓ 这类字符会直接抛异常；改成替换而不是崩溃
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")           # type: ignore[union-attr]
        except Exception:
            pass
    args = build_parser().parse_args(argv)
    batch_options = args.summarize_names or args.remove_identical or args.group or args.group_by or args.agg
    if batch_options and (args.make_template or not args.template or args.dedupe is not None):
        print("本次按姓名汇总、清洗完全相同的数据或分组汇总请用 -t 指定模板，"
              "不能同时使用 --make-template 或 --dedupe。", file=sys.stderr)
        return 2
    if args.summarize_names and (args.group or args.group_by or args.agg):
        print("--summarize-names 是按「姓名」列汇总的旧写法，不能和 --group、--group-by、--agg 同时使用。",
              file=sys.stderr)
        return 2
    try:
        options = _source_options(args)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        return 2

    if args.make_template:
        try:
            rule = SourceRule(**options)
            rule.validate()
            profile = engine.build_profile_from_files(
                [args.make_template, *args.files], header_row=args.header_row, header_depth=args.header_depth,
                source_rule=rule,
            )
        except (engine.MergeError, OSError, ValueError) as exc:
            print(f"生成模板失败：{exc}", file=sys.stderr)
            return 1
        target = Path(args.out)
        if target.suffix.lower() != ".json":
            target = target / f"{Path(args.make_template).stem}.json"
        try:
            target.parent.mkdir(parents=True, exist_ok=True)
            profile.save(target)
        except OSError as exc:
            print(f"无法保存模板 {target}。请换一个可写入的文件夹。{exc}", file=sys.stderr)
            return 1
        print(f"已生成模板：{target}（{len(profile.columns)} 列：{'、'.join(c.field for c in profile.columns)}）")
        return 0

    if not args.files:
        print("没有指定要合并的文件。", file=sys.stderr)
        return 2

    def log(level: str, message: str) -> None:
        if not args.quiet or level in ("error", "warn"):
            print(f"[{level}] {message}")

    files = []
    for pattern in args.files:
        if Path(pattern).exists() or not glob.has_magic(pattern):
            files.append(pattern)
            continue
        matches = sorted(glob.glob(pattern))
        if not matches:
            print(f"没有文件匹配：{pattern}", file=sys.stderr)
            return 1
        files.extend(matches)
    if args.preview is not None and args.preview < 1:
        print("预览行数必须大于 0。", file=sys.stderr)
        return 2
    if not args.template:
        if not payroll.matches(files):
            print("请选择单表模板（-t），或提供含表四「教师月工资发放花名表」的工作簿。", file=sys.stderr)
            return 2
        if args.dedupe or options:
            print("修改读取范围、表头或去重规则请使用单表模板（-t）。", file=sys.stderr)
            return 2
        try:
            profile, result = payroll.merge(files, preview_limit=args.preview, log=log)
            target = Path(args.out)
            if target.suffix.lower() != ".xlsx":
                target = target / (payroll.TITLE + ".xlsx")
            print(f"已导出表四 {result.total_rows} 条教师年度汇总：{payroll.write(profile, result, target)}")
        except Exception as exc:
            print(f"表四处理失败：{exc}", file=sys.stderr)
            return 1
        return 0

    try:
        profile = MergeProfile.load(args.template)
    except Exception as exc:
        print(f"模板读取失败：{exc}", file=sys.stderr)
        return 1
    source = profile.source
    changed = {field for field, value in options.items() if value != getattr(source, field)}
    if changed & {"header_row", "header_depth"}:
        source.data_start_row = None
    if changed & {"header_row", "header_depth", "start_column", "end_column",
                  "skip_columns", "skip_hidden_columns", "skip_empty_columns"}:
        source.header_signature = []
        source.auto_header = False
    for field, value in options.items():
        setattr(source, field, value)
    if args.dedupe:
        profile.dedupe.enabled = True
        profile.dedupe.keys = [k.strip() for k in args.dedupe.split(",") if k.strip()]

    if batch_options and profile.dedupe.enabled:
        log("info", "本次暂停模板的按列去重。")
        profile.dedupe.enabled = False

    group = None
    if args.group or args.group_by or args.agg:
        group = GroupRule(keys=list(profile.group.keys), aggregations=dict(profile.group.aggregations))
        if args.group_by:
            keys = [k.strip() for item in args.group_by for k in item.replace("，", ",").split(",") if k.strip()]
            group.keys = list(dict.fromkeys(keys))
        chosen = []
        for item in args.agg or []:
            name, sep, method = item.partition("=")
            code = AGGREGATION_CODES.get(method.strip().lower()) if sep else None
            if not sep or not name.strip() or code is None:
                print(f"--agg 的写法应为「列名=方式」，方式可用：{'、'.join(AGGREGATION_LABELS)}。", file=sys.stderr)
                return 2
            chosen.append(name.strip())
            group.aggregations[name.strip()] = code
        if not group.keys:
            group.keys = [engine.default_group_key(profile.columns)]
        on_keys = [name for name in chosen if name in group.keys]
        if on_keys:
            print(f"「{'、'.join(on_keys)}」是汇总依据列，不能设置聚合方式。", file=sys.stderr)
            return 2
        if group.keys:
            log("info", f"本次按「{'」＋「'.join(group.keys)}」分组汇总。")
    problems = profile.validate()
    if problems:
        print("模板有问题：\n  " + "\n  ".join(problems), file=sys.stderr)
        return 1

    try:
        result = engine.merge_files(
            files, profile, on_log=log, max_rows_per_file=args.preview,
            summarize_names=args.summarize_names, remove_identical=args.remove_identical, group=group)
    except engine.MergeError as exc:
        print(f"合并失败：{exc}", file=sys.stderr)
        return 1

    if profile.source.auto_header and result.failed_files:
        print("自动模板有文件未通过校验，未生成部分结果。请核对表头或分批处理。", file=sys.stderr)
        return 3
    if result.total_rows == 0:
        print("没有读到任何数据，未生成文件。", file=sys.stderr)
        return 1

    out = Path(args.out)
    if out.suffix.lower() in (".xlsx", ".xlsm"):
        target = out
    else:
        target = engine.resolve_output_name(profile, out)
    try:
        written = engine.write_workbook(result.rows, profile, target, columns=result.columns)
    except (engine.MergeError, OSError, ValueError) as exc:
        print(f"导出失败：{exc}", file=sys.stderr)
        return 1
    print(f"完成：{result.total_rows} 行 → {written}")
    if result.failed_files:
        print(f"注意：{result.failed_files} 个文件处理失败。", file=sys.stderr)
        return 3
    return 0


if __name__ == "__main__":
    sys.exit(main())
