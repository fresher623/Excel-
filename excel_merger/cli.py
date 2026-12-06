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
from .profile import MergeProfile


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
    parser.add_argument("--preview", type=int, default=None, help="只处理每个文件的前 N 行，用于检查")
    parser.add_argument("--dedupe", metavar="列名", default=None, help="按指定列去重（逗号分隔多列）")
    parser.add_argument("--quiet", action="store_true", help="不打印每条日志")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return parser


def main(argv: list[str] | None = None) -> int:
    enforce_offline()
    # 中文 Windows 的控制台是 GBK，遇到 ✓ 这类字符会直接抛异常；改成替换而不是崩溃
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")           # type: ignore[union-attr]
        except Exception:
            pass
    args = build_parser().parse_args(argv)

    if args.make_template:
        try:
            profile = engine.build_profile_from_files([args.make_template, *args.files], header_row=args.header_row,
                                                      header_depth=args.header_depth)
        except (engine.MergeError, OSError, ValueError) as exc:
            print(f"生成模板失败：{exc}", file=sys.stderr)
            return 1
        target = Path(args.out)
        if target.suffix.lower() != ".json":
            target = target / f"{Path(args.make_template).stem}.json"
        target.parent.mkdir(parents=True, exist_ok=True)
        profile.save(target)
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
        if args.dedupe or args.header_row is not None or args.header_depth is not None:
            print("修改列规则或表头请使用单表模板（-t）。", file=sys.stderr)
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
    if args.header_row is not None:
        profile.source.header_row = args.header_row
    if args.header_depth is not None:
        profile.source.header_depth = args.header_depth
    if args.dedupe:
        profile.dedupe.enabled = True
        profile.dedupe.keys = [k.strip() for k in args.dedupe.split(",") if k.strip()]

    problems = profile.validate()
    if problems:
        print("模板有问题：\n  " + "\n  ".join(problems), file=sys.stderr)
        return 1

    result = engine.merge_files(
        files, profile, on_log=log, max_rows_per_file=args.preview)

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
