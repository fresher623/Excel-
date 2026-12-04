"""端到端冒烟测试：不依赖界面，直接验证合并引擎。"""

from __future__ import annotations

import sys
import datetime as dt
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))

from openpyxl import load_workbook

from excel_merger import engine
from excel_merger.profile import ColumnSpec, MergeProfile, OutputRule, SourceRule
import gen_samples

PASS, FAIL = 0, 0


def check(name: str, condition: bool, detail: str = "") -> None:
    global PASS, FAIL
    if condition:
        PASS += 1
        print(f"  [PASS] {name}")
    else:
        FAIL += 1
        print(f"  [FAIL] {name} {detail}")


def std_profile() -> MergeProfile:
    return MergeProfile(
        source=SourceRule(header_row=1),
        columns=[
            ColumnSpec(field="订单号", match=["订单编号", "单号", "*订单号*"], type="text", required=True),
            ColumnSpec(field="客户名称", match=["客户", "客户名"], type="text"),
            ColumnSpec(field="下单日期", match=["日期", "下单日期"], type="date"),
            ColumnSpec(field="金额", match=["金额", "总金额"], type="number", decimals=2, default=0),
            ColumnSpec(field="备注", match=["备注"], type="text"),
        ],
        output=OutputRule(add_source_columns=["来源文件名"]),
    )


def main() -> None:
    print("== 1. 生成样例文件 ==")
    files = gen_samples.main()
    for f in files:
        print("  ", f.name, f"({f.stat().st_size} bytes)")
    check("样例文件数量", len(files) == 4)
    east, north, south, csv_file = files

    print("\n== 2. 自动生成模板 ==")
    auto = engine.build_profile_from_files([east])
    print("   字段:", [c.field for c in auto.columns])
    print("   类型:", [(c.field, c.type) for c in auto.columns])
    check("识别出 5 列", len(auto.columns) == 5, str(len(auto.columns)))
    check("类型猜对（日期/金额）",
          [c.type for c in auto.columns][2:4] == ["date", "number"],
          str([c.type for c in auto.columns]))

    print("\n== 3. 别名匹配合并（表头一致的三份文件） ==")
    profile = std_profile()
    batch = [east, north, csv_file]
    result = engine.merge_files(batch, profile)
    print("   入表行数:", result.total_rows, " 成功:", result.ok_files, " 失败:", result.failed_files)
    for level, line in result.logs:
        print("   ", level, line)
    check("没有失败文件", result.failed_files == 0, str([s.error for s in result.stats]))
    check("总行数 = 12", result.total_rows == 12, str(result.total_rows))

    print("\n== 4. 类型转换 ==")
    money = [r[3] for r in result.rows]
    dates = [r[2] for r in result.rows]
    check("金额都是数字", all(isinstance(m, (int, float)) for m in money), str(money))
    check('"12,480.00" → 12480.0', 12480.0 in money, str(money))
    check("日期都是 date", all(isinstance(d, dt.date) for d in dates), str(dates))
    check('"2024/3/7" → 2024-03-07', dt.date(2024, 3, 7) in dates)
    check("来源文件名已附加", all(len(r) == 6 for r in result.rows))

    print("\n== 5. 表头在第 3 行 + 剔除小计行 ==")
    shifted = engine.build_profile_from_files([south], header_row=3)
    check("表头行 3 识别出 5 列", len(shifted.columns) == 5, str(len(shifted.columns)))
    shifted.subtotal.enabled = True
    sub = engine.merge_files([south], shifted)
    for level, line in sub.logs:
        print("   ", level, line)
    check("华南合并 4 行（剔除空行和小计）", sub.total_rows == 4, str(sub.total_rows))
    sub_dates = [r[2] for r in sub.rows]
    check('"2024年3月10日" → 2024-03-10', dt.date(2024, 3, 10) in sub_dates, str(sub_dates))

    print("\n== 6. 去重（跨文件重复订单） ==")
    dedup_profile = profile.clone()
    dedup_profile.dedupe.enabled = True
    dedup_profile.dedupe.keys = ["订单号"]
    dedup = engine.merge_files([east, north], dedup_profile)
    check("去重后 8 行（9-1）", dedup.total_rows == 8, str(dedup.total_rows))
    check("去重计数 = 1", dedup.dedup_removed == 1, str(dedup.dedup_removed))

    print("\n== 7. 必需列缺失要报错且不写半截数据 ==")
    broken = profile.clone()
    broken.columns.append(ColumnSpec(field="不存在的列", match=["绝不存在的表头"], required=True))
    bad = engine.merge_files([east], broken)
    check("识别为失败", bad.failed_files == 1, str(bad.failed_files))
    check("报错里有列名", any("不存在的列" in s.error for s in bad.stats), str([s.error for s in bad.stats]))
    check("没有留下半截行", bad.total_rows == 0, str(bad.total_rows))

    print("\n== 8. 写盘并回读 ==")
    out_dir = ROOT / "output"
    out = engine.resolve_output_name(profile, out_dir)
    written = engine.write_workbook(result.rows, profile, out, columns=result.columns)
    print("   输出:", written)
    check("文件已生成", written.exists())
    book = load_workbook(written)
    sheet = book.active
    print("   表头:", [c.value for c in sheet[1]])
    print("   首行:", [c.value for c in sheet[2]])
    check("表头 6 列", sheet.max_column == 6, str(sheet.max_column))
    check("数据 12 行 + 表头", sheet.max_row == 13, str(sheet.max_row))
    check("日期单元格是日期格式", "yy" in sheet["C2"].number_format.lower(), sheet["C2"].number_format)
    check("金额带两位小数格式", sheet["D2"].number_format == "0.00", sheet["D2"].number_format)
    check("冻结首行", sheet.freeze_panes == "A2", str(sheet.freeze_panes))
    check("自动筛选", sheet.auto_filter.ref is not None, str(sheet.auto_filter.ref))
    book.close()

    print("\n== 9. 模板保存 / 读取往返 ==")
    tpl = ROOT / "templates" / "_tmp_roundtrip.json"
    profile.save(tpl)
    loaded = MergeProfile.load(tpl)
    check("保存后读回完全一致", loaded.to_dict() == profile.to_dict())
    check("中文没有乱码", loaded.columns[0].field == "订单号", loaded.columns[0].field)
    tpl.unlink(missing_ok=True)

    print("\n== 10. 边界 ==")
    check("空文件列表返回 0 行", engine.merge_files([], profile).total_rows == 0)
    missing = engine.merge_files([ROOT / "nope.xlsx"], profile)
    check("不存在的文件记为失败", missing.failed_files == 1)

    print(f"\n结果：{PASS} 通过 / {FAIL} 失败")
    sys.exit(1 if FAIL else 0)


if __name__ == "__main__":
    main()
