"""用合成表单验证"表头在第 3 行 + 序号结束列"的合并效果。"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from openpyxl import Workbook, load_workbook

from excel_merger import engine
from excel_merger.profile import ColumnSpec, MergeProfile, OutputRule, SourceRule

WORK = ROOT / ".formtest"

# 第 3 行表头（演示表头带换行，这里保留）
HEADERS = ["序号", "姓名", "身份证号", "职称", "课时标准\n金额", "课时\n数",
           "实发\n金额", "代缴\n税金", "应发\n金额", "银行账号", "所属银行",
           "项目名称", "培训内容", "培训时间", "专家电话", "组织者"]

COLUMNS = [
    ColumnSpec(field="序号", match=["序号", "编号"], type="int"),
    ColumnSpec(field="姓名", match=["姓名"], type="text"),
    ColumnSpec(field="身份证号", match=["身份证号", "身份证"], type="text"),
    ColumnSpec(field="职称", match=["职称"], type="text"),
    ColumnSpec(field="课时标准金额", match=["课时标准金额"], type="number", decimals=2),
    ColumnSpec(field="课时数", match=["课时数"], type="number"),
    ColumnSpec(field="实发金额", match=["实发金额"], type="number", decimals=2),
    ColumnSpec(field="代缴税金", match=["代缴税金"], type="number", decimals=2),
    ColumnSpec(field="应发金额", match=["应发金额"], type="number", decimals=2),
    ColumnSpec(field="银行账号", match=["银行账号", "账号"], type="text"),
    ColumnSpec(field="所属银行", match=["所属银行", "银行"], type="text"),
    ColumnSpec(field="项目名称", match=["项目名称"], type="text"),
    ColumnSpec(field="培训内容", match=["培训内容"], type="text"),
    ColumnSpec(field="培训时间", match=["培训时间"], type="text"),
]

PROFILE = MergeProfile(
    profile_name="课时费表单模板",
    source=SourceRule(header_row=3, stop_column="序号"),
    columns=COLUMNS,
    output=OutputRule(file_name_template="课时费汇总_{yyyyMMdd_HHmmss}.xlsx",
                      add_source_columns=["来源文件名"]),
)


def make_form(path: Path, rows: list[tuple], title: str = "培训课时费发放表") -> None:
    """生成一份合成表单：标题、单位、第3行表头、数据、合计、大写、签字。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["B1"] = title
    ws.merge_cells("B1:P1")
    ws["J2"] = "单位：元"
    ws.merge_cells("J2:M2")

    for index, header in enumerate(HEADERS, start=1):
        ws.cell(row=3, column=index, value=header)

    for offset, row in enumerate(rows, start=4):
        for index, value in enumerate(row, start=1):
            ws.cell(row=offset, column=index, value=value)

    total_row = 4 + len(rows)
    ws.cell(row=total_row, column=1, value="合计")
    ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=3)
    last = total_row + 1
    ws.cell(row=last, column=1, value="实发金额大写：")
    ws.merge_cells(start_row=last, start_column=1, end_row=last, end_column=3)
    ws.cell(row=last, column=4, value="肆仟元整")
    ws.merge_cells(start_row=last, start_column=4, end_row=last, end_column=8)
    ws.cell(row=last, column=9, value="应发金额大写：")
    ws.cell(row=last, column=10, value="肆仟柒佰陆拾壹元玖角整")
    ws.merge_cells(start_row=last, start_column=10, end_row=last, end_column=16)

    ws.cell(row=last + 2, column=2, value="部门主任签字：")
    ws.cell(row=last + 2, column=12, value="制表人：测试")
    ws.cell(row=last + 3, column=2, value="主管主任签字：")
    ws.cell(row=last + 4, column=2, value="中心主任签字：")
    ws.cell(row=last + 4, column=12, value="制表时间：2026年11月25日")

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def main() -> int:
    fails = 0

    def check(name: str, ok: bool, detail: str = "") -> None:
        nonlocal fails
        print(("  [PASS] " if ok else "  [FAIL] ") + name + ("" if ok else f"  {detail}"))
        if not ok:
            fails += 1

    one = WORK / "表单一_1条.xlsx"
    two = WORK / "表单二_3条.xlsx"
    three = WORK / "表单三_2条.xlsx"
    make_form(one, [(1, "测试人员01", "000000000000000001", "中级", 300, 10, 3000, 300, 3300,
                     "0000000000000000001", "中国工商银行", "项目A", "安全培训", "2026-11-20")])
    make_form(two, [
        (1, "测试人员02", "000000000000000003", "副高", 400, 12, 4800, 480, 5280,
         "0000000000000000002", "中国建设银行", "项目B", "技术培训", "2026-11-21"),
        (2, "测试人员03", "000000000000000005", "中级", 350, 8, 2800, 280, 3080,
         "0000000000000000003", "中国农业银行", "项目B", "技术培训", "2026-11-22"),
        (3, "测试人员04", "000000000000000007", "初级", 250, 6, 1500, 150, 1650,
         "0000000000000000004", "中国银行", "项目C", "岗前培训", "2026-11-23"),
    ])
    make_form(three, [
        (1, "测试人员05", "000000000000000009", "正高", 500, 10, 5000, 500, 5500,
         "0000000000000000005", "交通银行", "项目D", "管理培训", "2026-11-24"),
        (2, "周八", "000000000000000011", "中级", 300, 5, 1500, 150, 1650,
         "0000000000000000006", "招商银行", "项目D", "管理培训", "2026-11-24"),
    ])

    print("== 1. 单条合成表单 ==")
    result = engine.merge_files([one], PROFILE)
    check("排除合计、大写金额和签字行", result.total_rows == 1 and result.failed_files == 0)
    if result.rows:
        check("序号为 1", result.rows[0][0] == 1)
        check("账号前导零保留", result.rows[0][9] == "0000000000000000001")
        check("金额是数字", isinstance(result.rows[0][4], (int, float)))

    print("\n== 2. 三份一起合（1 条 + 3 条 + 2 条 = 6 行）==")
    result2 = engine.merge_files([one, two, three], PROFILE)
    for level, line in result2.logs:
        if level != "info":
            print("   ", level, line)
    check("总行数 = 6", result2.total_rows == 6, str(result2.total_rows))
    names = [r[1] for r in result2.rows]
    check("姓名顺序正确", names[:3] == ["测试人员01", "测试人员02", "测试人员03"], str(names))
    check("每行都带来源文件名", all(len(r) == 15 and r[-1] for r in result2.rows))

    if result2.total_rows:
        out = engine.write_workbook(result2.rows, PROFILE, WORK / "课时费汇总.xlsx",
                                    columns=result2.columns)
        print("\n  输出:", out)
        check("文件已生成", out.exists())
        wb = load_workbook(out)
        check("表头 15 列（14 + 来源文件名）", wb.active.max_column == 15, str(wb.active.max_column))
        check("数据 6 行", wb.active.max_row == 7, str(wb.active.max_row))
        wb.close()

    print(f"\n结果：{'全部通过' if fails == 0 else f'{fails} 项失败'}")
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
