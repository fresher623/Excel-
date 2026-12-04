"""生成演示用的样例表格：模拟真实场景里常见的数据脏点。"""

from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import Workbook

HEADERS = ["订单号", "客户名称", "下单日期", "金额", "备注"]

BRANCHES = [
    ("华东", [("A1001", "上海鸿运贸易", dt.date(2024, 3, 5), 12800.00, "月结"),
              ("A1002", "苏州精密机械", dt.date(2024, 3, 6), 5400.50, ""),
              ("A1003", "杭州云图科技", dt.date(2024, 3, 8), 23800.00, "加急"),
              ("A1004", "南京和顺物流", dt.date(2024, 3, 9), 760.00, ""),
              ("A1005", "上海鸿运贸易", dt.date(2024, 3, 12), 9900.00, "返单")]),
    ("华北", [("A2001", "北京中科仪器", dt.date(2024, 3, 5), 31500.00, ""),
              ("A2002", "天津港盛货运", "2024/3/7", "12,480.00", "电汇"),
              ("A2003", "北京中科仪器", dt.date(2024, 3, 11), 4200.00, ""),
              ("A1001", "上海鸿运贸易", dt.date(2024, 3, 5), 12800.00, "月结（重复单）")]),
    ("华南", [("A3001", "广州锐驰电子", dt.date(2024, 3, 6), 8800.00, ""),
              ("A3002", "深圳鹏程实业", "2024年3月10日", 15600.00, "分期"),
              ("A3003", "东莞恒信五金", dt.date(2024, 3, 15), 2350.75, ""),
              ("", "", None, None, ""),                       # 空行，应被过滤
              ("小计", "", None, 56450.75, ""),                 # 小计行，应被剔除
              ("A3004", "佛山陶瓷集团", dt.date(2024, 3, 18), 6100.00, "")]),
]


def build_file(path: Path, rows: list[tuple], header_row: int = 1) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "订单明细"

    if header_row > 1:
        sheet.cell(row=1, column=1, value="2024 年第一季度订单明细表")
        sheet.cell(row=2, column=1, value="制表：业务部    制表日期：2024-04-01")

    for index, header in enumerate(HEADERS, start=1):
        sheet.cell(row=header_row, column=index, value=header)

    for offset, row in enumerate(rows):
        for index, value in enumerate(row, start=1):
            sheet.cell(row=header_row + 1 + offset, column=index, value=value)

    sheet.column_dimensions["A"].width = 12
    sheet.column_dimensions["B"].width = 22
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def build_csv(path: Path) -> None:
    lines = [",".join(HEADERS)]
    lines += [
        "A4001,成都天府建材,2024-03-07,3300.00,",
        "A4002,重庆长江电子,2024-03-13,\"7,800.00\",补货",
        "A4003,西安丝路商贸,2024-03-20,1560.00,",
    ]
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")


def main() -> list[Path]:
    root = Path(__file__).resolve().parent.parent / "samples"
    paths: list[Path] = []
    for index, (branch, rows) in enumerate(BRANCHES, start=1):
        # 华南这份故意把标题行放在前面，演示"表头不在第 1 行"的用法，单独放子目录
        target_dir = root / "表头在第3行" if branch == "华南" else root
        target = target_dir / f"{index:02d}_{branch}分公司_订单明细.xlsx"
        build_file(target, rows, header_row=3 if branch == "华南" else 1)
        paths.append(target)
    csv_path = root / "04_西南分公司_订单明细.csv"
    build_csv(csv_path)
    paths.append(csv_path)
    return paths


if __name__ == "__main__":
    for created in main():
        print("生成:", created)
