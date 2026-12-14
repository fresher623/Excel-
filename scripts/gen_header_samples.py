"""生成独立的表头兼容测试样例，所有姓名和数字均为虚构。

按子目录分别导入。前三组的首行相同，但表头深度不同，混选应提示拆批。
第 4 组有跨列标题和左侧空列，第 5 组只需要 C 到 G 列。
"""

from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


NAMES = ("林书宁", "苏明远", "程雨萱", "顾晓禾", "沈安然", "周知夏", "陆文彬", "乔思源")
FIRST = ["姓名", "上期", None, None, "本期", None, None]
SECOND = [None, "课堂课时", "课堂人数", "实践课时", "课堂课时", "课堂人数", "实践课时"]
GROUPS = [None, "课堂", None, "实践", "课堂", None, "实践"]
DETAIL = [None, "课时", "人数", "课时", "课时", "人数", "课时"]


def _write(path: Path, headers, rows, *, merges=(), title=False, highlight=None):
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix == ".csv":
        with path.open("w", newline="", encoding="utf-8-sig") as handle:
            writer = csv.writer(handle)
            writer.writerows(headers)
            writer.writerows(rows)
        return

    book = Workbook()
    sheet = book.active
    sheet.title = "教学记录"
    for row in [*headers, *rows]:
        sheet.append(row)
    for span in merges:
        sheet.merge_cells(span)
    for col in range(1, sheet.max_column + 1):
        blank = all(not sheet.cell(row, col).value for row in range(1, sheet.max_row + 1))
        sheet.column_dimensions[get_column_letter(col)].width = 4 if blank else 16
    for r, cells in enumerate(sheet.rows, 1):
        head = r <= len(headers)
        sheet.row_dimensions[r].height = 26 if head else 22
        for cell in cells:
            outside = highlight and cell.column not in highlight
            if head:
                color = "64748B" if outside else ("16355A" if title and r == 1 else "245F98")
            elif outside:
                color = "E2E8F0"
            else:
                color = "EFF6FF" if r % 2 == 0 else "FFFFFF"
            cell.fill = PatternFill("solid", fgColor=color)
            cell.font = Font(name="Microsoft YaHei", size=11, bold=head,
                             color="FFFFFF" if head else ("64748B" if outside else "142D46"))
            cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = f"A{len(headers) + 1}"
    book.save(path)


def generate(root: Path) -> dict[str, list[Path]]:
    """同一批的两份文件分别包含 3 人和 5 人。返回值按组列出实际路径。"""
    groups: dict[str, list[Path]] = {}

    def add(group, name, *args, **kwargs):
        path = root / group / name
        _write(path, *args, **kwargs)
        groups.setdefault(group, []).append(path)

    for batch, indices in (("甲组_3人", range(3)), ("乙组_5人", range(3, 8))):
        first = indices.start == 0
        rows = [[NAMES[i], 12 + i, 30 + i, 3 + i, 16 + i, 34 + i, 5 + i] for i in indices]
        totals = [[name, a + c, None, None, d + f] for name, a, _, c, d, _, f in rows]
        add("01_单行", f"单行_{batch}.xlsx", [FIRST], totals)
        add("02_两行", f"两行_{batch}_{'合并单元格' if first else '未合并'}.xlsx",
            [FIRST, SECOND], rows, merges=("A1:A2", "B1:D1", "E1:G1") if first else ())
        add("03_三行", f"三行_{batch}.{'xlsx' if first else 'csv'}", [FIRST, GROUPS, DETAIL], rows,
            merges=("A1:A3", "B1:D1", "E1:G1", "B2:C2", "E2:F2"))

        # 左右两侧故意放置同名字段，灰色区域不属于中间的业务表。
        headers = [
            ["姓名", "序号", "姓名", "上期", None, "本期", None, "姓名", "金额"],
            [None, None, None, "课时", "人数", "课时", "人数", None, None],
        ]
        middle = [["左侧备注", "忽略", name, a, b, d, e, "右侧备注", 999]
                  for name, a, b, _, d, e, _ in rows]
        add("05_只取C到G列", f"取C到G列_{batch}.{'xlsx' if first else 'csv'}", headers, middle,
            merges=("C1:C2", "D1:E1", "F1:G1"), highlight=range(3, 8))

    notes = [[None, None, name, course, "校内", "已复核"] for name, course in
             zip(NAMES, ("物理", "生物", "地理", "化学", "美术"))]
    add("04_标题和纯文本", "左侧两列空白_5人.xlsx",
        [[None, None, "教研活动登记表"], [None, None, "姓名", "学科", "地点", "状态"]],
        notes, merges=("C1:F1",), title=True)
    return groups


if __name__ == "__main__":
    target = Path(__file__).resolve().parents[1] / "samples" / "表头兼容测试"
    for files in generate(target).values():
        for file in files:
            print(file)
