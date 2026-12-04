"""按「培训课时费发放表」的版式随机生成若干份表单。

合成表单版式：
    第1行  标题（B1:P1 合并）
    第2行  单位：元（J2:M2 合并）
    第3行  表头（16 列，含换行）
    第4行起 数据（序号 1、2、3…）
    数据下方：合计行、大写金额行、签字行

用法：
    python scripts\\gen_random_forms.py --out "output/随机样表" --count 8
    python scripts\\gen_random_forms.py --out "output/随机样表" --count 8 --seed 42
"""

from __future__ import annotations

import argparse
import datetime as dt
import random
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEADERS = ["序号", "姓名", "身份证号", "职称", "课时标准\n金额", "课时\n数",
           "实发\n金额", "代缴\n税金", "应发\n金额", "银行账号", "所属银行",
           "项目名称", "培训内容", "培训时间", "专家电话", "组织者"]

WIDTHS = [6, 10, 20, 9, 14, 8, 12, 12, 12, 20, 14, 18, 14, 12, 13, 10]

TITLES = ["正高级", "副高级", "中级", "初级"]

BANKS = ["中国工商银行", "中国建设银行", "中国农业银行", "中国银行",
         "交通银行", "招商银行", "中国邮政储蓄银行", "中信银行"]

PROJECTS = ["2026 年教师能力提升培训", "2026 年安全生产培训", "2026 年新课标研修",
            "2026 年信息技术应用培训", "2026 年班主任工作培训", "2026 年财务制度培训"]

CONTENTS = ["名师话幼教", "课堂教学设计", "实训指导", "新课标解读",
            "心理健康教育", "信息化教学", "安全管理实务"]

ORGANIZERS = ["刘主任", "陈科长", "王主任", "赵老师", "孙老师"]

HEADERS_FILL = PatternFill("solid", start_color="FFDDEBF7", end_color="FFDDEBF7")
HEAD_FONT = Font(name="宋体", size=10, bold=True)
BODY_FONT = Font(name="宋体", size=10)
TITLE_FONT = Font(name="宋体", size=14, bold=True)
THIN = Side(style="thin", color="FF808080")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

DIGITS = "零壹贰叁肆伍陆柒捌玖"
UNITS = ["", "拾", "佰", "仟"]
BIG_UNITS = ["", "万", "亿"]


def _four(num: int) -> str:
    """把 0-9999 转成大写，返回带"零"的字符串。"""
    text = ""
    zero = False
    for index in range(3, -1, -1):
        digit = (num // (10 ** index)) % 10
        if digit == 0:
            zero = bool(text)
            continue
        if zero:
            text += "零"
            zero = False
        text += DIGITS[digit] + UNITS[index]
    return text


def rmb_upper(amount: float) -> str:
    """金额转人民币大写，如 4761.90 -> 肆仟柒佰陆拾壹元玖角整"""
    if amount < 0:
        return "负" + rmb_upper(-amount)
    integer = int(amount)
    fraction = int(round((amount - integer) * 100))
    if integer == 0 and fraction == 0:
        return "零元整"

    int_text = ""
    if integer == 0:
        int_text = "零"
    else:
        groups = []
        value = integer
        while value > 0:
            groups.append(value % 10000)
            value //= 10000
        parts = []
        for index in range(len(groups) - 1, -1, -1):
            group = groups[index]
            if group == 0:
                if parts and not parts[-1].endswith("零"):
                    parts.append("零")
                continue
            # 低位组不足千位时补一个"零"，例如 10001 -> 壹万零壹
            prefix = "零" if (parts and group < 1000) else ""
            parts.append(prefix + _four(group) + BIG_UNITS[index])
        int_text = "".join(parts).rstrip("零") or "零"

    result = int_text + "元"
    jiao, fen = divmod(fraction, 10)
    if jiao == 0 and fen == 0:
        return result + "整"
    if jiao:
        result += DIGITS[jiao] + "角"
    elif integer:
        result += "零"
    if fen:
        result += DIGITS[fen] + "分"
    else:
        result += "整"
    return result


def random_person(rng: random.Random, index: int) -> dict:
    name = f"测试人员{index:02d}"
    id_card = f"{index:018d}"

    standard = rng.choice([200, 250, 300, 350, 400, 450, 500])
    hours = rng.randint(4, 20)
    gross = round(standard * hours, 2)
    tax = round(gross * rng.choice([0.03, 0.05, 0.1]), 2)
    net = round(gross - tax, 2)

    return {
        "序号": index,
        "姓名": name,
        "身份证号": id_card,
        "职称": rng.choice(TITLES),
        "课时标准金额": float(standard),
        "课时数": float(hours),
        "实发金额": net,
        "代缴税金": tax,
        "应发金额": gross,
        "银行账号": f"{index:019d}",
        "所属银行": rng.choice(BANKS),
        "项目名称": rng.choice(PROJECTS),
        "培训内容": rng.choice(CONTENTS),
        "培训时间": f"2026-11-{rng.randint(1, 28):02d}",
        "专家电话": f"{index:011d}",
        "组织者": rng.choice(ORGANIZERS),
    }


def key_of(header: str) -> str:
    """表头里带换行（如"课时标准\\n金额"），取数据时要用去掉换行的键。"""
    return header.replace("\n", "").replace(" ", "")


def build_form(path: Path, rows: list[dict], maker: str, made_date: str) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"

    sheet["B1"] = "培训课时费发放表"
    sheet["B1"].font = TITLE_FONT
    sheet["B1"].alignment = Alignment(horizontal="center", vertical="center")
    sheet.merge_cells("B1:P1")
    sheet.row_dimensions[1].height = 30

    sheet["J2"] = "单位：元"
    sheet.merge_cells("J2:M2")
    sheet["J2"].alignment = Alignment(horizontal="right")

    for index, header in enumerate(HEADERS, start=1):
        cell = sheet.cell(row=3, column=index, value=header)
        cell.font = HEAD_FONT
        cell.fill = HEADERS_FILL
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sheet.row_dimensions[3].height = 34

    for offset, row in enumerate(rows, start=4):
        for index, header in enumerate(HEADERS, start=1):
            value = row[key_of(header)]
            cell = sheet.cell(row=offset, column=index, value=value)
            cell.font = BODY_FONT
            cell.border = BORDER
            if key_of(header) in ("课时标准金额", "实发金额", "代缴税金", "应发金额"):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")
            elif key_of(header) in ("银行账号", "身份证号", "专家电话", "姓名", "培训时间"):
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="center")

    total_row = 4 + len(rows)
    sheet.cell(row=total_row, column=1, value="合计").font = HEAD_FONT
    sheet.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=3)
    for column, header in ((7, "实发金额"), (8, "代缴税金"), (9, "应发金额")):
        cell = sheet.cell(row=total_row, column=column,
                          value=round(sum(r[header] for r in rows), 2))
        cell.font = HEAD_FONT
        cell.number_format = "#,##0.00"

    big_row = total_row + 1
    sheet.cell(row=big_row, column=1, value="实发金额大写：").font = BODY_FONT
    sheet.merge_cells(start_row=big_row, start_column=1, end_row=big_row, end_column=3)
    sheet.cell(row=big_row, column=4,
               value=rmb_upper(round(sum(r["实发金额"] for r in rows), 2))).font = BODY_FONT
    sheet.merge_cells(start_row=big_row, start_column=4, end_row=big_row, end_column=8)
    sheet.cell(row=big_row, column=9, value="应发金额大写：").font = BODY_FONT
    sheet.cell(row=big_row, column=10,
               value=rmb_upper(round(sum(r["应发金额"] for r in rows), 2))).font = BODY_FONT
    sheet.merge_cells(start_row=big_row, start_column=10, end_row=big_row, end_column=16)

    sign_row = big_row + 2
    sheet.cell(row=sign_row, column=2, value="部门主任签字：")
    sheet.cell(row=sign_row, column=12, value=f"制表人：{maker}")
    sheet.cell(row=sign_row + 1, column=2, value="主管主任签字：")
    sheet.cell(row=sign_row + 2, column=2, value="中心主任签字：")
    sheet.cell(row=sign_row + 2, column=12, value=f"制表时间：{made_date}")

    for index, width in enumerate(WIDTHS, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def main() -> int:
    parser = argparse.ArgumentParser(description="按表单版式随机生成若干 xlsx")
    parser.add_argument("--out", default="output/随机样表", help="合成表单输出目录")
    parser.add_argument("--count", type=int, default=8, help="生成几份，默认 8")
    parser.add_argument("--seed", type=int, default=None, help="随机种子")
    parser.add_argument("--prefix", default="随机表单", help="文件名前缀")
    parser.add_argument("--max-rows", type=int, default=6, help="单份最多几条数据")
    args = parser.parse_args()

    seed = args.seed if args.seed is not None else random.randrange(1, 10 ** 6)
    rng = random.Random(seed)
    out_dir = Path(args.out)
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        print(f"无法使用输出目录 {out_dir}：{exc}")
        return 2
    if not out_dir.is_dir():
        print(f"输出目录不可用：{out_dir}")
        return 2

    # 先排好每份几条：保证至少有 2 份只有 1 条、至少有 2 份是多条
    counts = [1, 1]
    counts += [rng.randint(2, max(1, args.max_rows)) for _ in range(max(0, args.count - 4))]
    counts += [rng.randint(1, args.max_rows) for _ in range(2)]
    counts = counts[: args.count]
    rng.shuffle(counts)

    today = dt.date.today().strftime("%Y年%m月%d日")
    makers = ["曹老师", "李老师", "王老师", "刘老师"]

    created: list[Path] = []
    for index, rows_count in enumerate(counts, start=1):
        rows = [random_person(rng, i + 1) for i in range(rows_count)]
        name = f"{args.prefix}_{index:02d}_{rows_count}条.xlsx"
        target = out_dir / name
        suffix = 1
        while target.exists():
            target = out_dir / f"{args.prefix}_{index:02d}_{rows_count}条_{suffix}.xlsx"
            suffix += 1
        build_form(target, rows, rng.choice(makers), today)
        created.append(target)
        total = round(sum(r["应发金额"] for r in rows), 2)
        print(f"  {target.name}  →  {rows_count} 条数据，应发合计 {total:,.2f}")

    print(f"\n共生成 {len(created)} 份，目录：{out_dir}（随机种子 {seed}）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
