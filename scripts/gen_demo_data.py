"""生成 4 份示例表格：同一个固定格式、表头完全一致，用来试用合并功能。

特点：
  · 6 列固定表头（订单号/客户名称/下单日期/金额/销售员/备注）
  · 已排版：表头深色底白字、加粗、冻结首行、自动筛选、列宽、金额千分位
  · 数据干净（日期是日期、金额是数字），直接拖进去就能合并

运行：python scripts\\gen_demo_data.py
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEADERS = ["订单号", "客户名称", "下单日期", "金额", "销售员", "备注"]

BRANCHES: dict[str, list[tuple]] = {
    "华东分公司": [
        ("HD2401001", "上海鸿运贸易有限公司", dt.date(2024, 1, 8), 12800.00, "张伟", "月结30天"),
        ("HD2401002", "苏州精密机械制造厂", dt.date(2024, 1, 12), 34500.50, "李娜", "加急"),
        ("HD2401003", "杭州云图科技有限公司", dt.date(2024, 1, 15), 23800.00, "张伟", ""),
        ("HD2401004", "南京和顺物流有限公司", dt.date(2024, 1, 19), 7600.00, "王强", ""),
        ("HD2401005", "无锡华光电子有限公司", dt.date(2024, 1, 23), 18600.00, "李娜", "分两批发货"),
        ("HD2401006", "上海鸿运贸易有限公司", dt.date(2024, 2, 2), 9900.00, "张伟", "返单"),
        ("HD2401007", "宁波海天注塑设备厂", dt.date(2024, 2, 6), 56200.00, "王强", "含运费"),
        ("HD2401008", "合肥智造自动化有限公司", dt.date(2024, 2, 14), 12750.00, "陈静", ""),
        ("HD2401009", "苏州精密机械制造厂", dt.date(2024, 2, 20), 8900.00, "李娜", ""),
        ("HD2401010", "杭州云图科技有限公司", dt.date(2024, 2, 26), 31500.00, "张伟", "季末冲量"),
        ("HD2401011", "上海远洋进出口公司", dt.date(2024, 3, 4), 46800.00, "陈静", ""),
        ("HD2401012", "常州骏达汽配有限公司", dt.date(2024, 3, 7), 5600.00, "王强", ""),
        ("HD2401013", "南京和顺物流有限公司", dt.date(2024, 3, 12), 10400.00, "张伟", ""),
        ("HD2401014", "昆山通达模具厂", dt.date(2024, 3, 15), 27600.00, "李娜", "试模费另计"),
        ("HD2401015", "上海鸿运贸易有限公司", dt.date(2024, 3, 19), 15300.00, "陈静", ""),
        ("HD2401016", "义乌小商品集采中心", dt.date(2024, 3, 22), 4200.00, "王强", ""),
        ("HD2401017", "苏州工业园区鑫源电子", dt.date(2024, 3, 26), 19800.00, "李娜", ""),
        ("HD2401018", "杭州云图科技有限公司", dt.date(2024, 3, 28), 7750.00, "张伟", "月结"),
    ],
    "华北分公司": [
        ("HB2401001", "北京中科仪器有限公司", dt.date(2024, 1, 9), 31500.00, "刘洋", ""),
        ("HB2401002", "天津港盛货运代理公司", dt.date(2024, 1, 16), 12480.00, "赵磊", "电汇"),
        ("HB2401003", "北京中科仪器有限公司", dt.date(2024, 1, 24), 4200.00, "刘洋", ""),
        ("HB2401004", "石家庄恒通建材有限公司", dt.date(2024, 2, 5), 23600.00, "孙丽", "含安装"),
        ("HB2401005", "天津滨海重工集团", dt.date(2024, 2, 13), 68900.00, "赵磊", "分期付款"),
        ("HB2401006", "北京世纪蓝天环保公司", dt.date(2024, 2, 21), 9800.00, "刘洋", ""),
        ("HB2401007", "唐山钢铁配套服务中心", dt.date(2024, 2, 28), 45700.00, "孙丽", ""),
        ("HB2401008", "太原晋能机械设备公司", dt.date(2024, 3, 6), 13200.00, "赵磊", ""),
        ("HB2401009", "北京中科仪器有限公司", dt.date(2024, 3, 11), 8600.00, "刘洋", "返单"),
        ("HB2401010", "保定长城汽车零部件厂", dt.date(2024, 3, 14), 52400.00, "孙丽", ""),
        ("HB2401011", "天津港盛货运代理公司", dt.date(2024, 3, 18), 6200.00, "赵磊", ""),
        ("HB2401012", "呼和浩特蒙元能源有限公司", dt.date(2024, 3, 21), 17800.00, "孙丽", "陆运"),
        ("HB2401013", "北京世纪蓝天环保公司", dt.date(2024, 3, 25), 11400.00, "刘洋", ""),
        ("HB2401014", "唐山钢铁配套服务中心", dt.date(2024, 3, 27), 26900.00, "赵磊", "月底前发货"),
        ("HB2401015", "沧州明珠管材有限公司", dt.date(2024, 3, 29), 7300.00, "孙丽", ""),
        ("HB2401016", "北京中科仪器有限公司", dt.date(2024, 3, 30), 15800.00, "刘洋", "季度结算"),
    ],
    "华南分公司": [
        ("HN2401001", "广州锐驰电子有限公司", dt.date(2024, 1, 10), 18800.00, "陈静", ""),
        ("HN2401002", "深圳鹏程实业股份公司", dt.date(2024, 1, 17), 25600.00, "周涛", "分期"),
        ("HN2401003", "东莞恒信五金制品厂", dt.date(2024, 1, 22), 2350.75, "陈静", ""),
        ("HN2401004", "佛山陶瓷集团采购中心", dt.date(2024, 2, 1), 6100.00, "周涛", ""),
        ("HN2401005", "珠海格力配套供应商", dt.date(2024, 2, 8), 43200.00, "陈静", "年框协议"),
        ("HN2401006", "中山灯饰产业联盟", dt.date(2024, 2, 16), 8900.00, "周涛", ""),
        ("HN2401007", "广州锐驰电子有限公司", dt.date(2024, 2, 22), 14600.00, "陈静", "返单"),
        ("HN2401008", "惠州TCL供应链公司", dt.date(2024, 2, 27), 67800.00, "周涛", "分两批"),
        ("HN2401009", "深圳鹏程实业股份公司", dt.date(2024, 3, 5), 9300.00, "陈静", ""),
        ("HN2401010", "江门motors配件城", dt.date(2024, 3, 8), 5400.00, "周涛", ""),
        ("HN2401011", "东莞恒信五金制品厂", dt.date(2024, 3, 13), 31200.00, "陈静", ""),
        ("HN2401012", "海口椰风食品有限公司", dt.date(2024, 3, 16), 7800.00, "周涛", "冷链运输"),
        ("HN2401013", "珠海格力配套供应商", dt.date(2024, 3, 20), 19500.00, "陈静", ""),
        ("HN2401014", "佛山陶瓷集团采购中心", dt.date(2024, 3, 24), 4300.00, "周涛", ""),
        ("HN2401015", "广州锐驰电子有限公司", dt.date(2024, 3, 26), 22700.00, "陈静", "月结"),
        ("HN2401016", "深圳前海智联科技公司", dt.date(2024, 3, 28), 36800.00, "周涛", ""),
        ("HN2401017", "汕头超声电子配套厂", dt.date(2024, 3, 31), 11200.00, "陈静", "季度末交货"),
    ],
    "西南分公司": [
        ("XN2401001", "成都天府建材有限公司", dt.date(2024, 1, 11), 13300.00, "王强", ""),
        ("XN2401002", "重庆长江电子科技公司", dt.date(2024, 1, 18), 17800.00, "李娜", "补货"),
        ("XN2401003", "西安丝路商贸有限公司", dt.date(2024, 1, 26), 5600.00, "孙丽", ""),
        ("XN2401004", "昆明滇池农业装备公司", dt.date(2024, 2, 3), 8900.00, "王强", ""),
        ("XN2401005", "成都天府建材有限公司", dt.date(2024, 2, 12), 26400.00, "李娜", "返单"),
        ("XN2401006", "贵阳大数据配套设备厂", dt.date(2024, 2, 19), 39100.00, "孙丽", "含调试"),
        ("XN2401007", "重庆长江电子科技公司", dt.date(2024, 2, 23), 7400.00, "王强", ""),
        ("XN2401008", "绵阳科技城精密仪器厂", dt.date(2024, 3, 1), 46800.00, "李娜", ""),
        ("XN2401009", "西安丝路商贸有限公司", dt.date(2024, 3, 9), 12600.00, "孙丽", ""),
        ("XN2401010", "拉萨高原建设物资供应站", dt.date(2024, 3, 15), 9300.00, "王强", "陆运周期长"),
        ("XN2401011", "成都天府建材有限公司", dt.date(2024, 3, 19), 21500.00, "李娜", ""),
        ("XN2401012", "重庆两江新区智能制造公司", dt.date(2024, 3, 22), 55700.00, "孙丽", "分期"),
        ("XN2401013", "昆明滇池农业装备公司", dt.date(2024, 3, 25), 6800.00, "王强", ""),
        ("XN2401014", "贵阳大数据配套设备厂", dt.date(2024, 3, 27), 14900.00, "李娜", ""),
        ("XN2401015", "西安丝路商贸有限公司", dt.date(2024, 3, 29), 37600.00, "孙丽", "季度末"),
    ],
}

HEADER_FILL = PatternFill("solid", start_color="FF1F3864", end_color="FF1F3864")
HEADER_FONT = Font(name="微软雅黑", size=11, bold=True, color="FFFFFFFF")
BODY_FONT = Font(name="微软雅黑", size=10)
THIN = Side(style="thin", color="FFBFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WIDTHS = {"A": 14, "B": 30, "C": 13, "D": 13, "E": 10, "F": 20}


def build_file(path: Path, rows: list[tuple], title: str) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "销售订单"

    for index, header in enumerate(HEADERS, start=1):
        cell = sheet.cell(row=1, column=index, value=header)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER

    for offset, row in enumerate(rows, start=2):
        for index, value in enumerate(row, start=1):
            cell = sheet.cell(row=offset, column=index, value=value)
            cell.font = BODY_FONT
            cell.border = BORDER
            if index == 3:                      # 下单日期
                cell.number_format = "yyyy-mm-dd"
                cell.alignment = Alignment(horizontal="center")
            elif index == 4:                    # 金额
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:F{len(rows) + 1}"
    sheet.row_dimensions[1].height = 26
    for column, width in WIDTHS.items():
        sheet.column_dimensions[column].width = width

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def main() -> list[Path]:
    root = Path(__file__).resolve().parent.parent / "samples" / "示例数据"
    created: list[Path] = []
    for index, (branch, rows) in enumerate(BRANCHES.items(), start=1):
        target = root / f"{index:02d}_{branch}_2024Q1销售订单.xlsx"
        build_file(target, rows, branch)
        created.append(target)
    return created


if __name__ == "__main__":
    for path in main():
        print("已生成:", path)
