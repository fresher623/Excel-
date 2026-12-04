"""大数据量基准测试：合并多少行、耗时多少、峰值内存多少。

用法：
    python tests\\bench_large.py 10000 10      # 合计 1 万行，分 10 个文件
    python tests\\bench_large.py 100000 10
    python tests\\bench_large.py 300000 3
"""

from __future__ import annotations

import ctypes
import datetime as dt
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from openpyxl import Workbook

from excel_merger import engine
from excel_merger.profile import ColumnSpec, MergeProfile, OutputRule, SourceRule

WORK = ROOT / ".bench"
HEADERS = ["订单号", "客户名称", "下单日期", "金额", "数量", "备注"]
CITIES = ["上海", "北京", "广州", "深圳", "杭州", "成都", "武汉", "西安"]
GOODS = ["精密机械", "电子元件", "建材", "五金", "化工原料", "包装材料"]


class PMC(ctypes.Structure):
    _fields_ = [
        ("cb", ctypes.c_ulong), ("PageFaultCount", ctypes.c_ulong),
        ("PeakWorkingSetSize", ctypes.c_size_t), ("WorkingSetSize", ctypes.c_size_t),
        ("QuotaPeakPagedPoolUsage", ctypes.c_size_t), ("QuotaPagedPoolUsage", ctypes.c_size_t),
        ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t), ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
        ("PagefileUsage", ctypes.c_size_t), ("PeakPagefileUsage", ctypes.c_size_t),
    ]


def peak_mb() -> float:
    counters = PMC()
    counters.cb = ctypes.sizeof(counters)
    get_process = ctypes.windll.kernel32.GetCurrentProcess
    get_process.restype = ctypes.c_void_p
    get_memory = ctypes.windll.psapi.GetProcessMemoryInfo
    get_memory.argtypes = (ctypes.c_void_p, ctypes.POINTER(PMC), ctypes.c_ulong)
    get_memory.restype = ctypes.c_int
    try:
        ok = get_memory(get_process(), ctypes.byref(counters), counters.cb)
    except OSError:
        return -1
    return counters.PeakWorkingSetSize / 1024 / 1024 if ok else -1


def make_files(total_rows: int, file_count: int) -> list[Path]:
    WORK.mkdir(parents=True, exist_ok=True)
    per_file = max(1, total_rows // file_count)
    paths: list[Path] = []
    for file_index in range(file_count):
        path = WORK / f"big_{total_rows}_{file_index:02d}.xlsx"
        if path.exists():
            paths.append(path)
            continue
        workbook = Workbook(write_only=True)
        sheet = workbook.create_sheet("订单")
        sheet.append(HEADERS)
        base = dt.date(2024, 1, 1)
        for row_index in range(per_file):
            number = file_index * per_file + row_index + 1
            sheet.append([
                f"DD{number:08d}",
                f"{CITIES[number % len(CITIES)]}{GOODS[number % len(GOODS)]}有限公司",
                base + dt.timedelta(days=number % 365),
                round(100 + (number % 50000) * 1.37, 2),
                number % 100,
                "月结" if number % 7 == 0 else "",
            ])
        workbook.save(path)
        paths.append(path)
    return paths


def build_profile() -> MergeProfile:
    return MergeProfile(
        profile_name="压测模板",
        source=SourceRule(header_row=1),
        columns=[
            ColumnSpec(field="订单号", match=["订单号"], type="text"),
            ColumnSpec(field="客户名称", match=["客户名称"], type="text"),
            ColumnSpec(field="下单日期", match=["下单日期"], type="date"),
            ColumnSpec(field="金额", match=["金额"], type="number", decimals=2),
            ColumnSpec(field="数量", match=["数量"], type="int"),
            ColumnSpec(field="备注", match=["备注"], type="text"),
        ],
        output=OutputRule(add_source_columns=["来源文件名"]),
    )


def main() -> int:
    total = int(sys.argv[1]) if len(sys.argv) > 1 else 10000
    files = int(sys.argv[2]) if len(sys.argv) > 2 else 10

    print(f"== 准备数据：合计约 {total:,} 行 / {files} 个文件 ==")
    t0 = time.time()
    paths = make_files(total, files)
    print(f"   生成/复用 {len(paths)} 个文件，用时 {time.time() - t0:.1f}s，"
          f"合计 {sum(p.stat().st_size for p in paths) / 1024 / 1024:.1f} MB")

    profile = build_profile()
    print("== 开始合并 ==")
    t1 = time.time()
    result = engine.merge_files(paths, profile, on_log=lambda level, msg: None)
    merge_seconds = time.time() - t1
    print(f"   读取+转换：{result.total_rows:,} 行，用时 {merge_seconds:.1f}s")

    out = WORK / f"合并_{total}.xlsx"
    if out.exists():
        out.unlink()
    t2 = time.time()
    written = engine.write_workbook(result.rows, profile, out, columns=result.columns)
    write_seconds = time.time() - t2
    print(f"   写出 Excel：用时 {write_seconds:.1f}s，文件 {written.stat().st_size / 1024 / 1024:.1f} MB")

    total_seconds = merge_seconds + write_seconds
    print(f"\n合计耗时 {total_seconds:.1f}s（读 {merge_seconds:.1f}s + 写 {write_seconds:.1f}s）")
    memory = peak_mb()
    print(f"峰值内存 {memory:.0f} MB" if memory >= 0 else "此环境无法读取峰值内存")
    print(f"速度 {result.total_rows / max(total_seconds, 0.001):,.0f} 行/秒")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
