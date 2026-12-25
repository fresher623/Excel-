"""用临时表格核对按姓名汇总、清洗重复明细及其对旧模板和预览的影响。"""

from __future__ import annotations

import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excel_merger import engine
from excel_merger.profile import ColumnSpec, DedupeRule, MergeProfile, OutputRule


class NameMergeCheck(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.profile = MergeProfile(
            columns=[
                ColumnSpec("序号", type="int"), ColumnSpec("姓名"), ColumnSpec("年月"),
                ColumnSpec("课时", type="int"), ColumnSpec("合计金额", type="number", decimals=2),
                ColumnSpec("备注"),
            ],
            output=OutputRule(add_source_columns=["来源文件名", "来源工作表"]),
        )
        self.paths = [
            self.make_book("甲", [
                (10, "林青", "2025-01", 1, 0.1, "常规"),
                (11, "林青2", "2025-01", 2, 1.25, "替班"),
                (12, "林青", "2025-01", 1, 0.1, "常规"),
                (13, None, "2025-01", 4, 2, "待补一"),
            ]),
            self.make_book("乙", [
                (20, "林青", "2025-01", 1, 0.1, "常规"),
                (21, "林青", "2025-02", 1, 0.1, "常规"),
                (22, "林青", "2025-01", 1, 0.1, "加班"),
                (23, "林青", "2025-01", 3, 0.2, "常规"),
                (24, None, "2025-02", 5, 4, "待补二"),
            ]),
        ]

    def make_book(self, label, rows):
        book = Workbook()
        sheet = book.active
        sheet.title = f"{label}组"
        sheet.append([c.field for c in self.profile.columns] + ["未选批次"])
        for row in rows:
            sheet.append([*row, f"{label}-{row[0]}"])
        path = self.folder / f"{label}.xlsx"
        book.save(path)
        return path

    def merge(self, **options):
        result = engine.merge_files(self.paths, self.profile, **options)
        self.assertEqual(result.ok_files, len(self.paths), result.logs)
        self.assertEqual(result.coercion.failed, {})
        return result

    def test_details_and_identical_rows(self):
        plain = self.merge()
        self.assertIsNone(plain.group_count)
        self.assertEqual(plain.dedup_removed, 0)
        self.assertEqual([r[0] for r in plain.rows], [10, 11, 12, 13, 20, 21, 22, 23, 24])

        clean = self.merge(remove_identical=True)
        self.assertIsNone(clean.group_count)
        self.assertEqual(clean.dedup_removed, 2)
        self.assertEqual(clean.cross_period_removed, 0)
        # 序号、来源和未选批次均不同，但第 12、20 号的业务列与第 10 号完全相同。
        self.assertEqual([r[1:6] for r in clean.rows], [r[1:6] for r in plain.rows if r[0] not in (12, 20)])

    def test_summary_and_export_with_and_without_cleaning(self):
        for clean, removed, hours, amount in [(False, 0, 8, 0.7), (True, 2, 6, 0.5)]:
            with self.subTest(remove_identical=clean):
                result = self.merge(summarize_names=True, remove_identical=clean)
                self.assertEqual(result.dedup_removed, removed)
                self.assertEqual(result.group_count, 4)
                self.assertEqual([row[:2] for row in result.rows],
                                 [[1, "林青"], [2, "林青2"], [3, None], [4, None]])
                first = result.rows[0]
                self.assertEqual(first[3], hours)
                self.assertAlmostEqual(first[4], amount)
                self.assertEqual(first[2], "2025-01；2025-02")
                self.assertEqual(first[5:], ["常规；加班", "甲.xlsx；乙.xlsx", "甲组；乙组"])
                self.assertEqual([row[3:6] for row in result.rows[1:]],
                                 [[2, 1.25, "替班"], [4, 2, "待补一"], [5, 4, "待补二"]])

                output = engine.write_workbook(result.rows, self.profile, self.folder / "汇总.xlsx", result.columns)
                book = load_workbook(output, read_only=True, data_only=True)
                try:
                    header, *rows = book.active.values
                finally:
                    book.close()
                self.assertEqual(header, ("序号", "姓名", "年月", "课时", "合计金额", "备注", "来源文件名", "来源工作表"))
                self.assertEqual(rows[0], (1, "林青", "2025-01；2025-02", hours, amount,
                                           "常规；加班", "甲.xlsx；乙.xlsx", "甲组；乙组"))
                self.assertEqual(rows[1:], [tuple(r) for r in result.rows[1:]])

    def test_compare_before_rounding_and_preserve_numeric_year_and_month(self):
        path = self.folder / "月报.csv"
        path.write_text("姓名,年份,月份,课时\n周明,2025,1,1.1\n周明,2025,1,1.2\n 周明 ,2025,1,1.2\n"
                        "周明,2025,2,1.2\n周明,2026,2,1.2\n", encoding="utf-8-sig")
        self.paths = [path]
        self.profile = MergeProfile(
            columns=[ColumnSpec("姓名"), ColumnSpec("年份", type="int"),
                     ColumnSpec("月份", type="int"), ColumnSpec("课时", type="int")],
            round_integers=True,
        )
        clean = self.merge(remove_identical=True)
        self.assertEqual(clean.dedup_removed, 1)
        self.assertEqual(clean.rows, [["周明", 2025, 1, 1], ["周明", 2025, 1, 1],
                                      ["周明", 2025, 2, 1], ["周明", 2026, 2, 1]])
        both = self.merge(remove_identical=True, summarize_names=True)
        self.assertEqual(both.rows, [["周明", "2025；2026", "1；2", 4]])
        self.profile.trim_text = False
        self.assertEqual(self.merge(remove_identical=True).dedup_removed, 0)

    def test_auto_detected_serial_is_excluded_from_comparison_and_sum(self):
        path = self.folder / "序号别名.csv"
        self.paths = [path]
        for serial in ("序号NO", "序号（自动）", "N"):
            with self.subTest(serial=serial):
                path.write_text(f"{serial},姓名,金额\n12,林青,2\n35,林青,2\n", encoding="utf-8-sig")
                self.profile = engine.build_profile_from_files(self.paths)
                self.assertEqual(self.profile.source.stop_column, serial)
                result = self.merge(remove_identical=True, summarize_names=True)
                self.assertEqual(result.dedup_removed, 1)
                self.assertEqual(result.rows, [[1, "林青", 2, path.name]])

    def test_year_month_above_header_does_not_block_cleaning(self):
        self.paths = []
        for serial, period in enumerate(("2026年一月", "2026年二月", "2026年1月", "2025年一月"), 1):
            path = self.folder / f"明细{serial}.xlsx"
            book = Workbook()
            sheet = book.active
            sheet["C1"] = period
            sheet.append(["序号", "姓名", "课时", "合计金额"])
            sheet.append([10 * serial, "林青", 3, 1.25])
            book.save(path)
            self.paths.append(path)
        self.profile = engine.build_profile_from_files(self.paths)
        self.assertEqual(self.profile.source.header_row, 2)
        # 不清洗时，标题月份不同的相同明细都要计入。
        self.assertEqual(self.merge(summarize_names=True).rows[0][2:4], [12, 5])
        # 选择清洗后只看业务列是否完全相同。2026年一月与 2026年1月 属于同月，不算跨月份。
        clean = self.merge(remove_identical=True)
        self.assertEqual(clean.dedup_removed, 3)
        self.assertEqual(clean.cross_period_removed, 2)
        self.assertEqual(clean.rows, [[10, "林青", 3, 1.25, "明细1.xlsx"]])
        self.assertTrue(any(level == "warn" and "标题年月不同" in msg for level, msg in clean.logs))
        both = self.merge(remove_identical=True, summarize_names=True)
        self.assertEqual(both.dedup_removed, 3)
        self.assertEqual(both.cross_period_removed, 2)
        self.assertEqual(both.rows, [[1, "林青", 3, 1.25, "明细1.xlsx"]])

    def test_summary_requires_one_unambiguous_name(self):
        for headers in (["序号", "金额"], ["申请人 / 姓名", "审核人 / 姓名", "金额"]):
            with self.subTest(headers=headers), self.assertRaisesRegex(engine.MergeError, "姓名"):
                profile = MergeProfile(columns=[ColumnSpec(name) for name in headers])
                engine.merge_files(self.paths, profile, summarize_names=True)

    def test_title_spans_column_excluded_from_business_data(self):
        self.paths = []
        for month in ("一", "二", "02"):
            book = Workbook()
            sheet = book.active
            sheet.merge_cells("A1:C1")
            sheet["A1"] = f"2026年{month}月"
            sheet.append(["序号", "姓名", "合计"])
            sheet.append([1, "林青", 292])
            target = self.folder / f"{month}.xlsx"
            book.save(target)
            self.paths.append(target)
        self.profile = engine.build_profile_from_files(self.paths, start_column=2, end_column=3)
        self.assertEqual(self.profile.source.header_row, 2)
        result = self.merge(remove_identical=True, summarize_names=True)
        self.assertEqual(result.dedup_removed, 2)
        self.assertEqual(result.cross_period_removed, 2)
        self.assertEqual(result.rows, [["林青", 292, "一.xlsx"]])
        self.assertEqual(self.merge(summarize_names=True).rows, [["林青", 876, "一.xlsx；二.xlsx；02.xlsx"]])

    def test_missing_name_or_unmapped_business_columns_do_not_lose_rows(self):
        data = self.folder / "缺姓名.csv"
        data.write_text("姓名,金额,备注\n,292,\n,292,\n林青,120,\n", encoding="utf-8-sig")
        incomplete = self.folder / "缺备注列.csv"
        incomplete.write_text("姓名,金额\n林青,120\n林青,120\n", encoding="utf-8-sig")
        self.paths = [data, incomplete]
        self.profile = MergeProfile(columns=[
            ColumnSpec("姓名"), ColumnSpec("金额", type="number"), ColumnSpec("备注")])
        result = self.merge(remove_identical=True, summarize_names=True)
        self.assertEqual(result.dedup_removed, 0)
        self.assertEqual(result.rows, [[None, 292, None], [None, 292, None], ["林青", 360, None]])
        self.assertIn("备注", result.stats[-1].unmatched)

    def test_nonnumeric_default_reports_the_affected_column(self):
        path = self.make_book("缺金额", [(1, "林青", "2025-01", 1, None, "待核对")])
        self.profile.columns[4].default = "待定"
        self.assertEqual(engine.merge_files([path], self.profile).rows[0][4], "待定")
        with self.assertRaisesRegex(engine.MergeError, "合计金额.*默认值"):
            engine.merge_files([path], self.profile, summarize_names=True)

    def test_failed_sheet_does_not_affect_totals_or_later_duplicates(self):
        pending = (30, "周明", "2025-01", 1, 50, "正常")
        bad = self.make_book("异常", [pending, (31, "林青", "2025-01", 1, 0.1, "常规"),
                                    (32, "周明", "2025-02", 1, "=2+3", "无公式缓存")])
        replacement = self.make_book("补录", [pending])
        self.profile.source.require_formula_results = True
        result = engine.merge_files([self.paths[0], bad, replacement], self.profile,
                                    remove_identical=True, summarize_names=True)
        self.assertEqual(result.failed_files, 1)
        self.assertEqual(result.dedup_removed, 1)
        self.assertEqual(result.group_count, 4)
        self.assertEqual(result.rows[-1], [4, "周明", "2025-01", 1, 50, "正常", "补录.xlsx", "补录组"])

    def test_options_only_override_template_for_current_merge(self):
        self.profile.dedupe = DedupeRule(enabled=True, keys=["姓名"], keep="last")
        before = self.profile.clone()
        for summarize, clean, count, removed in [(False, True, 7, 2), (True, False, 4, 0), (True, True, 4, 2)]:
            with self.subTest(summarize_names=summarize, remove_identical=clean):
                result = self.merge(summarize_names=summarize, remove_identical=clean)
                self.assertEqual((result.total_rows, result.dedup_removed), (count, removed))
                self.assertEqual(self.profile, before)
                legacy = self.merge()
                self.assertEqual([r[0] for r in legacy.rows], [23, 11, 24])
                self.assertEqual(legacy.dedup_removed, 6)
                self.assertIsNone(legacy.group_count)

    def test_preview_sums_whole_batch_before_limiting_names(self):
        self.paths = [self.folder / "上半月.csv", self.folder / "下半月.csv"]
        header = "序号,姓名,课时\n"
        people = "".join(f"{i},教师{i},1\n" for i in range(1, 53))
        self.paths[0].write_text(header + people + "53,教师1,3\n54,教师1,3\n", encoding="utf-8-sig")
        self.paths[1].write_text(header + "1,教师50,2\n2,教师53,5\n", encoding="utf-8-sig")
        self.profile = engine.build_profile_from_files(self.paths)
        self.assertEqual(self.merge(max_rows_per_file=50).total_rows, 52)
        for clean, hours, removed in [(False, 7, 0), (True, 4, 1)]:
            with self.subTest(remove_identical=clean):
                options = dict(summarize_names=True, remove_identical=clean)
                preview = self.merge(max_rows_per_file=50, **options)
                full = self.merge(**options)
                self.assertEqual(preview.group_count, 53)
                self.assertEqual(full.total_rows, 53)
                self.assertEqual(preview.dedup_removed, removed)
                self.assertEqual(preview.rows, full.rows[:50])
                self.assertEqual(preview.rows[0][:3], [1, "教师1", hours])
                self.assertEqual(preview.rows[-1][:3], [50, "教师50", 3])


if __name__ == "__main__":
    unittest.main(verbosity=2)
