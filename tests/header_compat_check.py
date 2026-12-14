"""按用户实际导入顺序检查表头识别、历史模板、预览和导出，所有读写隔离到临时目录。"""

from __future__ import annotations

import sys
import unittest
from itertools import permutations
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excel_merger import engine
from excel_merger.profile import ColumnSpec, MergeProfile, SourceRule, parse_column
from scripts.gen_header_samples import generate


class HeaderCompatibility(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        temp = TemporaryDirectory()
        cls.addClassCleanup(temp.cleanup)
        cls.folder = Path(temp.name)
        examples = generate(cls.folder)
        cls.layouts = [examples[key] for key in ("01_单行", "02_两行", "03_三行")]
        cls.text = examples["04_标题和纯文本"]
        cls.middle = examples["05_只取C到G列"]

    def saved(self, name, profile):
        path = self.folder / (name + ".json")
        profile.save(path)
        return path, MergeProfile.load(path)

    def check_output(self, files, profile, first, count):
        """从实际写回的文件核对字段和值，避免预览与导出的取列范围不一致。"""
        self.assertFalse(profile.validate())
        preview = engine.merge_files(files, profile, max_rows_per_file=1)
        self.assertEqual(preview.failed_files, 0, preview.logs)
        self.assertEqual(preview.total_rows, len(files))
        self.assertEqual(preview.rows[0][:len(first)], first)
        result = engine.merge_files(files, profile)
        self.assertEqual(result.failed_files, 0, result.logs)
        self.assertEqual(result.total_rows, count)
        self.assertEqual(result.rows[0], preview.rows[0])
        self.assertEqual(len({r[0] for r in result.rows}), count)
        path = engine.write_workbook(result.rows, profile, self.folder / "输出.xlsx", result.columns)
        book = load_workbook(path, read_only=True)
        try:
            rows = list(book.active.values)
            self.assertEqual(rows[0], tuple(result.columns))
            self.assertEqual(rows[1:], [tuple(r) for r in result.rows])
        finally:
            book.close()

    def test_same_first_line_different_depth_and_data_count(self):
        expected = [
            ["姓名", "上期", "本期"],
            ["姓名", "上期 / 课堂课时", "上期 / 课堂人数", "上期 / 实践课时",
             "本期 / 课堂课时", "本期 / 课堂人数", "本期 / 实践课时"],
            ["姓名", "上期 / 课堂 / 课时", "上期 / 课堂 / 人数", "上期 / 实践 / 课时",
             "本期 / 课堂 / 课时", "本期 / 课堂 / 人数", "本期 / 实践 / 课时"],
        ]
        for depth, files in enumerate(self.layouts, 1):
            for batch in (files, files[::-1]):
                with self.subTest(depth=depth, first=batch[0].name):
                    profile = engine.build_profile_from_files(batch)
                    self.assertEqual((profile.source.header_row, profile.source.header_depth), (1, depth))
                    self.assertEqual([c.field for c in profile.columns], expected[depth - 1])
                    values = ["林书宁", 15, 21] if depth == 1 else ["林书宁", 12, 30, 3, 16, 34, 5]
                    self.check_output(files, profile, values, 8)

    def test_mixed_files_are_rejected_regardless_of_order(self):
        for a, b in permutations(self.layouts, 2):
            with self.subTest(first=a[0].name, second=b[0].name):
                with self.assertRaises(engine.MergeError):
                    engine.build_profile_from_files([a[0], b[0]])
                with self.assertRaises(engine.MergeError):
                    engine.build_profile_from_files([a[0], b[0]], header_row=1, header_depth=1)

    def test_mixed_sheets_in_one_workbook_are_checked_individually(self):
        book = load_workbook(self.layouts[0][0])
        sheet = book.create_sheet("两层")
        sheet.append(["姓名", "上期", None, None, "本期", None, None])
        sheet.append([None, "课堂课时", "课堂人数", "实践课时", "课堂课时", "课堂人数", "实践课时"])
        sheet.append(["林书宁", 12, 30, 3, 16, 34, 5])
        for span in ("A1:A2", "B1:D1", "E1:G1"):
            sheet.merge_cells(span)
        path = self.folder / "同表头首行的两张表.xlsx"
        book.save(path)
        with self.assertRaises(engine.MergeError):
            engine.build_profile_from_files([path])
        for name, depth in (("教学记录", 1), ("两层", 2)):
            profile = engine.build_profile_from_files([path], sheet=[name])
            self.assertEqual(profile.source.header_depth, depth)
            self.assertEqual(engine.merge_files([path], profile).total_rows, 3 if depth == 1 else 1)

    def test_saved_templates_do_not_cross_match(self):
        candidates = []
        for depth, files in enumerate(self.layouts, 1):
            profile = engine.build_profile_from_files([files[0]])
            profile.profile_name = "同一个模板名"
            candidates.append(self.saved(f"历史{depth}", profile))
        for index, files in enumerate(self.layouts):
            with self.subTest(layout=files[0].parent.name):
                self.assertEqual(engine.match_saved_profiles(files, candidates), [candidates[index]])
                self.assertEqual(engine.match_saved_profiles([files[1]], candidates), [candidates[index]])
                mixed = [files[0], self.layouts[(index + 1) % len(self.layouts)][0]]
                self.assertEqual(engine.match_saved_profiles(mixed, candidates), [])

    def test_legacy_profile_without_signature_respects_header_depth(self):
        profile = MergeProfile(columns=[ColumnSpec(label) for label in ("姓名", "上期", "本期")])
        candidate = self.saved("无表头记录的旧模板", profile)
        self.assertEqual(engine.match_saved_profiles(self.layouts[0], [candidate]), [candidate])
        for files in self.layouts[1:]:
            self.assertEqual(engine.match_saved_profiles(files, [candidate]), [])

    def test_identical_flattened_fields_still_keep_separate_layouts(self):
        grouped = self.layouts[1][0]
        grouped_profile = engine.build_profile_from_files([grouped])
        flat = self.folder / "完全同名的单行列名.xlsx"
        book = Workbook()
        book.active.append([c.field for c in grouped_profile.columns])
        book.active.append(["林书宁", 12, 30, 3, 16, 34, 5])
        book.save(flat)
        flat_profile = engine.build_profile_from_files([flat])
        self.assertEqual(flat_profile.source.header_signature, grouped_profile.source.header_signature)
        self.assertEqual(flat_profile.source.header_depth, 1)
        self.assertEqual(grouped_profile.source.header_depth, 2)
        with self.assertRaises(engine.MergeError):
            engine.build_profile_from_files([flat, grouped])
        candidates = [self.saved("展平", flat_profile), self.saved("分组", grouped_profile)]
        for path, expected in zip([flat, grouped], candidates):
            self.assertEqual(engine.match_saved_profiles([path], candidates), [expected])

    def test_reusing_generated_profile_checks_input_again_before_merging(self):
        for a, b in permutations(self.layouts, 2):
            with self.subTest(template=a[0].name, input=b[0].name):
                _, generated = self.saved("自动模板", engine.build_profile_from_files(a))
                result = engine.merge_files([b[0]], generated)
                self.assertEqual((result.failed_files, result.total_rows), (1, 0))

    def test_repeated_parent_names_with_identical_leaf_names(self):
        path = self.folder / "平铺分组.xlsx"
        book = Workbook()
        book.active.append(["姓名", "上期", "上期", "本期", "本期"])
        book.active.append([None, "课时", "人数", "课时", "人数"])
        book.active.append(["林书宁", 12, 30, 16, 34])
        book.save(path)
        profile = engine.build_profile_from_files([path])
        self.assertEqual(profile.source.header_depth, 2)
        self.assertEqual([c.field for c in profile.columns],
                         ["姓名", "上期 / 课时", "上期 / 人数", "本期 / 课时", "本期 / 人数"])
        self.check_output([path], profile, ["林书宁", 12, 30, 16, 34], 1)

    def test_title_blank_columns_and_text_first_record(self):
        profile = engine.build_profile_from_files(self.text)
        self.assertEqual((profile.source.header_row, profile.source.header_depth), (2, 1))
        self.assertEqual([c.field for c in profile.columns], ["姓名", "学科", "地点", "状态"])
        self.check_output(self.text, profile, ["林书宁", "物理", "校内", "已复核"], 5)

    def test_sparse_header_does_not_promote_an_all_text_record(self):
        path = self.folder / "文字记录.csv"
        path.write_text("姓名,上期,,本期,\n林书宁,待定,校内,通过,校外\n程雨萱,通过,,通过,\n",
                        encoding="utf-8-sig")
        profile = engine.build_profile_from_files([path])
        self.assertEqual(profile.source.header_depth, 1)
        self.check_output([path], profile, ["林书宁", "待定", "通过"], 2)

    def test_two_complete_groups_with_different_children(self):
        path = self.folder / "不同子列.csv"
        path.write_text("人员,,考勤,\n姓名,学科,天数,课时\n林书宁,物理,10,32\n", encoding="utf-8-sig")
        profile = engine.build_profile_from_files([path])
        self.assertEqual(profile.source.header_depth, 2)
        self.assertEqual([c.field for c in profile.columns],
                         ["人员 / 姓名", "人员 / 学科", "考勤 / 天数", "考勤 / 课时"])
        self.check_output([path], profile, ["林书宁", "物理", 10, 32], 1)

    def test_one_merged_group_followed_by_text_data(self):
        path = self.folder / "单个分组.xlsx"
        book = Workbook()
        book.active.append(["个人信息", None, "教学"])
        book.active.append(["姓名", "性别", "专业"])
        book.active.append(["林书宁", "女", "物理"])
        book.active.merge_cells("A1:B1")
        book.save(path)
        profile = engine.build_profile_from_files([path])
        self.assertEqual(profile.source.header_depth, 2)
        self.assertEqual([c.field for c in profile.columns], ["个人信息 / 姓名", "个人信息 / 性别", "教学 / 专业"])
        self.check_output([path], profile, ["林书宁", "女", "物理"], 1)

    def test_numeric_years_above_identical_field_names(self):
        path = self.folder / "按年.xlsx"
        book = Workbook()
        book.active.append(["姓名", 2026, None, 2027, None])
        book.active.append([None, "课时", "人数", "课时", "人数"])
        book.active.append(["林书宁", 12, 30, 16, 34])
        for span in ("A1:A2", "B1:C1", "D1:E1"):
            book.active.merge_cells(span)
        book.save(path)
        profile = engine.build_profile_from_files([path])
        self.assertEqual(profile.source.header_depth, 2)
        self.assertEqual([c.field for c in profile.columns],
                         ["姓名", "2026 / 课时", "2026 / 人数", "2027 / 课时", "2027 / 人数"])
        self.check_output([path], profile, ["林书宁", 12, 30, 16, 34], 1)

    def test_group_begins_on_last_scanned_row(self):
        path = self.folder / "第12行.csv"
        path.write_text("\n" * 11 + "姓名,上期,,本期,\n,课时,人数,课时,人数\n林书宁,12,30,16,34\n",
                        encoding="utf-8-sig")
        profile = engine.build_profile_from_files([path])
        self.assertEqual((profile.source.header_row, profile.source.header_depth), (12, 2))
        self.check_output([path], profile, ["林书宁", 12, 30, 16, 34], 1)

    def test_last_header_row_is_fully_covered_by_vertical_merges(self):
        path = self.folder / "纵向合并.xlsx"
        book = Workbook()
        sheet = book.active
        sheet.append(["序号", "教学", None])
        sheet.append([None, "课时", "人数"])
        for span in ("A1:A3", "B1:C1", "B2:B3", "C2:C3"):
            sheet.merge_cells(span)
        sheet["A4"], sheet["B4"], sheet["C4"] = 1, 12, 30
        book.save(path)
        profile = engine.build_profile_from_files([path])
        self.assertEqual(profile.source.header_depth, 3)
        self.check_output([path], profile, [1, 12, 30], 1)

    def test_range_with_duplicate_names_on_both_sides_and_misleading_stop_column(self):
        with self.assertRaises(engine.MergeError):
            engine.build_profile_from_files(self.middle)
        for options in ({}, dict(header_row=1, header_depth=2)):
            with self.subTest(options=options):
                profile = engine.build_profile_from_files(self.middle, start_column=3, end_column=7, **options)
                candidate = self.saved("中间五列", profile)
                rule = candidate[1].source
                self.assertEqual((rule.start_column, rule.end_column, rule.header_depth), (3, 7, 2))
                self.assertFalse(rule.stop_column)
                self.assertEqual([c.field for c in candidate[1].columns],
                                 ["姓名", "上期 / 课时", "上期 / 人数", "本期 / 课时", "本期 / 人数"])
                self.assertEqual(engine.match_saved_profiles(self.middle, [candidate]), [candidate])
                self.check_output(self.middle, candidate[1], ["林书宁", 12, 30, 16, 34], 8)
        raw = engine.read_source_preview(self.middle[0])
        self.assertEqual(raw.rows[2][:3], ("左侧备注", "忽略", "林书宁"))

    def test_history_cache_separates_column_ranges(self):
        profile = engine.build_profile_from_files(self.middle, start_column=3, end_column=7)
        expected = self.saved("正确列", profile)
        for start, end in ((1, 7), (3, 5)):
            other = profile.clone()
            other.source.start_column = start
            other.source.end_column = end
            wrong = self.saved("错误列", other)
            for candidates in ([wrong, expected], [expected, wrong]):
                self.assertEqual(engine.match_saved_profiles(self.middle, candidates), [expected])

    def test_single_row_starting_at_aa_with_stop_marker(self):
        book = Workbook()
        for row in (["序号", "姓名", "金额"], [1, "林书宁", 18.5], ["合计", "忽略", 18.5]):
            book.active.append(["说明"] + [None] * 25 + row + ["备注"])
        path = self.folder / "右侧明细.xlsx"
        book.save(path)
        profile = engine.build_profile_from_files([path], start_column=27, end_column=29)
        self.assertEqual(profile.source.stop_column, "序号")
        self.assertEqual([c.field for c in profile.columns], ["序号", "姓名", "金额"])
        self.check_output([path], profile, [1, "林书宁", 18.5], 1)

    def test_blank_padding_differs_per_file(self):
        first, second = self.folder / "从A开始.csv", self.folder / "从C开始.csv"
        first.write_text("序号,姓名,课时\n1,程雨萱,4\n合计,,4\n", encoding="utf-8-sig")
        second.write_text(",,序号,姓名,课时\n,,2,顾晓禾,3.5\n,,合计,,3.5\n", encoding="utf-8-sig")
        files = [first, second]
        profile = engine.build_profile_from_files(files)
        self.assertEqual([c.type for c in profile.columns], ["int", "text", "number"])
        self.check_output(files, profile, [1, "程雨萱", 4], 2)
        self.assertEqual(engine.merge_files(files, profile).rows[1][:3], [2, "顾晓禾", 3.5])

    def test_reordered_groups_align_by_full_field_name(self):
        a, b = self.folder / "正常.csv", self.folder / "调换.csv"
        a.write_text("姓名,上期,,本期,\n,课时,人数,课时,人数\n林书宁,12,30,16,34\n", encoding="utf-8-sig")
        b.write_text(",,姓名,本期,,上期,\n,,,人数,课时,人数,课时\n,,顾晓禾,37,19,33,15\n", encoding="utf-8-sig")
        profile = engine.build_profile_from_files([a, b])
        self.check_output([a, b], profile, ["林书宁", 12, 30, 16, 34], 2)
        self.assertEqual(engine.merge_files([a, b], profile).rows[1][:5], ["顾晓禾", 15, 33, 19, 37])

    def test_clipped_parent_keeps_its_name_without_importing_outside_formulas(self):
        path = self.folder / "跨边界合并.xlsx"
        book = Workbook()
        book.active.append(["姓名", "上期", None, None, "本期"])
        book.active.append([None, "课堂课时", "课堂人数", "实践课时", "课堂课时"])
        book.active.append(["林书宁", "=2+3", 30, 3, "=2+4"])
        book.active.merge_cells("B1:D1")
        book.save(path)
        profile = engine.build_profile_from_files([path], header_row=1, header_depth=2,
                                                  start_column=3, end_column=4)
        profile.source.require_formula_results = True
        self.assertEqual([c.field for c in profile.columns], ["上期 / 课堂人数", "上期 / 实践课时"])
        self.check_output([path], profile, [30, 3], 1)

    def test_column_defaults_validation_and_letters(self):
        legacy = SourceRule.from_dict({"header_row": 2, "header_depth": 1, "stop_column": "序号"})
        self.assertEqual((legacy.start_column, legacy.end_column, legacy.stop_column), (1, None, "序号"))
        for value, number in (("A", 1), (" ｃ ", 3), ("27", 27), ("aa", 27), ("XFD", 16384)):
            self.assertEqual(parse_column(value), number)
        for invalid in ("0", "A2", "XFE", "16385", "-1", "C:G"):
            with self.assertRaises(ValueError):
                parse_column(invalid)
        for start, end in ((0, None), (3, 2), (1, 16385)):
            profile = MergeProfile(source=SourceRule(start_column=start, end_column=end),
                                   columns=[ColumnSpec("姓名")])
            self.assertTrue(profile.validate())
            with self.assertRaises(engine.MergeError):
                engine.build_profile_from_files(self.middle, start_column=start, end_column=end)


if __name__ == "__main__":
    unittest.main(verbosity=2)
