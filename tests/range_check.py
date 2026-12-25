"""验证原表范围设置的解析、旧模板兼容、命令行生成及合并。"""

from __future__ import annotations

import io
import sys
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excel_merger import cli, engine
from excel_merger.profile import (
    MAX_COLUMN, MAX_ROW, ColumnSpec, MergeProfile, SourceRule, format_ranges, parse_columns, parse_rows,
)


class RangeSettings(unittest.TestCase):
    def test_original_coordinates_and_compact_display(self):
        rows = parse_rows(" ８－１０，2, 3-5, 4-5、10, 1048576 ")
        columns = parse_columns("Ｃ， 26-AB, B-D, a， XFD")
        self.assertEqual(rows, [2, 3, 4, 5, 8, 9, 10, MAX_ROW])
        self.assertEqual(columns, [1, 2, 3, 4, 26, 27, 28, MAX_COLUMN])
        self.assertEqual(format_ranges(rows), "2-5,8-10,1048576")
        self.assertEqual(format_ranges(reversed(columns), columns=True), "A-D,Z-AB,XFD")
        self.assertEqual(parse_rows(format_ranges(rows)), rows)
        self.assertEqual(parse_columns(format_ranges(columns, columns=True)), columns)
        self.assertEqual(format_ranges([]), "")
        self.assertEqual(parse_rows(" "), [])
        self.assertEqual(parse_columns(""), [])

    def test_invalid_ranges(self):
        for parse, examples in (
            (parse_rows, ["-1", "0", "5-4", "3-", "1-2-3", "A5", "1-1048577"]),
            (parse_columns, ["0", "AA-Z", "A2", "-C", "A-", "A--B", "C-XFE", "16385"]),
        ):
            for text in examples:
                with self.subTest(text=text), self.assertRaises(ValueError):
                    parse(text)

    def test_legacy_profiles_and_round_trip(self):
        old = SourceRule.from_dict({"stop_column": "编号"})
        self.assertEqual(old.end_mode, "serial")
        self.assertEqual(SourceRule.from_dict({"stop_column": ""}).end_mode, "auto")
        self.assertEqual(SourceRule.from_dict({"stop_column": "序号", "end_mode": "sheet"}).end_mode, "sheet")
        self.assertEqual(old.stop_prefixes, ("合计", "总计", "负责人签字"))
        self.assertTrue(old.skip_empty_columns)
        self.assertFalse(old.skip_hidden_rows or old.skip_hidden_columns)
        rule = SourceRule(header_row=3, header_depth=2, data_start_row=7, data_end_row=12,
                          skip_rows=[8, 10], skip_columns=[2, 4], end_mode="row",
                          stop_text="总计， 合计；负责人签字", blank_count=3,
                          skip_hidden_rows=True, skip_hidden_columns=True, skip_empty_columns=False)
        saved = MergeProfile(source=rule).clone().source
        self.assertEqual(saved, rule)
        self.assertEqual(saved.stop_prefixes, ("总计", "合计", "负责人签字"))
        self.assertIsNot(saved.skip_columns, rule.skip_columns)

    def test_invalid_rule_values(self):
        for data in (
            {"end_mode": "other"}, {"end_mode": "row"}, {"end_mode": "row", "data_end_row": 1},
            {"end_mode": "row", "data_start_row": 5, "data_end_row": 4},
            {"end_mode": "row", "header_depth": 3, "data_end_row": 3},
            {"data_end_row": True}, {"data_end_row": MAX_ROW + 1},
            {"end_mode": "serial", "stop_column": " "}, {"end_mode": "text", "stop_text": "， , ；"},
            {"blank_count": 0}, {"blank_count": True}, {"blank_count": 1.5}, {"stop_text": []},
            {"skip_columns": "C"}, {"skip_columns": [False]}, {"skip_columns": [0]},
            {"skip_columns": [MAX_COLUMN + 1]}, {"skip_hidden_rows": 0},
            {"skip_hidden_columns": "false"}, {"skip_empty_columns": None},
        ):
            with self.subTest(data=data), self.assertRaises(ValueError):
                SourceRule.from_dict(data)
        SourceRule(end_mode="row", data_start_row=2, data_end_row=2).validate()


class RangeCLI(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.template = self.folder / "模板.json"

    def run_cli(self, *args, expected=0):
        messages = io.StringIO()
        with redirect_stdout(messages), redirect_stderr(messages):
            result = cli.main(list(map(str, args)))
        self.assertEqual(result, expected, messages.getvalue())
        return messages.getvalue()

    @staticmethod
    def read_rows(path):
        book = load_workbook(path, read_only=True)
        try:
            return list(book.active.values)
        finally:
            book.close()

    def test_generate_and_reuse_hidden_and_skipped_ranges(self):
        path = self.folder / "课时.xlsx"
        book = Workbook()
        sheet = book.active
        sheet.append(["课时表"])
        sheet.append(["姓名", "姓名", "内部编号", "旧值", "旧值", "课时", None, "人数", "姓名"])
        for row in range(3, 10):
            sheet.append(["外部", f"教师{row}", row, 1, 2, row * 2, None, row * 3, "外部"])
        sheet.row_dimensions[5].hidden = True
        sheet.column_dimensions["C"].hidden = True
        book.save(path)
        self.run_cli("--make-template", path, "-o", self.template, "--header-row", 2,
                     "--data-start-row", 4, "--data-end-row", 8, "--skip-rows", "6-7",
                     "--start-column", "B", "--end-column", "H", "--skip-columns", "D-E",
                     "--skip-hidden-rows", "--skip-hidden-columns")
        profile = MergeProfile.load(self.template)
        self.assertEqual([c.field for c in profile.columns], ["姓名", "课时", "人数"])
        self.assertEqual(profile.source.skip_columns, [4, 5])
        self.assertEqual(profile.source.skip_rows, [6, 7])
        self.assertEqual(profile.source.end_mode, "row")
        for name, options, numbers in (
            ("按模板", [], [4, 8]),
            ("临时调整", ["--no-skip-hidden-rows", "--data-end-row", "5"], [4, 5]),
        ):
            output = self.folder / f"{name}.xlsx"
            self.run_cli("-t", self.template, "-o", output, *options, path)
            rows = self.read_rows(output)
            self.assertEqual([r[:3] for r in rows[1:]], [(f"教师{i}", i * 2, i * 3) for i in numbers])
        self.assertEqual(MergeProfile.load(self.template), profile)

    def test_end_modes_override_an_existing_serial_marker(self):
        path = self.folder / "名单.csv"
        path.write_text("序号,姓名\n1,甲\n2,乙\n小计,丙\n3,丁\n中途说明,戊\n,\n4,己\n,\n,\n"
                        "5,庚\n合计,辛\n6,壬\n", encoding="utf-8-sig")
        MergeProfile(source=SourceRule(stop_column="序号"),
                     columns=[ColumnSpec("序号"), ColumnSpec("姓名")]).save(self.template)
        for mode, options, names in (
            ("auto", ["--end-mode", "auto"], "甲乙丁己庚"),
            ("serial", ["--stop-column", "序号"], "甲乙"),
            ("row", ["--data-end-row", "2"], "甲"),
            ("text", ["--stop-text", "签字，中途"], "甲乙丙丁"),
            ("blank", ["--blank-count", "2"], "甲乙丙丁戊己"),
            ("sheet", ["--end-mode", "sheet"], "甲乙丙丁戊己庚辛壬"),
        ):
            with self.subTest(mode=mode):
                output = self.folder / f"{mode}.xlsx"
                self.run_cli("-t", self.template, "-o", output, *options, path)
                self.assertEqual([row[1] for row in self.read_rows(output)[1:]], list(names))

    def test_auto_keeps_mixed_serials_inside_and_beyond_type_sample(self):
        for count, kind in ((0, "text"), (200, "int")):
            with self.subTest(numeric_prefix=count):
                path = self.folder / f"混合序号{count}.csv"
                numbers = "".join(f"{i},教师{i}\n" for i in range(1, count + 1))
                path.write_text("序号,姓名\n" + numbers + "A001,甲\n,乙\n,\n小计,2\nA002,丙\n001,丁\n合计,4\n",
                                encoding="utf-8-sig")
                self.run_cli("--make-template", path, "-o", self.template)
                profile = MergeProfile.load(self.template)
                self.assertEqual(profile.columns[0].type, kind)
                output = path.with_suffix(".xlsx")
                self.run_cli("-t", self.template, "-o", output, path)
                rows = self.read_rows(output)[1:]
                self.assertEqual(len(rows), count + 4)
                self.assertEqual([r[:2] for r in rows[-4:]],
                                 [("A001", "甲"), (None, "乙"), ("A002", "丙"), ("001", "丁")])

    def test_keep_unlabelled_column_and_original_position(self):
        path = self.folder / "空表头.csv"
        path.write_text("备注,姓名,,人数\n内部,甲,班组甲,3\n内部,乙,班组乙,4\n", encoding="utf-8-sig")
        self.run_cli("--make-template", path, "-o", self.template, "--start-column", "B",
                     "--no-skip-empty-columns")
        profile = MergeProfile.load(self.template)
        self.assertFalse(profile.source.skip_empty_columns)
        self.assertEqual([c.field for c in profile.columns], ["姓名", "未命名列 C", "人数"])
        output = self.folder / "空表头.xlsx"
        self.run_cli("-t", self.template, "-o", output, path)
        self.assertEqual([row[:3] for row in self.read_rows(output)[1:]], [("甲", "班组甲", 3), ("乙", "班组乙", 4)])

    def test_stop_text_applies_to_kept_cells_in_sampling_preview_and_export(self):
        path = self.folder / "签字.csv"
        path.write_text("姓名,课时,说明,内部\n甲,12,已签字,签字\n乙,测算,签字样例,\n丙,16,正常,\n"
                        "负责人,不计入,　签字人：李,\n丁,其他,正常,\n", encoding="utf-8-sig")
        self.run_cli("--make-template", path, "-o", self.template, "--stop-text", "汇总，签字",
                     "--skip-rows", 3, "--skip-columns", "D")
        profile = MergeProfile.load(self.template)
        self.assertEqual(profile.source.end_mode, "text")
        self.assertEqual(profile.columns[1].type, "int")
        preview = engine.merge_files([path], profile, max_rows_per_file=50)
        self.assertEqual([row[:2] for row in preview.rows], [["甲", 12], ["丙", 16]])
        output = self.folder / "核对.xlsx"
        self.run_cli("-t", self.template, "-o", output, path)
        self.assertEqual(self.read_rows(output)[1:], [tuple(row) for row in preview.rows])

    def test_merged_header_skipping_group_origin_and_hidden_formulas(self):
        path = self.folder / "分组.xlsx"
        book = Workbook()
        sheet = book.active
        sheet.append(["姓名", "本期", None, None, "金额"])
        sheet.append([None, "原值", "课时", "人数", None])
        sheet.merge_cells("B1:D1")
        sheet.append(["甲", 9, 8, "=1+2", 6])
        sheet.append(["乙", "=1+2", "=3+4", 12, 30])
        sheet.row_dimensions[3].hidden = True
        sheet.column_dimensions["C"].hidden = True
        book.save(path)
        self.run_cli("--make-template", path, "-o", self.template,
                     "--skip-columns", "B", "--skip-hidden-columns", "--skip-hidden-rows")
        profile = MergeProfile.load(self.template)
        self.assertEqual(profile.source.header_depth, 2)
        self.assertEqual([c.field for c in profile.columns], ["姓名", "本期 / 人数", "金额"])
        profile.source.require_formula_results = True
        merged = engine.merge_files([path], profile)
        self.assertEqual(merged.failed_files, 0, merged.logs)
        self.assertEqual([row[:3] for row in merged.rows], [["乙", 12, 30]])

    def test_batch_options_are_exclusive_with_dedupe_and_not_saved(self):
        path = self.folder / "工时.csv"
        path.write_text("姓名,课时\n林青,2\n林青,2\n周明,4\n林青,1\n", encoding="utf-8-sig")
        self.run_cli("--make-template", path, "-o", self.template)
        original = self.template.read_bytes()
        for clean, hours in ((False, 5), (True, 3)):
            output = self.folder / f"结果{clean}.xlsx"
            args = ["--summarize-names", "--preview", 1]
            if clean:
                args.append("--remove-identical")
            self.run_cli("-t", self.template, "-o", output, *args, path)
            self.assertEqual(self.read_rows(output)[1:], [("林青", hours, path.name)])
        self.run_cli("-t", self.template, "--dedupe", "姓名", "--remove-identical", path, expected=2)
        self.run_cli("--make-template", path, "-o", self.template, "--summarize-names", expected=2)
        self.assertEqual(self.template.read_bytes(), original)

    def test_invalid_settings_do_not_create_template(self):
        common = ("--make-template", self.folder / "样例.csv", "-o", self.template)
        errors = self.run_cli(*common, "--data-start-row", "5", "--end-row", "4", expected=1)
        self.assertIn("末行", errors)
        errors = self.run_cli(*common, "--end-row", "6", "--stop-text", "合计", expected=2)
        self.assertIn("--end-mode", errors)
        self.assertFalse(self.template.exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
