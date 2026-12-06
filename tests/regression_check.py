"""覆盖合并出错后的回滚，以及预览、CSV、公式和批处理入口。"""

import io
import datetime as dt
import sys
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from openpyxl import Workbook, load_workbook

from excel_merger import cli, engine, payroll, ui
from excel_merger.profile import ColumnSpec, MergeProfile


class MergeRegression(unittest.TestCase):
    def setUp(self):
        self.workspace = TemporaryDirectory()
        self.addCleanup(self.workspace.cleanup)
        self.folder = Path(self.workspace.name)
        self.profile = MergeProfile(columns=[
            ColumnSpec(field="id", required=True),
            ColumnSpec(field="note", required=True),
        ])

    def test_source_preview_keeps_raw_titles_and_bounds_rows_and_columns(self):
        path = self.folder / "wide.xlsx"
        book = Workbook()
        book.active.title = "其他"
        book.active["A1"] = "不能串表"
        sheet = book.create_sheet("表二")
        sheet.append(["报表标题"])
        sheet.append(["跨列标题"])
        sheet.merge_cells("A2:B2")
        for row in range(3, 70):
            sheet.append([row, None, "x" * 180, *range(60)])
        book.create_sheet("隐藏").sheet_state = "hidden"
        book.save(path)
        preview = engine.read_source_preview(path, patterns=("表*",))
        self.assertEqual(preview.sheets, ("其他", "表二"))
        self.assertEqual(preview.sheet, "表二")
        self.assertEqual(len(preview.rows), 30)
        self.assertEqual(len(preview.rows[-1]), 48)
        self.assertEqual(preview.rows[0][0], "报表标题")
        self.assertEqual(preview.rows[1][:2], ("跨列标题", ""))
        self.assertEqual(preview.rows[2][2], "x" * 160 + "…")
        self.assertEqual(preview.rows[-1][0], "30")
        self.assertEqual(engine.read_source_preview(path, ("表*",), "其他").rows[0][0], "不能串表")

    def test_csv_source_preview_stops_after_the_requested_window(self):
        read = []

        def rows(_path):
            for line in range(1, 100):
                read.append(line)
                yield line, [f"{line:05d}", *range(60)]

        with patch.object(engine, "_iter_csv_rows", rows):
            preview = engine.read_source_preview(self.folder / "data.csv")
        self.assertEqual(read, list(range(1, 31)))
        self.assertEqual(len(preview.rows[0]), 48)
        self.assertEqual(preview.rows[0][0], "00001")

    def test_source_preview_limits_metadata_before_opening_workbook(self):
        path = self.folder / "heavy.xlsx"
        with ZipFile(path, "w") as archive:
            archive.writestr("xl/sharedStrings.xml", "x" * 100)
        with patch.object(engine, "SOURCE_PREVIEW_METADATA_BYTES", 99), patch.object(engine.ExcelReader, "read_manifest") as load:
            with self.assertRaisesRegex(engine.MergeError, "共享文本"):
                engine.read_source_preview(path)
            load.assert_not_called()

    def test_source_preview_reads_only_selected_sheet_without_a_dimension(self):
        path = self.folder / "no-dimension.xlsx"
        book = Workbook(write_only=True)
        book.create_sheet("第一页").append(["其他"])
        sheet = book.create_sheet("第二页")
        for index in range(60):
            sheet.append([index, "数据"])
        book.save(path)
        opened = []
        open_part = ZipFile.open

        def track(archive, member, *args, **kwargs):
            opened.append(member)
            return open_part(archive, member, *args, **kwargs)

        with patch.object(ZipFile, "open", track):
            preview = engine.read_source_preview(path, selected="第二页")
        self.assertEqual(preview.rows[-1], ("29", "数据"))
        self.assertNotIn("xl/worksheets/sheet1.xml", opened)
        self.assertEqual(opened.count("xl/worksheets/sheet2.xml"), 1)

    def test_grouped_excel_headers_inference_history_and_export(self):
        files = []
        for n in (1, 3):
            path = self.folder / f"表{n}.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.append(["月报"])
            ws.append(["姓名", "收入", None, "支出"])
            ws.append([None, "金额", "笔数", "金额", "笔数"])
            for span in ("A2:A3", "B2:C2", "D2:E2"):
                ws.merge_cells(span)
            for i in range(n):
                ws.append(["甲", 15.25, 1, 2.75, 2])
            wb.save(path)
            files.append(path)
        profile = engine.build_profile_from_files(files)
        self.assertEqual((profile.source.header_row, profile.source.header_depth), (2, 2))
        self.assertEqual([c.field for c in profile.columns],
                         ["姓名", "收入 / 金额", "收入 / 笔数", "支出 / 金额", "支出 / 笔数"])
        template = self.folder / "月报.json"
        profile.save(template)
        saved = MergeProfile.load(template)
        self.assertTrue(engine.match_saved_profiles(files, [(template, saved)]))
        r = engine.merge_files(files, saved)
        self.assertEqual((r.failed_files, r.total_rows), (0, 4))
        out = engine.write_workbook(r.rows, saved, self.folder / "result.xlsx", r.columns)
        wb = load_workbook(out, read_only=True)
        try:
            self.assertEqual(next(wb.active.iter_rows(min_row=2, values_only=True))[:5],
                             ("甲", 15.25, 1, 2.75, 2))
        finally:
            wb.close()

    def test_three_level_csv_and_changed_parent(self):
        a, b = self.folder / "A.csv", self.folder / "B.csv"
        data = "一部,,,二部,,\n本月,,上月,本月,,上月\n金额,笔数,金额,金额,笔数,金额\n1,2,3,4,5,6\n"
        a.write_text(data, encoding="utf-8")
        b.write_text(data.replace("二部", "三部"), encoding="utf-8")
        profile = engine.build_profile_from_files([a])
        self.assertEqual(profile.source.header_depth, 3)
        self.assertEqual(profile.columns[3].field, "二部 / 本月 / 金额")
        self.assertEqual(engine.merge_files([a], profile).rows[0][:6], [1, 2, 3, 4, 5, 6])
        self.assertFalse(engine.match_saved_profiles([b], [(a, profile)]))
        with self.assertRaises(engine.MergeError):
            engine.build_profile_from_files([a, b])

    def test_all_sheets_contribute_types_and_validate_headers(self):
        path = self.folder / "batch.xlsx"
        wb = Workbook()
        for sheet, value in ((wb.active, 1), (wb.create_sheet("二月"), 2.5)):
            sheet.append(["姓名", "数量"])
            sheet.append(["甲", value])
        wb.save(path)
        self.assertEqual(engine.build_profile_from_files([path]).columns[1].type, "number")
        wb["二月"]["B1"] = "工时"
        wb.save(path)
        with self.assertRaisesRegex(engine.MergeError, "二月.*表头不一致"):
            engine.build_profile_from_files([path])

    def test_fraction_after_sampling_percentage_and_time(self):
        path = self.folder / "rates.csv"
        row = "1,12%,2026-12-04 09:30\n"
        path.write_text("数量,完成率,发生时间\n" + row * 200 + "1.5,80%,2026-12-04 18:45\n",
                        encoding="utf-8")
        profile = engine.build_profile_from_files([path])
        self.assertEqual([c.type for c in profile.columns], ["int", "percent", "datetime"])
        result = engine.merge_files([path], profile)
        expected = [1.5, .8, dt.datetime(2026, 12, 4, 18, 45)]
        self.assertEqual(result.rows[-1][:3], expected)
        self.assertIn("202 行", str(result.stats[0].review))
        out = engine.write_workbook(result.rows, profile, self.folder / "out.xlsx", result.columns)
        wb = load_workbook(out)
        try:
            self.assertEqual([cell.value for cell in wb.active[202]][:3], expected)
            self.assertIn("%", wb.active["B2"].number_format)
            self.assertIn("hh", wb.active["C2"].number_format)
        finally:
            wb.close()
        profile.round_integers = True
        self.assertEqual(engine.merge_files([path], profile).rows[-1][0], 2)

    def test_exact_aliases_trim_and_duplicate_preview(self):
        path = self.folder / "input.csv"
        path.write_text("未付金额,note\n1,  A  \n", encoding="utf-8")
        self.profile.columns[0] = ColumnSpec(field="金额", required=True)
        self.assertEqual(engine.merge_files([path], self.profile).failed_files, 1)
        self.profile.columns[0].match = ["*金额"]
        self.profile.trim_text = False
        self.assertEqual(engine.merge_files([path], self.profile).rows[0][1], "  A  ")
        path.write_text("未付金额,note\n" + "1,A\n" * 50 + "2,B\n", encoding="utf-8")
        self.profile.dedupe.enabled = True
        self.assertEqual(engine.merge_files([path], self.profile, max_rows_per_file=50).rows,
                         [["1", "A"]])

    def test_late_datetime_after_reusing_date_template(self):
        path = self.folder / "schedule.csv"
        path.write_text("时间\n2026-12-04\n", encoding="utf-8")
        template = self.folder / "schedule.json"
        engine.build_profile_from_files([path]).save(template)
        path.write_text("时间\n2026-12-05 14:30\n", encoding="utf-8")
        profile = MergeProfile.load(template)
        self.assertTrue(engine.match_saved_profiles([path], [(template, profile)]))
        result = engine.merge_files([path], profile)
        out = engine.write_workbook(result.rows, profile, self.folder / "dates.xlsx", result.columns)
        wb = load_workbook(out)
        try:
            self.assertEqual(wb.active["A2"].value, dt.datetime(2026, 12, 5, 14, 30))
            self.assertIn("hh", wb.active["A2"].number_format)
        finally:
            wb.close()

    def test_append_rechecks_full_batch(self):
        app = Mock()
        app.files = []
        for name in ("one", "two"):
            path = self.folder / (name + ".csv")
            path.touch()
            ui.MergeApp.add_paths(app, [str(path)])
        self.assertEqual(app._prepare_batch_template.call_count, 2)

    def _payroll_file(self, filename, unit, period, records, *, other_sheet=False):
        file = self.folder / filename
        book = Workbook()
        ws = book.active
        ws.title = payroll.SHEET
        if other_sheet:
            book.create_sheet("表2（教师月工资发放台账）", 0)["A1"] = "=1/0"
        ws["A1"] = f"单位（盖章）：{unit}"
        ws["C1"] = f"{period}教师绩效工资发放花名表"
        ws["D1"] = "单位：人.元"
        headers = ["序号", "姓名", "工作岗位", "实发工资额"]
        for col, header in enumerate(headers, 1):
            ws.cell(2, col, header)
            ws.merge_cells(start_column=col, end_column=col, start_row=2, end_row=5)
        for number, record in enumerate(records, 6):
            for col, value in enumerate(record, 1):
                ws.cell(number, col, value)
        book.save(file)
        return file

    def test_payroll_only_reads_sheet_four_and_skips_empty_names(self):
        records = [["合计", None, None, 100], [1, "第一人", "教学", 100],
                   [2, "  ", None, 0], [3, "第三人", "教学", 0]]
        files = []
        for unit in ("东校", "西校"):
            files.append(self._payroll_file(f"{unit}.xlsx", unit, "2027年（1）月", records,
                                            other_sheet=unit == "东校"))
        self.assertTrue(payroll.matches(files))
        profile, result = payroll.merge(files, preview_limit=1)
        self.assertEqual(result.total_rows, 1)
        self.assertEqual({s.sheet for s in result.stats}, {payroll.SHEET})
        out = self.folder / "output.xlsx"
        with redirect_stdout(io.StringIO()):
            self.assertEqual(cli.main(["-o", str(out), *map(str, files)]), 0)
        book = load_workbook(out, read_only=True)
        try:
            self.assertEqual(book.sheetnames, [profile.output.sheet_name])
            _, *rows = book.active.values
            self.assertEqual([r[1] for r in rows], ["第一人", "第三人"] * 2)
            self.assertEqual([r[5] for r in rows], [100, 0, 100, 0])
            self.assertEqual([r[-1] for r in rows], ["01月：东校.xlsx"] * 2 + ["01月：西校.xlsx"] * 2)
        finally:
            book.close()

    def test_payroll_cross_month_and_year_deduplicates_exact_rows(self):
        jan = self._payroll_file("jan.xlsx", "东校", "2027年1月",
                                 [[1, "刘丽（大）", "教学", 100.10], [2, "刘丽（小）", "教学", 73]])
        feb = self._payroll_file("feb.xlsx", "东校", "２０２７年（２）月",
                                 [[3, "刘丽（大）", "教学", 200.20]])
        another_jan = self._payroll_file("copy-of-jan.xlsx", "东校", "2027年01月",
                                         [[9, "刘丽（大）", "教学", 100.10]])
        next_year = self._payroll_file("next-year.xlsx", "东校", "2028年1月",
                                       [[1, "刘丽（大）", "教学", 999]])
        _, result = payroll.merge([jan, feb, another_jan, next_year])
        self.assertEqual(result.dedup_removed, 1)
        self.assertEqual(result.total_dropped, 1)
        self.assertEqual(result.rows[0][:5], ["东校", "刘丽（大）", 2027, 2, "01、02"])
        self.assertEqual(str(result.rows[0][5]), "300.3")
        self.assertEqual(result.rows[1][2:6], [2028, 1, "01", 999])
        self.assertEqual(result.rows[2][1], "刘丽（小）")

    def test_payroll_conflict_beyond_preview_limit_blocks_output(self):
        jan = self._payroll_file("jan.xlsx", "东校", "2027年1月",
                                 [[1, "甲", "教学", 10], [2, "乙", "教学", 20]])
        edited = self._payroll_file("edited.xlsx", "东校", "2027年1月", [[2, "乙", "教学", 22]])
        with self.assertRaisesRegex(engine.MergeError, "乙.*明细不同"):
            payroll.merge([jan, edited], preview_limit=1)
        out = self.folder / "output.xlsx"
        with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()) as err:
            self.assertEqual(cli.main(["-o", str(out), str(jan), str(edited)]), 1)
        self.assertIn("edited.xlsx", err.getvalue())
        self.assertFalse(out.exists())

    def test_payroll_rejects_period_disagreement_between_title_and_filename(self):
        path = self._payroll_file("2027年2月.xlsx", "东校", "2027年1月", [[1, "甲", "教学", 10]])
        with self.assertRaisesRegex(engine.MergeError, "文件名的年月与表内"):
            payroll.merge([path])

    def test_payroll_sheet_picker_uses_shared_tabs_and_the_selected_layout(self):
        quota, ledger = payroll.PAYROLL_SHEETS[:2]
        paths = []
        for i, names in enumerate(([quota, ledger], [ledger]), start=1):
            path = self.folder / f"unit{i}.xlsx"
            book = Workbook()
            book.remove(book.active)
            for name in names:
                sheet = book.create_sheet(name)
                sheet["A3"] = "项目"
                sheet["B3"] = "实发金额"
                sheet.merge_cells("A3:A6")
                sheet.merge_cells("B3:B6")
                monthly = "1月额度" if name == quota else "1月支出数"
                for row, (label, value) in enumerate((("年预计", 999), (monthly, 100 * i), ("累计", 100 * i)), 7):
                    sheet.cell(row, 1, label)
                    sheet.cell(row, 2, value)
            book.save(path)
            paths.append(path)
        self.assertEqual(payroll.sheet_choices(paths[:1]), (quota, ledger))
        self.assertEqual(payroll.sheet_choices(paths), (ledger,))
        result = engine.merge_files(paths, payroll.sheet_profile(paths[0], ledger))
        self.assertEqual([row[:2] for row in result.rows], [["1月支出数", 100], ["1月支出数", 200]])
        self.assertEqual({stat.sheet for stat in result.stats}, {ledger})

    def test_failed_sheet_rolls_back_dedupe(self):
        first, broken, last = [self.folder / name for name in ("first.xlsx", "broken.xlsx", "last.xlsx")]
        for path in (first, broken, last):
            path.touch()

        def sheet_rows(path):
            yield 1, ("id", "note")
            if path == broken:
                yield 2, ("A", "discard replacement")
                yield 3, ("B", "discard insertion")
                raise OSError("simulated read error")
            yield 2, ("A", "original") if path == first else ("B", "valid")

        def open_sources(path, profile, **options):
            return [engine.SheetSource(path, "Sheet", sheet_rows(path))], lambda: None

        self.profile.dedupe.enabled = True
        self.profile.dedupe.keys = ["id"]
        with patch.object(engine, "open_sources", open_sources):
            for keep in ("first", "last"):
                with self.subTest(keep=keep):
                    self.profile.dedupe.keep = keep
                    result = engine.merge_files([first, broken, last], self.profile)
                    self.assertEqual(result.rows, [["A", "original"], ["B", "valid"]])
                    self.assertEqual(result.failed_files, 1)
                    self.assertEqual(result.dedup_removed, 0)

    def test_quoted_csv_and_literal_text_in_export(self):
        source = self.folder / "input.csv"
        source.write_text('id,note\n1,";;;;;;"\n2,=1+1\n', encoding="utf-8")
        result = engine.merge_files([source], self.profile)
        self.assertEqual(result.rows, [["1", ";;;;;;"], ["2", "=1+1"]])
        output = engine.write_workbook(result.rows, self.profile, self.folder / "output.xlsx")
        workbook = load_workbook(output)
        try:
            cell = workbook.active["B3"]
            self.assertEqual((cell.value, cell.data_type), ("=1+1", "s"))
        finally:
            workbook.close()
        workbook = load_workbook(output, read_only=True)
        try:
            self.assertEqual((workbook.active.max_row, workbook.active.max_column), (3, 2))
        finally:
            workbook.close()

    def test_multi_sheet_preview_and_formula_warning(self):
        source = self.folder / "input.xlsx"
        workbook = Workbook()
        for sheet in (workbook.active, workbook.create_sheet()):
            sheet.append(["id", "note"])
            for index in range(30):
                sheet.append([str(index), "ok"])
        workbook.active["B2"] = "=1+1"
        workbook.save(source)
        result = engine.merge_files([source], self.profile, max_rows_per_file=50)
        self.assertEqual([stat.rows_out for stat in result.stats], [30, 20])
        self.assertEqual(result.ok_files, 1)
        self.assertIsNone(result.rows[0][1])
        self.assertTrue(any(level == "warn" and "B2" in msg and "公式" in msg for level, msg in result.logs))

    def test_missing_stop_column_and_cli_glob(self):
        source = self.folder / "input.csv"
        source.write_text("id,note\n1,ok\n", encoding="utf-8")
        self.profile.source.stop_column = "序号"
        result = engine.merge_files([source], self.profile)
        self.assertEqual(result.total_rows, 0)
        self.assertEqual(result.failed_files, 1)
        self.assertIn("结束列", result.stats[0].error)

        self.profile.source.stop_column = ""
        template = self.folder / "profile.json"
        self.profile.save(template)
        output = self.folder / "output.xlsx"
        arguments = ["-t", str(template), "-o", str(output)]
        with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()) as errors:
            self.assertEqual(cli.main(arguments + [str(self.folder / "*.csv")]), 0)
            self.assertEqual(cli.main(arguments + [str(self.folder / "*.xlsm")]), 1)
        self.assertTrue(output.is_file())
        self.assertIn("没有文件匹配", errors.getvalue())

    def test_infer_one_template_from_multiple_different_length_samples(self):
        files = []
        for index, amounts in enumerate(([1], [2, 3.125, 4], [5, 6])):
            path = self.folder / f"sample{index}.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["课时费发放表"])
            sheet.append(["单位：元"])
            sheet.append(["序号", "标识", "计量", "银行账号", "培训时间"])
            for number, value in enumerate(amounts, start=1):
                sheet.append([number, f"{number:04}", value, "000000012345", "111"])
            sheet.append(["合计"])
            workbook.save(path)
            files.append(path)
        candidates = engine.shared_header_candidates(files, self.profile)
        self.assertEqual(candidates[3], ["序号", "标识", "计量", "银行账号", "培训时间"])
        generated = engine.build_profile_from_files(files, header_row=3)
        self.assertEqual(generated.source.stop_column, "序号")
        self.assertEqual([column.type for column in generated.columns],
                         ["int", "text", "number", "text", "text"])
        merged = engine.merge_files(files, generated)
        self.assertEqual((merged.total_rows, merged.failed_files), (6, 0))
        self.assertEqual(merged.rows[2][1:3], ["0002", 3.125])
        different = self.folder / "different.csv"
        different.write_text("其他表\n单位：元\n序号,不同字段\n1,X\n", encoding="utf-8")
        with self.assertRaisesRegex(engine.MergeError, "different.csv.*表头不一致"):
            engine.build_profile_from_files([*files, different], header_row=3)


    def test_history_reuses_a_after_b_and_rejects_mixed_batch(self):
        external = self.folder / "other-location"
        external.mkdir()
        a = self.folder / "A.csv"
        a.write_text("id,note,unused\n001,alpha,x\n", encoding="utf-8")
        another_a = self.folder / "A2.csv"
        another_a.write_text("note,id,unused\nbeta,002,x\ngamma,003,y\n", encoding="utf-8")
        b = self.folder / "B.csv"
        b.write_text("id,amount\n001,125.20\n", encoding="utf-8")
        profile_a = self.profile.clone()
        profile_a.profile_name = "Template A"
        profile_a.source.header_signature = engine.batch_header_signature([a], profile_a)
        path_a = external / "A.json"
        profile_a.save(path_a)
        profile_b = engine.build_profile_from_files([b])
        path_b = self.folder / "B.json"
        profile_b.save(path_b)
        original_templates = set(self.folder.rglob("*.json"))

        app = Mock()
        app.settings = {"last_template": str(path_b), "template_history": [str(path_a)]}
        app.files = [a, another_a]
        app.payroll_sheet = None
        app.template_path = path_b
        app._collect_profile.return_value = profile_b
        app._template_snapshot = profile_b.to_dict()
        app._history_paths.side_effect = lambda: ui.MergeApp._history_paths(app)
        app._history_matches.side_effect = lambda: ui.MergeApp._history_matches(app)
        app._choose_history.side_effect = lambda matches: ui.MergeApp._choose_history(app, matches)
        app._activate_template.side_effect = lambda path, profile: ui.MergeApp._activate_template(app, path, profile)
        with patch.object(ui, "TEMPLATE_DIR", self.folder):
            ui.MergeApp._prepare_batch_template(app)
            self.assertEqual(app.template_path, path_a)
            app.autodetect_columns.assert_not_called()
            app.files = [a, b]
            self.assertEqual(app._history_matches(), [])
        self.assertEqual(set(self.folder.rglob("*.json")), original_templates)


if __name__ == "__main__":
    unittest.main()
