"""覆盖合并出错后的回滚，以及预览、CSV、公式和批处理入口。"""

import io
import sys
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from openpyxl import Workbook, load_workbook

from excel_merger import cli, engine, ui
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
