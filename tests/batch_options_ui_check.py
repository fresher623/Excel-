"""在隐藏的 Tk 窗口中验证本批次选项，原表、模板、设置及导出均放入临时目录。"""
from __future__ import annotations

import json
import sys
import time
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from tkinter import ttk
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from excel_merger import payroll, ui


class BatchOptionsWindow(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        temp = TemporaryDirectory()
        cls.addClassCleanup(temp.cleanup)
        cls.root = Path(temp.name)
        for key, folder in (("APP_DIR", cls.root), ("TEMPLATE_DIR", cls.root / "templates"),
                            ("OUTPUT_DIR", cls.root / "output")):
            folder.mkdir(exist_ok=True)
            change = patch.object(ui, key, folder)
            change.start()
            cls.addClassCleanup(change.stop)

        def sample(filename, rows, title="明细"):
            path = cls.root / filename
            book = Workbook()
            book.active.title = title
            for row in rows:
                book.active.append(row)
            book.save(path)
            book.close()
            return str(path)

        cls.files = [
            sample("一.xlsx", [["姓名", "金额"], ["林宁", 10], ["陈清", 20]]),
            sample("二.xlsx", [["姓名", "金额"], ["林宁", 10], ["林宁", 30]]),
        ]
        cls.no_name = sample("库存.xlsx", [["品名", "数量"], ["钢笔", 5], ["铅笔", 6]])
        cls.annual = sample("工资.xlsx", [["姓名", "实发工资额"], ["林宁", 10]], payroll.SHEET)
        cls.app = ui.MergeApp()
        cls.addClassCleanup(cls.app._on_close)
        cls.app.withdraw()

    def setUp(self):
        self.addCleanup(self.app.clear_files)
        change = patch.object(ui, "messagebox")
        self.messages = change.start()
        self.addCleanup(change.stop)
        self.messages.askyesno.return_value = False

    def wait_for(self, ready):
        deadline = time.monotonic() + 10
        while time.monotonic() < deadline:
            self.app.update()
            self.messages.showerror.assert_not_called()
            self.messages.showwarning.assert_not_called()
            if ready():
                return
            time.sleep(.02)
        self.fail(self.app.status_label.cget("text"))

    def check_export(self):
        app = self.app
        expected = [tuple(app.preview_columns), *map(tuple, app.preview_rows)]
        previous = app.last_output
        with patch.object(ui.filedialog, "askdirectory", return_value=str(ui.OUTPUT_DIR)):
            app.start_export()
            self.wait_for(lambda: app.last_output and app.last_output != previous)
        book = load_workbook(app.last_output, read_only=True)
        try:
            self.assertEqual(list(book.active.values), expected)
        finally:
            book.close()

    def test_preview_refresh_and_export(self):
        app = self.app
        app.add_paths(self.files)
        for button in (app.group_button, app.identical_button):
            self.assertIsInstance(button, ttk.Checkbutton)
            self.assertTrue(button.instate(["!disabled", "!selected"]))
        self.assertFalse(app.var_group_enabled.get())
        self.assertFalse(app.var_remove_identical.get())
        self.assertEqual(app.group_keys, ["姓名"])

        # 仅第一次手动预览。切换时即使行数相同，也要等到金额重新计算。
        for action, expected in (
            (app.start_preview, [("林宁", 10), ("陈清", 20), ("林宁", 10), ("林宁", 30)]),
            (app.identical_button.invoke, [("林宁", 10), ("陈清", 20), ("林宁", 30)]),
            (app.group_button.invoke, [("林宁", 40), ("陈清", 20)]),
            (app.identical_button.invoke, [("林宁", 50), ("陈清", 20)]),
        ):
            previous = app.preview_rows
            action()
            self.wait_for(lambda: app.preview_rows and app.preview_rows is not previous)
            self.assertEqual(app.notebook.select(), str(app.tab_preview))
            self.assertEqual(len(app.preview_tree.get_children()), len(expected))
            self.assertCountEqual([tuple(row[:2]) for row in app.preview_rows], expected)
            self.check_export()

    def test_options_are_temporary(self):
        app = self.app
        app.add_paths(self.files)
        original = app._collect_profile().to_dict()
        app.group_button.invoke()
        app.identical_button.invoke()
        self.assertTrue(app.var_group_enabled.get())
        self.assertTrue(app.var_remove_identical.get())
        target = ui.TEMPLATE_DIR / "明细.json"
        app._write_template(target)
        self.assertEqual(json.loads(target.read_text(encoding="utf-8-sig")), original)

        app.clear_files()
        self.assertFalse(app.var_group_enabled.get())
        self.assertFalse(app.var_remove_identical.get())
        app.add_paths(self.files)
        self.assertEqual(app.template_path, target)
        self.assertFalse(app.var_group_enabled.get())
        self.assertFalse(app.var_remove_identical.get())

    def test_clear_files_resets_both_options(self):
        app = self.app
        app.add_paths(self.files)
        app.identical_button.invoke()
        app.group_button.invoke()
        self.assertTrue(app.var_remove_identical.get())
        self.assertTrue(app.var_group_enabled.get())
        app.clear_files()
        self.assertFalse(app.var_remove_identical.get())
        self.assertFalse(app.var_group_enabled.get())

    def test_ineligible_sheets(self):
        app = self.app
        for source, annual in ((self.no_name, False), (self.annual, True)):
            app.clear_files()
            app.add_paths([source])
            self.assertEqual(app.payroll_mode, annual)
            if not annual:
                # 没有「姓名」列时也能分组，默认依据第一列。
                self.assertEqual([col.field for col in app.column_specs], ["品名", "数量"])
                self.assertEqual(app.group_keys, ["品名"])
                self.assertTrue(app.group_button.instate(["!disabled"]))
                app.group_button.invoke()
                self.assertTrue(app.var_group_enabled.get())
            else:
                self.assertTrue(app.group_button.instate(["disabled"]))
                app.group_button.invoke()
                self.assertFalse(app.var_group_enabled.get())


if __name__ == "__main__":
    unittest.main()
