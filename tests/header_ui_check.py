"""实际创建 Tk 窗口。设置、历史模板和导出只写入临时目录。"""
from __future__ import annotations

import sys
import time
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from excel_merger import ui
from scripts.gen_header_samples import generate


class TemplateWindow(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        temp = TemporaryDirectory()
        cls.addClassCleanup(temp.cleanup)
        cls.root = Path(temp.name)
        cls.files = generate(cls.root / "原表")
        for key, folder in (("APP_DIR", cls.root), ("TEMPLATE_DIR", cls.root / "templates")):
            folder.mkdir(exist_ok=True)
            change = patch.object(ui, key, folder)
            change.start()
            cls.addClassCleanup(change.stop)
        cls.app = ui.MergeApp()
        cls.addClassCleanup(cls.app._on_close)
        cls.app.withdraw()

    def wait_for(self, ready):
        deadline = time.monotonic() + 10
        while time.monotonic() < deadline:
            self.app.update()
            if ready():
                return
            time.sleep(.02)
        self.fail(self.app.status_label.cget("text"))

    def load(self, key):
        self.app.clear_files()
        self.app.add_paths(list(map(str, self.files[key])))

    def test_template_switch_and_export(self):
        app = self.app
        for key, depth in (("01_单行", 1), ("02_两行", 2), ("03_三行", 3), ("01_单行", 1)):
            self.load(key)
            self.assertEqual(app._collect_profile().source.header_depth, depth)
            target = ui.TEMPLATE_DIR / f"表头{depth}.json"
            if target.exists():
                self.assertEqual(app.template_path, target)
            else:
                app._write_template(target)
        self.assertEqual(len(list(ui.TEMPLATE_DIR.glob("*.json"))), 3)
        app.add_paths([str(self.files["02_两行"][0])])
        self.assertFalse(app.column_specs)
        self.assertIsNone(app.template_path)
        self.load("05_只取C到G列")
        self.assertFalse(app.column_specs)
        app.var_start_column.set("G")
        app.var_end_column.set("3")
        with patch.object(ui.messagebox, "showwarning") as warn:
            app.start_preview()
            warn.assert_called_once()
        app.var_start_column.set("c")
        app.var_end_column.set("7")
        app.notebook.select(app.tab_source_preview)
        self.wait_for(lambda: app.source_preview_tree.get_children())
        self.assertIn("范围外", app.source_preview_tree.heading("A", "text"))
        app.source_preview_tree.selection_set("1", "3")
        with patch.object(ui.messagebox, "showinfo") as info:
            app._use_source_rows()
            info.assert_called_once()
        app.source_preview_tree.selection_set("1", "2")
        app._use_source_rows()
        app.autodetect_columns(manual=True)
        self.assertEqual(app.var_header_depth.get(), "2")
        self.assertEqual(app.var_start_column.get(), "C")
        self.assertEqual(app.var_end_column.get(), "G")
        self.assertEqual(len(app.column_specs), 5)
        self.assertIn("第 3 行", app.range_hint.cget("text"))
        app.start_preview()
        self.wait_for(lambda: app.preview_rows)
        self.assertEqual(len(app.preview_rows), 8)
        self.assertEqual(app.preview_rows[0][:5], ["林书宁", 12, 30, 16, 34])
        with patch.object(ui.filedialog, "askdirectory", return_value=str(self.root)), \
                patch.object(ui.messagebox, "askyesno", return_value=False):
            app.start_export()
            self.wait_for(lambda: app.last_output)
        book = load_workbook(app.last_output, read_only=True)
        try:
            rows = list(book.active.values)
            self.assertEqual(rows[1:], [tuple(row) for row in app.preview_rows])
        finally:
            book.close()
        app.var_header_depth.set("1")
        with patch.object(ui.messagebox, "askyesno", return_value=False) as confirm:
            app.autodetect_columns(manual=True)
            confirm.assert_called_once()
        self.assertEqual(len(app.column_specs), 5)
        self.assertFalse(app.preview_rows)


if __name__ == "__main__":
    unittest.main()
