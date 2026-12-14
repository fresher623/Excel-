"""在透明的 Tk 窗口内用真实鼠标事件验证原表框选，不改动用户文件。"""
from __future__ import annotations

import sys
import time
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from excel_merger import ui


class SourceSelection(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        temp = TemporaryDirectory()
        cls.addClassCleanup(temp.cleanup)
        root = Path(temp.name)
        for key, folder in (("APP_DIR", root), ("TEMPLATE_DIR", root / "templates")):
            folder.mkdir(exist_ok=True)
            change = patch.object(ui, key, folder)
            change.start()
            cls.addClassCleanup(change.stop)

        book = Workbook()
        sample = book.active
        sample.title = "教学记录"
        sample.append(["标题"])
        sample.append(["单位"])
        sample.append([None, None, "姓名", "上期", None, "本期", None])
        sample.append([None, None, None, "课时", "人数", "课时", "人数"])
        for row in range(5, 10):
            sample.append([None, None, f"学员{row}", row, row + 1, row + 2, row + 3])
        wide = book.create_sheet("宽表")
        for row in range(40):
            wide.append([f"{row}-{c}" for c in range(52)])
        source = root / "范围.xlsx"
        book.save(source)
        book.close()
        cls.app = ui.MergeApp()
        cls.addClassCleanup(cls.app._on_close)
        cls.app.attributes("-alpha", 0)
        cls.app.files = [source]
        cls.tree = cls.app.source_preview_tree

    def wait_for(self, ready):
        deadline = time.monotonic() + 5
        while time.monotonic() < deadline:
            self.app.update()
            if ready():
                return
            time.sleep(.02)
        self.fail(self.app.source_preview_info.cget("text"))

    def setUp(self):
        app = self.app
        app.payroll_mode = False
        app._reset_range()
        app.source_preview_override = ""
        app.notebook.select(app.tab_source_preview)
        app._request_source_preview(force=True)
        self.wait_for(lambda: self.tree.get_children() and app.source_preview_sheet.get() == "教学记录")

    def event(self, name, row, column):
        x, y, w, h = self.tree.bbox(str(row), column)
        self.tree.event_generate(name, x=x + w // 2, y=y + h // 2)
        self.app.update()

    def drag(self, start, end):
        self.event("<ButtonPress-1>", *start)
        self.event("<B1-Motion>", *end)
        self.event("<ButtonRelease-1>", *end)

    def test_drag_header_and_data(self):
        app = self.app
        self.drag((4, "G"), (3, "C"))
        self.assertIn("C3:G4", app.source_preview_info.cget("text"))
        self.assertTrue(all(edge.winfo_ismapped() for edge in app._source_edges))
        app.source_use_rows.invoke()
        rule = app._reading_rule()
        self.assertEqual((rule.header_row, rule.header_depth, rule.start_column, rule.end_column), (3, 2, 3, 7))
        self.assertEqual((rule.first_data_row, rule.end_mode, rule.data_end_row), (5, "auto", None))
        self.assertEqual(rule.sheets, ["教学记录"])
        self.assertIn("范围外", self.tree.heading("B", "text"))
        self.assertEqual(self.tree.item("4", "tags"), ("header",))
        self.drag((4, "D"), (6, "G"))
        with patch.object(ui.messagebox, "showinfo") as warning:
            app.source_use_data.invoke()
            warning.assert_called_once()
        self.assertEqual(app._reading_rule(), rule)
        self.drag((6, "C"), (8, "G"))
        app.source_use_data.invoke()
        rule = app._reading_rule()
        self.assertEqual((rule.first_data_row, rule.end_mode, rule.data_end_row), (6, "row", 8))
        self.assertEqual(app.notebook.select(), str(app.tab_template))
        with patch.object(ui.messagebox, "askyesno", return_value=True), \
                patch.object(ui.messagebox, "showerror") as error:
            app.autodetect_columns(manual=True)
            error.assert_not_called()
        app.start_preview()
        self.wait_for(lambda: app.preview_rows)
        self.assertEqual([row[0] for row in app.preview_rows], ["学员6", "学员7", "学员8"])

    def test_row_selection_and_payroll(self):
        app = self.app
        self.event("<ButtonPress-1>", 3, "C")
        self.event("<ButtonRelease-1>", 3, "C")
        self.event("<Control-ButtonPress-1>", 5, "C")
        self.event("<ButtonRelease-1>", 5, "C")
        self.assertEqual(self.tree.selection(), ("3", "5"))
        with patch.object(ui.messagebox, "showinfo") as info:
            app.source_use_rows.invoke()
            info.assert_called_once()
        self.event("<Shift-ButtonPress-1>", 4, "C")
        self.event("<ButtonRelease-1>", 4, "C")
        self.assertEqual(self.tree.selection(), ("3", "4"))
        app.source_use_rows.invoke()
        rule = app._reading_rule()
        self.assertEqual((rule.header_row, rule.header_depth, rule.start_column, rule.end_column), (3, 2, 1, None))
        app.payroll_mode = True
        app._mark_source_header()
        self.assertTrue(app.source_use_rows.instate(["disabled"]))
        self.assertTrue(app.source_use_data.instate(["disabled"]))
        app._use_source_data()
        self.assertEqual(app._reading_rule(), rule)

    def test_sheet_change_and_scrolled_selection(self):
        app = self.app
        self.drag((3, "C"), (4, "G"))
        app.source_preview_sheet.set("宽表")
        app._source_preview_sheet_changed()
        self.wait_for(lambda: self.tree.get_children() and app.source_preview_sheet.get() == "宽表")
        self.assertIsNone(app._source_box)
        self.assertEqual((len(self.tree.get_children()), len(self.tree["columns"])), (30, 48))
        self.event("<ButtonPress-1>", 1, "A")
        x, y = self.tree.winfo_width() + 50, self.tree.winfo_height() + 50
        self.tree.event_generate("<B1-Motion>", x=x, y=y)
        self.assertGreater(self.tree.xview()[0], 0)
        self.tree.event_generate("<ButtonRelease-1>", x=x, y=y)
        self.assertIsNone(app._source_scroll_job)
        self.tree.xview_moveto(1)
        self.tree.yview_moveto(1)
        app.update()
        self.drag((30, "AV"), (28, "AT"))
        self.assertIn("AT28:AV30", app.source_preview_info.cget("text"))
        app.source_use_data.invoke()
        rule = app._reading_rule()
        self.assertEqual((rule.start_column, rule.end_column, rule.first_data_row, rule.data_end_row), (46, 48, 28, 30))


if __name__ == "__main__":
    unittest.main()
