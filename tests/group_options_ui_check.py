"""在隐藏的 Tk 窗口中验证分组汇总控件、高级设置和模板保存。原表、模板、设置及导出均放入临时目录。"""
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
from excel_merger import ui
from excel_merger.profile import ColumnSpec, MergeProfile


class GroupOptionsWindow(unittest.TestCase):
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

        header = ["月份", "部门", "姓名", "金额"]
        cls.files = [
            sample("一.xlsx", [header, ["1月", "技术部", "林宁", 10], ["1月", "技术部", "林宁", 10],
                              ["1月", "技术部", "林宁", 20], ["1月", "销售部", "陈清", 15],
                              ["2月", "技术部", "林宁", 5]]),
            sample("二.xlsx", [header, ["2月", "技术部", "林宁", 7], ["2月", "销售部", "陈清", 3]]),
        ]
        cls.app = ui.MergeApp()
        cls.addClassCleanup(cls.app._on_close)
        cls.app.withdraw()

    def setUp(self):
        app = self.app
        app.clear_files()
        for saved in ui.TEMPLATE_DIR.glob("*.json"):
            saved.unlink()
        app.settings = {}
        app.template_path = None
        app._apply_profile(MergeProfile(profile_name="新建模板"))
        self.addCleanup(app.clear_files)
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

    def act(self, action=lambda: None):
        """执行会触发预览的操作，等新结果出来再返回。"""
        app = self.app
        previous = app.preview_rows
        action()
        self.wait_for(lambda: app.preview_rows and app.preview_rows is not previous
                      and (app.worker is None or not app.worker.is_alive()))
        app.update()
        return [tuple(row) for row in app.preview_rows]

    def select_key(self, field):
        app = self.app
        app.var_group_key.set(field)
        app.group_key_box.event_generate("<<ComboboxSelected>>")
        app.update()

    def controls(self, dialog):
        return {spec.field: (is_key, box) for spec, is_key, box, _default in dialog.entries}

    # ------------------------------------------------------------ 依据列

    def test_default_key_and_switching(self):
        app = self.app
        app.add_paths(self.files)
        self.assertEqual([spec.field for spec in app.column_specs], ["月份", "部门", "姓名", "金额"])
        self.assertEqual(list(app.group_key_box.cget("values")), ["月份", "部门", "姓名", "金额"])
        self.assertEqual(app.group_keys, ["姓名"])
        self.assertEqual(app.var_group_key.get(), "姓名")
        self.assertTrue(app.group_key_box.instate(["disabled"]))
        self.assertEqual(len(self.act(app.start_preview)), 7)

        # 在预览页勾选后会自动重新预览，期间控件暂时禁用。
        app.group_button.invoke()
        rows = self.act()
        self.assertTrue(app.var_group_enabled.get())
        self.assertTrue(app.group_key_box.instate(["readonly"]))
        self.assertEqual([(row[2], row[3]) for row in rows], [("林宁", 52), ("陈清", 18)])
        self.assertIn("「姓名」", app.preview_info.cget("text"))
        self.assertIn("汇总前 7 条明细", app.preview_info.cget("text"))
        self.assertIn("汇总后 2 行", app.preview_info.cget("text"))
        self.assertIn("按「姓名」分组汇总 2 行", app.summary_label.cget("text"))

        rows = self.act(lambda: self.select_key("月份"))
        self.assertEqual([(row[0], row[3]) for row in rows], [("1月", 55), ("2月", 15)])
        self.assertEqual(app.group_keys, ["月份"])
        self.assertIn("「月份」", app.preview_info.cget("text"))

    def test_multi_keys_and_aggregation(self):
        app = self.app
        app.add_paths(self.files)
        app.group_button.invoke()
        dialog = app._open_group_dialog()
        controls = self.controls(dialog)
        self.assertEqual(set(controls), {"月份", "部门", "姓名", "金额"})
        self.assertTrue(controls["姓名"][0].get())
        self.assertEqual(controls["金额"][1].get(), "求和")
        controls["月份"][0].set(True)
        controls["部门"][0].set(True)
        controls["姓名"][0].set(False)
        self.assertEqual(controls["月份"][1].get(), "分组依据")
        self.assertTrue(controls["月份"][1].instate(["disabled"]))
        self.assertEqual(controls["姓名"][1].get(), "文本合并")
        controls["金额"][1].set("平均值")
        dialog.apply()
        app.update()
        self.assertEqual(app.group_keys, ["月份", "部门"])
        self.assertEqual(app.group_aggs, {"金额": "average"})
        self.assertEqual(app.group_more.cget("text"), "＋1 列")
        self.assertEqual(app.var_group_key.get(), "月份")
        rows = self.act(app.start_preview)
        self.assertEqual([row[:4] for row in rows], [
            ("1月", "技术部", "林宁", 13.33), ("1月", "销售部", "陈清", 15),   # 平均值按列的两位小数
            ("2月", "技术部", "林宁", 6), ("2月", "销售部", "陈清", 3)])
        # 顶部下拉框是单列快捷选择，选中后回到单列。
        self.select_key("姓名")
        self.assertEqual(app.group_keys, ["姓名"])
        self.assertEqual(app.group_more.cget("text"), "")

    def test_dialog_requires_a_key(self):
        app = self.app
        app.add_paths(self.files)
        dialog = app._open_group_dialog()
        for _spec, is_key, _box, _default in dialog.entries:
            is_key.set(False)
        dialog.apply()
        app.update()
        self.messages.showwarning.assert_called_once()
        self.assertTrue(dialog.winfo_exists())
        self.assertEqual(app.group_keys, ["姓名"])
        dialog.destroy()

    # ------------------------------------------------------------ 模板与列变化

    def test_template_save_and_reload(self):
        app = self.app
        app.add_paths(self.files)
        app.group_button.invoke()
        dialog = app._open_group_dialog()
        controls = self.controls(dialog)
        controls["月份"][0].set(True)
        controls["金额"][1].set("计数")
        dialog.apply()
        app.update()
        app.var_profile_name.set("分组模板")
        target = ui.TEMPLATE_DIR / "分组模板.json"
        app._write_template(target)
        saved = json.loads(target.read_text(encoding="utf-8-sig"))
        self.assertEqual(saved["group"], {"keys": ["月份", "姓名"], "aggregations": {"金额": "count"}})

        app.clear_files()
        self.assertFalse(app.var_group_enabled.get())
        other = MergeProfile(profile_name="无分组", columns=[ColumnSpec("品名"), ColumnSpec("数量", type="int")])
        app._apply_profile(other)
        self.assertEqual(list(app.group_key_box.cget("values")), ["品名", "数量"])
        self.assertEqual(app.group_keys, ["品名"])
        app._apply_profile(MergeProfile.load(target))
        self.assertEqual(app.group_keys, ["月份", "姓名"])
        self.assertEqual(app.group_aggs, {"金额": "count"})
        self.assertEqual(app.group_more.cget("text"), "＋1 列")
        self.assertEqual([spec.field for spec in app.column_specs], ["月份", "部门", "姓名", "金额"])

    def test_fields_follow_columns_and_stale_settings_reset(self):
        app = self.app
        app.add_paths(self.files)
        self.select_key("月份")
        self.assertEqual(app.group_keys, ["月份"])
        app.group_aggs = {"金额": "average"}
        app.column_tree.selection_set("0")
        app.remove_column()
        self.assertEqual(list(app.group_key_box.cget("values")), ["部门", "姓名", "金额"])
        self.assertEqual(app.group_keys, ["姓名"])
        self.assertIn("已不在输出列里", app.log_text.get("1.0", "end"))
        self.assertIn("请检查字段映射", app.status_label.cget("text"))
        self.act(app.start_preview)
        self.assertIn("请检查字段映射", app.preview_info.cget("text"))
        # 列类型改变后，不再允许的聚合方式恢复默认。
        app._on_column_edit("2", "type", "文本")
        self.assertEqual(app.group_aggs, {})
        self.assertIn("已恢复默认", app.log_text.get("1.0", "end"))
        self.assertIn("已恢复默认", app.status_label.cget("text"))

    # ------------------------------------------------------------ 关闭与组合

    def test_disabled_grouping_exports_plain_merge(self):
        app = self.app
        app.add_paths(self.files)
        self.assertEqual(len(self.act(app.start_preview)), 7)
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

    def test_cleaning_runs_before_grouping(self):
        app = self.app
        app.add_paths(self.files)
        app.group_button.invoke()
        app.identical_button.invoke()
        rows = self.act(app.start_preview)
        self.assertEqual([(row[2], row[3]) for row in rows], [("林宁", 42), ("陈清", 18)])
        self.assertIn("清洗相同明细 1 条", app.summary_label.cget("text"))
        self.assertIsInstance(app.group_button, ttk.Checkbutton)


if __name__ == "__main__":
    unittest.main(verbosity=2)
