"""用临时表格核对通用分组汇总：自定义依据列、多列组合、各聚合方式和报错提示。"""

from __future__ import annotations

import datetime as dt
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excel_merger import engine
from excel_merger.profile import ColumnSpec, DedupeRule, GroupRule, MergeProfile, OutputRule


class GroupSummaryCheck(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)

    def book(self, name, header, rows):
        book = Workbook()
        sheet = book.active
        sheet.append(header)
        for row in rows:
            sheet.append(row)
        path = self.folder / f"{name}.xlsx"
        book.save(path)
        return path

    def merge(self, paths, profile, **options):
        result = engine.merge_files(paths, profile, **options)
        self.assertEqual(result.failed_files, 0, result.logs)
        self.assertEqual(result.coercion.failed, {})
        return result

    # ------------------------------------------------------------ 验收 1–5

    def test_first_column_is_name(self):
        path = self.book("一", ["姓名", "金额"], [("林青", 10), ("林青", 20), ("周明", 5)])
        profile = MergeProfile(columns=[ColumnSpec("姓名"), ColumnSpec("金额", type="number")])
        result = self.merge([path], profile, group=GroupRule(keys=["姓名"]))
        self.assertEqual(result.rows, [["林青", 30], ["周明", 5]])
        self.assertEqual(result.group_keys, ["姓名"])
        self.assertEqual(result.group_count, 2)
        self.assertEqual(result.ungrouped_count, 0)

    def test_first_column_is_month(self):
        path = self.book("月", ["月份", "数量"], [("1月", 10), ("2月", 5), ("1月", 20)])
        profile = MergeProfile(columns=[ColumnSpec("月份"), ColumnSpec("数量", type="int")])
        result = self.merge([path], profile, group=GroupRule(keys=["月份"]))
        self.assertEqual(result.rows, [["1月", 30], ["2月", 5]])

    def test_third_column_is_name(self):
        path = self.book("三", ["部门", "月份", "姓名", "金额"],
                         [("技术部", "1月", "林青", 10), ("销售部", "1月", "林青", 5),
                          ("技术部", "2月", "林青", 7)])
        profile = MergeProfile(columns=[ColumnSpec("部门"), ColumnSpec("月份"), ColumnSpec("姓名"),
                                        ColumnSpec("金额", type="number")])
        result = self.merge([path], profile, group=GroupRule(keys=["姓名"]))
        self.assertEqual(result.rows, [["技术部；销售部", "1月；2月", "林青", 22]])

    def test_multi_column_keys(self):
        path = self.book("组合", ["月份", "部门", "数量"],
                         [("1月", "技术部", 10), ("1月", "技术部", 20), ("1月", "销售部", 15)])
        profile = MergeProfile(columns=[ColumnSpec("月份"), ColumnSpec("部门"), ColumnSpec("数量", type="int")])
        result = self.merge([path], profile, group=GroupRule(keys=["月份", "部门"]))
        self.assertEqual(result.rows, [["1月", "技术部", 30], ["1月", "销售部", 15]])
        self.assertEqual(result.group_keys, ["月份", "部门"])
        # 依据列的书写顺序不影响匹配。
        swapped = self.merge([path], profile, group=GroupRule(keys=["部门", "月份"]))
        self.assertEqual(swapped.rows, result.rows)

    def test_same_values_in_different_groups_stay_separate(self):
        path = self.book("同值", ["月份", "部门", "数量"],
                         [("1月", "技术部", 10), ("2月", "技术部", 10), ("1月", "销售部", 10)])
        profile = MergeProfile(columns=[ColumnSpec("月份"), ColumnSpec("部门"), ColumnSpec("数量", type="int")])
        result = self.merge([path], profile, group=GroupRule(keys=["月份", "部门"]))
        self.assertEqual(result.rows, [["1月", "技术部", 10], ["2月", "技术部", 10], ["1月", "销售部", 10]])

    # ------------------------------------------------------------ 验收 8、9

    def test_old_template_disabled_grouping_and_legacy_flag(self):
        old = {"profileName": "旧模板",
               "columns": [{"field": "姓名"}, {"field": "金额", "type": "number"}]}
        profile = MergeProfile.from_dict(old)
        self.assertEqual(profile.group, GroupRule())
        self.assertEqual(profile.to_dict()["group"], {"keys": [], "aggregations": {}})
        path = self.book("旧", ["姓名", "金额"], [("林青", 10), ("林青", 20), ("周明", 5)])
        plain = self.merge([path], profile)
        self.assertIsNone(plain.group_count)
        self.assertEqual(plain.rows, [["林青", 10], ["林青", 20], ["周明", 5]])
        legacy = self.merge([path], profile, summarize_names=True)
        grouped = self.merge([path], profile, group=GroupRule(keys=["姓名"]))
        self.assertEqual(legacy.rows, grouped.rows)
        self.assertEqual(legacy.group_keys, ["姓名"])

    def test_grouping_suspends_template_dedupe_without_touching_the_profile(self):
        path = self.book("去重", ["姓名", "金额"], [("林青", 10), ("林青", 20)])
        profile = MergeProfile(columns=[ColumnSpec("姓名"), ColumnSpec("金额", type="number")],
                              dedupe=DedupeRule(enabled=True, keys=["姓名"]))
        before = profile.clone()
        result = self.merge([path], profile, group=GroupRule(keys=["姓名"]))
        self.assertEqual(result.rows, [["林青", 30]])
        self.assertEqual(profile, before)

    # ------------------------------------------------------------ 聚合方式

    def profile_with_every_type(self):
        return MergeProfile(columns=[
            ColumnSpec("姓名"), ColumnSpec("课时", type="int"), ColumnSpec("评分", type="number"),
            ColumnSpec("占比", type="percent"), ColumnSpec("日期", type="date"), ColumnSpec("备注"),
        ])

    def test_default_aggregations_match_the_previous_behaviour(self):
        path = self.book("默认", ["姓名", "课时", "评分", "占比", "日期", "备注"],
                         [("林青", 2, 4.0, 0.1, dt.date(2026, 1, 5), "常规"),
                          ("林青", 3, 5.0, 0.2, dt.date(2026, 2, 9), "加班"),
                          ("周明", 1, 3.0, 0.5, dt.date(2026, 1, 7), "常规")])
        result = self.merge([path], self.profile_with_every_type(), group=GroupRule(keys=["姓名"]))
        # 百分比列沿用旧版：不自动相加，保留不同内容；需要相加时在高级设置里选「求和」。
        self.assertEqual(result.rows[0], ["林青", 5, 9, "0.1；0.2", "2026-01-05；2026-02-09", "常规；加班"])
        self.assertEqual(result.rows[1], ["周明", 1, 3, 0.5, dt.date(2026, 1, 7), "常规"])

    def test_every_aggregation(self):
        path = self.book("聚合", ["姓名", "课时", "评分", "占比", "日期", "备注"],
                         [("林青", 2, 4.0, 0.1, dt.date(2026, 1, 5), "常规"),
                          ("林青", None, 5.0, 0.2, dt.date(2026, 2, 9), "加班"),
                          ("林青", 3, None, None, dt.date(2026, 1, 20), "常规")])
        rule = GroupRule(keys=["姓名"], aggregations={
            "课时": "count", "评分": "average", "占比": "sum", "日期": "max", "备注": "first"})
        result = self.merge([path], self.profile_with_every_type(), group=rule)
        # 计数统计组内记录数；平均值跳过空值；最大值取最晚的日期。
        self.assertEqual(result.rows, [["林青", 3, 4.5, 0.3, dt.date(2026, 2, 9), "常规"]])
        rule = GroupRule(keys=["姓名"], aggregations={
            "课时": "min", "评分": "max", "占比": "average", "日期": "min", "备注": "merge"})
        result = self.merge([path], self.profile_with_every_type(), group=rule)
        self.assertEqual(result.rows, [["林青", 2, 5, 0.15, dt.date(2026, 1, 5), "常规；加班"]])

    def test_average_respects_column_decimals(self):
        path = self.book("均值", ["姓名", "金额"], [("林青", 1), ("林青", 2)])
        profile = MergeProfile(columns=[ColumnSpec("姓名"), ColumnSpec("金额", type="number", decimals=2)])
        result = self.merge([path], profile, group=GroupRule(keys=["姓名"], aggregations={"金额": "average"}))
        self.assertEqual(result.rows, [["林青", 1.5]])
        plain = MergeProfile(columns=[ColumnSpec("姓名"), ColumnSpec("金额", type="number")])
        third = self.book("三", ["姓名", "金额"], [("林青", 1), ("林青", 1), ("林青", 2)])
        result = self.merge([third], plain, group=GroupRule(keys=["姓名"], aggregations={"金额": "average"}))
        self.assertEqual(result.rows, [["林青", 1.333333]])

    def test_serial_and_source_columns(self):
        first = self.book("甲", ["序号", "姓名", "金额"], [(7, "林青", 10), (8, "林青", 20)])
        second = self.book("乙", ["序号", "姓名", "金额"], [(1, "周明", 5)])
        profile = MergeProfile(columns=[ColumnSpec("序号", type="int"), ColumnSpec("姓名"),
                                        ColumnSpec("金额", type="number")],
                              output=OutputRule(add_source_columns=["来源文件名"]))
        result = self.merge([first, second], profile, group=GroupRule(keys=["姓名"]))
        self.assertEqual(result.rows, [[1, "林青", 30, "甲.xlsx"], [2, "周明", 5, "乙.xlsx"]])

    # ------------------------------------------------------------ 提示与报错

    def test_blank_keys_are_listed_individually(self):
        path = self.book("缺依据", ["月份", "部门", "数量"],
                         [("1月", "技术部", 10), (None, "技术部", 5), ("1月", "", 7), ("1月", "技术部", 1)])
        profile = MergeProfile(columns=[ColumnSpec("月份"), ColumnSpec("部门"), ColumnSpec("数量", type="int")])
        result = self.merge([path], profile, group=GroupRule(keys=["月份", "部门"]))
        self.assertEqual(result.rows, [["1月", "技术部", 11], [None, "技术部", 5], ["1月", None, 7]])
        self.assertEqual(result.ungrouped_count, 2)
        self.assertTrue(any(level == "warn" and "缺少汇总依据" in message for level, message in result.logs))

    def test_type_mismatch_and_missing_columns_are_reported(self):
        path = self.book("报错", ["姓名", "课时", "评分", "占比", "日期", "备注"],
                         [("林青", 2, 4.0, 0.1, dt.date(2026, 1, 5), "常规")])
        profile = self.profile_with_every_type()
        with self.assertRaisesRegex(engine.MergeError, "备注.*文本列.*不能求和"):
            self.merge([path], profile, group=GroupRule(keys=["姓名"], aggregations={"备注": "sum"}))
        with self.assertRaisesRegex(engine.MergeError, "日期.*日期列.*不能求和"):
            self.merge([path], profile, group=GroupRule(keys=["姓名"], aggregations={"日期": "sum"}))
        with self.assertRaisesRegex(engine.MergeError, "无法识别"):
            self.merge([path], profile, group=GroupRule(keys=["姓名"], aggregations={"课时": "median"}))
        with self.assertRaisesRegex(engine.MergeError, "部门.*不在输出列里"):
            self.merge([path], profile, group=GroupRule(keys=["部门"]))
        with self.assertRaisesRegex(engine.MergeError, "至少选择一个汇总依据列"):
            self.merge([path], profile, group=GroupRule())

    def test_non_numeric_values_report_the_column(self):
        path = self.book("缺金额", ["姓名", "金额"], [("林青", None)])
        profile = MergeProfile(columns=[ColumnSpec("姓名"), ColumnSpec("金额", type="number")])
        profile.columns[1].default = "待定"
        with self.assertRaisesRegex(engine.MergeError, "金额.*无法累加"):
            self.merge([path], profile, group=GroupRule(keys=["姓名"]))

    # ------------------------------------------------------------ 预览、清洗与模板

    def test_preview_keeps_first_groups_and_counts_all(self):
        rows = [(f"教师{i}", 1) for i in range(1, 6)] + [("教师1", 3), ("教师5", 2)]
        path = self.book("多人", ["姓名", "课时"], rows)
        profile = MergeProfile(columns=[ColumnSpec("姓名"), ColumnSpec("课时", type="int")])
        result = self.merge([path], profile, max_rows_per_file=3, group=GroupRule(keys=["姓名"]))
        self.assertEqual(result.group_count, 5)
        self.assertEqual(result.rows, [["教师1", 4], ["教师2", 1], ["教师3", 1]])

    def test_cleaning_runs_before_grouping(self):
        path = self.book("重复", ["姓名", "金额"], [("林青", 10), ("林青", 10), ("林青", 20)])
        profile = MergeProfile(columns=[ColumnSpec("姓名"), ColumnSpec("金额", type="number")])
        result = self.merge([path], profile, remove_identical=True, group=GroupRule(keys=["姓名"]))
        self.assertEqual((result.dedup_removed, result.rows), (1, [["林青", 30]]))

    def test_default_key_prefers_the_legacy_name_column(self):
        self.assertEqual(engine.default_group_key([ColumnSpec("部门"), ColumnSpec("姓名"), ColumnSpec("金额")]),
                         "姓名")
        self.assertEqual(engine.default_group_key([ColumnSpec("月份"), ColumnSpec("数量")]), "月份")
        self.assertEqual(engine.default_group_key([ColumnSpec("申请人 / 姓名"), ColumnSpec("审核人 / 姓名")]),
                         "申请人 / 姓名")
        self.assertEqual(engine.default_group_key([]), "")

    def test_template_round_trip(self):
        profile = MergeProfile(columns=[ColumnSpec("月份"), ColumnSpec("部门"), ColumnSpec("金额", type="number")],
                              group=GroupRule(keys=["月份", "部门"], aggregations={"金额": "average"}))
        target = self.folder / "分组.json"
        profile.save(target)
        loaded = MergeProfile.load(target)
        self.assertEqual(loaded.group, profile.group)
        self.assertEqual(loaded, profile)
        self.assertEqual(loaded.clone(), profile)
        self.assertEqual(GroupRule.from_dict({"keys": [" 月份 ", "月份", 3], "aggregations": {"金额": "sum", "x": 1}}),
                         GroupRule(keys=["月份"], aggregations={"金额": "sum"}))
        self.assertEqual(GroupRule.from_dict(None), GroupRule())


if __name__ == "__main__":
    unittest.main(verbosity=2)
