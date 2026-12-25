"""包含空页签的 Excel 工作簿。临时生成样表，不依赖用户文件。"""

import sys
import unittest
from pathlib import Path
from struct import pack
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook
from xlrd import biffh

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excel_merger import engine


def xls_with_blank_sheet():
    """用最小 BIFF8 记录构造真实的 .xls 输入，避免引入写入旧格式的依赖。"""
    def record(code, body=b""):
        return pack("<HH", code, len(body)) + body

    def directory(name, offset):
        return record(biffh.XL_BOUNDSHEET, pack("<IBBBB", offset, 0, 0, len(name), 0) + name)

    def label(row, column, text):
        return record(biffh.XL_LABEL, pack("<HHHHB", row, column, 0, len(text), 0) + text)

    book = record(biffh.XL_BOF, pack("<HHHHII", 0x600, biffh.XL_WORKBOOK_GLOBALS, 0, 1998, 0, 0))
    sheet = record(biffh.XL_BOF, pack("<HHHHII", 0x600, biffh.XL_WORKSHEET, 0, 1998, 0, 0))
    end = record(biffh.XL_EOF)
    blank = sheet + end
    data = sheet + label(0, 0, b"ID") + label(0, 1, b"Name") + label(1, 0, b"01") + label(1, 1, b"A") + end
    start = len(book + directory(b"Blank", 0) + directory(b"Data", 0) + end)
    return book + directory(b"Blank", start) + directory(b"Data", start + len(blank)) + end + blank + data


class EmptySheets(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)

    def workbook(self):
        book = Workbook()
        book.active.title = "空白"
        sheet = book.create_sheet("明细")
        sheet.append(["姓名", "收入", None])
        sheet.append([None, "应发", "实发"])
        sheet.merge_cells("A1:A2")
        sheet.merge_cells("B1:C1")
        sheet.append(["甲", 42, 30])
        sheet.append(["乙", 35, 25])
        book.create_sheet("只有格式")["D7"].number_format = "0.0"
        book.create_sheet("只有空格", 1)["B2"] = " \t　\n"
        return book

    def test_empty_tabs_skipped_in_detection_history_preview_and_merge(self):
        files = [self.folder / name for name in ("一.xlsx", "二.xlsx")]
        for path in files:
            self.workbook().save(path)
        raw = engine.read_source_preview(files[0])
        self.assertEqual(raw.sheet, "明细")
        self.assertEqual(raw.rows[0][0], "姓名")
        for options in ({}, {"header_row": 1, "header_depth": 2}):
            with self.subTest(options=options):
                profile = engine.build_profile_from_files(files, **options)
                self.assertEqual(engine.detect_header_layouts(files[0], profile), {"明细": (1, 2)})
                self.assertEqual(engine.detect_headers(files[0], profile, require_all=True),
                                 [("明细", ["姓名", "收入 / 应发", "收入 / 实发"])])
                self.assertEqual(engine.batch_header_signature(files, profile), profile.source.header_signature)
                candidates = [(self.folder / "历史.json", profile)]
                self.assertEqual(engine.match_saved_profiles(files, candidates), candidates)
                for limit, count in ((1, 2), (None, 4)):
                    result = engine.merge_files(files, profile, max_rows_per_file=limit)
                    self.assertEqual((result.failed_files, result.total_rows), (0, count), result.logs)
                    self.assertEqual([s.sheet for s in result.stats], ["明细", "明细"])
                    self.assertEqual(result.rows[0][:3], ["甲", 42, 30])

    def test_explicit_empty_or_all_empty_is_an_error(self):
        path = self.folder / "页签.xlsx"
        book = self.workbook()
        book.save(path)
        profile = engine.build_profile_from_files([path])
        for sheet in ("空白", ["明细", "空白"]):
            with self.assertRaisesRegex(engine.MergeError, "空白.*工作表为空"):
                engine.build_profile_from_files([path], sheet=sheet)
        with self.assertRaisesRegex(engine.MergeError, "空白.*工作表为空"):
            engine.read_source_preview(path, selected="空白")
        book["明细"].sheet_state = "hidden"
        book.save(path)
        with self.assertRaisesRegex(engine.MergeError, "工作表均为空"):
            engine.build_profile_from_files([path])
        with self.assertRaisesRegex(engine.MergeError, "工作表均为空"):
            engine.read_source_preview(path)
        result = engine.merge_files([path], profile)
        self.assertEqual((result.failed_files, result.total_rows), (1, 0))
        self.assertIn("工作表均为空", result.stats[0].error)
        self.assertFalse(engine.match_saved_profiles([path], [(path, profile)]))
        self.assertEqual(engine.read_source_preview(path, include_hidden=True).sheet, "明细")

    def test_real_content_still_checked_even_outside_header_window_or_selection(self):
        path = self.folder / "异表.xlsx"
        self.workbook().save(path)
        profile = engine.build_profile_from_files([path], end_column=3)
        for address, value in (("A1", "说明"), ("A1", 0), ("B1", "=1+1"), ("A10000", "延后"), ("Z1", "选区外")):
            with self.subTest(address=address, value=value):
                book = self.workbook()
                book.create_sheet("其他")[address] = value
                book.save(path)
                with self.assertRaisesRegex(engine.MergeError, "其他"):
                    engine.build_profile_from_files([path], end_column=3)
                self.assertFalse(engine.match_saved_profiles([path], [(path, profile)]))
                self.assertEqual(engine.merge_files([path], profile).failed_files, 1)

    def test_worksheet_without_dimensions(self):
        path = self.folder / "无范围.xlsx"
        book = Workbook(write_only=True)
        book.create_sheet("空白")
        sheet = book.create_sheet("明细")
        sheet.append(["姓名", "数量"])
        sheet.append(["甲", 4])
        book.save(path)
        profile = engine.build_profile_from_files([path])
        self.assertEqual(engine.merge_files([path], profile).rows[0][:2], ["甲", 4])

    def test_blank_probe_is_bounded_and_does_not_consume_the_header(self):
        path = self.folder / "大表.xlsx"
        book = Workbook()
        book.active.append(["姓名", "数量"])
        later = book.create_sheet("延后")
        for i in range(1000):
            book.active.append(["甲", i])
            later.append([" " if i < 100 else "甲"])
        book.save(path)
        read = []
        parse = engine.WorkSheetParser.parse

        def tracked(parser):
            for row in parse(parser):
                read.append(row[0])
                yield row

        with patch.object(engine.WorkSheetParser, "parse", tracked):
            sources, close = engine.open_sources(path, engine.MergeProfile())
        try:
            self.assertLessEqual(len(read), engine.HEADER_SCAN_ROWS + 2)
            self.assertEqual(len(sources), 2)
            self.assertEqual(next(sources[0].rows), (1, ("姓名", "数量")))
        finally:
            close()

    def test_xls_preview_and_merge(self):
        path = self.folder / "旧表.xls"
        path.write_bytes(xls_with_blank_sheet())
        profile = engine.build_profile_from_files([path])
        self.assertEqual(engine.read_source_preview(path).sheet, "Data")
        self.assertEqual(engine.merge_files([path], profile).rows, [["01", "A", path.name]])
        with self.assertRaisesRegex(engine.MergeError, "Blank.*工作表为空"):
            engine.build_profile_from_files([path], sheet=["Blank"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
