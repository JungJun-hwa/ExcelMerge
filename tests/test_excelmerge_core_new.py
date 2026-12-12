"""개선판 정상/예외/경계 및 UI 회귀 테스트.
원본 테스트의 이전 UI 문구 기대값은 현재 소스 문구에 맞췄으며,
좌우 병합 숫자 서식은 원본 템플릿 유지 정책을 검증한다.
"""
import sys
sys.dont_write_bytecode = True
import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
import threading
import io
import zipfile
from unittest.mock import patch, Mock
import pandas as pd
import excelmerge_core_new as core
import ExcelMerge_main_new as ui
from PySide6.QtCore import QSettings
from PySide6.QtGui import QCloseEvent
from PySide6.QtWidgets import QApplication, QMessageBox
import tempfile
import time
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from excelmerge_core_new import (
    SOURCE_COLUMN,
    ValidationWorker,
    _build_left,
    _build_union,
    _write_frame_to_template,
    inspect_base,
)


def make_book(path: Path, rows, title="장비 현황"):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "자료"
    sheet.merge_cells("A1:C1")
    sheet["A1"] = title
    sheet["A1"].font = Font(bold=True, size=14)
    headers = ["IP", "담당자", "상태"]
    for column, value in enumerate(headers, start=1):
        cell = sheet.cell(2, column, value)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
    for row_index, values in enumerate(rows, start=3):
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row_index, column, value)
            cell.fill = PatternFill("solid", fgColor="FFF2CC")
    sheet.column_dimensions["A"].width = 18
    sheet.freeze_panes = "A3"
    sheet.auto_filter.ref = f"A2:C{max(2, 2 + len(rows))}"
    workbook.save(path)


def make_order_book(path: Path, rows, formatted: bool):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "자료"
    sheet.merge_cells("A1:C1")
    sheet["A1"] = "주문 내역"
    for column, value in enumerate(["주문번호", "주문일자", "금액"], start=1):
        cell = sheet.cell(2, column, value)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
    data_rows = rows or [(None, None, None)]
    for row_index, values in enumerate(data_rows, start=3):
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row_index, column, value)
            cell.fill = PatternFill("solid", fgColor="FFF2CC")
        if formatted:
            sheet.cell(row_index, 2).number_format = "yyyy-mm-dd"
            sheet.cell(row_index, 3).number_format = "#,##0"
    workbook.save(path)


class ExcelMergeCoreTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.folder = Path(self.temp.name)

    def tearDown(self):
        self.temp.cleanup()

    def test_header_detection_and_union_template_output(self):
        base = self.folder / "기준.xlsx"
        one = self.folder / "A관서.xlsx"
        two = self.folder / "B관서.xlsx"
        make_book(base, [("001", None, None), ("002", None, None)])
        make_book(one, [("001", "홍길동", "정상"), (None, None, None)])
        make_book(two, [("002", "김철수", "점검")])

        inspection = inspect_base(base)
        self.assertEqual(inspection.detected_header_row, 2)
        worker = ValidationWorker("union", base, [one, two], 2, None)
        result = worker._validate(time.perf_counter())
        self.assertTrue(result.base_ok)
        self.assertEqual(len(result.normal_paths), 2)
        self.assertEqual(len(result.warning_paths), 0)

        frame = _build_union(result, result.normal_paths)
        self.assertEqual(len(frame), 2)
        self.assertEqual(frame.columns[-1], SOURCE_COLUMN)
        output = self.folder / "(취합)기준.xlsx"
        _write_frame_to_template(base, output, frame, 2, True, worker._cancel, lambda *_: None)
        written = load_workbook(output)
        sheet = written.active
        self.assertEqual(sheet["A1"].value, "장비 현황")
        self.assertEqual(sheet["D2"].value, SOURCE_COLUMN)
        self.assertEqual(sheet["D3"].value, "A관서.xlsx")
        self.assertEqual(sheet["D4"].value, "B관서.xlsx")
        self.assertEqual(sheet["A3"].fill.fgColor.rgb, "00FFF2CC")
        self.assertEqual(sheet["D3"].fill.fgColor.rgb, "00FFF2CC")
        written.close()

    def test_header_row_mismatch_messages_are_single_line_errors(self):
        base = self.folder / "기준.xlsx"
        submitted = self.folder / "제출.xlsx"

        base_book = Workbook()
        base_sheet = base_book.active
        base_sheet.merge_cells("A1:C1")
        base_sheet["A1"] = "주문 내역"
        base_sheet.append([None, None, None])
        base_sheet.append(["주문번호", "주문일자", "지점"])
        base_book.save(base)

        submitted_book = Workbook()
        submitted_sheet = submitted_book.active
        submitted_sheet.merge_cells("A1:C1")
        submitted_sheet["A1"] = "주문 내역"
        submitted_sheet.append(["주문번호", "주문일자", "지점"])
        submitted_sheet.append(["ORD-1001", datetime(2026, 8, 1), "서울"])
        submitted_book.save(submitted)

        result = ValidationWorker("union", base, [submitted], 3, None)._validate(
            time.perf_counter()
        )
        file_issues = result.file_results[str(submitted.resolve())].issues
        by_item = {issue.item: issue for issue in file_issues}

        missing = by_item["열 누락"]
        self.assertEqual(missing.severity, "오류")
        self.assertEqual(
            missing.detail,
            "검사한 헤더 행: 3행 | 누락된 열: 주문번호, 주문일자, 지점",
        )
        self.assertNotIn("\n", missing.detail)

        extra = by_item["추가 열"]
        self.assertEqual(extra.severity, "오류")
        self.assertIn("원본 파일에 없는 열:", extra.detail)
        self.assertIn("A3=ORD-1001", extra.detail)
        self.assertIn("C3=서울", extra.detail)
        self.assertNotIn("\n", extra.detail)

        title = by_item["제목 영역 차이"]
        self.assertEqual(title.severity, "경고")
        self.assertEqual(
            title.detail,
            "원본 파일과 제출 파일의 제목 영역(1~2행) 셀 내용이 다릅니다.",
        )
        self.assertNotIn("\n", title.detail)

    def test_extra_column_does_not_create_false_title_difference(self):
        base = self.folder / "기준.xlsx"
        submitted = self.folder / "제출.xlsx"
        make_book(base, [])
        make_book(submitted, [("001", "홍길동", "정상")])

        workbook = load_workbook(submitted)
        sheet = workbook.active
        sheet["D2"] = "출처파일명"
        sheet["D3"] = "원본.xlsx"
        workbook.save(submitted)
        workbook.close()

        result = ValidationWorker("union", base, [submitted], 2, None)._validate(
            time.perf_counter()
        )
        issues = result.file_results[str(submitted.resolve())].issues

        self.assertTrue(any(issue.item == "추가 열" for issue in issues))
        self.assertFalse(any(issue.item == "제목 영역 차이" for issue in issues))

    def test_actual_title_difference_is_warning(self):
        base = self.folder / "기준.xlsx"
        submitted = self.folder / "제출.xlsx"
        make_book(base, [])
        make_book(submitted, [("001", "홍길동", "정상")], title="다른 제목")

        result = ValidationWorker("union", base, [submitted], 2, None)._validate(
            time.perf_counter()
        )
        issues = result.file_results[str(submitted.resolve())].issues
        title_issues = [issue for issue in issues if issue.item == "제목 영역 차이"]

        self.assertEqual(len(title_issues), 1)
        self.assertEqual(title_issues[0].severity, "경고")
        self.assertFalse(result.file_results[str(submitted.resolve())].has_error)

    def test_left_join_keeps_base_rows_and_blank_does_not_erase(self):
        base = self.folder / "기준.xlsx"
        one = self.folder / "A관서.xlsx"
        make_book(base, [("001", "기존", "정상"), ("002", None, None)])
        make_book(one, [("001", None, "교체"), ("002", "김철수", None)])
        worker = ValidationWorker("left", base, [one], 2, "IP")
        result = worker._validate(time.perf_counter())
        self.assertTrue(result.base_ok)
        self.assertFalse(result.error_paths)
        frame, changes = _build_left(result, result.normal_paths)
        self.assertEqual(len(frame), 2)
        self.assertEqual(frame.loc[0, "담당자"], "기존")
        self.assertEqual(frame.loc[0, "상태"], "교체")
        self.assertEqual(frame.loc[1, "담당자"], "김철수")
        self.assertEqual(changes, 1)

    def test_left_join_supports_multiple_identifier_columns(self):
        base = self.folder / "기준.xlsx"
        submitted = self.folder / "제출.xlsx"
        make_book(
            base,
            [("001", "홍길동", "기존"), ("001", "김철수", "기존")],
        )
        make_book(
            submitted,
            [("001", "홍길동", "변경"), ("001", "김철수", None)],
        )

        worker = ValidationWorker(
            "left", base, [submitted], 2, ["IP", "담당자"]
        )
        result = worker._validate(time.perf_counter())

        self.assertTrue(result.base_ok)
        self.assertFalse(result.error_paths)
        self.assertEqual(result.key, ("IP", "담당자"))
        frame, changes = _build_left(result, result.normal_paths)
        self.assertEqual(frame.loc[0, "상태"], "변경")
        self.assertEqual(frame.loc[1, "상태"], "기존")
        self.assertEqual(changes, 1)

    def test_union_preserves_submitted_column_number_formats(self):
        base = self.folder / "기준.xlsx"
        one = self.folder / "서울.xlsx"
        two = self.folder / "부산.xlsx"
        make_order_book(base, [], formatted=False)
        make_order_book(one, [("A-1", datetime(2026, 8, 1), 135000)], formatted=True)
        make_order_book(two, [("B-1", datetime(2026, 8, 2), 198000)], formatted=True)

        worker = ValidationWorker("union", base, [one, two], 2, None)
        result = worker._validate(time.perf_counter())
        self.assertTrue(result.base_ok)
        self.assertFalse(result.error_paths)
        frame = _build_union(result, result.normal_paths)
        output = self.folder / "(취합)기준.xlsx"
        _write_frame_to_template(
            base,
            output,
            frame,
            2,
            True,
            worker._cancel,
            lambda *_: None,
            format_source_paths=result.normal_paths,
        )

        written = load_workbook(output)
        sheet = written.active
        self.assertEqual(sheet["B3"].number_format, "yyyy-mm-dd")
        self.assertEqual(sheet["B4"].number_format, "yyyy-mm-dd")
        self.assertEqual(sheet["C3"].number_format, "#,##0")
        self.assertEqual(sheet["C4"].number_format, "#,##0")
        written.close()

    def test_left_join_preserves_template_numeric_and_source_date_formats(self):
        base = self.folder / "기준.xlsx"
        submitted = self.folder / "제출.xlsx"
        make_order_book(base, [("A-1", None, None)], formatted=False)
        make_order_book(
            submitted,
            [("A-1", datetime(2026, 8, 1), 135000)],
            formatted=True,
        )

        worker = ValidationWorker("left", base, [submitted], 2, "주문번호")
        result = worker._validate(time.perf_counter())
        self.assertTrue(result.base_ok)
        self.assertFalse(result.error_paths)
        date_sources = {}
        frame, _ = _build_left(result, result.normal_paths, date_sources)
        output = self.folder / "(취합)기준.xlsx"
        _write_frame_to_template(
            base,
            output,
            frame,
            2,
            False,
            worker._cancel,
            lambda *_: None,
            format_source_paths=result.normal_paths,
            left_date_sources=date_sources,
        )

        written = load_workbook(output)
        sheet = written.active
        self.assertEqual(sheet["B3"].number_format, "yyyy-mm-dd")
        self.assertEqual(sheet["C3"].number_format, "General")
        written.close()

    def test_duplicate_written_identifier_is_error(self):
        base = self.folder / "기준.xlsx"
        one = self.folder / "A관서.xlsx"
        two = self.folder / "B관서.xlsx"
        make_book(base, [("001", None, None)])
        make_book(one, [("001", "홍길동", None)])
        make_book(two, [("001", None, "정상")])
        result = ValidationWorker("left", base, [one, two], 2, "IP")._validate(time.perf_counter())
        self.assertEqual(len(result.error_paths), 2)
        self.assertTrue(any(issue.item.startswith("제출 파일 간 기준 항목 중복") for issue in result.issues))

    @unittest.skipUnless(Path(r"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE").exists(), "Microsoft Excel 필요")
    def test_xls_input_and_xls_template_conversion(self):
        import pythoncom
        import win32com.client

        xlsx_base = self.folder / "기준_변환전.xlsx"
        xls_base = self.folder / "기준.xls"
        submitted = self.folder / "제출.xlsx"
        output = self.folder / "(취합)기준.xlsx"
        make_book(xlsx_base, [("001", None, None)])
        make_book(submitted, [("001", "홍길동", "정상")])

        pythoncom.CoInitialize()
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        workbook = None
        try:
            workbook = excel.Workbooks.Open(str(xlsx_base.resolve()), ReadOnly=True)
            workbook.SaveAs(str(xls_base.resolve()), FileFormat=56)
            workbook.Close(False)
            workbook = None
        finally:
            if workbook is not None:
                workbook.Close(False)
            excel.Quit()
            pythoncom.CoUninitialize()

        inspection = inspect_base(xls_base)
        self.assertEqual(inspection.detected_header_row, 2)
        worker = ValidationWorker("union", xls_base, [submitted], 2, None)
        result = worker._validate(time.perf_counter())
        self.assertTrue(result.base_ok)
        frame = _build_union(result, result.normal_paths)
        _write_frame_to_template(xls_base, output, frame, 2, True, worker._cancel, lambda *_: None)
        self.assertTrue(output.exists())
        written = load_workbook(output, read_only=True)
        self.assertEqual(written.active["A3"].value, "001")
        written.close()



class WorkbookFixture(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.folder = Path(self.temp.name)
        self.base = self.folder / "base.xlsx"
        self.one = self.folder / "one.xlsx"
        self.two = self.folder / "two.xlsx"

    def tearDown(self):
        self.temp.cleanup()

    def book(self, path, headers=("ID", "값"), rows=(), formats=None):
        book = Workbook()
        sheet = book.active
        sheet.append(list(headers))
        for row in rows:
            sheet.append(list(row))
        for coordinate, value in (formats or {}).items():
            sheet[coordinate].number_format = value
        book.save(path)
        book.close()

    def validate(self, mode="union", keys=None, paths=None):
        return core.ValidationWorker(mode, self.base, paths or [self.one], 1, keys)._validate(time.perf_counter())


class ImprovementTests(WorkbookFixture):
    def test_excel_automation_disables_macros_and_events_before_open(self):
        excel = Mock()
        def open_book(*args, **kwargs):
            self.assertEqual(excel.AutomationSecurity, 3)
            self.assertIs(excel.EnableEvents, False)
            return Mock()
        excel.Workbooks.Open.side_effect = open_book
        import types
        pythoncom = types.ModuleType("pythoncom")
        pythoncom.CoInitialize = Mock()
        pythoncom.CoUninitialize = Mock()
        win32 = types.ModuleType("win32com")
        client = types.ModuleType("win32com.client")
        client.DispatchEx = Mock(return_value=excel)
        win32.client = client
        with patch.dict(sys.modules, {"pythoncom": pythoncom, "win32com": win32, "win32com.client": client}):
            core._convert_xls_with_excel(self.folder / "a.xls", self.one)
        excel.Quit.assert_called_once()
        pythoncom.CoUninitialize.assert_called_once()

    def test_source_column_collision_blocks_validation_and_builder(self):
        self.book(self.base, ["ID", core.SOURCE_COLUMN])
        self.book(self.one, ["ID", core.SOURCE_COLUMN], [(1, "keep")])
        result = self.validate()
        self.assertFalse(result.base_ok)
        with self.assertRaisesRegex(ValueError, "충돌"):
            core._build_union(result, [self.one])

    def test_internal_and_multiple_empty_headers_are_rejected(self):
        for headers in (["ID", None, "값"], [None, None, "값"], ["ID", None, None]):
            with self.subTest(headers=headers):
                self.book(self.base, headers, [(1, None, 3)])
                self.book(self.one, headers, [(1, None, 3)])
                result = self.validate()
                self.assertFalse(result.base_ok)
                self.assertTrue(any(i.item == "빈 헤더" for i in result.issues))

    def test_duplicate_header_has_no_false_order_error(self):
        self.book(self.base, ["ID", "값"], [(1, 2)])
        self.book(self.one, ["ID", "값", "값"], [(1, 2, 3)])
        result = self.validate()
        items = [i.item for i in result.issues]
        self.assertIn("중복 헤더", items)
        self.assertNotIn("열 순서 불일치", items)

    def test_empty_string_formula_cache_and_uncached_numeric_formula(self):
        self.book(self.one, ["A", "B", "C", "D"], [(1, 1, 1, 1)])
        with zipfile.ZipFile(self.one) as archive:
            entries = {name: archive.read(name) for name in archive.namelist()}
        part = "xl/worksheets/sheet1.xml"
        from xml.etree import ElementTree as ET
        root = ET.fromstring(entries[part])
        ns = "{" + core._SPREADSHEET_NS + "}"
        for cell in root.iter(ns + "c"):
            if cell.attrib["r"] in ("A2", "B2", "C2", "D2"):
                for child in list(cell):
                    cell.remove(child)
                cell.set("t", "str" if cell.attrib["r"] in ("A2", "B2", "D2") else "n")
                ET.SubElement(cell, ns + "f").text = 'IF(1,"",1)'
                if cell.attrib["r"] != "D2":
                    ET.SubElement(cell, ns + "v")
        entries[part] = ET.tostring(root)
        # Cover both XML encodings of an empty cached string value.
        entries[part] = entries[part].replace(b'<ns0:v />', b'<ns0:v></ns0:v>', 1)
        with zipfile.ZipFile(self.one, "w") as archive:
            for name, data in entries.items():
                archive.writestr(name, data)
        self.assertEqual(core._uncached_formula_cells(self.one), ["C2", "D2"])

    def test_invalid_files_do_not_poison_valid_file_keys(self):
        self.book(self.base, rows=[("1", None), ("2", None)])
        for bad_rows in ([('1', 'bad'), (None, 'bad')], [('1', 'bad'), ('1', 'bad')], [('1', 'bad'), ('x', 'bad')]):
            with self.subTest(bad_rows=bad_rows):
                self.book(self.one, rows=bad_rows)
                self.book(self.two, rows=[('1', 'good')])
                result = self.validate("left", "ID", [self.one, self.two])
                self.assertEqual(result.normal_paths, [self.two])
                self.assertFalse(any(i.item.startswith("제출 파일 간") for i in result.issues))

    def test_union_preserves_cell_formats_within_and_across_files(self):
        self.book(self.base)
        self.book(self.one, rows=[(1, .5), (2, .5)], formats={"B2": "0%", "B3": "General"})
        self.book(self.two, rows=[(3, .5)], formats={"B2": "0.00"})
        result = self.validate(paths=[self.one, self.two])
        frame = core._build_union(result, result.normal_paths)
        output = self.folder / "out.xlsx"
        core._write_frame_to_template(self.base, output, frame, 1, True, threading.Event(), lambda *_: None)
        book = load_workbook(output)
        try:
            self.assertEqual([book.active.cell(r, 2).number_format for r in (2, 3, 4)], ["0%", "General", "0.00"])
        finally:
            book.close()

    def test_union_missing_provenance_fails_safely(self):
        self.book(self.base)
        frame = pd.DataFrame([[1, 2, "one"]], columns=["ID", "값", core.SOURCE_COLUMN])
        with self.assertRaisesRegex(ValueError, "원본 행 정보"):
            core._write_frame_to_template(self.base, self.two, frame, 1, True, threading.Event(), lambda *_: None)
        self.assertFalse(self.two.exists())

    def test_excel_error_and_same_text_warn_and_change_consistently(self):
        self.book(self.base, rows=[("1", "#N/A")])
        self.book(self.one, rows=[("1", "#N/A")])
        book = load_workbook(self.one)
        book.active["B2"].data_type = "s"
        book.save(self.one)
        book.close()
        result = self.validate("left", "ID")
        self.assertTrue(any(i.item == "기준값 변경" for i in result.issues))
        frame, changed = core._build_left(result, result.normal_paths)
        self.assertEqual(changed, 1)
        self.assertNotIsInstance(frame.iloc[0, 1], core.ExcelCellError)

    def test_date_format_blank_or_none_is_safe(self):
        self.book(self.one, rows=[("1", datetime(2026, 1, 1))], formats={"B2": "yyyy/mm/dd"})
        for value in (None, "", "General"):
            sheet = Mock()
            sheet.cell.return_value.number_format = value
            formats = core._left_date_number_formats(sheet, {(2, 2): (self.one, 2)})
            self.assertEqual(formats[(2, 2)], "yyyy/mm/dd")

    def test_empty_source_date_format_is_safe(self):
        sheet = Mock()
        sheet.cell.return_value.number_format = "General"
        for value in (None, ""):
            with patch.object(core, "_cell_number_formats", return_value={(2, 2): value}):
                self.assertEqual(core._left_date_number_formats(sheet, {(2, 2): (self.one, 2)}), {})

    def test_left_date_restores_actual_source_row_format(self):
        self.book(self.base, rows=[("1", None), ("2", None)])
        self.book(self.one, rows=[("2", datetime(2026, 1, 2)), ("1", datetime(2026, 1, 1))],
                  formats={"B2": "dd/mm/yyyy", "B3": "yyyy-mm-dd"})
        result = self.validate("left", "ID")
        sources = {}
        frame, _ = core._build_left(result, result.normal_paths, sources)
        output = self.folder / "out.xlsx"
        core._write_frame_to_template(self.base, output, frame, 1, False, threading.Event(), lambda *_: None, left_date_sources=sources)
        book = load_workbook(output)
        try:
            self.assertEqual(book.active["B2"].number_format, "yyyy-mm-dd")
            self.assertEqual(book.active["B3"].number_format, "dd/mm/yyyy")
        finally:
            book.close()

    def test_worker_refuses_changed_or_missing_stamps(self):
        self.book(self.base)
        self.book(self.one, rows=[(1, 2)])
        result = self.validate()
        self.one.write_bytes(self.one.read_bytes() + b"changed")
        worker = core.MergeWorker(result, [self.one], self.two)
        errors = []
        worker.failed.connect(errors.append)
        worker.run()
        self.assertTrue(errors)
        self.assertFalse(worker.was_cancelled)
        self.assertFalse(self.two.exists())
        result.stamps.clear()
        self.assertFalse(core.validation_files_current(result))

    def test_change_during_save_keeps_existing_output(self):
        self.book(self.base)
        self.book(self.one, rows=[(1, 2)])
        result = self.validate()
        frame = core._build_union(result, [self.one])
        self.two.write_bytes(b"existing")
        with self.assertRaisesRegex(ValueError, "변경"):
            core._write_frame_to_template(self.base, self.two, frame, 1, True, threading.Event(), lambda *_: None, freshness_check=lambda: False)
        self.assertEqual(self.two.read_bytes(), b"existing")
        self.assertFalse(list(self.folder.glob(".two_*.xlsx")))

    def test_builders_cancel_and_worker_marks_explicit_cancellation(self):
        self.book(self.base, rows=[(1, None)])
        self.book(self.one, rows=[(1, 2)])
        result = self.validate("left", "ID")
        cancel = threading.Event()
        cancel.set()
        with self.assertRaises(InterruptedError):
            core._build_left(result, [self.one], cancel=cancel)
        with self.assertRaises(InterruptedError):
            core._build_union(result, [self.one], cancel)
        worker = core.MergeWorker(result, [self.one], self.two)
        worker.cancel()
        worker.run()
        self.assertTrue(worker.was_cancelled)

    def test_excel_limits_exact_and_overflow(self):
        core._check_excel_limits(1, core.EXCEL_MAX_ROWS - 1, core.EXCEL_MAX_COLUMNS)
        for args in ((1, core.EXCEL_MAX_ROWS, 1), (1, 0, core.EXCEL_MAX_COLUMNS + 1), (0, 0, 1)):
            with self.assertRaises(ValueError):
                core._check_excel_limits(*args)
        self.book(self.base)
        frame = pd.DataFrame(columns=range(core.EXCEL_MAX_COLUMNS + 1))
        with self.assertRaises(ValueError):
            core._write_frame_to_template(self.base, self.two, frame, 1, False, threading.Event(), lambda *_: None)
        self.assertFalse(self.two.exists())

    def test_validation_blocks_union_overflow_before_writing(self):
        self.book(self.base)
        self.book(self.one, rows=[(1, 2), (2, 3)])
        with patch.object(core, "EXCEL_MAX_ROWS", 2):
            result = self.validate()
        self.assertFalse(result.base_ok)
        self.assertTrue(any(i.item == "Excel 한계" for i in result.issues))

    def test_all_key_columns_are_blocked(self):
        self.book(self.base, rows=[(1, 2)])
        self.book(self.one, rows=[(1, 3)])
        result = self.validate("left", ("ID", "값"))
        self.assertFalse(result.base_ok)
        self.assertTrue(any(i.item == "값 열 없음" for i in result.issues))
        with self.assertRaisesRegex(ValueError, "값 열"):
            core._build_left(result, [self.one])

    def test_minimal_key_inference_and_pruning(self):
        raw = pd.DataFrame([["ID", "지역", "번호"], ["a", "x", 1], ["b", "x", 2], ["c", "y", 1]])
        self.assertEqual(core.infer_key_headers(raw, 1, list(raw.iloc[0])), ("ID",))
        raw = pd.DataFrame([["지역", "번호"], ["x", 1], ["x", 2], ["y", 1]])
        self.assertEqual(core.infer_key_headers(raw, 1, list(raw.iloc[0])), ("지역", "번호"))
        self.assertEqual(core.infer_key_headers(pd.DataFrame([["ID"], ["a"], ["a"]]), 1, ["ID"]), ())

    def test_raw_cache_reuses_read_for_header_change_and_invalidates_stamp(self):
        self.book(self.one, rows=[(1, 2)])
        core._raw_sheet_cached.cache_clear()
        with patch.object(core, "_read_raw_sheet_uncached", wraps=core._read_raw_sheet_uncached) as read:
            core.inspect_base(self.one, 1)
            core.inspect_base(self.one, 2)
            self.assertEqual(read.call_count, 1)
            self.book(self.one, rows=[(1, 2), (3, 4)])
            core.inspect_base(self.one, 1)
            self.assertEqual(read.call_count, 2)

    def test_format_cache_reloads_only_after_change(self):
        self.book(self.one, rows=[(1, 2)])
        core._cell_number_formats_cached.cache_clear()
        core._cell_number_formats(self.one)
        core._cell_number_formats(self.one)
        cached = core._cell_number_formats_cached.cache_info()
        self.assertEqual((cached.hits, cached.misses), (1, 1))
        self.book(self.one, rows=[(1, 2)], formats={"B2": "0%"})
        self.assertEqual(core._cell_number_formats(self.one)[(2, 2)], "0%")
        self.assertEqual(core._cell_number_formats_cached.cache_info().misses, 2)

    def test_progress_is_throttled_and_ends_at_85(self):
        self.book(self.base)
        frame = pd.DataFrame([(i, i) for i in range(200)], columns=["ID", "값"])
        progress = []
        core._write_frame_to_template(self.base, self.two, frame, 1, False, threading.Event(), lambda value, msg: progress.append(value))
        self.assertIn(85, progress)
        self.assertEqual(progress[-1], 96)
        self.assertLess(len(progress), 90)

    def test_sparse_union_preserves_actual_source_row_format(self):
        self.book(self.base)
        self.book(self.one)
        book = load_workbook(self.one)
        book.active.cell(10002, 1, "sparse")
        book.active.cell(10002, 2, .25).number_format = "0%"
        book.save(self.one)
        book.close()
        result = self.validate()
        self.assertFalse(result.error_paths)
        submission = result.sheets[str(self.one.resolve())]
        self.assertEqual(submission.source_row_numbers, (10002,))
        frame = core._build_union(result, [self.one])
        self.assertEqual(frame.attrs["union_sources"], [(self.one, 10002)])
        core._write_frame_to_template(self.base, self.two, frame, 1, True, threading.Event(), lambda *_: None)
        book = load_workbook(self.two)
        try:
            self.assertEqual(book.active["B2"].number_format, "0%")
        finally:
            book.close()

    def test_builders_check_cancel_during_rows(self):
        self.book(self.base, rows=[(str(i), None) for i in range(600)])
        self.book(self.one, rows=[(str(i), i) for i in range(600)])
        result = self.validate("left", "ID")
        for build in (core._build_union, core._build_left):
            cancel = threading.Event()
            seen = 0
            original = core._check_cancel
            def cancel_during_rows(event):
                nonlocal seen
                seen += 1
                # Initial check, first row, then the next row batch.
                if seen == 3:
                    cancel.set()
                return original(event)
            with patch.object(core, "_check_cancel", side_effect=cancel_during_rows):
                with self.assertRaises(InterruptedError):
                    build(result, [self.one], cancel=cancel)
            self.assertEqual(seen, 3)

    def test_cancelled_validation_and_inspection_mark_state(self):
        for worker in (core.ValidationWorker("union", self.base, [], 1, None), core.BaseInspectionWorker(self.base)):
            worker.cancel()
            errors = []
            worker.failed.connect(errors.append)
            worker.run()
            self.assertTrue(worker.was_cancelled)
            self.assertEqual(len(errors), 1)

    def test_merge_worker_success_path(self):
        self.book(self.base)
        self.book(self.one, rows=[(1, .5)], formats={"B2": "0%"})
        result = self.validate()
        worker = core.MergeWorker(result, [self.one], self.two)
        completed, failed = [], []
        worker.completed.connect(completed.append)
        worker.failed.connect(failed.append)
        worker.run()
        self.assertFalse(failed)
        self.assertEqual(completed[0].row_count, 1)
        self.assertTrue(self.two.exists())


class UiImprovementTests(WorkbookFixture):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        super().setUp()
        self.settings = QSettings(str(self.folder / "settings.ini"), QSettings.Format.IniFormat)
        with patch.object(ui.MainWindow, "_restore_settings"), patch.object(ui, "QSettings", return_value=self.settings):
            self.window = ui.MainWindow()

    def tearDown(self):
        self.window._thread = None
        self.window.close()
        self.window.deleteLater()
        self.app.processEvents()
        super().tearDown()

    def test_refresh_updates_list_preserves_existing_and_clears_removed_base(self):
        self.book(self.base)
        self.book(self.one)
        w = self.window
        w.folder_path = self.folder
        w.load_folder()
        with patch.object(w, "_start_base_inspection"):
            w.base_combo.setCurrentIndex(w.base_combo.findData(str(self.base)))
        self.book(self.two)
        w.refresh_folder()
        self.assertEqual(w.base_file_path, self.base)
        self.assertGreaterEqual(w.base_combo.findData(str(self.two)), 0)
        self.base.unlink()
        w.refresh_folder()
        self.assertIsNone(w.base_file_path)
        self.assertEqual(w.base_combo.currentIndex(), 0)
        self.assertEqual(w.key_table.rowCount(), 0)

    def test_cancel_button_remains_hidden_and_outside_layout(self):
        w = self.window
        self.assertTrue(w.btn_cancel.isHidden())
        from PySide6.QtWidgets import QLayout
        for layout in w.findChildren(QLayout):
            self.assertEqual(layout.indexOf(w.btn_cancel), -1)
        self.assertEqual(w.result_splitter.count(), 2)
        w.key_table.set_headers(["긴 기준 항목"])
        self.assertIn("긴 기준 항목", w.key_table.item(0, 0).toolTip())

    def test_failure_title_uses_explicit_state(self):
        w = self.window
        w._worker = Mock(was_cancelled=False)
        with patch.object(ui.QMessageBox, "warning") as dialog:
            w._work_failed("취소라는 이름의 파일 읽기 오류")
            self.assertEqual(dialog.call_args.args[1], "작업 오류")
            w._worker.was_cancelled = True
            w._work_failed("중단됨")
            self.assertEqual(dialog.call_args.args[1], "작업 취소")

    def test_close_during_work_waits_and_closes_after_thread_finished(self):
        w = self.window
        thread, worker = Mock(), Mock(was_cancelled=True)
        thread.isRunning.return_value = True
        w._thread, w._worker = thread, worker
        event = QCloseEvent()
        with patch.object(ui.QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes):
            w.closeEvent(event)
        self.assertTrue(w._close_pending)
        self.assertFalse(event.isAccepted())
        worker.cancel.assert_called_once()
        with patch.object(ui.QMessageBox, "critical") as dialog:
            w._inspection_failed("사용자가 작업을 취소했습니다.")
            dialog.assert_not_called()
        with patch.object(w, "close") as close:
            w._thread_finished()
            close.assert_called_once()
        self.assertIsNone(w._thread)

    def test_close_declined_leaves_work_running(self):
        w = self.window
        w._thread, w._worker = Mock(), Mock()
        w._thread.isRunning.return_value = True
        event = QCloseEvent()
        with patch.object(ui.QMessageBox, "question", return_value=QMessageBox.StandardButton.No):
            w.closeEvent(event)
        self.assertFalse(w._close_pending)
        w._worker.cancel.assert_not_called()

    def test_merge_checks_freshness_after_confirmation(self):
        self.book(self.base)
        self.book(self.one, rows=[(1, 2)])
        result = self.validate()
        w = self.window
        w.validation_result = result
        output = core.result_path_for(self.base)
        output.write_bytes(b"existing")
        with patch.object(w, "_can_merge", return_value=True), patch.object(w, "_validation_still_current", side_effect=[True, False]) as check, patch.object(ui.QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes), patch.object(ui.QMessageBox, "warning"), patch.object(w, "_start_worker") as start:
            w.start_merge()
            self.assertEqual(check.call_count, 2)
            start.assert_not_called()
        self.assertIsNone(w.validation_result)

    def test_all_key_columns_ui_warning(self):
        self.book(self.base)
        self.book(self.one)
        w = self.window
        w.base_file_path = self.base
        w.file_model.set_records([self.one])
        w.radio_left.setChecked(True)
        w.key_table.set_headers(["ID", "값"], ["ID", "값"])
        with patch.object(ui.QMessageBox, "warning") as warning, patch.object(w, "_start_worker") as start:
            w.start_validation()
            self.assertEqual(warning.call_args.args[1], "값 열 없음")
            start.assert_not_called()


    def test_shared_thread_runner_finishes_and_releases_references(self):
        self.book(self.base, rows=[("1", "v")])
        w = self.window
        completed = []
        w._start_worker(core.BaseInspectionWorker(self.base, 1), completed.append)
        deadline = time.monotonic() + 5
        while w._thread is not None and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(.005)
        if w._thread is not None:
            w._worker.cancel()
            w._thread.quit()
            w._thread.wait(5000)
            self.fail("작업 스레드가 제한 시간 안에 종료되지 않았습니다.")
        self.assertEqual(len(completed), 1)
        self.assertIsNone(w._worker)


class FastScanAndWriteRegressionTests(WorkbookFixture):
    def scan_xml(self, body):
        xml = ('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
               'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
               '<sheetData>' + body + '</sheetData></worksheet>').encode()
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w") as archive:
            archive.writestr("sheet.xml", xml)
        with zipfile.ZipFile(buffer) as archive:
            return core._try_fast_scan_worksheet(archive, "sheet.xml", len(xml))

    def test_fast_scan_rejects_ambiguous_rows(self):
        first = '<row r="10"><c r="A10"><v>1</v></c></row>'
        cases = {
            "partial_missing_r": first + '<row><c r="A11"><v>2</v></c></row>',
            "reverse": first + '<row r="2"><c r="A2"><v>2</v></c></row>',
            "duplicate": first + first,
            "decimal_entity": '<row r="1"><c r="A1" t="&#101;"><v>#DIV/0!</v></c></row>',
            "hex_entity": '<row r="1"><c r="A1" t="&#x65;"><v>#DIV/0!</v></c></row>',
            "styled_only": first + '<row r="11"><c r="A11" s="1"/></row>',
            "self_closing": first + '<row r="11"/>',
            "custom_r": '<row custom-r="100"><c r="A1"><v>1</v></c></row>',
            "comment": first + '<!-- ignored -->',
            "cdata": first + '<![CDATA[<row r="11">]]>',
            "formula": '<row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row>',
            "literal_error": '<row r="1"><c r="A1" t="e"><v>#N/A</v></c></row>',
            "oversized_tag": '<row ' + ' ' * (64 * 1024) + 'r="1"><c><v>1</v></c></row>',
        }
        for name, body in cases.items():
            with self.subTest(name=name):
                self.assertIsNone(self.scan_xml(body))

    def test_fast_scan_accepts_prefixes_and_ignores_row_breaks(self):
        body = ('<x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row>'
                '<row custom-r="999" r="2"><c r="A2" t="inlineStr"><is><t>x</t></is></c></row>')
        scan = self.scan_xml(body)
        self.assertEqual((scan.max_row, scan.meaningful_row_count), (2, 2))
        scan = self.scan_xml(body + '<rowBreaks count="1"><brk id="2"/></rowBreaks>')
        self.assertEqual((scan.max_row, scan.meaningful_row_count), (2, 2))

    def test_fast_scan_carries_split_long_tags_and_special_markers(self):
        # Position each token across the actual 256 KiB read boundary.
        prefix = ('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                  'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>')
        for token in ('<row ' + ' ' * 300 + 'r="2"><c r="A2"><v>2</v></c></row>',
                      '<row r="2"><c r="A2" t="' + ' ' * 300 + '&#101;"><v>x</v></c></row>',
                      '<!-- comment -->', '<![CDATA[text]]>'):
            for split in (2, 5, 150):
                with self.subTest(token=token[:20], split=split):
                    first = '<row r="1"><c r="A1"><v>1</v></c></row>'
                    padding = ' ' * (256 * 1024 - len(prefix) - len(first) - split)
                    scan = self.scan_xml(first + padding + token)
                    if token.startswith('<row ' + ' ' * 300):
                        self.assertEqual(scan.max_row, 2)
                    else:
                        self.assertIsNone(scan)

    def test_fallback_restores_entity_errors_and_missing_row_numbers(self):
        self.book(self.one)
        with zipfile.ZipFile(self.one) as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        parts['xl/worksheets/sheet1.xml'] = (
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetData><row r="10"><c r="A10"><v>1</v></c></row>'
            '<row><c r="A11" t="&#101;"><v>#DIV/0!</v></c></row>'
            '<row r="12"><c r="A12" s="1"/></row></sheetData></worksheet>').encode()
        with zipfile.ZipFile(self.one, 'w') as archive:
            for name, value in parts.items():
                archive.writestr(name, value)
        scan = core._scan_first_worksheet(self.one)
        self.assertFalse(scan.fast_scanned)
        self.assertEqual((scan.max_row, scan.meaningful_row_count), (11, 2))
        self.assertIsInstance(scan.error_values[11, 1], core.ExcelCellError)

    def test_union_cleans_only_residual_values_and_preserves_patterns(self):
        self.book(self.base, rows=[('old', 1), ('old2', 2), ('old3', 3)])
        book = load_workbook(self.base)
        sheet = book.active
        sheet['B2'].font = Font(bold=True)
        sheet['B2'].number_format = '0.00'
        sheet['B3'].fill = PatternFill('solid', fgColor='FF0000')
        sheet.row_dimensions[2].height = 24
        sheet.row_dimensions[3].height = 36
        sheet['E2'] = 'right'
        sheet.merge_cells('E6:F6')
        sheet['E6'] = 'below merged'
        book.save(self.base)
        book.close()
        self.book(self.one, rows=[('a', 1), ('b', 2), ('c', 3), ('d', 4)], formats={'B2': '0%'})
        frame = pd.DataFrame([('a', 1, 'one'), ('b', 2, 'one'), ('c', 3, 'one'), ('d', 4, 'one')],
                             columns=['ID', '값', SOURCE_COLUMN])
        frame.attrs['union_sources'] = [(self.one, r) for r in range(2, 6)]
        with patch.object(core, '_clear_data_values', side_effect=AssertionError('full clear')):
            core._write_frame_to_template(self.base, self.two, frame, 1, True, threading.Event(), lambda *_: None)
        book = load_workbook(self.two)
        try:
            sheet = book.active
            self.assertEqual(sheet['B2'].number_format, '0%')
            self.assertEqual(sheet['C2'].number_format, '0.00')
            self.assertTrue(sheet['B4'].font.bold)
            self.assertEqual(sheet['B5'].fill.fgColor.rgb, '00FF0000')
            self.assertEqual([sheet.row_dimensions[r].height for r in range(2, 6)], [24, 36, 24, 36])
            self.assertIsNone(sheet['E2'].value)
            self.assertIsNone(sheet['E6'].value)
            self.assertIn('E6:F6', sheet.merged_cells)
        finally:
            book.close()
        frame = frame.iloc[:0].copy()
        frame.attrs['union_sources'] = []
        core._write_frame_to_template(self.base, self.two, frame, 1, True, threading.Event(), lambda *_: None)
        book = load_workbook(self.two)
        try:
            self.assertEqual(book.active['C1'].value, SOURCE_COLUMN)
            self.assertTrue(all(cell.value is None for row in book.active.iter_rows(min_row=2) for cell in row))
        finally:
            book.close()

    def test_builders_and_writer_do_not_use_iterrows(self):
        large_id = 9007199254740993
        self.book(self.base, rows=[(large_id, None)])
        self.book(self.one, rows=[(large_id, 1.5)])
        result = self.validate("left", ("ID",))
        # Use an exact integer in memory: XLSX numeric storage has its own limits.
        result.base_sheet.frame.iloc[0, 0] = large_id
        result.sheets[str(self.one.resolve())].frame.iloc[0, 0] = large_id
        with patch.object(pd.DataFrame, 'iterrows', side_effect=AssertionError('iterrows')):
            union = core._build_union(result, [self.one])
            left, _ = core._build_left(result, [self.one])
            self.assertEqual(union.iloc[0, 0], large_id)
            self.assertEqual(left.iloc[0, 0], large_id)
            self.assertEqual(left.iloc[0, 1], 1.5)
            core._write_frame_to_template(self.base, self.two, union, 1, True, threading.Event(), lambda *_: None)

    def test_general_formats_skip_workbook_and_worksheet_reads(self):
        self.book(self.one, rows=[('one', 1)])
        core._cell_number_formats_cached.cache_clear()
        original_open = zipfile.ZipFile.open
        opened = []
        def track_open(archive, name, *args, **kwargs):
            opened.append(name.filename if isinstance(name, zipfile.ZipInfo) else name)
            return original_open(archive, name, *args, **kwargs)
        with patch.object(core, 'load_workbook', side_effect=AssertionError('workbook load')), \
                patch.object(zipfile.ZipFile, 'open', new=track_open):
            self.assertEqual(core._cell_number_formats(self.one), {})
        self.assertEqual(opened, ['xl/styles.xml'])

    def test_number_formats_match_openpyxl_builtin_custom_and_date(self):
        self.book(self.one, rows=[('a', 1), ('b', 2), ('c', 3), ('d', 4)],
                  formats={'B2': '0.00', 'B3': 'yyyy-mm-dd', 'B4': '#,##0.0000" kg"', 'B5': '0%'})
        expected = {}
        book = load_workbook(self.one)
        try:
            for row in book.active:
                for cell in row:
                    if cell.number_format != 'General':
                        expected[cell.row, cell.column] = cell.number_format
        finally:
            book.close()
        with patch.object(core, 'load_workbook', side_effect=AssertionError('workbook load')):
            self.assertEqual(core._cell_number_formats(self.one), expected)

    def test_union_style_cache_isolates_dates_and_format_variants(self):
        self.book(self.base, rows=[('pattern', None), ('pattern2', None)])
        book = load_workbook(self.base)
        for row in (2, 3):
            book.active.cell(row, 2).font = Font(bold=True)
        book.save(self.base)
        book.close()
        values = [1, 2, 3, datetime(2026, 1, 1), .25, 6, datetime(2026, 2, 1), 8]
        frame = pd.DataFrame([(str(i), value, 'source') for i, value in enumerate(values)],
                             columns=['ID', '값', SOURCE_COLUMN], dtype=object)
        frame.attrs['union_sources'] = [(self.one, r) for r in range(2, 10)]
        # Both date cells deliberately have General to exercise automatic formats.
        with patch.object(core, '_cell_number_formats', return_value={(6, 2): '0%'}):
            core._write_frame_to_template(self.base, self.two, frame, 1, True, threading.Event(), lambda *_: None)
        book = load_workbook(self.two)
        try:
            for row, value in enumerate(values, 2):
                cell = book.active.cell(row, 2)
                self.assertEqual(cell.value, value)
                self.assertTrue(cell.font.bold)
                if isinstance(value, datetime):
                    self.assertTrue(core.is_date_format(cell.number_format))
                else:
                    self.assertEqual(cell.number_format, '0%' if row == 6 else 'General')
        finally:
            book.close()

    def test_fast_scan_chunk_splits_error_attributes_and_prefixed_specials(self):
        class ShortReads(io.BytesIO):
            def read(self, size=-1):
                return super().read(min(size, self.chunk_size))
        bodies = [
            ('<row r="1"><c r="A1"><v>1</v></c></row>', True),
            ('<row r="1"><c r="A1" t="e"><v>#N/A</v></c></row>', False),
            ('<row r="1"><c note="a>b" r="A1" t="&#101;"><v>#N/A</v></c></row>', False),
            ('<row r="1"><c r="A1"><x:f>1</x:f><v>1</v></c></row>', False),
            ('<row r="1"><c r="A1"><v>1</v></c></row><x:mergeCell ref="A2:B2"/>', False),
            ('<row r="1"><c r="A1" s="1"/></row>', False),
            ('<row r="1"></row>', False),
            ('<!-- row --><row r="1"><c r="A1"><v>1</v></c></row>', False),
            ('<![CDATA[row]]><row r="1"><c r="A1"><v>1</v></c></row>', False),
        ]
        for body, accepted in bodies:
            xml = ('<worksheet><sheetData>' + body + '</sheetData></worksheet>').encode()
            for chunk_size in (1, 2, 7, 31):
                with self.subTest(body=body, chunk_size=chunk_size):
                    stream = ShortReads(xml)
                    stream.chunk_size = chunk_size
                    archive = Mock()
                    archive.open.return_value = stream
                    result = core._try_fast_scan_worksheet(archive, 'sheet.xml', len(xml))
                    self.assertEqual(result is not None, accepted)
        xml = '<worksheet><row r="1"><c><v>1</v></c></row></worksheet>'.encode('utf-16')
        archive = Mock()
        archive.open.return_value = io.BytesIO(xml)
        self.assertIsNone(core._try_fast_scan_worksheet(archive, 'sheet.xml', len(xml)))

    def test_empty_value_tags_fall_back_even_after_nonempty_rows(self):
        tags = ['<v/>', '<v />', '<v></v>', '<is/>', '<is></is>',
                '<is><t/></is>', '<is><t></t></is>',
                '<is><r><t/></r></is>', '<is><t xml:space="preserve"></t></is>',
                '<x:v/>', '<x:v></x:v>', '<x:is/>',
                '<x:is><x:t/></x:is>', '<x:is><x:t></x:t></x:is>']
        first = '<row r="1"><c r="A1"><v>1</v></c></row>'
        for tag in tags:
            with self.subTest(tag=tag):
                self.assertIsNone(self.scan_xml(first + '<row r="2"><c r="A2">' + tag + '</c></row>'))
        # An empty cell does not invalidate a row with another real value.
        for tag in ('<v>0</v>', '<v> </v>', '<is><t>x</t></is>',
                    '<is><r><t/></r><r><t>text</t></r></is>'):
            with self.subTest(nonempty=tag):
                scan = self.scan_xml('<row r="1"><c r="A1"><v/></c><c r="B1">' + tag + '</c></row>')
                self.assertEqual(scan.meaningful_row_count, 1)

    def test_value_content_split_at_every_byte_boundary(self):
        class ShortReads(io.BytesIO):
            def read(self, size=-1):
                return super().read(min(size, self.chunk_size))
        for tag, accepted in [
            ('<v/>', False), ('<v></v>', False), ('<is/>', False),
            ('<is><t/></is>', False), ('<is><t></t></is>', False),
            ('<v>0</v>', True), ('<is><t>x</t></is>', True),
            ('<x:is><x:r><x:t>text</x:t></x:r></x:is>', True),
        ]:
            xml = ('<worksheet><row r="1"><c r="A1">' + tag + '</c></row></worksheet>').encode()
            for chunk_size in range(1, len(xml) + 1):
                with self.subTest(tag=tag, chunk_size=chunk_size):
                    stream = ShortReads(xml)
                    stream.chunk_size = chunk_size
                    archive = Mock()
                    archive.open.return_value = stream
                    scan = core._try_fast_scan_worksheet(archive, 'sheet.xml', len(xml))
                    self.assertEqual(scan is not None, accepted)

    def rewrite_xml_part(self, part, transform):
        from xml.etree import ElementTree as ET
        with zipfile.ZipFile(self.one) as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        root = ET.fromstring(parts[part])
        transform(root)
        parts[part] = ET.tostring(root)
        with zipfile.ZipFile(self.one, 'w') as archive:
            for name, value in parts.items():
                archive.writestr(name, value)

    def test_dangling_number_format_is_general_without_custom_definitions(self):
        self.book(self.one, rows=[(1, 2)], formats={'A2': '0%'})
        ns = '{' + core._SPREADSHEET_NS + '}'
        def edit(root):
            root.find(ns + 'cellXfs')[1].set('numFmtId', '999')
        self.rewrite_xml_part('xl/styles.xml', edit)
        self.assertEqual(core._cell_number_formats(self.one), {})

    def test_dangling_number_format_does_not_alias_normalized_custom_format(self):
        from copy import deepcopy
        ns = '{' + core._SPREADSHEET_NS + '}'
        custom_format = '0.0000" units"'
        for dangling_id in (164, 999):
            with self.subTest(dangling_id=dangling_id):
                self.book(self.one, rows=[(1, 2)], formats={'A2': custom_format, 'B2': custom_format})
                def edit_styles(root):
                    root.find(ns + 'numFmts')[0].set('numFmtId', '500')
                    xfs = root.find(ns + 'cellXfs')
                    xfs[1].set('numFmtId', '500')
                    dangling = deepcopy(xfs[1])
                    dangling.set('numFmtId', str(dangling_id))
                    xfs.append(dangling)
                    xfs.set('count', str(len(xfs)))
                self.rewrite_xml_part('xl/styles.xml', edit_styles)
                def edit_cells(root):
                    root.find('.//' + ns + 'c[@r="A2"]').set('s', '2')
                self.rewrite_xml_part('xl/worksheets/sheet1.xml', edit_cells)
                core._cell_number_formats_cached.cache_clear()
                self.assertEqual(core._cell_number_formats(self.one), {(2, 2): custom_format})

    def test_missing_cell_coordinate_skips_only_unaddressed_format(self):
        self.book(self.one, rows=[(1, 2)], formats={'A2': '0%', 'B2': '0%'})
        ns = '{' + core._SPREADSHEET_NS + '}'
        def edit(root):
            del root.find('.//' + ns + 'c[@r="A2"]').attrib['r']
        self.rewrite_xml_part('xl/worksheets/sheet1.xml', edit)
        self.assertEqual(core._cell_number_formats(self.one), {(2, 2): '0%'})

    def test_style_copy_matches_previous_behavior(self):
        from copy import copy
        from openpyxl.styles import Alignment, Protection
        book = Workbook()
        sheet = book.active
        for styled in (False, True):
            with self.subTest(styled=styled):
                source = sheet.cell(1, 1 if styled else 2)
                if styled:
                    source.font = Font(bold=True)
                    source.alignment = Alignment(horizontal='center')
                    source.protection = Protection(locked=False)
                    source.number_format = '0%'
                actual, expected = sheet.cell(2, 1), sheet.cell(2, 2)
                for target in (actual, expected):
                    target.font = Font(italic=True)
                    target.number_format = '0.00'
                    target.alignment = Alignment(horizontal='right')
                if source.has_style:
                    expected._style = copy(source._style)
                expected.number_format = source.number_format
                expected.alignment = copy(source.alignment)
                expected.protection = copy(source.protection)
                core._copy_cell_style(source, actual)
                self.assertEqual(actual._style, expected._style)
                self.assertIsNot(actual._style, source._style)
        book.close()

if __name__ == "__main__":
    unittest.main()
