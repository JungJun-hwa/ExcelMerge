import tempfile
import time
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from excelmerge_core import (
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
        self.assertIn("기준 파일에 없는 열:", extra.detail)
        self.assertIn("A3=ORD-1001", extra.detail)
        self.assertIn("C3=서울", extra.detail)
        self.assertNotIn("\n", extra.detail)

        title = by_item["제목 영역 차이"]
        self.assertEqual(title.severity, "경고")
        self.assertEqual(
            title.detail,
            "기준 파일과 제출 파일의 제목 영역(1~2행) 셀 내용이 다릅니다.",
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

    def test_left_join_preserves_submitted_column_number_formats(self):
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
        frame, _ = _build_left(result, result.normal_paths)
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
        )

        written = load_workbook(output)
        sheet = written.active
        self.assertEqual(sheet["B3"].number_format, "yyyy-mm-dd")
        self.assertEqual(sheet["C3"].number_format, "#,##0")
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
        self.assertTrue(any(issue.item == "중복 작성 식별값" for issue in result.issues))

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


if __name__ == "__main__":
    unittest.main()
