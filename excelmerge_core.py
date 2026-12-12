"""개선판 코어 (원본 보존).

변경 이력: 자동화 보안, 헤더/키/한계 검증, 셀별 숫자 서식, 변경 감지,
취소 검사와 캐싱을 보강한다. 행 단위 XML 스캔·표시 형식 및 불변 스타일 캐시로 대용량 쓰기를 최적화한다. 비표준 XML은 정밀 스캔한다. 사용법: ExcelMerge_main_new.py를 실행한다.
헤더가 비었거나 출처파일명 열이 충돌하면 수정 후 재검증해야 한다.
검증 이후 파일 변경 시 재검증하며, 좌우 병합에는 값 열이 하나 이상 필요하다.
"""
from __future__ import annotations

import importlib.util
import os
import posixpath
import re
import tempfile
import threading
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
from copy import copy
from dataclasses import dataclass, field
from datetime import date, datetime
from functools import lru_cache
from itertools import combinations
from pathlib import Path
from typing import Iterable, Iterator
from xml.parsers import expat
from xml.etree import ElementTree

import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.cell.read_only import ReadOnlyCell
from openpyxl.styles.cell_style import StyleArray
from openpyxl.styles.stylesheet import Stylesheet
from openpyxl.styles.numbers import (
    is_date_format, BUILTIN_FORMATS, BUILTIN_FORMATS_REVERSE, BUILTIN_FORMATS_MAX_SIZE,
)
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries
from PySide6.QtCore import QObject, Signal, Slot


SUPPORTED_SUFFIXES = {".xls", ".xlsx", ".xlsm"}
RESULT_PREFIX = "(취합)"
SOURCE_COLUMN = "출처파일명"
EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384


def _check_cancel(cancel: threading.Event | None) -> None:
    if cancel is not None and cancel.is_set():
        raise InterruptedError("사용자가 작업을 취소했습니다.")


def _check_excel_limits(header_row: int, rows: int, columns: int) -> None:
    if header_row < 1 or header_row + rows > EXCEL_MAX_ROWS or not 1 <= columns <= EXCEL_MAX_COLUMNS:
        raise ValueError("Excel 최대 행(1,048,576) 또는 열(16,384) 한계를 초과합니다.")


def _same_cell_value(left: object, right: object) -> bool:
    return (str(left) == str(right)
            and isinstance(left, ExcelCellError) == isinstance(right, ExcelCellError))



class ExcelCellError(str):
    """An Excel error value, distinct from text with the same spelling."""


def is_blank(value: object) -> bool:
    if value is None:
        return True
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    return str(value).strip() == ""


def normalized_text(value: object) -> str:
    if is_blank(value):
        return ""
    return " ".join(str(value).replace("\r\n", "\n").replace("\r", "\n").split()).casefold()


def display_header(value: object) -> str:
    return "" if is_blank(value) else " ".join(str(value).split())


def normalized_key(value: object) -> str | None:
    """식별값은 숫자형 정규화 없이 문자열 표현과 앞자리 0을 유지한다."""
    if is_blank(value):
        return None
    return str(value).strip()


def normalized_composite_key(row: pd.Series, keys: tuple[str, ...]) -> tuple[str, ...] | None:
    """선택한 모든 기준 항목이 채워진 경우에만 복합 식별값을 만든다."""
    values: list[str] = []
    for key in keys:
        value = normalized_key(row[key])
        if value is None:
            return None
        values.append(value)
    return tuple(values)


def display_composite_key(keys: tuple[str, ...], values: tuple[str, ...]) -> str:
    return " / ".join(f"{key}={value}" for key, value in zip(keys, values))


def excel_value(value: object) -> object:
    # Most dense sheets contain plain strings and Python numeric scalars.
    # Keep extension scalars, errors and dates on the existing conversion path.
    value_type = type(value)
    if value_type is str:
        return value if value.strip() else None
    if value_type is int or value_type is bool:
        return value
    if value_type is float:
        return None if value != value else value
    if is_blank(value):
        return None
    if hasattr(value, "item"):
        try:
            return value.item()
        except (ValueError, AttributeError):
            pass
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    if isinstance(value, (datetime, date, str, int, float, bool)):
        return value
    return str(value)


def active_row_mask(df: pd.DataFrame, columns: list[str] | None = None) -> pd.Series:
    if df.empty or columns == []:
        return pd.Series(False, index=df.index, dtype=bool)
    values = df if columns is None else df.loc[:, columns]
    mask = pd.Series(False, index=values.index, dtype=bool)
    for idx in range(len(values.columns)):
        col = values.iloc[:, idx]
        dtype = col.dtype
        if (
            pd.api.types.is_numeric_dtype(dtype)
            or pd.api.types.is_bool_dtype(dtype)
            or pd.api.types.is_datetime64_any_dtype(dtype)
        ):
            mask |= col.notna()
        else:
            notna = col.notna()
            if notna.any():
                non_null = col[notna]
                non_empty = (non_null != "") & non_null.astype(str).str.strip().ne("")
                col_mask = pd.Series(False, index=values.index, dtype=bool)
                col_mask.loc[non_null.index] = non_empty
                mask |= col_mask
    return mask


@dataclass(frozen=True)
class FileStamp:
    size: int
    mtime_ns: int


def file_stamp(path: Path) -> FileStamp:
    stat = path.stat()
    return FileStamp(stat.st_size, stat.st_mtime_ns)


@dataclass
class ValidationIssue:
    severity: str
    file_name: str
    item: str
    detail: str
    action: str = ""
    sheet_name: str = ""
    cell_address: str = ""
    expected_value: str = ""
    actual_value: str = ""


@dataclass
class FileValidation:
    path: Path
    row_count: int | str = "-"
    status: str = "대기"
    issues: list[ValidationIssue] = field(default_factory=list)

    @property
    def has_error(self) -> bool:
        return any(issue.severity == "오류" for issue in self.issues)

    @property
    def has_warning(self) -> bool:
        return any(issue.severity == "경고" for issue in self.issues)


@dataclass
class SheetData:
    headers: list[str]
    normalized_headers: list[str]
    title_rows: list[list[str]]
    frame: pd.DataFrame
    sheet_name: str = ""
    blank_data_header_cells: list[str] = field(default_factory=list)
    source_max_row: int = 0
    source_row_numbers: tuple[int, ...] | None = None


@dataclass
class BaseInspection:
    detected_header_row: int
    headers: list[str]
    warning: str = ""
    recommended_keys: tuple[str, ...] = ()


@dataclass
class ValidationResult:
    mode: str
    base_path: Path
    header_row: int
    key: tuple[str, ...]
    files: list[Path]
    base_sheet: SheetData | None
    sheets: dict[str, SheetData]
    file_results: dict[str, FileValidation]
    issues: list[ValidationIssue]
    stamps: dict[str, FileStamp]
    elapsed: float
    base_ok: bool

    @property
    def normal_paths(self) -> list[Path]:
        return [
            path for path in self.files
            if not self.file_results[str(path.resolve())].has_error
        ]

    @property
    def error_paths(self) -> list[Path]:
        return [
            path for path in self.files
            if self.file_results[str(path.resolve())].has_error
        ]

    @property
    def warning_paths(self) -> list[Path]:
        return [
            path for path in self.files
            if self.file_results[str(path.resolve())].has_warning
            and not self.file_results[str(path.resolve())].has_error
        ]


@dataclass
class MergeSummary:
    output_path: Path
    row_count: int
    file_count: int
    warning_count: int
    elapsed: float


def discover_excel_files(folder: Path) -> list[Path]:
    files = []
    for path in folder.iterdir():
        if not path.is_file():
            continue
        if path.suffix.lower() not in SUPPORTED_SUFFIXES:
            continue
        if path.name.startswith("~$") or path.name.startswith(RESULT_PREFIX):
            continue
        files.append(path.resolve())
    return sorted(files, key=lambda item: item.name.casefold())


def result_path_for(base_path: Path) -> Path:
    return base_path.parent / f"{RESULT_PREFIX}{base_path.stem}.xlsx"


def _convert_xls_with_excel(source: Path, destination: Path) -> None:
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError(
            ".xls 처리를 위한 Microsoft Excel 자동화 모듈을 사용할 수 없습니다. "
            "파일을 .xlsx로 변환한 뒤 다시 시도하십시오."
        ) from exc

    pythoncom.CoInitialize()
    excel = None
    workbook = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        excel.EnableEvents = False
        workbook = excel.Workbooks.Open(
            str(source.resolve()), UpdateLinks=0, ReadOnly=True, IgnoreReadOnlyRecommended=True
        )
        workbook.SaveAs(str(destination.resolve()), FileFormat=51)
        workbook.Close(SaveChanges=False)
        workbook = None
    except Exception as exc:
        raise RuntimeError(
            f".xls 파일을 .xlsx로 변환하지 못했습니다: {source.name}. "
            "Microsoft Excel 설치 여부와 파일 상태를 확인하십시오."
        ) from exc
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


@contextmanager
def xlsx_compatible_path(path: Path) -> Iterator[Path]:
    if path.suffix.lower() != ".xls":
        yield path
        return
    with tempfile.TemporaryDirectory(prefix="excelmerge_xls_") as temp_dir:
        converted = Path(temp_dir) / f"{path.stem}.xlsx"
        _convert_xls_with_excel(path, converted)
        yield converted


_SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_DOCUMENT_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_LARGE_WORKSHEET_XML_SIZE = 4 * 1024 * 1024
_MAX_REPORTED_FORMULA_CELLS = 20


@dataclass(frozen=True)
class WorksheetScan:
    """첫 워크시트에서 값 또는 수식이 실제로 존재하는 범위이다."""

    max_row: int
    max_column: int
    meaningful_row_count: int
    uncached_formula_cells: tuple[str, ...]
    xml_size: int
    trailing_styles: dict[tuple[str, str], str]
    merged_ranges: tuple[str, ...]
    error_values: dict[tuple[int, int], ExcelCellError]
    fast_scanned: bool = False

    @property
    def has_large_xml_with_small_data_range(self) -> bool:
        return self.xml_size >= _LARGE_WORKSHEET_XML_SIZE and self.max_row <= 10_000


# Only row tags enter Python; cell/value tags are searched in C over each chunk.
_FAST_TAG_PATTERN = re.compile(rb"""<(?:"[^"]*"|'[^']*'|[^'">])*>""")
_FAST_ROW_PATTERN = re.compile(rb"</?(?:[A-Za-z_][A-Za-z0-9_.-]*:)?row(?=[\s/>])([^>]*)>")
_FAST_XML_PREFIX = rb"(?:[A-Za-z_][A-Za-z0-9_.-]*:)?"
_FAST_TEXT_CONTENT = rb"(?:\s[^<>]*?)?(?<!/)>[^<]"
_FAST_VALUE_PATTERN = re.compile(
    rb"<" + _FAST_XML_PREFIX + rb"v" + _FAST_TEXT_CONTENT
    + rb"|<" + _FAST_XML_PREFIX + rb"is(?:\s[^<>]*?)?(?<!/)>"
    + rb"(?:(?!</" + _FAST_XML_PREFIX + rb"is[\s>]).)*?"
    + rb"<" + _FAST_XML_PREFIX + rb"t" + _FAST_TEXT_CONTENT,
    re.S,
)
_FAST_ATTR_PATTERN = re.compile(rb"""\s+([A-Za-z_][A-Za-z0-9_.:-]*)\s*=\s*(["'])(.*?)\2""", re.S)
_FAST_ERROR_PATTERN = re.compile(rb"""\bt\s*=\s*(?:"(?:e"|[^"]*&#)|'(?:e'|[^']*&#))""")
_FAST_MAX_TAG_SIZE = 64 * 1024
# Candidate long tags are checked separately, without rejecting long text runs.
_FAST_LONG_TOKEN_PATTERN = re.compile(rb"<[^<]{65536}")
_FAST_SPECIAL_MARKERS = (b"<!", b"<f", b":f", b"<mergeCell", b":mergeCell")


def _try_fast_scan_worksheet(archive: zipfile.ZipFile, worksheet_part: str, xml_size: int) -> WorksheetScan | None:
    """Stream dense rows without constructing or parsing individual cells."""
    pending = b""
    value_pending = b""
    row_count = last_row_r = 0
    in_row = row_has_value = False
    first_chunk = True
    with archive.open(worksheet_part) as worksheet_xml:
        while chunk := worksheet_xml.read(256 * 1024):
            if first_chunk:
                first_chunk = False
                if chunk.startswith((b"\xff\xfe", b"\xfe\xff")) or b"\x00" in chunk[:200]:
                    return None
            combined = pending + chunk
            # Only the last tag can be incomplete. Inspect it with quote awareness,
            # so even an attribute containing '>' cannot break boundary handling.
            last_open = combined.rfind(b"<")
            pending = b""
            if last_open >= 0 and _FAST_TAG_PATTERN.match(combined, last_open) is None:
                pending = combined[last_open:]
                combined = combined[:last_open]
                if len(pending) > _FAST_MAX_TAG_SIZE:
                    return None
            if (any(marker in combined for marker in _FAST_SPECIAL_MARKERS)
                    or _FAST_ERROR_PATTERN.search(combined)):
                return None
            for long_token in _FAST_LONG_TOKEN_PATTERN.finditer(combined):
                complete = _FAST_TAG_PATTERN.match(combined, long_token.start())
                if complete is None or complete.end() - complete.start() > _FAST_MAX_TAG_SIZE:
                    return None
            consumed = 0
            for match in _FAST_ROW_PATTERN.finditer(combined):
                if in_row and not row_has_value:
                    if value_pending:
                        row_has_value = _FAST_VALUE_PATTERN.search(value_pending + combined[consumed:match.start()]) is not None
                    else:
                        row_has_value = _FAST_VALUE_PATTERN.search(combined, consumed, match.start()) is not None
                tag = match.group()
                consumed = match.end()
                if tag.startswith(b"</"):
                    if not in_row or not row_has_value:
                        return None
                    in_row = False
                    continue
                if in_row or tag.endswith(b"/>"):
                    return None
                # Parse attributes only on row starts, never on every cell.
                attributes = match[1]
                attrs = {}
                attr_end = 0
                for attr in _FAST_ATTR_PATTERN.finditer(attributes):
                    if attributes[attr_end:attr.start()].strip() or attr[1] in attrs:
                        return None
                    attrs[attr[1]] = attr[3]
                    attr_end = attr.end()
                if attributes[attr_end:].strip():
                    return None
                row_r = attrs.get(b"r", b"")
                if not row_r.isdigit() or len(row_r) > 7:
                    return None
                row_number = int(row_r)
                if not last_row_r < row_number <= EXCEL_MAX_ROWS:
                    return None
                last_row_r = row_number
                row_count += 1
                in_row, row_has_value = True, False
                value_pending = b""
            if in_row and not row_has_value:
                # A complete <v>/<t> may end at a chunk boundary before its text.
                # Retain only an unresolved row fragment, with a bounded fallback.
                fragment = value_pending + combined[consumed:]
                row_has_value = _FAST_VALUE_PATTERN.search(fragment) is not None
                value_pending = b"" if row_has_value else fragment
                if len(value_pending) > _FAST_MAX_TAG_SIZE:
                    return None
    if pending or in_row or row_count == 0:
        return None
    if xml_size >= _LARGE_WORKSHEET_XML_SIZE and xml_size > row_count * 4096:
        return None
    if last_row_r - row_count > max(10_000, row_count * 4):
        return None
    return WorksheetScan(
        max_row=last_row_r, max_column=0, meaningful_row_count=row_count,
        uncached_formula_cells=(), xml_size=xml_size, trailing_styles={},
        merged_ranges=(), error_values={}, fast_scanned=True,
    )


def _first_worksheet_part(archive: zipfile.ZipFile) -> str:
    workbook_root = ElementTree.fromstring(archive.read("xl/workbook.xml"))
    first_sheet = workbook_root.find(f"{{{_SPREADSHEET_NS}}}sheets/{{{_SPREADSHEET_NS}}}sheet")
    if first_sheet is None:
        raise ValueError("통합 문서에 워크시트가 없습니다.")
    relationship_id = first_sheet.attrib.get(f"{{{_DOCUMENT_REL_NS}}}id")
    if not relationship_id:
        raise ValueError("첫 번째 워크시트의 연결 정보를 찾을 수 없습니다.")

    relationships_root = ElementTree.fromstring(
        archive.read("xl/_rels/workbook.xml.rels")
    )
    for relationship in relationships_root.findall(f"{{{_PACKAGE_REL_NS}}}Relationship"):
        if relationship.attrib.get("Id") != relationship_id:
            continue
        target = relationship.attrib.get("Target", "")
        if not target:
            break
        if target.startswith("/"):
            return target.lstrip("/")
        return posixpath.normpath(posixpath.join("xl", target))
    raise ValueError("첫 번째 워크시트 파일을 찾을 수 없습니다.")


@lru_cache(maxsize=128)
def _scan_first_worksheet_cached(
    resolved_path: str,
    file_size: int,
    modified_ns: int,
) -> WorksheetScan:
    """서식 전용 셀을 제외하고 XLSX XML을 한 번만 스트리밍한다."""
    del file_size, modified_ns  # 파일 변경 시 캐시 키를 바꾸기 위한 값이다.
    max_row = max_column = meaningful_row_count = 0
    merged_ranges: list[str] = []
    uncached_formulas: list[str] = []
    trailing_styles: dict[tuple[str, str], str] = {}
    error_values: dict[tuple[int, int], ExcelCellError] = {}
    prefix = f"{_SPREADSHEET_NS}}}"
    cell_tag, row_tag = prefix + "c", prefix + "row"
    formula_tag, value_tag = prefix + "f", prefix + "v"
    inline_tag, text_tag = prefix + "is", prefix + "t"
    merge_tag = prefix + "mergeCell"

    parser = expat.ParserCreate(namespace_separator="}")
    cell_type = ""
    value_present = False
    coordinate: str | None = None
    style_id: str | None = None
    error_parts: list[str] | None = None
    has_formula = has_value = has_inline_text = in_inline = False
    row_has_value = False

    def mark_value(text: str) -> None:
        nonlocal has_value
        has_value = has_value or bool(text)

    def mark_error_value(text: str) -> None:
        mark_value(text)
        if error_parts is not None:
            error_parts.append(text)

    def mark_inline_text(text: str) -> None:
        nonlocal has_inline_text
        has_inline_text = has_inline_text or bool(text)

    def start_element(tag: str, attrs: dict[str, str]) -> None:
        nonlocal coordinate, style_id, has_formula, has_value, has_inline_text, in_inline
        nonlocal row_has_value, error_parts, cell_type, value_present
        if tag == row_tag:
            row_has_value = False
        elif tag == cell_tag:
            coordinate = attrs.get("r")
            cell_type = attrs.get("t", "")
            value_present = False
            style_id = attrs.get("s") if collect_styles else None
            error_parts = [] if attrs.get("t") == "e" else None
            has_formula = has_value = has_inline_text = in_inline = False
        elif coordinate:
            if tag == formula_tag:
                has_formula = True
            elif tag == value_tag:
                value_present = True
                parser.CharacterDataHandler = mark_value if error_parts is None else mark_error_value
            elif tag == inline_tag:
                in_inline = True
            elif tag == text_tag and in_inline:
                parser.CharacterDataHandler = mark_inline_text
        elif tag == merge_tag:
            merged_ranges.append(attrs["ref"])

    def end_element(tag: str) -> None:
        nonlocal coordinate, in_inline, max_row, max_column, row_has_value
        nonlocal meaningful_row_count
        if tag == cell_tag and coordinate:
            if has_formula or has_value or has_inline_text:
                row_index, column_index = coordinate_to_tuple(coordinate)
                max_column = max(max_column, column_index)
                max_row = max(max_row, row_index)
                row_has_value = True
                if error_parts:
                    error_values[row_index, column_index] = ExcelCellError("".join(error_parts))
                if (
                    has_formula and not has_value
                    and not (cell_type == "str" and value_present)
                    and len(uncached_formulas) < _MAX_REPORTED_FORMULA_CELLS
                ):
                    uncached_formulas.append(coordinate)
            elif style_id and style_id != "0" and not row_has_value:
                column = coordinate.rstrip("0123456789")
                trailing_styles.setdefault((column, style_id), coordinate)
            coordinate = None
        elif tag == row_tag and row_has_value:
            meaningful_row_count += 1
            trailing_styles.clear()
        elif tag == value_tag or tag == text_tag:
            parser.CharacterDataHandler = None
        elif tag == inline_tag:
            in_inline = False

    with zipfile.ZipFile(resolved_path, "r") as archive:
        worksheet_part = _first_worksheet_part(archive)
        xml_size = archive.getinfo(worksheet_part).file_size
        fast_result = _try_fast_scan_worksheet(archive, worksheet_part, xml_size)
        if fast_result is not None:
            return fast_result
        collect_styles = xml_size >= _LARGE_WORKSHEET_XML_SIZE
        parser.StartElementHandler = start_element
        parser.EndElementHandler = end_element
        with archive.open(worksheet_part) as worksheet_xml:
            try:
                while chunk := worksheet_xml.read(256 * 1024):
                    parser.Parse(chunk, False)
                parser.Parse(b"", True)
            finally:
                parser.StartElementHandler = None
                parser.EndElementHandler = None
                parser.CharacterDataHandler = None

    return WorksheetScan(
        max_row, max_column, meaningful_row_count, tuple(uncached_formulas),
        xml_size, trailing_styles, tuple(merged_ranges), error_values,
    )


def _scan_first_worksheet(path: Path) -> WorksheetScan:
    stamp = file_stamp(path)
    return _scan_first_worksheet_cached(
        str(path.resolve()), stamp.size, stamp.mtime_ns
    )


def _read_raw_sheet_uncached(
    path: Path, nrows: int | None = None
) -> tuple[pd.DataFrame, str]:
    suffix = path.suffix.lower()
    has_calamine = importlib.util.find_spec("python_calamine") is not None
    if suffix == ".xls" and not has_calamine:
        with xlsx_compatible_path(path) as converted:
            return _read_raw_sheet_with_name(converted, nrows)

    scan = _scan_first_worksheet(path) if suffix in {".xlsx", ".xlsm"} else None
    row_limit = nrows
    if scan is not None:
        row_limit = scan.max_row if nrows is None else min(nrows, scan.max_row)
    errors = {
        (row, column): value
        for (row, column), value in (scan.error_values.items() if scan else ())
        if row_limit is None or row <= row_limit
    }
    # Excel readers may expose error cells as blanks, including cells beyond the
    # non-empty area they report. Restore these from the worksheet scan.
    usecols = range(scan.max_column) if scan is not None and not scan.fast_scanned and not errors else None
    engine = (
        "calamine"
        if has_calamine and not (scan and scan.has_large_xml_with_small_data_range)
        else "openpyxl"
    )
    with pd.ExcelFile(path, engine=engine) as excel_file:
        sheet_name = excel_file.sheet_names[0]
        if scan is not None and not scan.fast_scanned and (scan.max_row == 0 or scan.max_column == 0):
            return pd.DataFrame(), sheet_name
        frame = pd.read_excel(
            excel_file, sheet_name=0, header=None, dtype=object,
            nrows=row_limit, usecols=usecols, na_filter=False,
        )
    if scan is not None and not scan.fast_scanned:
        frame = frame.iloc[:, :scan.max_column]
    if errors:
        last_row = max(max(row for row, _ in errors), len(frame.index))
        last_column = max(max(column for _, column in errors), len(frame.columns))
        frame = frame.reindex(index=range(last_row), columns=range(last_column)).astype(object)
        for (row, column), value in errors.items():
            frame.iat[row - 1, column - 1] = value
    return frame, sheet_name


@lru_cache(maxsize=4)
def _raw_sheet_cached(path: str, stamp: FileStamp, nrows: int | None):
    return _read_raw_sheet_uncached(Path(path), nrows)


def _read_raw_sheet_with_name(path: Path, nrows: int | None = None):
    raw, name = _raw_sheet_cached(str(path.resolve()), file_stamp(path), nrows)
    return raw.copy(deep=True), name


def _read_raw_sheet(path: Path, nrows: int | None = None) -> pd.DataFrame:
    return _read_raw_sheet_with_name(path, nrows)[0]


def _is_sparse_row_candidate(scan: WorksheetScan, header_row: int) -> bool:
    """값이 있는 행에 비해 마지막 행이 지나치게 먼 경우만 희소 로딩을 쓴다."""
    data_span = max(0, scan.max_row - header_row)
    meaningful_rows = max(scan.meaningful_row_count, 1)
    return data_span >= 10_000 and data_span > meaningful_rows * 8


def _read_sparse_ooxml_sheet_with_name(
    path: Path, header_row: int
) -> tuple[pd.DataFrame, str]:
    """제목/헤더 행과 값이 있는 데이터 행만 DataFrame으로 만든다."""
    workbook = load_workbook(
        path,
        read_only=False,
        data_only=True,
        keep_vba=False,
    )
    try:
        if not workbook.worksheets:
            raise ValueError("통합 문서에 워크시트가 없습니다.")
        worksheet = workbook.worksheets[0]
        values_by_row: dict[int, dict[int, object]] = {}
        max_column = 0

        for (row_index, column_index), cell in worksheet._cells.items():
            if isinstance(cell, MergedCell) or is_blank(cell.value):
                continue
            value = ExcelCellError(cell.value) if cell.data_type == "e" else cell.value
            values_by_row.setdefault(row_index, {})[column_index] = value
            max_column = max(max_column, column_index)

        row_numbers = list(range(1, header_row + 1))
        row_numbers.extend(
            row_index
            for row_index in sorted(values_by_row)
            if row_index > header_row
        )
        if max_column == 0:
            return pd.DataFrame(index=range(len(row_numbers))), worksheet.title

        rows = [
            [
                values_by_row.get(row_index, {}).get(column_index)
                for column_index in range(1, max_column + 1)
            ]
            for row_index in row_numbers
        ]
        return pd.DataFrame(rows, index=row_numbers, dtype=object), worksheet.title
    finally:
        workbook.close()


def _header_values(raw: pd.DataFrame, row_index: int) -> list[object]:
    if row_index < 0 or row_index >= len(raw.index):
        return []
    values = raw.iloc[row_index].tolist()
    last_nonblank = -1
    for index, value in enumerate(values):
        if not is_blank(value):
            last_nonblank = index
    return values[: last_nonblank + 1]


_KEY_NAME_HINTS = ("id", "key", "번호", "코드", "식별", "키", "순번", "일련", "ip", "mac", "uuid", "guid")
_NON_KEY_NAME_HINTS = ("이름", "명칭", "설명", "내용", "비고", "주소", "이메일", "전화", "날짜", "일자", "금액", "수량", "상태", "출처")
_MAX_RECOMMENDED_KEY_COLUMNS = 4
_MAX_RECOMMENDED_CANDIDATE_COLUMNS = 20


def _key_header_score(header: str, column_index: int) -> float:
    compact = "".join(header.casefold().split())
    score = 0.0
    if compact in {"id", "key", "ip", "mac", "uuid", "guid", "pk"}:
        score += 150.0
    elif any(hint in compact for hint in _KEY_NAME_HINTS):
        score += 100.0
    if any(hint in compact for hint in _NON_KEY_NAME_HINTS):
        score -= 70.0
    if column_index == 0:
        score += 18.0
    else:
        score += max(0.0, 8.0 - column_index)
    return score


def infer_key_headers(
    raw: pd.DataFrame, header_row: int, headers: list[str]
) -> tuple[str, ...]:
    """원본 데이터에서 중복과 빈 값이 없는 최소 단일키 또는 복합키를 추천한다."""
    if not headers or len(raw.index) <= header_row:
        return ()

    width = min(len(headers), len(raw.columns))
    normalized_headers = [normalized_text(header) for header in headers[:width]]
    header_counts: dict[str, int] = {}
    for header in normalized_headers:
        if header:
            header_counts[header] = header_counts.get(header, 0) + 1

    usable_indices = [
        index
        for index, header in enumerate(normalized_headers)
        if header and header_counts.get(header) == 1
    ]
    if not usable_indices:
        return ()

    data = raw.iloc[header_row:, :width]
    usable_mask = active_row_mask(data.iloc[:, usable_indices])
    if not usable_mask.any():
        return ()
    active_data = data.loc[usable_mask]

    values_by_column: dict[int, tuple[str, ...]] = {}
    for column_index in usable_indices:
        values = tuple(
            normalized_key(value)
            for value in active_data.iloc[:, column_index].tolist()
        )
        if all(value is not None for value in values):
            values_by_column[column_index] = values  # type: ignore[assignment]

    if not values_by_column:
        return ()

    ranked_columns = sorted(
        values_by_column,
        key=lambda index: (
            -_key_header_score(headers[index], index),
            -len(set(values_by_column[index])),
            index,
        ),
    )[:_MAX_RECOMMENDED_CANDIDATE_COLUMNS]
    ranked_columns.sort()

    unique_candidates: list[tuple[int, ...]] = []
    max_size = min(_MAX_RECOMMENDED_KEY_COLUMNS, len(ranked_columns))
    for size in range(1, max_size + 1):
        searched = False
        for candidate in combinations(ranked_columns, size):
            if any(set(other).issubset(candidate) for other in unique_candidates):
                continue
            searched = True
            seen = set()
            for value in zip(*(values_by_column[index] for index in candidate)):
                if value in seen:
                    break
                seen.add(value)
            else:
                unique_candidates.append(candidate)
        if not searched:
            break  # Every larger combination also contains a known unique subset.

    if not unique_candidates:
        return ()

    def candidate_score(candidate: tuple[int, ...]) -> tuple[float, int, tuple[int, ...]]:
        semantic = sum(_key_header_score(headers[index], index) for index in candidate)
        distinct_bonus = sum(
            len(set(values_by_column[index])) / len(active_data.index) * 10.0
            for index in candidate
        )
        size_penalty = (len(candidate) - 1) * 25.0
        return semantic + distinct_bonus - size_penalty, -len(candidate), tuple(-i for i in candidate)

    best = max(unique_candidates, key=candidate_score)
    return tuple(headers[index] for index in best)


def inspect_base(path: Path, forced_header_row: int | None = None) -> BaseInspection:
    raw = _read_raw_sheet(path)
    if raw.empty:
        raise ValueError("첫 번째 시트에 읽을 수 있는 셀이 없습니다.")

    candidates: list[tuple[float, int, list[object]]] = []
    for row_index in range(min(5, len(raw.index))):
        values = _header_values(raw, row_index)
        nonblank = [normalized_text(value) for value in values if not is_blank(value)]
        if not nonblank:
            continue
        unique = len(set(nonblank))
        contiguous = sum(1 for value in values if not is_blank(value))
        score = len(nonblank) * 10 + unique * 3 + contiguous - row_index * 0.01
        candidates.append((score, row_index + 1, values))

    if forced_header_row is not None:
        row = forced_header_row
        values = _header_values(raw, row - 1)
        if not values:
            raise ValueError(f"{row}행에서 헤더 값을 찾을 수 없습니다.")
        headers = [display_header(value) for value in values]
        return BaseInspection(
            row,
            headers,
            recommended_keys=infer_key_headers(raw, row, headers),
        )

    if not candidates:
        raise ValueError("1행부터 5행 사이에서 헤더 후보를 찾을 수 없습니다.")
    candidates.sort(reverse=True, key=lambda item: item[0])
    best = candidates[0]
    warning = ""
    if len(candidates) > 1 and abs(best[0] - candidates[1][0]) < 5:
        warning = "헤더 후보 점수가 비슷합니다. 헤더 행을 직접 확인하십시오."
    headers = [display_header(value) for value in best[2]]
    return BaseInspection(
        best[1],
        headers,
        warning,
        infer_key_headers(raw, best[1], headers),
    )


def load_sheet(
    path: Path,
    header_row: int,
    canonical_headers: list[str] | None = None,
    sparse_data_rows: bool = False,
) -> SheetData:
    scan = (
        _scan_first_worksheet(path)
        if path.suffix.lower() in {".xlsx", ".xlsm"}
        else None
    )
    use_sparse_rows = bool(
        sparse_data_rows
        and scan is not None
        and _is_sparse_row_candidate(scan, header_row)
    )
    source_row_numbers = None
    if use_sparse_rows:
        try:
            raw, sheet_name = _read_sparse_ooxml_sheet_with_name(path, header_row)
            source_row_numbers = tuple(raw.index[header_row:])
        except Exception:
            # 특수한 OOXML 구조를 만나면 속도보다 기존 결과 보존을 우선한다.
            raw, sheet_name = _read_raw_sheet_with_name(path)
    else:
        raw, sheet_name = _read_raw_sheet_with_name(path)
    if raw.empty or len(raw.index) < header_row:
        raise ValueError(f"첫 번째 시트의 {header_row}행을 헤더로 읽을 수 없습니다.")
    header_values = raw.iloc[header_row - 1].tolist()
    last_named_header = -1
    for index, value in enumerate(header_values):
        if not is_blank(value):
            last_named_header = index

    data_slice = raw.iloc[header_row:]
    data_has_value: list[bool] = [
        bool(active_row_mask(data_slice.iloc[:, [column_index]]).any())
        for column_index in range(len(raw.columns))
    ]

    last_data_column = max(
        (index for index, has_value in enumerate(data_has_value) if has_value),
        default=-1,
    )
    width = max(last_named_header, last_data_column) + 1
    raw_headers = header_values[:width]
    headers = [display_header(value) for value in raw_headers]
    normalized_headers = [normalized_text(value) for value in raw_headers]
    if width == 0:
        raise ValueError(f"{header_row}행에 헤더가 없습니다.")
    blank_data_header_cells = [
        f"{get_column_letter(index + 1)}{header_row}"
        for index in range(width)
        if is_blank(raw_headers[index])
    ]
    data = raw.iloc[header_row:, :width].copy()
    data.columns = canonical_headers if canonical_headers is not None and len(canonical_headers) == width else headers
    data.reset_index(drop=True, inplace=True)
    title_rows = []
    for row_index in range(header_row - 1):
        values = raw.iloc[row_index, :width].tolist()
        title_rows.append([normalized_text(value) for value in values])
    return SheetData(
        headers, normalized_headers, title_rows, data,
        sheet_name, blank_data_header_cells,
        scan.max_row if scan is not None else len(raw.index), source_row_numbers,
    )


def _merged_cell_ranges(path: Path) -> tuple[str, ...]:
    if path.suffix.lower() != ".xls":
        return _scan_first_worksheet(path).merged_ranges
    if importlib.util.find_spec("python_calamine") is not None:
        from python_calamine import CalamineWorkbook

        with CalamineWorkbook.from_path(path) as workbook:
            sheet = workbook.get_sheet_by_index(0)
            ranges = getattr(sheet, "merged_cell_ranges", None)
            if ranges is not None:
                return tuple(
                    f"{get_column_letter(first_col + 1)}{first_row + 1}:"
                    f"{get_column_letter(last_col + 1)}{last_row + 1}"
                    for (first_row, first_col), (last_row, last_col) in ranges
                )
    with xlsx_compatible_path(path) as converted:
        return _scan_first_worksheet(converted).merged_ranges


def _intersecting_merged_ranges(
    ranges: Iterable[str], first_row: int, last_row: int, last_column: int
) -> Iterator[str]:
    for ref in ranges:
        left, top, _, bottom = range_boundaries(ref)
        if left <= last_column and top <= last_row and bottom >= first_row:
            yield ref


def _merged_cell_issues(
    path: Path,
    sheet: SheetData,
    ranges: Iterable[str],
    first_row: int,
    last_row: int,
    last_column: int,
) -> Iterator[ValidationIssue]:
    for ref in _intersecting_merged_ranges(ranges, first_row, last_row, last_column):
        yield ValidationIssue(
            "오류", path.name, "병합된 셀",
            "헤더 또는 데이터 처리 범위에 병합된 셀이 있습니다.",
            "표시된 범위의 셀 병합을 해제하고 각 셀에 필요한 값을 입력한 뒤 다시 검증하십시오.",
            sheet_name=sheet.sheet_name,
            cell_address=ref,
        )


def _uncached_formula_cells(path: Path, limit: int = 20) -> list[str]:
    if path.suffix.lower() == ".xls":
        return []
    with xlsx_compatible_path(path) as readable:
        scan = _scan_first_worksheet(readable)
    return list(scan.uncached_formula_cells[:limit])


def _duplicate_values(values: list[object]) -> set[object]:
    seen: set[object] = set()
    duplicates: set[object] = set()
    for value in values:
        if value in seen:
            duplicates.add(value)
        seen.add(value)
    return duplicates


def _comparable_title_rows(rows: list[list[str]]) -> list[list[str]]:
    """제목 비교에 의미 없는 각 행 오른쪽 끝의 빈 셀을 제거한다."""
    comparable: list[list[str]] = []
    for row in rows:
        trimmed = list(row)
        while trimmed and not trimmed[-1]:
            trimmed.pop()
        comparable.append(trimmed)
    return comparable


class BaseInspectionWorker(QObject):
    progress = Signal(int, str)
    completed = Signal(object)
    failed = Signal(str)
    finished = Signal()

    def __init__(self, path: Path, forced_header_row: int | None = None):
        super().__init__()
        self.path = path
        self.forced_header_row = forced_header_row
        self._cancel = threading.Event()
        self.was_cancelled = False

    def cancel(self) -> None:
        self._cancel.set()

    @Slot()
    def run(self) -> None:
        try:
            self.progress.emit(0, f"원본 파일 분석: {self.path.name}")
            if self._cancel.is_set():
                raise InterruptedError("사용자가 작업을 취소했습니다.")
            inspection = inspect_base(self.path, self.forced_header_row)
            if self._cancel.is_set():
                raise InterruptedError("사용자가 작업을 취소했습니다.")
            self.progress.emit(100, "원본 파일 분석 완료")
            self.completed.emit(inspection)
        except InterruptedError as exc:
            self.was_cancelled = True
            self.failed.emit(str(exc))
        except Exception as exc:
            self.failed.emit(str(exc))
        finally:
            self.finished.emit()


class ValidationWorker(QObject):
    progress = Signal(int, str)
    completed = Signal(object)
    failed = Signal(str)
    finished = Signal()

    def __init__(
        self,
        mode: str,
        base_path: Path,
        files: list[Path],
        header_row: int,
        key: str | list[str] | tuple[str, ...] | None,
    ):
        super().__init__()
        self.mode = mode
        self.base_path = base_path
        self.files = files
        self.header_row = header_row
        self.key = (key,) if isinstance(key, str) else tuple(key or ())
        self._cancel = threading.Event()
        self.was_cancelled = False

    def cancel(self) -> None:
        self._cancel.set()

    def _check_cancel(self) -> None:
        if self._cancel.is_set():
            raise InterruptedError("사용자가 작업을 취소했습니다.")

    @Slot()
    def run(self) -> None:
        started = time.perf_counter()
        try:
            result = self._validate(started)
            self.completed.emit(result)
        except InterruptedError as exc:
            self.was_cancelled = True
            self.failed.emit(str(exc))
        except Exception as exc:
            self.failed.emit(f"검증 중 예상하지 못한 오류가 발생했습니다.\n{exc}")
        finally:
            self.finished.emit()

    def _validate(self, started: float) -> ValidationResult:
        issues: list[ValidationIssue] = []
        sheets: dict[str, SheetData] = {}
        file_results: dict[str, FileValidation] = {
            str(path.resolve()): FileValidation(path) for path in self.files
        }
        stamps: dict[str, FileStamp] = {}

        self.progress.emit(0, f"원본 파일 검증: {self.base_path.name}")
        self._check_cancel()
        stamps[str(self.base_path.resolve())] = file_stamp(self.base_path)
        base_sheet: SheetData | None = None
        base_ok = True
        try:
            base_sheet = load_sheet(self.base_path, self.header_row)
            base_merges = _merged_cell_ranges(self.base_path)
            output_width = len(base_sheet.headers) + (self.mode == "union")
            base_last_row = self.header_row
            if self.mode == "left":
                base_last_row += len(base_sheet.frame)
            issues.extend(_merged_cell_issues(
                self.base_path, base_sheet, base_merges,
                self.header_row, base_last_row, output_width,
            ))
            base_errors = self._validate_headers(
                self.base_path.name, base_sheet, self.header_row
            )
            issues.extend(base_errors)
            _check_excel_limits(self.header_row, len(base_sheet.frame) if self.mode == "left" else 0, output_width)
            if self.mode == "union" and normalized_text(SOURCE_COLUMN) in base_sheet.normalized_headers:
                issues.append(ValidationIssue("오류", self.base_path.name, "출처 열 충돌",
                                              f"기존 열 {SOURCE_COLUMN}의 이름을 변경하십시오."))
            missing_formula = _uncached_formula_cells(self.base_path)
            if missing_formula:
                issues.append(ValidationIssue(
                    "오류", self.base_path.name, "수식 계산 결과 없음",
                    ", ".join(missing_formula),
                    "Excel에서 수식을 다시 계산하고 저장한 뒤 재시도하십시오.",
                    sheet_name=base_sheet.sheet_name,
                    cell_address=", ".join(missing_formula),
                    expected_value="저장된 수식 계산 결과",
                    actual_value="계산 결과 없음",
                ))
            base_ok = not any(issue.severity == "오류" and issue.file_name == self.base_path.name for issue in issues)
        except Exception as exc:
            base_ok = False
            issues.append(ValidationIssue(
                "오류", self.base_path.name, "원본 파일 읽기", str(exc),
                "파일이 손상되었거나 암호화되었는지 확인한 뒤 다시 시도하십시오.",
                actual_value=str(exc),
            ))

        if not base_ok or base_sheet is None:
            return ValidationResult(
                self.mode, self.base_path, self.header_row, self.key, self.files,
                base_sheet, sheets, file_results, issues, stamps,
                time.perf_counter() - started, False
            )

        base_norm = base_sheet.normalized_headers
        base_headers = base_sheet.headers
        missing_keys = [key for key in self.key if key not in base_headers]
        if self.mode == "left" and (not self.key or missing_keys):
            detail = (
                f"원본 파일에 없는 열: {', '.join(missing_keys)}"
                if missing_keys else "기준 항목을 하나 이상 선택해야 합니다."
            )
            issues.append(ValidationIssue(
                "오류", self.base_path.name, "기준 항목", detail,
                "원본 파일에 존재하는 기준 항목을 하나 이상 선택하십시오.",
                sheet_name=base_sheet.sheet_name,
                expected_value=", ".join(self.key) or "기준 항목 1개 이상",
                actual_value=", ".join(base_headers),
            ))
            base_ok = False

        if self.mode == "left" and not [h for h in base_headers if h not in self.key]:
            issues.append(ValidationIssue("오류", self.base_path.name, "값 열 없음",
                                          "전체 열이 기준 항목입니다. 값을 입력할 열을 하나 이상 남기십시오."))
            base_ok = False

        base_key_set: set[tuple[str, ...]] = set()
        if self.mode == "left" and base_ok:
            raw_keys = [
                normalized_composite_key(row, self.key)
                for _, row in base_sheet.frame.iterrows()
            ]
            blank_count = sum(value is None for value in raw_keys)
            valid_keys = [value for value in raw_keys if value is not None]
            duplicates = _duplicate_values(valid_keys)
            if blank_count:
                issues.append(ValidationIssue(
                    "오류", self.base_path.name, "빈 식별값",
                    f"원본 파일에 빈 식별값이 {blank_count:,}건 있습니다.",
                    "모든 원본 데이터 행의 기준 항목 값을 입력하십시오.",
                    sheet_name=base_sheet.sheet_name,
                    cell_address=f"{self.header_row + 1}행 이후 기준 항목",
                    expected_value="모든 기준 항목 값 입력",
                    actual_value=f"빈 식별값 {blank_count:,}건",
                ))
            if duplicates:
                duplicate_text = "; ".join(
                    display_composite_key(self.key, value)
                    for value in sorted(duplicates)[:10]
                )
                issues.append(ValidationIssue(
                    "오류", self.base_path.name, "중복 식별값",
                    f"중복값 {len(duplicates):,}개: {duplicate_text}",
                    "원본 파일의 기준 항목 값 조합이 고유하도록 수정하십시오.",
                    sheet_name=base_sheet.sheet_name,
                    cell_address=f"{self.header_row + 1}행 이후 기준 항목",
                    expected_value="고유한 식별값",
                    actual_value=duplicate_text,
                ))
            base_key_set = set(valid_keys)
            base_ok = not any(issue.severity == "오류" and issue.file_name == self.base_path.name for issue in issues)

        written_sources: dict[tuple[str, ...], list[Path]] = {}
        total_steps = max(len(self.files), 1)

        def _preload_file(target_path: Path) -> tuple[FileStamp, SheetData]:
            st = file_stamp(target_path)
            sh = load_sheet(
                target_path,
                self.header_row,
                base_headers,
                sparse_data_rows=True,
            )
            return st, sh

        base_key = str(self.base_path.resolve())
        preload_targets = [p for p in self.files if str(p.resolve()) != base_key]
        preloaded: dict[str, tuple[FileStamp | None, SheetData | None, Exception | None]] = {}
        if len(preload_targets) > 1:
            with ThreadPoolExecutor(max_workers=min(4, len(preload_targets))) as pool:
                future_map = {str(p.resolve()): pool.submit(_preload_file, p) for p in preload_targets}
                for kp, fut in future_map.items():
                    try:
                        self._check_cancel()
                    except Exception:
                        for pending in future_map.values():
                            pending.cancel()
                        raise
                    try:
                        st, sh = fut.result()
                        preloaded[kp] = (st, sh, None)
                    except Exception as exc:
                        preloaded[kp] = (None, None, exc)

        for index, path in enumerate(self.files, start=1):
            self._check_cancel()
            self.progress.emit(int((index - 1) / total_steps * 100), f"파일 검증: {path.name}")
            key_path = str(path.resolve())
            result = file_results[key_path]
            try:
                if key_path in preloaded:
                    st, sh, load_exc = preloaded[key_path]
                    if load_exc is not None:
                        raise load_exc
                    assert st is not None and sh is not None
                    stamps[key_path] = st
                    sheet = sh
                else:
                    stamps[key_path] = file_stamp(path)
                    sheet = load_sheet(
                        path,
                        self.header_row,
                        base_headers,
                        sparse_data_rows=True,
                    )
                sheets[key_path] = sheet
                result.row_count = int(active_row_mask(sheet.frame).sum())
                result.issues.extend(_merged_cell_issues(
                    path, sheet, _merged_cell_ranges(path), self.header_row,
                    sheet.source_max_row, max(len(sheet.headers), len(base_headers)),
                ))
                result.issues.extend(self._compare_structure(path.name, base_sheet, sheet))
                missing_formula = _uncached_formula_cells(path)
                if missing_formula:
                    result.issues.append(ValidationIssue(
                        "오류", path.name, "수식 계산 결과 없음",
                        ", ".join(missing_formula),
                        "Excel에서 수식을 다시 계산하고 저장한 뒤 재시도하십시오.",
                        sheet_name=sheet.sheet_name,
                        cell_address=", ".join(missing_formula),
                        expected_value="저장된 수식 계산 결과",
                        actual_value="계산 결과 없음",
                    ))

                if self.mode == "left" and not result.has_error:
                    self._validate_left_file(
                        path, sheet, base_sheet, base_headers, base_key_set,
                        result, written_sources
                    )
            except InterruptedError:
                raise
            except Exception as exc:
                result.issues.append(ValidationIssue(
                    "오류", path.name, "파일 읽기", str(exc),
                    "파일이 손상되었거나 암호화되었는지 확인한 뒤 다시 시도하십시오.",
                    actual_value=str(exc),
                ))

            issues.extend(result.issues)
            if result.has_error:
                result.status = f"오류 {sum(i.severity == '오류' for i in result.issues)}건"
            elif result.has_warning:
                result.status = f"정상(경고 {sum(i.severity == '경고' for i in result.issues)}건)"
            else:
                result.status = "정상"

        if self.mode == "left":
            conflicts = {key: paths for key, paths in written_sources.items() if len(paths) > 1}
            if conflicts:
                adjacency: dict[Path, set[Path]] = {}
                for paths in conflicts.values():
                    unique_paths = list(dict.fromkeys(paths))
                    for path in unique_paths:
                        adjacency.setdefault(path, set()).update(
                            other for other in unique_paths if other != path
                        )

                remaining = set(adjacency)
                while remaining:
                    start = min(remaining, key=lambda path: path.name.casefold())
                    component: set[Path] = set()
                    pending = [start]
                    while pending:
                        path = pending.pop()
                        if path in component:
                            continue
                        component.add(path)
                        pending.extend(adjacency.get(path, ()))
                    remaining.difference_update(component)

                    component_conflicts = {
                        key_value: [path for path in paths if path in component]
                        for key_value, paths in conflicts.items()
                        if len([path for path in paths if path in component]) > 1
                    }
                    conflict_counts = {
                        path: sum(
                            path in paths for paths in component_conflicts.values()
                        )
                        for path in component
                    }
                    primary = min(
                        component,
                        key=lambda path: (
                            -conflict_counts[path],
                            -len(adjacency.get(path, ())),
                            path.name.casefold(),
                        ),
                    )
                    all_keys = sorted(component_conflicts)
                    key_label = " + ".join(self.key)

                    def display_key(key_value: tuple[str, ...]) -> str:
                        if len(self.key) == 1:
                            return key_value[0]
                        return display_composite_key(self.key, key_value)

                    def display_key_list(key_values: list[tuple[str, ...]]) -> str:
                        shown = ", ".join(display_key(value) for value in key_values[:10])
                        if len(key_values) > 10:
                            shown += f" 외 {len(key_values) - 10:,}건"
                        return shown

                    duplicate_files = sorted(
                        (path.name for path in component), key=str.casefold
                    )
                    detail_lines = [
                        f"중복된 값 : {display_key_list(all_keys)}",
                        "",
                        f"중복된 파일 : {', '.join(duplicate_files)}",
                    ]

                    issue = ValidationIssue(
                        "오류",
                        primary.name,
                        f"제출 파일 간 기준 항목 중복({key_label})",
                        "\n".join(detail_lines),
                        f"중복된 파일들을 서로 확인하여 {key_label}로 중복된 값이 없도록 "
                        "정리한 후 파일검증을 다시 실행하십시오.",
                    )
                    issues.append(issue)
                    for path in component:
                        result = file_results[str(path.resolve())]
                        result.issues.append(issue)
                        result.status = (
                            f"오류 {sum(i.severity == '오류' for i in result.issues)}건"
                        )

        if self.mode == "union" and base_merges:
            # Only accepted files contribute rows to the vertically stacked result.
            output_last_row = self.header_row + sum(
                result.row_count for result in file_results.values() if not result.has_error
            )
            if output_last_row > self.header_row:
                merge_issues = list(_merged_cell_issues(
                    self.base_path, base_sheet, base_merges,
                    self.header_row + 1, output_last_row, output_width,
                ))
                issues.extend(merge_issues)
                base_ok = not merge_issues

        try:
            rows = (sum(int(item.row_count) for item in file_results.values()
                        if not item.has_error and isinstance(item.row_count, int))
                    if self.mode == "union" else len(base_sheet.frame))
            _check_excel_limits(self.header_row, rows, output_width)
        except ValueError as exc:
            issues.append(ValidationIssue("오류", self.base_path.name, "Excel 한계", str(exc)))
            base_ok = False
        if any(file_stamp(Path(path)) != stamp for path, stamp in stamps.items()):
            raise ValueError("검증 중 파일이 변경되었습니다. 다시 검증하십시오.")
        self.progress.emit(100, "검증 완료")
        return ValidationResult(
            self.mode, self.base_path, self.header_row, self.key, self.files,
            base_sheet, sheets, file_results, issues, stamps,
            time.perf_counter() - started, base_ok
        )

    @staticmethod
    def _validate_headers(
        file_name: str, sheet: SheetData, header_row: int
    ) -> list[ValidationIssue]:
        issues: list[ValidationIssue] = []
        duplicates = _duplicate_values([value for value in sheet.normalized_headers if value])
        blank_cells = sorted(set(sheet.blank_data_header_cells) | {
            f"{get_column_letter(i + 1)}{header_row}"
            for i, header in enumerate(sheet.normalized_headers) if not header
        }, key=coordinate_to_tuple)
        if blank_cells:
            issues.append(ValidationIssue(
                "오류", file_name, "빈 헤더",
                "처리 범위에 이름이 없는 헤더가 있습니다: "
                + ", ".join(blank_cells),
                "해당 열에 헤더 이름을 입력하거나 데이터를 제거하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=", ".join(blank_cells),
                expected_value="비어 있지 않은 헤더 이름",
                actual_value="빈 값",
            ))
        if duplicates:
            duplicate_cells = [
                f"{get_column_letter(index + 1)}"
                for index, value in enumerate(sheet.normalized_headers)
                if value in duplicates
            ]
            issues.append(ValidationIssue(
                "오류", file_name, "중복 헤더", ", ".join(sorted(duplicates)),
                "중복되지 않도록 헤더 이름을 수정하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=", ".join(
                    f"{column}{header_row}" for column in duplicate_cells
                ),
                expected_value="고유한 헤더 이름",
                actual_value=", ".join(sorted(duplicates)),
            ))
        return issues

    def _compare_structure(self, file_name: str, base: SheetData, submitted: SheetData) -> list[ValidationIssue]:
        issues = self._validate_headers(file_name, submitted, self.header_row)
        if submitted.normalized_headers != base.normalized_headers:
            base_set = set(base.normalized_headers)
            submitted_set = set(submitted.normalized_headers)
            missing = [base.headers[index] for index, value in enumerate(base.normalized_headers) if value not in submitted_set]
            extra = [
                submitted.headers[index]
                for index, value in enumerate(submitted.normalized_headers)
                if value and value not in base_set
            ]
            if missing:
                issues.append(ValidationIssue(
                    "오류",
                    file_name,
                    "열 누락",
                    f"검사한 헤더 행: {self.header_row}행 | 누락된 열: {', '.join(missing)}",
                    "원본 파일과 동일한 열을 추가하십시오.",
                    sheet_name=submitted.sheet_name,
                    cell_address=f"{self.header_row}행",
                    expected_value=", ".join(base.headers),
                    actual_value=", ".join(submitted.headers),
                ))
            if extra:
                extra_cells = [
                    f"{get_column_letter(index + 1)}{self.header_row}={submitted.headers[index]}"
                    for index, value in enumerate(submitted.normalized_headers)
                    if value and value not in base_set
                ]
                issues.append(ValidationIssue(
                    "오류",
                    file_name,
                    "추가 열",
                    f"원본 파일에 없는 열: {', '.join(extra_cells)}",
                    "원본 파일에 없는 열을 제거하십시오.",
                    sheet_name=submitted.sheet_name,
                    cell_address=", ".join(
                        cell.split("=", 1)[0] for cell in extra_cells
                    ),
                    expected_value=", ".join(base.headers),
                    actual_value=", ".join(submitted.headers),
                ))
            if not missing and not extra and not issues and not _duplicate_values(base.normalized_headers):
                issues.append(ValidationIssue(
                    "오류", file_name, "열 순서 불일치",
                    f"기준: {', '.join(base.headers)} / 제출: {', '.join(submitted.headers)}",
                    "원본 파일과 동일한 열 순서로 수정하십시오.",
                    sheet_name=submitted.sheet_name,
                    cell_address=f"{self.header_row}행",
                    expected_value=", ".join(base.headers),
                    actual_value=", ".join(submitted.headers),
                ))
        if _comparable_title_rows(submitted.title_rows) != _comparable_title_rows(base.title_rows):
            title_end_row = self.header_row - 1
            title_range = "없음" if title_end_row < 1 else (
                "1행" if title_end_row == 1 else f"1~{title_end_row}행"
            )
            issues.append(ValidationIssue(
                "경고",
                file_name,
                "제목 영역 차이",
                f"원본 파일과 제출 파일의 제목 영역({title_range}) 셀 내용이 다릅니다.",
                "제목 내용을 확인하십시오. 헤더와 데이터 구조가 정상이면 병합할 수 있습니다.",
                sheet_name=submitted.sheet_name,
                cell_address=title_range,
                expected_value=str(_comparable_title_rows(base.title_rows)),
                actual_value=str(_comparable_title_rows(submitted.title_rows)),
            ))
        return issues

    def _validate_left_file(
        self,
        path: Path,
        sheet: SheetData,
        base_sheet: SheetData,
        base_headers: list[str],
        base_key_set: set[tuple[str, ...]],
        result: FileValidation,
        written_sources: dict[tuple[str, ...], list[Path]],
    ) -> None:
        missing_keys = [key for key in self.key if key not in sheet.frame.columns]
        if missing_keys:
            result.issues.append(ValidationIssue(
                "오류", path.name, "기준 항목",
                f"기준 항목 열이 없습니다: {', '.join(missing_keys)}",
                "선택한 기준 항목 열을 제출 파일에 추가하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=f"{self.header_row}행",
                expected_value=", ".join(self.key),
                actual_value=", ".join(sheet.headers),
            ))
            return
        value_columns = [column for column in base_headers if column not in self.key]
        active = sheet.frame.loc[active_row_mask(sheet.frame, value_columns)]
        active_keys = [
            normalized_composite_key(row, self.key)
            for _, row in active.iterrows()
        ]
        blank_count = sum(value is None for value in active_keys)
        valid_keys = [value for value in active_keys if value is not None]
        duplicates = _duplicate_values(valid_keys)
        unknown = sorted({value for value in valid_keys if value not in base_key_set})
        base_index = {
            key_value: index
            for index, row in base_sheet.frame.iterrows()
            if (key_value := normalized_composite_key(row, self.key)) is not None
        }
        changed_cells: list[str] = []
        for _, submitted_row in active.iterrows():
            key_value = normalized_composite_key(submitted_row, self.key)
            target_index = base_index.get(key_value)
            if target_index is None:
                continue
            for column in value_columns:
                submitted_value = submitted_row[column]
                base_value = base_sheet.frame.at[target_index, column]
                if is_blank(submitted_value) or is_blank(base_value):
                    continue
                if not _same_cell_value(submitted_value, base_value):
                    changed_cells.append(
                        f"{display_composite_key(self.key, key_value)}/{column}: "
                        f"{base_value} -> {submitted_value}"
                    )
        if blank_count:
            result.issues.append(ValidationIssue(
                "오류", path.name, "작성 행의 빈 식별값", f"{blank_count:,}건",
                "작성한 행의 모든 기준 항목 값을 입력하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=f"{self.header_row + 1}행 이후 기준 항목",
                expected_value="모든 기준 항목 값 입력",
                actual_value=f"빈 식별값 {blank_count:,}건",
            ))
        if duplicates:
            result.issues.append(ValidationIssue(
                "오류", path.name, "파일 내부 중복 작성",
                "; ".join(
                    display_composite_key(self.key, value)
                    for value in sorted(duplicates)[:10]
                ),
                "한 파일에서 동일한 기준 항목 조합을 한 번만 작성하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=f"{self.header_row + 1}행 이후 기준 항목",
                expected_value="고유한 작성 식별값",
                actual_value="; ".join(
                    display_composite_key(self.key, value)
                    for value in sorted(duplicates)[:10]
                ),
            ))
        if unknown:
            unknown_values = [
                value[0] if len(self.key) == 1
                else display_composite_key(self.key, value)
                for value in unknown[:10]
            ]
            unknown_text = ", ".join(unknown_values)
            if len(unknown) > 10:
                unknown_text += f" 외 {len(unknown) - 10:,}건"
            key_label = " + ".join(self.key)
            result.issues.append(ValidationIssue(
                "오류", path.name, f"원본파일에 없는 기준항목({key_label}) 값 존재",
                f"미존재 기준항목 값 : {unknown_text}\n\n해당 파일 : {path.name}",
                "해당 파일을 확인해서 원본파일에 없는 기준항목 값은 제거한 후 "
                "파일검증을 다시 실행하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=f"{self.header_row + 1}행 이후 기준 항목",
                expected_value="원본 파일에 존재하는 식별값",
                actual_value="; ".join(
                    display_composite_key(self.key, value) for value in unknown[:10]
                ),
            ))
        if changed_cells:
            result.issues.append(ValidationIssue(
                "경고", path.name, "기준값 변경",
                f"{len(changed_cells):,}셀: {'; '.join(changed_cells[:10])}",
                "제출값으로 덮어쓰며 변경 전·후 값을 확인하십시오.",
                sheet_name=sheet.sheet_name,
                cell_address=f"{self.header_row + 1}행 이후 변경 셀",
                expected_value="원본 파일의 기존 값",
                actual_value="; ".join(changed_cells[:10]),
            ))
        if result.has_error:
            return
        for key_value in valid_keys:
            if key_value in base_key_set:
                written_sources.setdefault(key_value, []).append(path)


def _copy_cell_style(source, destination) -> None:
    if source.has_style:
        destination._style = copy(source._style)
    else:
        # Preserve the previous reset behavior when the source has no style.
        if source.number_format:
            destination.number_format = source.number_format
        destination.alignment = copy(source.alignment)
        destination.protection = copy(source.protection)


def _prepare_template(base_path: Path):
    context = xlsx_compatible_path(base_path)
    template_path = context.__enter__()
    try:
        # 편집 모드에서도 data_only는 셀 서식을 유지하고 수식은 저장된 값으로 읽는다.
        workbook = load_workbook(template_path, data_only=True, keep_vba=False)
        return workbook, context
    except Exception:
        context.__exit__(*__import__("sys").exc_info())
        raise


def _clear_data_values(sheet, start_row: int, max_column: int) -> None:
    for (row_index, column_index), cell in list(sheet._cells.items()):
        if (
            row_index >= start_row
            and column_index <= max_column
            and not isinstance(cell, MergedCell)
        ):
            cell.value = None


def _bounded_number_formats(
    path: Path,
    scan: WorksheetScan,
    header_row: int,
    unresolved: list[int],
) -> dict[int, str]:
    """데이터 구간과 서식만 있는 뒷부분의 첫 후보로 열의 표시 형식을 찾는다."""
    filled: dict[int, str] = {}
    blanks: dict[int, str] = {}
    workbook = load_workbook(path, data_only=False, read_only=True, keep_links=False)
    try:
        sheet = workbook.worksheets[0]
        first_column = unresolved[0] + 1
        last_column = unresolved[-1] + 1
        rows = sheet.iter_rows(
            min_row=header_row + 1, max_row=scan.max_row,
            min_col=first_column, max_col=last_column,
        )
        try:
            for row in rows:
                for index in unresolved:
                    cell = row[index + 1 - first_column]
                    if index in filled or cell.number_format in (None, "", "General"):
                        continue
                    if is_blank(cell.value):
                        blanks.setdefault(index, cell.number_format)
                    else:
                        filled[index] = cell.number_format
                if len(filled) == len(unresolved):
                    break
        finally:
            rows.close()

        pending = set(unresolved).difference(filled, blanks)
        for (_, style_id), coordinate in scan.trailing_styles.items():
            row_index, column_index = coordinate_to_tuple(coordinate)
            index = column_index - 1
            if index in pending:
                cell = ReadOnlyCell(sheet, row_index, column_index, None, style_id=int(style_id))
                if cell.number_format not in (None, "", "General"):
                    blanks[index] = cell.number_format
                    pending.remove(index)
            if not pending:
                break
        return blanks | filled
    finally:
        workbook.close()


def _source_column_number_formats(
    source_paths: list[Path] | None,
    header_row: int,
    column_count: int,
) -> list[str | None]:
    """제출 파일에서 열별로 실제 데이터에 사용된 명시적 표시 형식을 찾는다."""
    formats: list[str | None] = [None] * column_count
    if not source_paths or column_count <= 0:
        return formats

    for path in source_paths:
        unresolved = [index for index, value in enumerate(formats) if value is None]
        if not unresolved:
            break
        if path.suffix.lower() in {".xlsx", ".xlsm"}:
            scan = _scan_first_worksheet(path)
            if (
                scan.has_large_xml_with_small_data_range
                and scan.max_row >= header_row
                and all(range_boundaries(ref)[3] <= header_row for ref in scan.merged_ranges)
            ):
                for index, number_format in _bounded_number_formats(
                    path, scan, header_row, unresolved
                ).items():
                    formats[index] = number_format
                continue
        with xlsx_compatible_path(path) as readable:
            source_book = load_workbook(
                readable, data_only=False, read_only=False, keep_links=False
            )
            try:
                source_sheet = source_book.worksheets[0]
                data_start = header_row + 1
                cells_by_column: dict[int, list[object]] = {}
                for (row_index, column_index), cell in source_sheet._cells.items():
                    if row_index >= data_start and column_index <= column_count:
                        cells_by_column.setdefault(column_index, []).append(cell)
                for column_offset in unresolved:
                    column_index = column_offset + 1
                    formatted_blank: str | None = None
                    cells = sorted(
                        cells_by_column.get(column_index, []),
                        key=lambda cell: cell.row,
                    )
                    for cell in cells:
                        number_format = cell.number_format
                        if not number_format or number_format == "General":
                            continue
                        if formatted_blank is None:
                            formatted_blank = number_format
                        if not is_blank(cell.value):
                            formats[column_offset] = number_format
                            break
                    if formats[column_offset] is None and formatted_blank is not None:
                        formats[column_offset] = formatted_blank
            finally:
                source_book.close()
    return formats


@lru_cache(maxsize=32)
def _cell_number_formats_cached(path: str, stamp: FileStamp) -> dict[tuple[int, int], str]:
    # Reading only styles.xml avoids loading the potentially huge sharedStrings
    # table. Use openpyxl's own normalization for custom and built-in formats.
    with xlsx_compatible_path(Path(path)) as readable:
        with zipfile.ZipFile(readable) as archive:
            try:
                style_xml = archive.read("xl/styles.xml")
            except KeyError:
                return {}
            style_root = ElementTree.fromstring(style_xml)
            ns = f"{{{_SPREADSHEET_NS}}}"
            declared_formats = {
                int(node.attrib["numFmtId"])
                for node in style_root.findall(f"{ns}numFmts/{ns}numFmt")
            }
            # Check original IDs before openpyxl rebases custom IDs to 164+:
            # a dangling ID must not alias a valid format after normalization.
            dangling_styles = {
                index for index, node in enumerate(style_root.findall(f"{ns}cellXfs/{ns}xf"))
                if (number_id := int(node.get("numFmtId", "0"))) >= BUILTIN_FORMATS_MAX_SIZE
                and number_id not in declared_formats
            }
            stylesheet = Stylesheet.from_tree(style_root)
            by_style = {}
            for style_id, style in enumerate(stylesheet.cell_styles):
                number_id = style.numFmtId
                custom_index = number_id - BUILTIN_FORMATS_MAX_SIZE
                if style_id in dangling_styles:
                    number_format = "General"
                elif number_id < BUILTIN_FORMATS_MAX_SIZE:
                    number_format = BUILTIN_FORMATS.get(number_id, "General")
                elif 0 <= custom_index < len(stylesheet.number_formats):
                    number_format = stylesheet.number_formats[custom_index]
                else:
                    number_format = "General"
                if number_format != "General":
                    by_style[style_id] = number_format
            if not by_style:
                return {}
            scan = _scan_first_worksheet(readable)
            formats = {}
            cell_tag = f"{_SPREADSHEET_NS}}}c"
            parser = expat.ParserCreate(namespace_separator="}")

            def start(tag, attrs):
                if tag != cell_tag or not attrs.get("s"):
                    return
                number_format = by_style.get(int(attrs["s"]))
                # Do not parse coordinates for the common General style.
                coordinate = attrs.get("r")
                if number_format is None or not coordinate:
                    # Do not guess where an unaddressed cell's style belongs.
                    return
                row, column = coordinate_to_tuple(coordinate)
                if row > scan.max_row or (not scan.fast_scanned and column > scan.max_column):
                    return
                formats[row, column] = number_format

            parser.StartElementHandler = start
            try:
                with archive.open(_first_worksheet_part(archive)) as xml:
                    while chunk := xml.read(256 * 1024):
                        parser.Parse(chunk, False)
                    parser.Parse(b"", True)
            finally:
                parser.StartElementHandler = None
            return formats


def _cell_number_formats(path: Path):
    return _cell_number_formats_cached(str(path.resolve()), file_stamp(path))


def _left_date_number_formats(sheet, sources):
    formats = {}
    source_formats = {}
    for (row, column), (path, source_row) in sources.items():
        if sheet.cell(row, column).number_format not in (None, "", "General"):
            continue
        try:
            if path not in source_formats:
                source_formats[path] = _cell_number_formats(path)
            number_format = source_formats[path].get((source_row, column), "General")
            if number_format and is_date_format(number_format):
                formats[row, column] = number_format
        except RuntimeError:
            if path.suffix.lower() != ".xls":
                raise
    return formats


def _write_frame_to_template(
    base_path: Path,
    output_path: Path,
    frame: pd.DataFrame,
    header_row: int,
    union_mode: bool,
    cancel: threading.Event,
    progress_callback,
    format_source_paths: list[Path] | None = None,
    left_date_sources: dict[tuple[int, int], tuple[Path, int]] | None = None,
    freshness_check=None,
) -> None:
    _check_cancel(cancel)
    _check_excel_limits(header_row, len(frame), len(frame.columns))
    if union_mode and (list(frame.columns).count(SOURCE_COLUMN) != 1 or frame.columns[-1] != SOURCE_COLUMN):
        raise ValueError("출처파일명 열 구조가 올바르지 않습니다.")
    workbook, context = _prepare_template(base_path)
    try:
        sheet = workbook.worksheets[0]
        conflict = next(_intersecting_merged_ranges(
            (merged.coord for merged in sheet.merged_cells.ranges),
            header_row, header_row + len(frame), len(frame.columns),
        ), None)
        if conflict:
            raise ValueError(
                f"{base_path.name} / {sheet.title} / {conflict} 셀 병합을 해제한 뒤 다시 검증하십시오."
            )
        data_start = header_row + 1
        original_max_row = max(sheet.max_row, data_start)
        original_max_col = max(sheet.max_column, len(frame.columns))
        template_data_columns = len(frame.columns) - (1 if union_mode else 0)
        if template_data_columns < 1:
            raise ValueError("데이터 열이 없습니다.")
        style_rows = max(min(original_max_row - data_start + 1, 2), 1)
        union_sources = frame.attrs.get("union_sources", [])
        if union_mode and len(union_sources) != len(frame):
            raise ValueError("셀별 서식을 보존할 원본 행 정보가 없습니다. 병합 데이터를 다시 구성하십시오.")
        source_formats = {}
        if union_mode:
            for path in dict.fromkeys(path for path, _ in union_sources):
                _check_cancel(cancel)
                source_formats[path] = _cell_number_formats(path)

        left_date_formats = _left_date_number_formats(sheet, left_date_sources or {})
        pattern_styles = []
        pattern_heights = []
        if union_mode:
            for pattern_row in range(data_start, data_start + style_rows):
                styles = []
                for column in range(1, template_data_columns + 1):
                    cell = sheet.cell(pattern_row, column)
                    styles.append((copy(cell._style) if cell.has_style else None,
                                   copy(cell.alignment), copy(cell.protection)))
                pattern_styles.append(styles)
                pattern_heights.append(sheet.row_dimensions[pattern_row].height)

        for column_index, header in enumerate(frame.columns, start=1):
            header_cell = sheet.cell(header_row, column_index)
            if header_cell.value != header:
                source_header = sheet.cell(header_row, max(1, column_index - 1))
                _copy_cell_style(source_header, header_cell)
            header_cell.value = header
            if isinstance(header, str):
                header_cell.data_type = "s"

        final_row = data_start + len(frame) - 1
        cleanup_start = max(final_row + 1, data_start)
        cleanup_columns = max(original_max_col, len(frame.columns))
        for (row_index, column_index), cell in sheet._cells.items():
            if (
                (row_index >= cleanup_start or (
                    union_mode and row_index >= data_start and column_index > len(frame.columns)
                ))
                and column_index <= cleanup_columns
                and not isinstance(cell, MergedCell)
            ):
                cell.value = None

        # These styles belong only to this write. Non-date values never mutate
        # them; dates receive a private copy before openpyxl's automatic format.
        union_style_cache = {}
        number_format_ids = {"General": 0}
        cell_at = sheet.cell
        total = max(len(frame), 1)
        last_progress = -1
        last_progress_time = time.monotonic()
        for offset, row in enumerate(frame.itertuples(index=False, name=None)):
            if cancel.is_set():
                raise InterruptedError("사용자가 작업을 취소했습니다.")
            target_row = data_start + offset
            pattern_index = offset % style_rows
            pattern_row = data_start + pattern_index
            if union_mode:
                row_formats = source_formats[union_sources[offset][0]]
                source_row = union_sources[offset][1]
                height = pattern_heights[pattern_index]
                if target_row != pattern_row and height is not None:
                    sheet.row_dimensions[target_row].height = height
            for column_index, value in enumerate(row, start=1):
                target = cell_at(target_row, column_index)
                converted_value = excel_value(value)
                if union_mode:
                    source_column = min(column_index, template_data_columns)
                    style, alignment, protection = pattern_styles[pattern_index][source_column - 1]
                    copy_style = target_row != pattern_row or column_index > template_data_columns
                    if column_index <= template_data_columns:
                        number_format = row_formats.get((source_row, column_index), "General")
                        number_id = number_format_ids.get(number_format)
                        if number_id is None:
                            number_id = BUILTIN_FORMATS_REVERSE.get(number_format)
                            if number_id is None:
                                number_id = workbook._number_formats.add(number_format) + BUILTIN_FORMATS_MAX_SIZE
                            number_format_ids[number_format] = number_id
                    else:
                        number_id = style.numFmtId if style is not None else 0
                    if copy_style and (style is not None or not target.has_style):
                        style_key = (pattern_index, source_column, number_id)
                        final_style = union_style_cache.get(style_key)
                        if final_style is None:
                            final_style = copy(style) if style is not None else StyleArray()
                            final_style.numFmtId = number_id
                            union_style_cache[style_key] = final_style
                        target._style = copy(final_style) if isinstance(converted_value, date) else final_style
                    else:
                        # Preserve font/fill/border on existing destinations when
                        # the pattern is unstyled, matching _copy_cell_style.
                        if copy_style:
                            target.alignment = alignment
                            target.protection = protection
                        if target._style is None:
                            if number_id:
                                target._style = StyleArray()
                                target._style.numFmtId = number_id
                        else:
                            target._style.numFmtId = number_id
                original_number_format = (target.number_format or "General") if not union_mode else None
                target.value = converted_value
                if isinstance(value, str) and target.value is not None:
                    target.data_type = "e" if isinstance(value, ExcelCellError) else "s"
                if original_number_format is not None:
                    date_format = left_date_formats.get((target_row, column_index))
                    if date_format is not None:
                        target.number_format = date_format
                    elif original_number_format != "General" or not isinstance(value, date):
                        target.number_format = original_number_format
            value = int((offset + 1) / total * 85)
            now = time.monotonic()
            if offset + 1 == len(frame) or (value != last_progress and now - last_progress_time >= 0.1):
                progress_callback(value, f"결과 작성 {offset + 1:,}/{len(frame):,}행")
                last_progress, last_progress_time = value, now

        if sheet.auto_filter.ref:
            last_col = get_column_letter(len(frame.columns))
            sheet.auto_filter.ref = f"A{header_row}:{last_col}{max(final_row, header_row)}"

        output_path.parent.mkdir(parents=True, exist_ok=True)
        handle, temporary_name = tempfile.mkstemp(
            prefix=f".{output_path.stem}_", suffix=".xlsx", dir=output_path.parent
        )
        os.close(handle)
        temporary_path = Path(temporary_name)
        try:
            progress_callback(90, "임시 결과 파일 저장")
            workbook.save(temporary_path)
            with zipfile.ZipFile(temporary_path, "r") as archive:
                corrupt = archive.testzip()
                if corrupt:
                    raise RuntimeError(f"생성된 Excel 파일이 손상되었습니다: {corrupt}")
            check_book = load_workbook(temporary_path, read_only=True, data_only=True)
            check_book.close()
            if cancel.is_set():
                raise InterruptedError("사용자가 작업을 취소했습니다.")
            if freshness_check is not None and not freshness_check():
                raise ValueError("병합 중 파일이 변경되었습니다. 다시 검증하십시오.")
            progress_callback(96, "결과 파일 교체")
            os.replace(temporary_path, output_path)
        finally:
            if temporary_path.exists():
                temporary_path.unlink(missing_ok=True)
    finally:
        workbook.close()
        context.__exit__(None, None, None)


def _build_union(result: ValidationResult, paths: list[Path], cancel: threading.Event | None = None) -> pd.DataFrame:
    if any(normalized_text(h) == normalized_text(SOURCE_COLUMN) for h in result.base_sheet.headers):
        raise ValueError(f"기존 열과 {SOURCE_COLUMN} 열이 충돌합니다.")
    frames = []
    sources = []
    count = 0
    for path in paths:
        _check_cancel(cancel)
        submission = result.sheets[str(path.resolve())]
        if any(normalized_text(h) == normalized_text(SOURCE_COLUMN) for h in submission.headers):
            raise ValueError(f"기존 열과 {SOURCE_COLUMN} 열이 충돌합니다.")
        active = submission.frame.loc[active_row_mask(submission.frame)].copy()
        for offset, index in enumerate(active.index):
            if offset % 256 == 0:
                _check_cancel(cancel)
            source_row = (submission.source_row_numbers[index] if submission.source_row_numbers is not None
                          else index + result.header_row + 1)
            sources.append((path, source_row))
        count += len(active)
        _check_excel_limits(result.header_row, count, len(result.base_sheet.headers) + 1)
        active[SOURCE_COLUMN] = path.name
        frames.append(active)
    frame = (pd.concat(frames, ignore_index=True) if frames
             else pd.DataFrame(columns=list(result.base_sheet.headers) + [SOURCE_COLUMN]))
    frame.attrs["union_sources"] = sources
    return frame


def _build_left(
    result: ValidationResult,
    paths: list[Path],
    date_sources: dict[tuple[int, int], tuple[Path, int]] | None = None,
    cancel: threading.Event | None = None,
) -> tuple[pd.DataFrame, int]:
    _check_cancel(cancel)
    _check_excel_limits(result.header_row, len(result.base_sheet.frame), len(result.base_sheet.headers))
    base = result.base_sheet.frame.copy()
    keys = result.key
    value_columns = [column for column in base.columns if column not in keys]
    if not value_columns:
        raise ValueError("값 열이 없습니다. 기준 항목을 줄이십시오.")
    column_numbers = {column: index for index, column in enumerate(base.columns, 1)}
    data_start = result.header_row + 1
    key_to_index = {}
    key_rows = base.loc[:, list(keys)].itertuples(index=False, name=None)
    for offset, (index, row) in enumerate(zip(base.index, key_rows)):
        if offset % 256 == 0:
            _check_cancel(cancel)
        normalized = tuple(normalized_key(value) for value in row)
        if all(value is not None for value in normalized):
            key_to_index[normalized] = index
    change_count = 0
    for path in paths:
        _check_cancel(cancel)
        submission = result.sheets[str(path.resolve())]
        submitted = submission.frame
        active = submitted.loc[active_row_mask(submitted, value_columns)]
        key_positions = [active.columns.get_loc(key) for key in keys]
        value_positions = [(column, active.columns.get_loc(column)) for column in value_columns]
        for offset, (source_index, row) in enumerate(zip(active.index, active.itertuples(index=False, name=None))):
            if offset % 256 == 0:
                _check_cancel(cancel)
            key_value = tuple(normalized_key(row[position]) for position in key_positions)
            target_index = key_to_index.get(key_value)
            if target_index is None:
                continue
            for column, position in value_positions:
                value = row[position]
                if is_blank(value):
                    continue
                old_value = base.at[target_index, column]
                if not is_blank(old_value) and (
                    not _same_cell_value(old_value, value)
                ):
                    change_count += 1
                base.at[target_index, column] = value
                if date_sources is not None:
                    destination = (target_index + data_start, column_numbers[column])
                    if isinstance(value, date):
                        source_rows = submission.source_row_numbers
                        source_row = source_rows[source_index] if source_rows is not None else source_index + data_start
                        date_sources[destination] = (path, source_row)
                    else:
                        date_sources.pop(destination, None)
    return base, change_count


def validation_files_current(result: ValidationResult) -> bool:
    required = {str(p.resolve()) for p in [result.base_path, *result.files]}
    if not required.issubset(result.stamps):
        return False
    try:
        return all(file_stamp(Path(path)) == stamp for path, stamp in result.stamps.items())
    except OSError:
        return False


class MergeWorker(QObject):
    progress = Signal(int, str)
    completed = Signal(object)
    failed = Signal(str)
    finished = Signal()

    def __init__(self, result: ValidationResult, paths: list[Path], output_path: Path):
        super().__init__()
        self.result = result
        self.paths = paths
        self.output_path = output_path
        self._cancel = threading.Event()
        self.was_cancelled = False

    def cancel(self) -> None:
        self._cancel.set()

    @Slot()
    def run(self) -> None:
        started = time.perf_counter()
        try:
            if not self.result.base_ok or any(
                self.result.file_results[str(path.resolve())].has_error for path in self.paths
            ):
                raise ValueError("검증 오류를 확인한 뒤 다시 시도하십시오.")
            _check_cancel(self._cancel)
            if not validation_files_current(self.result):
                raise ValueError("검증 후 파일이 변경되었습니다. 다시 검증하십시오.")
            self.progress.emit(0, "병합 데이터 구성")
            date_sources: dict[tuple[int, int], tuple[Path, int]] = {}
            if self.result.mode == "union":
                frame = _build_union(self.result, self.paths, self._cancel)
                changes = 0
            else:
                frame, changes = _build_left(self.result, self.paths, date_sources, self._cancel)
            if self._cancel.is_set():
                raise InterruptedError("사용자가 작업을 취소했습니다.")
            _write_frame_to_template(
                self.result.base_path,
                self.output_path,
                frame,
                self.result.header_row,
                self.result.mode == "union",
                self._cancel,
                self.progress.emit,
                format_source_paths=self.paths,
                left_date_sources=date_sources,
                freshness_check=lambda: validation_files_current(self.result),
            )
            self.progress.emit(100, "병합 완료")
            self.completed.emit(MergeSummary(
                self.output_path, len(frame), len(self.paths), changes,
                time.perf_counter() - started
            ))
        except InterruptedError as exc:
            self.was_cancelled = True
            self.failed.emit(str(exc))
        except PermissionError:
            self.failed.emit(
                "결과 파일을 교체할 수 없습니다. Excel 등에서 결과 파일을 닫은 후 다시 시도하십시오. "
                "기존 결과 파일은 변경하지 않았습니다."
            )
        except Exception as exc:
            self.failed.emit(f"병합 또는 저장 중 오류가 발생했습니다.\n{exc}")
        finally:
            self.finished.emit()
