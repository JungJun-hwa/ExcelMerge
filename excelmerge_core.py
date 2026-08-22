from __future__ import annotations

import importlib.util
import os
import tempfile
import threading
import time
import zipfile
from contextlib import contextmanager
from copy import copy
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Iterator

import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from PySide6.QtCore import QObject, Signal, Slot


SUPPORTED_SUFFIXES = {".xls", ".xlsx", ".xlsm"}
RESULT_PREFIX = "(취합)"
SOURCE_COLUMN = "출처파일명"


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


def excel_value(value: object) -> object:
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


def active_row_mask(df: pd.DataFrame, columns: list[str]) -> pd.Series:
    if not columns or df.empty:
        return pd.Series(False, index=df.index, dtype=bool)
    values = df.loc[:, columns]
    return values.apply(lambda col: col.map(lambda value: not is_blank(value))).any(axis=1)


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


@dataclass
class BaseInspection:
    detected_header_row: int
    headers: list[str]
    warning: str = ""


@dataclass
class ValidationResult:
    mode: str
    base_path: Path
    header_row: int
    key: str | None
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


def _read_raw_sheet(path: Path, nrows: int | None = None) -> pd.DataFrame:
    suffix = path.suffix.lower()
    has_calamine = importlib.util.find_spec("python_calamine") is not None
    if has_calamine:
        return pd.read_excel(
            path, sheet_name=0, header=None, dtype=object, nrows=nrows, engine="calamine"
        )
    if suffix == ".xls":
        with xlsx_compatible_path(path) as converted:
            return pd.read_excel(
                converted, sheet_name=0, header=None, dtype=object, nrows=nrows,
                engine="openpyxl"
            )
    return pd.read_excel(
        path, sheet_name=0, header=None, dtype=object, nrows=nrows, engine="openpyxl"
    )


def _header_values(raw: pd.DataFrame, row_index: int) -> list[object]:
    if row_index < 0 or row_index >= len(raw.index):
        return []
    values = raw.iloc[row_index].tolist()
    last_nonblank = -1
    for index, value in enumerate(values):
        if not is_blank(value):
            last_nonblank = index
    return values[: last_nonblank + 1]


def inspect_base(path: Path, forced_header_row: int | None = None) -> BaseInspection:
    raw = _read_raw_sheet(path, nrows=5)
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
        return BaseInspection(row, [display_header(value) for value in values])

    if not candidates:
        raise ValueError("1행부터 5행 사이에서 헤더 후보를 찾을 수 없습니다.")
    candidates.sort(reverse=True, key=lambda item: item[0])
    best = candidates[0]
    warning = ""
    if len(candidates) > 1 and abs(best[0] - candidates[1][0]) < 5:
        warning = "헤더 후보 점수가 비슷합니다. 헤더 행을 직접 확인하십시오."
    return BaseInspection(best[1], [display_header(value) for value in best[2]], warning)


def load_sheet(path: Path, header_row: int, canonical_headers: list[str] | None = None) -> SheetData:
    raw = _read_raw_sheet(path)
    if raw.empty or len(raw.index) < header_row:
        raise ValueError(f"첫 번째 시트의 {header_row}행을 헤더로 읽을 수 없습니다.")
    raw_headers = _header_values(raw, header_row - 1)
    headers = [display_header(value) for value in raw_headers]
    normalized_headers = [normalized_text(value) for value in raw_headers]
    width = len(headers)
    if width == 0:
        raise ValueError(f"{header_row}행에 헤더가 없습니다.")
    data = raw.iloc[header_row:, :width].copy()
    data.columns = canonical_headers if canonical_headers is not None and len(canonical_headers) == width else headers
    data.reset_index(drop=True, inplace=True)
    title_rows = []
    for row_index in range(header_row - 1):
        values = raw.iloc[row_index, :width].tolist()
        title_rows.append([normalized_text(value) for value in values])
    return SheetData(headers, normalized_headers, title_rows, data)


def _uncached_formula_cells(path: Path, limit: int = 20) -> list[str]:
    if path.suffix.lower() == ".xls":
        return []
    missing: list[str] = []
    with xlsx_compatible_path(path) as readable:
        formula_book = load_workbook(readable, read_only=True, data_only=False, keep_links=False)
        value_book = load_workbook(readable, read_only=True, data_only=True, keep_links=False)
        try:
            formula_sheet = formula_book.worksheets[0]
            value_sheet = value_book.worksheets[0]
            for formula_row, value_row in zip(formula_sheet.iter_rows(), value_sheet.iter_rows()):
                for formula_cell, value_cell in zip(formula_row, value_row):
                    if formula_cell.data_type == "f" and value_cell.value is None:
                        missing.append(formula_cell.coordinate)
                        if len(missing) >= limit:
                            return missing
        finally:
            formula_book.close()
            value_book.close()
    return missing


def _duplicate_values(values: list[str]) -> set[str]:
    seen: set[str] = set()
    duplicates: set[str] = set()
    for value in values:
        if value in seen:
            duplicates.add(value)
        seen.add(value)
    return duplicates


class ValidationWorker(QObject):
    progress = Signal(int, str)
    completed = Signal(object)
    failed = Signal(str)
    finished = Signal()

    def __init__(self, mode: str, base_path: Path, files: list[Path], header_row: int, key: str | None):
        super().__init__()
        self.mode = mode
        self.base_path = base_path
        self.files = files
        self.header_row = header_row
        self.key = key
        self._cancel = threading.Event()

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

        self.progress.emit(0, f"기준 파일 검증: {self.base_path.name}")
        self._check_cancel()
        stamps[str(self.base_path.resolve())] = file_stamp(self.base_path)
        base_sheet: SheetData | None = None
        base_ok = True
        try:
            base_sheet = load_sheet(self.base_path, self.header_row)
            base_errors = self._validate_headers(self.base_path.name, base_sheet)
            issues.extend(base_errors)
            missing_formula = _uncached_formula_cells(self.base_path)
            if missing_formula:
                issues.append(ValidationIssue(
                    "오류", self.base_path.name, "수식 계산 결과 없음",
                    ", ".join(missing_formula),
                    "Excel에서 수식을 다시 계산하고 저장한 뒤 재시도하십시오."
                ))
            base_ok = not any(issue.severity == "오류" and issue.file_name == self.base_path.name for issue in issues)
        except Exception as exc:
            base_ok = False
            issues.append(ValidationIssue("오류", self.base_path.name, "기준 파일 읽기", str(exc)))

        if not base_ok or base_sheet is None:
            return ValidationResult(
                self.mode, self.base_path, self.header_row, self.key, self.files,
                base_sheet, sheets, file_results, issues, stamps,
                time.perf_counter() - started, False
            )

        base_norm = base_sheet.normalized_headers
        base_headers = base_sheet.headers
        key_index = base_headers.index(self.key) if self.key in base_headers else -1
        if self.mode == "left" and key_index < 0:
            issues.append(ValidationIssue(
                "오류", self.base_path.name, "식별 열", f"'{self.key}' 열이 없습니다."
            ))
            base_ok = False

        base_key_set: set[str] = set()
        if self.mode == "left" and base_ok:
            raw_keys = [normalized_key(value) for value in base_sheet.frame[self.key].tolist()]
            blank_count = sum(value is None for value in raw_keys)
            valid_keys = [value for value in raw_keys if value is not None]
            duplicates = _duplicate_values(valid_keys)
            if blank_count:
                issues.append(ValidationIssue(
                    "오류", self.base_path.name, "빈 식별값",
                    f"기준 파일에 빈 식별값이 {blank_count:,}건 있습니다."
                ))
            if duplicates:
                issues.append(ValidationIssue(
                    "오류", self.base_path.name, "중복 식별값",
                    f"중복값 {len(duplicates):,}개: {', '.join(sorted(duplicates)[:10])}"
                ))
            base_key_set = set(valid_keys)
            base_ok = not any(issue.severity == "오류" and issue.file_name == self.base_path.name for issue in issues)

        written_sources: dict[str, list[Path]] = {}
        total_steps = max(len(self.files), 1)
        for index, path in enumerate(self.files, start=1):
            self._check_cancel()
            self.progress.emit(int((index - 1) / total_steps * 100), f"파일 검증: {path.name}")
            result = file_results[str(path.resolve())]
            try:
                stamps[str(path.resolve())] = file_stamp(path)
                sheet = load_sheet(path, self.header_row, base_headers)
                sheets[str(path.resolve())] = sheet
                result.row_count = len(sheet.frame)
                result.issues.extend(self._compare_structure(path.name, base_sheet, sheet))
                missing_formula = _uncached_formula_cells(path)
                if missing_formula:
                    result.issues.append(ValidationIssue(
                        "오류", path.name, "수식 계산 결과 없음",
                        ", ".join(missing_formula),
                        "Excel에서 수식을 다시 계산하고 저장한 뒤 재시도하십시오."
                    ))

                if self.mode == "left" and not result.has_error:
                    self._validate_left_file(
                        path, sheet, base_sheet, base_headers, base_key_set,
                        result, written_sources
                    )
            except Exception as exc:
                result.issues.append(ValidationIssue("오류", path.name, "파일 읽기", str(exc)))

            issues.extend(result.issues)
            if result.has_error:
                result.status = f"오류 {sum(i.severity == '오류' for i in result.issues)}건"
            elif result.has_warning:
                result.status = f"정상(경고 {sum(i.severity == '경고' for i in result.issues)}건)"
            else:
                result.status = "정상"

        if self.mode == "left":
            conflicts = {key: paths for key, paths in written_sources.items() if len(paths) > 1}
            for key_value, paths in conflicts.items():
                source_names = ", ".join(path.name for path in paths)
                for path in paths:
                    result = file_results[str(path.resolve())]
                    issue = ValidationIssue(
                        "오류", path.name, "중복 작성 식별값",
                        f"{key_value}: {source_names}",
                        "동일 식별값은 하나의 제출 파일에서만 작성하십시오."
                    )
                    result.issues.append(issue)
                    issues.append(issue)
                    result.status = f"오류 {sum(i.severity == '오류' for i in result.issues)}건"

        self.progress.emit(100, "검증 완료")
        return ValidationResult(
            self.mode, self.base_path, self.header_row, self.key, self.files,
            base_sheet, sheets, file_results, issues, stamps,
            time.perf_counter() - started, base_ok
        )

    @staticmethod
    def _validate_headers(file_name: str, sheet: SheetData) -> list[ValidationIssue]:
        issues: list[ValidationIssue] = []
        blanks = [str(index + 1) for index, value in enumerate(sheet.normalized_headers) if not value]
        duplicates = _duplicate_values([value for value in sheet.normalized_headers if value])
        if blanks:
            issues.append(ValidationIssue(
                "오류", file_name, "빈 헤더", f"빈 열 위치: {', '.join(blanks)}"
            ))
        if duplicates:
            issues.append(ValidationIssue(
                "오류", file_name, "중복 헤더", ", ".join(sorted(duplicates))
            ))
        return issues

    def _compare_structure(self, file_name: str, base: SheetData, submitted: SheetData) -> list[ValidationIssue]:
        issues = self._validate_headers(file_name, submitted)
        if submitted.normalized_headers != base.normalized_headers:
            base_set = set(base.normalized_headers)
            submitted_set = set(submitted.normalized_headers)
            missing = [base.headers[index] for index, value in enumerate(base.normalized_headers) if value not in submitted_set]
            extra = [submitted.headers[index] for index, value in enumerate(submitted.normalized_headers) if value not in base_set]
            if missing:
                issues.append(ValidationIssue("오류", file_name, "열 누락", ", ".join(missing)))
            if extra:
                issues.append(ValidationIssue("오류", file_name, "추가 열", ", ".join(extra)))
            if not missing and not extra:
                issues.append(ValidationIssue(
                    "오류", file_name, "열 순서 불일치",
                    f"기준: {', '.join(base.headers)} / 제출: {', '.join(submitted.headers)}"
                ))
        if submitted.title_rows != base.title_rows:
            issues.append(ValidationIssue(
                "경고", file_name, "제목 영역 차이",
                "기준 파일과 제목 영역의 셀 내용이 다릅니다."
            ))
        return issues

    def _validate_left_file(
        self,
        path: Path,
        sheet: SheetData,
        base_sheet: SheetData,
        base_headers: list[str],
        base_key_set: set[str],
        result: FileValidation,
        written_sources: dict[str, list[Path]],
    ) -> None:
        if self.key not in sheet.frame.columns:
            result.issues.append(ValidationIssue(
                "오류", path.name, "식별 열", f"'{self.key}' 열이 없습니다."
            ))
            return
        value_columns = [column for column in base_headers if column != self.key]
        active = sheet.frame.loc[active_row_mask(sheet.frame, value_columns)]
        active_keys = [normalized_key(value) for value in active[self.key].tolist()]
        blank_count = sum(value is None for value in active_keys)
        valid_keys = [value for value in active_keys if value is not None]
        duplicates = _duplicate_values(valid_keys)
        unknown = sorted({value for value in valid_keys if value not in base_key_set})
        base_index = {
            key_value: index
            for index, value in base_sheet.frame[self.key].items()
            if (key_value := normalized_key(value)) is not None
        }
        changed_cells: list[str] = []
        for _, submitted_row in active.iterrows():
            key_value = normalized_key(submitted_row[self.key])
            target_index = base_index.get(key_value)
            if target_index is None:
                continue
            for column in value_columns:
                submitted_value = submitted_row[column]
                base_value = base_sheet.frame.at[target_index, column]
                if is_blank(submitted_value) or is_blank(base_value):
                    continue
                if str(submitted_value) != str(base_value):
                    changed_cells.append(
                        f"{key_value}/{column}: {base_value} -> {submitted_value}"
                    )
        if blank_count:
            result.issues.append(ValidationIssue(
                "오류", path.name, "작성 행의 빈 식별값", f"{blank_count:,}건"
            ))
        if duplicates:
            result.issues.append(ValidationIssue(
                "오류", path.name, "파일 내부 중복 작성",
                ", ".join(sorted(duplicates)[:10])
            ))
        if unknown:
            result.issues.append(ValidationIssue(
                "오류", path.name, "기준에 없는 식별값",
                f"{len(unknown):,}건: {', '.join(unknown[:10])}"
            ))
        if changed_cells:
            result.issues.append(ValidationIssue(
                "경고", path.name, "기준값 변경",
                f"{len(changed_cells):,}셀: {'; '.join(changed_cells[:10])}",
                "제출값으로 덮어쓰며 변경 전·후 값을 확인하십시오."
            ))
        for key_value in valid_keys:
            if key_value in base_key_set:
                written_sources.setdefault(key_value, []).append(path)


def _copy_cell_style(source, destination) -> None:
    if source.has_style:
        destination._style = copy(source._style)
    if source.number_format:
        destination.number_format = source.number_format
    destination.alignment = copy(source.alignment)
    destination.protection = copy(source.protection)


def _replace_formulas_with_cached_values(formula_book, value_book) -> None:
    for sheet_index, formula_sheet in enumerate(formula_book.worksheets):
        if sheet_index >= len(value_book.worksheets):
            break
        value_sheet = value_book.worksheets[sheet_index]
        for row in formula_sheet.iter_rows():
            for cell in row:
                if cell.data_type == "f" and not isinstance(cell, MergedCell):
                    cell.value = value_sheet[cell.coordinate].value


def _prepare_template(base_path: Path):
    context = xlsx_compatible_path(base_path)
    template_path = context.__enter__()
    try:
        formula_book = load_workbook(template_path, data_only=False, keep_vba=False)
        value_book = load_workbook(template_path, data_only=True, keep_vba=False)
        _replace_formulas_with_cached_values(formula_book, value_book)
        value_book.close()
        return formula_book, context
    except Exception:
        context.__exit__(*__import__("sys").exc_info())
        raise


def _clear_data_values(sheet, start_row: int, max_column: int) -> None:
    for row in sheet.iter_rows(min_row=start_row, max_row=sheet.max_row, max_col=max_column):
        for cell in row:
            if not isinstance(cell, MergedCell):
                cell.value = None


def _write_frame_to_template(
    base_path: Path,
    output_path: Path,
    frame: pd.DataFrame,
    header_row: int,
    union_mode: bool,
    cancel: threading.Event,
    progress_callback,
) -> None:
    workbook, context = _prepare_template(base_path)
    try:
        sheet = workbook.worksheets[0]
        data_start = header_row + 1
        original_max_row = max(sheet.max_row, data_start)
        original_max_col = max(sheet.max_column, len(frame.columns))
        template_data_columns = max(1, len(frame.columns) - (1 if union_mode else 0))
        style_rows = max(min(original_max_row - data_start + 1, 2), 1)

        if union_mode:
            _clear_data_values(sheet, data_start, original_max_col)

        for column_index, header in enumerate(frame.columns, start=1):
            header_cell = sheet.cell(header_row, column_index)
            if column_index > sheet.max_column or header_cell.value != header:
                source_header = sheet.cell(header_row, max(1, min(column_index - 1, sheet.max_column)))
                _copy_cell_style(source_header, header_cell)
            header_cell.value = header

        total = max(len(frame), 1)
        for offset, (_, row) in enumerate(frame.iterrows()):
            if cancel.is_set():
                raise InterruptedError("사용자가 작업을 취소했습니다.")
            target_row = data_start + offset
            pattern_row = data_start + (offset % style_rows)
            if target_row != pattern_row:
                source_dimension = sheet.row_dimensions[pattern_row]
                if source_dimension.height is not None:
                    sheet.row_dimensions[target_row].height = source_dimension.height
            for column_index, value in enumerate(row.tolist(), start=1):
                target = sheet.cell(target_row, column_index)
                if isinstance(target, MergedCell):
                    continue
                source_column = min(column_index, template_data_columns)
                source = sheet.cell(pattern_row, source_column)
                if target_row != pattern_row or column_index > len(frame.columns) - (1 if union_mode else 0):
                    _copy_cell_style(source, target)
                target.value = excel_value(value)
            progress_callback(int((offset + 1) / total * 85), f"결과 작성 {offset + 1:,}/{len(frame):,}행")

        final_row = data_start + len(frame) - 1
        for row_index in range(max(final_row + 1, data_start), sheet.max_row + 1):
            for column_index in range(1, max(original_max_col, len(frame.columns)) + 1):
                cell = sheet.cell(row_index, column_index)
                if not isinstance(cell, MergedCell):
                    cell.value = None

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
            progress_callback(96, "결과 파일 교체")
            os.replace(temporary_path, output_path)
        finally:
            if temporary_path.exists():
                temporary_path.unlink(missing_ok=True)
    finally:
        workbook.close()
        context.__exit__(None, None, None)


def _build_union(result: ValidationResult, paths: list[Path]) -> pd.DataFrame:
    frames: list[pd.DataFrame] = []
    for path in paths:
        frame = result.sheets[str(path.resolve())].frame.copy()
        active = frame.loc[active_row_mask(frame, list(frame.columns))].copy()
        active[SOURCE_COLUMN] = path.name
        frames.append(active)
    if not frames:
        columns = list(result.base_sheet.headers) + [SOURCE_COLUMN]
        return pd.DataFrame(columns=columns)
    return pd.concat(frames, ignore_index=True)


def _build_left(result: ValidationResult, paths: list[Path]) -> tuple[pd.DataFrame, int]:
    base = result.base_sheet.frame.copy()
    key = result.key
    value_columns = [column for column in base.columns if column != key]
    key_to_index = {
        normalized: index
        for index, value in base[key].items()
        if (normalized := normalized_key(value)) is not None
    }
    change_count = 0
    for path in paths:
        submitted = result.sheets[str(path.resolve())].frame
        active = submitted.loc[active_row_mask(submitted, value_columns)]
        for _, row in active.iterrows():
            key_value = normalized_key(row[key])
            target_index = key_to_index.get(key_value)
            if target_index is None:
                continue
            for column in value_columns:
                value = row[column]
                if is_blank(value):
                    continue
                old_value = base.at[target_index, column]
                if not is_blank(old_value) and str(old_value) != str(value):
                    change_count += 1
                base.at[target_index, column] = value
    return base, change_count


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

    def cancel(self) -> None:
        self._cancel.set()

    @Slot()
    def run(self) -> None:
        started = time.perf_counter()
        try:
            self.progress.emit(0, "취합 데이터 구성")
            if self.result.mode == "union":
                frame = _build_union(self.result, self.paths)
                changes = 0
            else:
                frame, changes = _build_left(self.result, self.paths)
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
            )
            self.progress.emit(100, "취합 완료")
            self.completed.emit(MergeSummary(
                self.output_path, len(frame), len(self.paths), changes,
                time.perf_counter() - started
            ))
        except InterruptedError as exc:
            self.failed.emit(str(exc))
        except PermissionError:
            self.failed.emit(
                "결과 파일을 교체할 수 없습니다. Excel 등에서 결과 파일을 닫은 후 다시 시도하십시오. "
                "기존 결과 파일은 변경하지 않았습니다."
            )
        except Exception as exc:
            self.failed.emit(f"취합 또는 저장 중 오류가 발생했습니다.\n{exc}")
        finally:
            self.finished.emit()
