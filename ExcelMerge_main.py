from __future__ import annotations

import sys
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import QAbstractTableModel, QModelIndex, QRect, QSettings, QThread, Qt, Signal, Slot
from PySide6.QtGui import QColor, QMouseEvent, QPainter
from PySide6.QtWidgets import (
    QApplication, QButtonGroup, QComboBox, QFileDialog, QGroupBox,
    QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMainWindow, QMessageBox,
    QPlainTextEdit, QProgressBar, QPushButton, QRadioButton, QStyle,
    QStyleOptionButton, QTableView, QVBoxLayout, QWidget,
)

from excelmerge_core import (
    FileStamp, FileValidation, MergeSummary, MergeWorker, ValidationIssue,
    ValidationResult, ValidationWorker, discover_excel_files, file_stamp,
    inspect_base, result_path_for,
)


APP_NAME = "ExcelMerge"
APP_VERSION = "2.0.0"
ORGANIZATION_NAME = "JungJun-hwa"


@dataclass
class FileRecord:
    path: Path
    checked: bool = True
    size: int = 0
    modified: str = "-"
    stamp: FileStamp | None = None
    row_count: int | str = "-"
    status: str = "대기"


class FileTableModel(QAbstractTableModel):
    checkedChanged = Signal()
    HEADERS = ("선택", "파일명", "수정일시", "크기", "행 수", "검증결과")

    def __init__(self, parent=None):
        super().__init__(parent)
        self.records: list[FileRecord] = []

    def rowCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self.records)

    def columnCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self.HEADERS)

    def data(self, index: QModelIndex, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        record = self.records[index.row()]
        column = index.column()
        if role == Qt.ItemDataRole.CheckStateRole and column == 0:
            return Qt.CheckState.Checked if record.checked else Qt.CheckState.Unchecked
        if role == Qt.ItemDataRole.DisplayRole:
            values = (
                "", record.path.name, record.modified, self.format_size(record.size),
                str(record.row_count), record.status,
            )
            return values[column]
        if role == Qt.ItemDataRole.UserRole:
            return str(record.path)
        if role == Qt.ItemDataRole.ForegroundRole and column == 5:
            if record.status.startswith("오류"):
                return QColor("#b42318")
            if "경고" in record.status:
                return QColor("#9a6700")
            if record.status == "정상":
                return QColor("#067647")
        if role == Qt.ItemDataRole.TextAlignmentRole and column in (0, 2, 3, 4):
            return Qt.AlignmentFlag.AlignCenter
        return None

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if orientation == Qt.Orientation.Horizontal and role == Qt.ItemDataRole.DisplayRole:
            return self.HEADERS[section]
        if orientation == Qt.Orientation.Vertical and role == Qt.ItemDataRole.DisplayRole:
            return str(section + 1)
        return None

    def flags(self, index: QModelIndex):
        flags = Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
        if index.isValid() and index.column() == 0:
            flags |= Qt.ItemFlag.ItemIsUserCheckable
        return flags

    def setData(self, index: QModelIndex, value, role=Qt.ItemDataRole.EditRole) -> bool:
        if not index.isValid() or index.column() != 0 or role != Qt.ItemDataRole.CheckStateRole:
            return False
        self.records[index.row()].checked = value in (Qt.CheckState.Checked, Qt.CheckState.Checked.value)
        self.dataChanged.emit(index, index, [Qt.ItemDataRole.CheckStateRole])
        self.headerDataChanged.emit(Qt.Orientation.Horizontal, 0, 0)
        self.checkedChanged.emit()
        return True

    def set_records(self, paths: list[Path]) -> None:
        self.beginResetModel()
        self.records = []
        for path in paths:
            try:
                stamp = file_stamp(path)
                modified = datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M")
                self.records.append(FileRecord(path, True, stamp.size, modified, stamp))
            except OSError:
                self.records.append(FileRecord(path, True, 0, "-", None, "-", "오류: 파일 정보"))
        self.endResetModel()
        self.headerDataChanged.emit(Qt.Orientation.Horizontal, 0, 0)
        self.checkedChanged.emit()

    def checked_paths(self) -> list[Path]:
        return [record.path for record in self.records if record.checked]

    def set_all_checked(self, checked: bool) -> None:
        if not self.records:
            return
        for record in self.records:
            record.checked = checked
        self.dataChanged.emit(self.index(0, 0), self.index(len(self.records) - 1, 0), [Qt.ItemDataRole.CheckStateRole])
        self.headerDataChanged.emit(Qt.Orientation.Horizontal, 0, 0)
        self.checkedChanged.emit()

    def aggregate_check_state(self) -> Qt.CheckState:
        if not self.records or not any(record.checked for record in self.records):
            return Qt.CheckState.Unchecked
        if all(record.checked for record in self.records):
            return Qt.CheckState.Checked
        return Qt.CheckState.PartiallyChecked

    def apply_validation(self, results: dict[str, FileValidation]) -> None:
        for record in self.records:
            result = results.get(str(record.path.resolve()))
            if result:
                record.row_count = result.row_count
                record.status = result.status
        if self.records:
            self.dataChanged.emit(self.index(0, 4), self.index(len(self.records) - 1, 5), [Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.ForegroundRole])

    def reset_validation(self) -> None:
        for record in self.records:
            record.row_count = "-"
            record.status = "대기"
        if self.records:
            self.dataChanged.emit(self.index(0, 4), self.index(len(self.records) - 1, 5))

    @staticmethod
    def format_size(size: int) -> str:
        if size < 1024:
            return f"{size} B"
        if size < 1024 * 1024:
            return f"{size / 1024:.1f} KB"
        return f"{size / (1024 * 1024):.1f} MB"


class CheckBoxHeader(QHeaderView):
    toggleRequested = Signal(bool)

    def __init__(self, model: FileTableModel, parent=None):
        super().__init__(Qt.Orientation.Horizontal, parent)
        self.file_model = model
        self.setSectionsClickable(True)
        model.headerDataChanged.connect(self.viewport().update)

    def _check_rect(self, section_rect: QRect) -> QRect:
        indicator = self.style().pixelMetric(QStyle.PixelMetric.PM_IndicatorWidth)
        return QRect(section_rect.left() + 6, section_rect.center().y() - indicator // 2, indicator, indicator)

    def paintSection(self, painter: QPainter, rect: QRect, logical_index: int) -> None:
        super().paintSection(painter, rect, logical_index)
        if logical_index != 0:
            return
        option = QStyleOptionButton()
        option.rect = self._check_rect(rect)
        option.state = QStyle.StateFlag.State_Enabled
        state = self.file_model.aggregate_check_state()
        if state == Qt.CheckState.Checked:
            option.state |= QStyle.StateFlag.State_On
        elif state == Qt.CheckState.PartiallyChecked:
            option.state |= QStyle.StateFlag.State_NoChange
        else:
            option.state |= QStyle.StateFlag.State_Off
        self.style().drawControl(QStyle.ControlElement.CE_CheckBox, option, painter, self)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        section = self.logicalIndexAt(event.position().toPoint())
        if section == 0:
            rect = QRect(self.sectionViewportPosition(0), 0, self.sectionSize(0), self.height())
            if self._check_rect(rect).contains(event.position().toPoint()):
                self.toggleRequested.emit(self.file_model.aggregate_check_state() != Qt.CheckState.Checked)
                event.accept()
                return
        super().mousePressEvent(event)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} {APP_VERSION}")
        self.resize(1180, 820)
        self.settings = QSettings()
        self.folder_path: Path | None = None
        self.available_files: list[Path] = []
        self.base_file_path: Path | None = None
        self.validation_result: ValidationResult | None = None
        self._thread: QThread | None = None
        self._worker: ValidationWorker | MergeWorker | None = None
        self._loading_ui = False
        self._build_ui()
        self._restore_settings()
        self._update_mode_ui()
        self._update_counts()

    def _build_ui(self) -> None:
        central = QWidget(self)
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(16, 16, 16, 16)
        root.setSpacing(10)

        folder_row = QHBoxLayout()
        folder_row.addWidget(QLabel("취합 폴더"))
        self.folder_edit = QLineEdit()
        self.folder_edit.setReadOnly(True)
        self.folder_edit.setPlaceholderText("기준 파일과 제출 파일이 들어 있는 폴더를 선택하십시오.")
        folder_row.addWidget(self.folder_edit, 1)
        self.btn_folder = QPushButton("폴더 선택...")
        self.btn_folder.clicked.connect(self.select_folder)
        folder_row.addWidget(self.btn_folder)
        root.addLayout(folder_row)

        setup_box = QGroupBox("취합 설정")
        setup_layout = QVBoxLayout(setup_box)
        mode_row = QHBoxLayout()
        mode_row.addWidget(QLabel("취합 방식"))
        self.radio_union = QRadioButton("제출자료 이어붙이기(Union all)")
        self.radio_left = QRadioButton("기준목록 유지 후 제출값 병합(Left join)")
        self.radio_left.setChecked(True)
        self.mode_group = QButtonGroup(self)
        self.mode_group.addButton(self.radio_union)
        self.mode_group.addButton(self.radio_left)
        mode_row.addWidget(self.radio_union)
        mode_row.addWidget(self.radio_left)
        mode_row.addStretch()
        setup_layout.addLayout(mode_row)

        source_row = QHBoxLayout()
        source_row.addWidget(QLabel("기준 파일"))
        self.base_combo = QComboBox()
        self.base_combo.setMinimumWidth(310)
        source_row.addWidget(self.base_combo, 1)
        source_row.addWidget(QLabel("헤더 행"))
        self.header_combo = QComboBox()
        self.header_combo.addItems([f"{number}행" for number in range(1, 6)])
        source_row.addWidget(self.header_combo)
        self.key_label = QLabel("식별 열")
        source_row.addWidget(self.key_label)
        self.key_combo = QComboBox()
        self.key_combo.setMinimumWidth(180)
        source_row.addWidget(self.key_combo)
        setup_layout.addLayout(source_row)

        error_row = QHBoxLayout()
        error_row.addWidget(QLabel("오류 파일 처리"))
        self.radio_all_normal = QRadioButton("모든 선택 파일이 정상일 때만 취합")
        self.radio_partial = QRadioButton("오류 파일은 제외하고 정상 파일만 취합")
        self.radio_all_normal.setChecked(True)
        self.error_group = QButtonGroup(self)
        self.error_group.addButton(self.radio_all_normal)
        self.error_group.addButton(self.radio_partial)
        error_row.addWidget(self.radio_all_normal)
        error_row.addWidget(self.radio_partial)
        error_row.addStretch()
        setup_layout.addLayout(error_row)
        root.addWidget(setup_box)

        self.file_count_label = QLabel("전체 0개 / 선택 0개")
        root.addWidget(self.file_count_label)

        self.file_model = FileTableModel(self)
        self.file_model.checkedChanged.connect(self._selection_changed)
        self.table = QTableView()
        self.table.setModel(self.file_model)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QTableView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QTableView.EditTrigger.NoEditTriggers)
        header = CheckBoxHeader(self.file_model, self.table)
        header.toggleRequested.connect(self.file_model.set_all_checked)
        self.table.setHorizontalHeader(header)
        for section in (0, 2, 3, 4):
            header.setSectionResizeMode(section, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        root.addWidget(self.table, 1)

        progress_row = QHBoxLayout()
        self.progress_label = QLabel("대기")
        progress_row.addWidget(self.progress_label)
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        progress_row.addWidget(self.progress, 1)
        self.btn_cancel = QPushButton("취소")
        self.btn_cancel.setEnabled(False)
        self.btn_cancel.clicked.connect(self.cancel_work)
        progress_row.addWidget(self.btn_cancel)
        root.addLayout(progress_row)

        action_row = QHBoxLayout()
        action_row.addStretch()
        self.btn_validate = QPushButton("파일검증")
        self.btn_validate.clicked.connect(self.start_validation)
        action_row.addWidget(self.btn_validate)
        self.btn_merge = QPushButton("취합하기")
        self.btn_merge.setEnabled(False)
        self.btn_merge.clicked.connect(self.start_merge)
        action_row.addWidget(self.btn_merge)
        root.addLayout(action_row)

        log_box = QGroupBox("검증 및 처리 로그")
        log_layout = QVBoxLayout(log_box)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        log_layout.addWidget(self.log)
        log_action_row = QHBoxLayout()
        log_action_row.addStretch()
        self.btn_save_log = QPushButton("로그 저장...")
        self.btn_save_log.clicked.connect(self.save_log)
        log_action_row.addWidget(self.btn_save_log)
        log_layout.addLayout(log_action_row)
        root.addWidget(log_box)

        self.radio_union.toggled.connect(self._configuration_changed)
        self.radio_left.toggled.connect(self._configuration_changed)
        self.radio_all_normal.toggled.connect(self._configuration_changed)
        self.radio_partial.toggled.connect(self._configuration_changed)
        self.base_combo.currentIndexChanged.connect(self._base_changed)
        self.header_combo.currentIndexChanged.connect(self._header_changed)
        self.key_combo.currentIndexChanged.connect(self._configuration_changed)

    def _restore_settings(self) -> None:
        geometry = self.settings.value("window/geometry")
        if geometry:
            self.restoreGeometry(geometry)
        self._loading_ui = True
        self.radio_left.setChecked(self.settings.value("merge/left_mode", True, type=bool))
        self.radio_partial.setChecked(self.settings.value("merge/allow_partial", False, type=bool))
        if not self.radio_partial.isChecked():
            self.radio_all_normal.setChecked(True)
        self._loading_ui = False
        folder = self.settings.value("paths/input_folder", "", type=str)
        if folder and Path(folder).is_dir():
            self.folder_path = Path(folder)
            self.folder_edit.setText(folder)
            self.load_folder()

    def closeEvent(self, event) -> None:
        if self._thread and self._thread.isRunning():
            answer = QMessageBox.question(self, "작업 중", "현재 작업을 취소하고 프로그램을 종료하시겠습니까?", QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No)
            if answer != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
            self.cancel_work()
            event.ignore()
            return
        self.settings.setValue("window/geometry", self.saveGeometry())
        event.accept()

    def select_folder(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "취합 폴더 선택", str(self.folder_path or Path.home()))
        if not folder:
            return
        self.folder_path = Path(folder)
        self.folder_edit.setText(folder)
        self.settings.setValue("paths/input_folder", folder)
        self.load_folder()

    def load_folder(self) -> None:
        if not self.folder_path:
            return
        try:
            self.available_files = discover_excel_files(self.folder_path)
        except OSError as exc:
            QMessageBox.critical(self, "폴더 오류", str(exc))
            return
        self.base_file_path = None
        self.key_combo.clear()
        self._loading_ui = True
        self.base_combo.clear()
        self.base_combo.addItem("기준이 되는 엑셀(원본 엑셀)을 선택하세요.", None)
        for path in self.available_files:
            self.base_combo.addItem(path.name, str(path))
        self.base_combo.setCurrentIndex(0)
        self._loading_ui = False
        self._refresh_file_records()
        self._invalidate_validation("취합 폴더를 불러왔습니다.")
        self._log(f"Excel 파일 {len(self.available_files):,}개를 찾았습니다.")

    def _refresh_file_records(self) -> None:
        paths = [path for path in self.available_files if not self.base_file_path or path.resolve() != self.base_file_path.resolve()]
        self.file_model.set_records(paths)
        self._update_counts()

    def _base_changed(self, _index: int) -> None:
        if self._loading_ui:
            return
        data = self.base_combo.currentData()
        self.base_file_path = Path(data) if data else None
        self.key_combo.clear()
        if not self.base_file_path:
            self._refresh_file_records()
            self._invalidate_validation("기준 파일을 선택하십시오.")
            return
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            inspection = inspect_base(self.base_file_path)
            self._loading_ui = True
            self.header_combo.setCurrentIndex(inspection.detected_header_row - 1)
            self.key_combo.addItems(inspection.headers)
            ip_index = next((i for i, value in enumerate(inspection.headers) if value.strip().casefold() == "ip"), -1)
            if ip_index >= 0:
                self.key_combo.setCurrentIndex(ip_index)
            self._loading_ui = False
            self._log(f"기준 파일: {self.base_file_path.name} / 자동판별 헤더: {inspection.detected_header_row}행")
            if inspection.warning:
                self._log(f"[경고] {inspection.warning}")
        except Exception as exc:
            self._loading_ui = False
            self.base_file_path = None
            self.base_combo.setCurrentIndex(0)
            QMessageBox.critical(self, "기준 파일 오류", str(exc))
        finally:
            QApplication.restoreOverrideCursor()
        self._refresh_file_records()
        self._invalidate_validation("기준 파일이 변경되었습니다.")

    def _header_changed(self, _index: int) -> None:
        if self._loading_ui or not self.base_file_path:
            return
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            inspection = inspect_base(self.base_file_path, self.header_combo.currentIndex() + 1)
            current_key = self.key_combo.currentText()
            self._loading_ui = True
            self.key_combo.clear()
            self.key_combo.addItems(inspection.headers)
            key_index = self.key_combo.findText(current_key)
            if key_index >= 0:
                self.key_combo.setCurrentIndex(key_index)
            self._loading_ui = False
        except Exception as exc:
            self._loading_ui = False
            QMessageBox.warning(self, "헤더 행 오류", str(exc))
        finally:
            QApplication.restoreOverrideCursor()
        self._invalidate_validation("헤더 행이 변경되었습니다.")

    def _configuration_changed(self, _checked=False) -> None:
        if self._loading_ui:
            return
        self._update_mode_ui()
        self.settings.setValue("merge/left_mode", self.radio_left.isChecked())
        self.settings.setValue("merge/allow_partial", self.radio_partial.isChecked())
        self._invalidate_validation("취합 설정이 변경되었습니다.")

    def _selection_changed(self) -> None:
        self._update_counts()
        if not self._loading_ui:
            self._invalidate_validation("선택 파일이 변경되었습니다.")

    def _update_mode_ui(self) -> None:
        left = self.radio_left.isChecked()
        self.key_label.setEnabled(left)
        self.key_combo.setEnabled(left)

    def _update_counts(self) -> None:
        self.file_count_label.setText(f"전체 {len(self.file_model.records):,}개 / 선택 {len(self.file_model.checked_paths()):,}개")

    def _invalidate_validation(self, reason: str = "") -> None:
        self.validation_result = None
        self.btn_merge.setEnabled(False)
        self.file_model.reset_validation()
        if reason and hasattr(self, "log"):
            self.progress_label.setText(reason)

    def start_validation(self) -> None:
        if self._thread and self._thread.isRunning():
            return
        if not self.base_file_path:
            QMessageBox.warning(self, "확인", "기준 파일을 선택하십시오.")
            return
        files = self.file_model.checked_paths()
        if not files:
            QMessageBox.warning(self, "확인", "검증할 제출 파일을 하나 이상 선택하십시오.")
            return
        if self.radio_left.isChecked() and not self.key_combo.currentText():
            QMessageBox.warning(self, "확인", "식별 열을 선택하십시오.")
            return
        self.validation_result = None
        self.btn_merge.setEnabled(False)
        self.log.clear()
        self._log("===== 파일검증 시작 =====")
        self._set_busy(True)
        self._thread = QThread(self)
        self._worker = ValidationWorker("left" if self.radio_left.isChecked() else "union", self.base_file_path, files, self.header_combo.currentIndex() + 1, self.key_combo.currentText() if self.radio_left.isChecked() else None)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.progress.connect(self._progress_updated)
        self._worker.completed.connect(self._validation_completed)
        self._worker.failed.connect(self._work_failed)
        self._worker.finished.connect(self._thread.quit)
        self._worker.finished.connect(self._worker.deleteLater)
        self._thread.finished.connect(self._thread_finished)
        self._thread.start()

    @Slot(object)
    def _validation_completed(self, result: ValidationResult) -> None:
        self.validation_result = result
        self.file_model.apply_validation(result.file_results)
        self._log_issues(result.issues)
        self._log("")
        self._log(f"선택 파일: {len(result.files):,}개")
        self._log(f"정상 파일: {len(result.normal_paths):,}개")
        self._log(f"경고 파일: {len(result.warning_paths):,}개")
        self._log(f"오류 파일: {len(result.error_paths):,}개")
        self._log(f"검증 시간: {result.elapsed:.2f}초")
        self._log("===== 파일검증 종료 =====")
        self.btn_merge.setEnabled(self._can_merge(result))
        if not result.base_ok:
            QMessageBox.critical(self, "기준 파일 오류", "기준 파일 검증에 실패했습니다. 로그를 확인하십시오.")
        elif not result.normal_paths:
            QMessageBox.warning(self, "검증 실패", "정상으로 취합할 제출 파일이 없습니다.")
        elif result.error_paths and self.radio_all_normal.isChecked():
            QMessageBox.warning(self, "오류 파일 발견", "오류 파일이 있어 현재 정책으로는 취합할 수 없습니다.\n오류를 수정하거나 제외 정책을 선택한 뒤 다시 검증하십시오.")
        else:
            QMessageBox.information(self, "검증 완료", "파일검증이 완료되었습니다.")

    def _can_merge(self, result: ValidationResult) -> bool:
        return bool(result.base_ok and result.normal_paths and (not result.error_paths or self.radio_partial.isChecked()))

    def start_merge(self) -> None:
        result = self.validation_result
        if result is None or not self._can_merge(result):
            QMessageBox.warning(self, "재검증 필요", "현재 설정으로 파일검증을 다시 실행하십시오.")
            return
        if not self._validation_still_current(result):
            self._invalidate_validation("검증 후 파일이 변경되었습니다.")
            QMessageBox.warning(self, "재검증 필요", "검증 후 기준 파일 또는 제출 파일이 변경되었습니다. 다시 검증하십시오.")
            return
        paths = result.normal_paths
        if result.error_paths:
            names = "\n".join(f"- {path.name}" for path in result.error_paths[:20])
            answer = QMessageBox.question(self, "오류 파일 제외 확인", f"정상 파일 {len(paths):,}개만 취합하고 오류 파일 {len(result.error_paths):,}개를 제외하시겠습니까?\n\n{names}", QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No)
            if answer != QMessageBox.StandardButton.Yes:
                return
        output = result_path_for(result.base_path)
        if output.exists():
            answer = QMessageBox.question(self, "결과 파일 덮어쓰기", f"기존 결과 파일을 덮어쓰시겠습니까?\n\n{output}", QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No)
            if answer != QMessageBox.StandardButton.Yes:
                return
        self._log("")
        self._log("===== 취합 시작 =====")
        self._set_busy(True)
        self._thread = QThread(self)
        self._worker = MergeWorker(result, paths, output)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.progress.connect(self._progress_updated)
        self._worker.completed.connect(self._merge_completed)
        self._worker.failed.connect(self._work_failed)
        self._worker.finished.connect(self._thread.quit)
        self._worker.finished.connect(self._worker.deleteLater)
        self._thread.finished.connect(self._thread_finished)
        self._thread.start()

    def _validation_still_current(self, result: ValidationResult) -> bool:
        if self.base_file_path != result.base_path or self.file_model.checked_paths() != result.files:
            return False
        if ("left" if self.radio_left.isChecked() else "union") != result.mode:
            return False
        if self.header_combo.currentIndex() + 1 != result.header_row:
            return False
        if result.mode == "left" and self.key_combo.currentText() != result.key:
            return False
        for raw_path, stamp in result.stamps.items():
            try:
                if file_stamp(Path(raw_path)) != stamp:
                    return False
            except OSError:
                return False
        return True

    @Slot(object)
    def _merge_completed(self, summary: MergeSummary) -> None:
        self._log(f"결과 파일: {summary.output_path}")
        self._log(f"취합 파일: {summary.file_count:,}개")
        self._log(f"결과 행: {summary.row_count:,}행")
        if summary.warning_count:
            self._log(f"기준값 변경: {summary.warning_count:,}셀")
        self._log(f"처리 시간: {summary.elapsed:.2f}초")
        self._log("===== 취합 종료 =====")
        QMessageBox.information(self, "취합 완료", f"Excel 취합이 완료되었습니다.\n\n결과: {summary.output_path}\n파일: {summary.file_count:,}개\n행: {summary.row_count:,}행\n처리 시간: {summary.elapsed:.2f}초")

    @Slot(str)
    def _work_failed(self, message: str) -> None:
        self._log(f"[오류] {message}")
        QMessageBox.warning(self, "작업 취소" if "취소" in message else "작업 오류", message)

    @Slot(int, str)
    def _progress_updated(self, value: int, message: str) -> None:
        self.progress.setValue(value)
        self.progress_label.setText(message)

    @Slot()
    def _thread_finished(self) -> None:
        self._set_busy(False)
        if self._thread:
            self._thread.deleteLater()
        self._thread = None
        self._worker = None

    def cancel_work(self) -> None:
        if self._worker:
            self.progress_label.setText("취소 요청 중...")
            self._worker.cancel()
            self.btn_cancel.setEnabled(False)

    def _set_busy(self, busy: bool) -> None:
        widgets = (self.btn_folder, self.base_combo, self.header_combo, self.key_combo, self.radio_union, self.radio_left, self.radio_all_normal, self.radio_partial, self.table, self.btn_validate, self.btn_merge, self.btn_save_log)
        for widget in widgets:
            widget.setEnabled(not busy)
        self.btn_cancel.setEnabled(busy)
        if busy:
            self.progress.setValue(0)
        else:
            if self.validation_result:
                self.btn_merge.setEnabled(self._can_merge(self.validation_result))
            self.btn_validate.setEnabled(True)
            self._update_mode_ui()

    def _log_issues(self, issues: list[ValidationIssue]) -> None:
        if not issues:
            self._log("검증 오류나 경고가 없습니다.")
            return
        self._log("")
        self._log("[검증 상세]")
        for issue in issues:
            line = f"[{issue.severity}] {issue.file_name} | {issue.item} | {issue.detail}"
            if issue.action:
                line += f" | 조치: {issue.action}"
            self._log(line)

    def save_log(self) -> None:
        if not self.log.toPlainText().strip():
            QMessageBox.information(self, "로그", "저장할 로그가 없습니다.")
            return
        default_folder = self.folder_path or Path.home()
        default_name = default_folder / f"ExcelMerge_로그_{datetime.now():%Y%m%d_%H%M%S}.txt"
        filename, _ = QFileDialog.getSaveFileName(self, "로그 저장", str(default_name), "텍스트 파일 (*.txt)")
        if not filename:
            return
        try:
            Path(filename).write_text(self.log.toPlainText(), encoding="utf-8-sig")
        except OSError as exc:
            QMessageBox.critical(self, "로그 저장 오류", str(exc))

    def _log(self, text: str) -> None:
        self.log.appendPlainText(text)


def main() -> None:
    app = QApplication(sys.argv)
    app.setOrganizationName(ORGANIZATION_NAME)
    app.setApplicationName(APP_NAME)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
