"""ExcelMerge UI. 실행: .venv312/Scripts/python.exe ExcelMerge_main.py

변경 이력: 폴더 새로 고침 시 원본 목록 갱신, 종료 대기, 명시적 취소 분류,
병합 직전 재검증, 로그 크기 조절 및 작업 스레드 연결 공통화.
사용 안내: 로그 경계선을 끌어 높이를 조절하고, 기준 항목에 마우스를 올려
전체 이름을 확인한다. 취소 버튼은 원본과 같이 숨겨 두며 레이아웃에 넣지 않는다.
"""
from __future__ import annotations

import sys
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import QAbstractTableModel, QEvent, QModelIndex, QPoint, QRect, QSettings, QThread, Qt, QUrl, Signal, Slot
from PySide6.QtGui import QColor, QDesktopServices, QMouseEvent, QPainter, QPen
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QButtonGroup, QComboBox, QDialog, QFileDialog, QFrame, QGroupBox,
    QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMainWindow, QMenu, QMessageBox,
    QPlainTextEdit, QProgressBar, QPushButton, QRadioButton, QStyle, QSplitter,
    QStyledItemDelegate, QStyleOptionButton, QStyleOptionViewItem, QTableView, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from app_version import APP_VERSION
from excelmerge_core import (
    BaseInspection, BaseInspectionWorker, FileStamp, FileValidation, MergeSummary,
    MergeWorker, ValidationIssue, ValidationResult, ValidationWorker,
    discover_excel_files, file_stamp, result_path_for, validation_files_current,
)


APP_NAME = "ExcelMerge"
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
    FILE_NAME_COLUMN = 1
    HEADERS = ("", "파일명", "수정일시", "크기", "행 수", "검증결과")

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
            row_count = record.row_count
            values = (
                "", record.path.name, record.modified, self.format_size(record.size),
                f"{row_count:,}" if isinstance(row_count, int) else row_count, record.status,
            )
            return values[column]
        if role == Qt.ItemDataRole.ToolTipRole and column == self.FILE_NAME_COLUMN:
            return f"{record.path.name}\n더블클릭하여 파일 열기"
        if role == Qt.ItemDataRole.UserRole:
            return str(record.path)
        if role == Qt.ItemDataRole.ForegroundRole and column == 5:
            if record.status.startswith("오류"):
                return QColor("#b42318")
            if "경고" in record.status:
                return QColor("#b35c00")
            if record.status == "정상":
                return QColor("#067647")
        if role == Qt.ItemDataRole.TextAlignmentRole and column in (0, 2, 3, 4):
            return Qt.AlignmentFlag.AlignCenter
        return None

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if orientation == Qt.Orientation.Horizontal and role == Qt.ItemDataRole.ToolTipRole and section == 4:
            return "헤더 아래에서 값이 하나라도 있는 행의 수입니다."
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
        width = self.style().pixelMetric(QStyle.PixelMetric.PM_IndicatorWidth)
        height = self.style().pixelMetric(QStyle.PixelMetric.PM_IndicatorHeight)
        return QRect(
            section_rect.left() + (section_rect.width() - width) // 2,
            section_rect.top() + (section_rect.height() - height) // 2,
            width, height,
        )

    def paintSection(self, painter: QPainter, rect: QRect, logical_index: int) -> None:
        # The base header painter can change the clip and other painter state.
        painter.save()
        super().paintSection(painter, rect, logical_index)
        painter.restore()
        painter.save()
        if logical_index == 0:
            option = QStyleOptionButton()
            option.initFrom(self)
            option.rect = self._check_rect(rect)
            option.state = QStyle.StateFlag.State_Enabled if self.isEnabled() else QStyle.StateFlag.State_None
            state = self.file_model.aggregate_check_state()
            if state == Qt.CheckState.Checked:
                option.state |= QStyle.StateFlag.State_On
            elif state == Qt.CheckState.PartiallyChecked:
                option.state |= QStyle.StateFlag.State_NoChange
            else:
                option.state |= QStyle.StateFlag.State_Off
            self.style().drawControl(QStyle.ControlElement.CE_CheckBox, option, painter, self)

        painter.setPen(QPen(QColor("#c8c8c8"), 1))
        right = rect.right() - 1
        bottom = rect.bottom() - 1
        painter.drawLine(rect.left(), rect.top(), right, rect.top())
        painter.drawLine(rect.left(), bottom, right, bottom)
        painter.drawLine(right, rect.top(), right, bottom)
        painter.restore()

    def mousePressEvent(self, event: QMouseEvent) -> None:
        section = self.logicalIndexAt(event.position().toPoint())
        if section == 0:
            rect = QRect(self.sectionViewportPosition(0), 0, self.sectionSize(0), self.height())
            if self._check_rect(rect).contains(event.position().toPoint()):
                self.toggleRequested.emit(self.file_model.aggregate_check_state() != Qt.CheckState.Checked)
                event.accept()
                return
        super().mousePressEvent(event)


class CenteredCheckBoxDelegate(QStyledItemDelegate):
    def paint(self, painter, option, index) -> None:
        item_option = QStyleOptionViewItem(option)
        self.initStyleOption(item_option, index)
        item_option.features &= ~QStyleOptionViewItem.ViewItemFeature.HasCheckIndicator
        widget = option.widget
        style = widget.style()
        painter.save()
        style.drawControl(QStyle.ControlElement.CE_ItemViewItem, item_option, painter, widget)
        check_option = QStyleOptionButton()
        check_option.initFrom(widget)
        check_option.rect = widget.horizontalHeader()._check_rect(option.rect)
        check_option.state = QStyle.StateFlag.State_Enabled if widget.isEnabled() else QStyle.StateFlag.State_None
        check_option.state |= (
            QStyle.StateFlag.State_On
            if index.data(Qt.ItemDataRole.CheckStateRole) == Qt.CheckState.Checked
            else QStyle.StateFlag.State_Off
        )
        style.drawControl(QStyle.ControlElement.CE_CheckBox, check_option, painter, widget)
        painter.restore()

    def editorEvent(self, event, model, option, index) -> bool:
        if not (index.flags() & Qt.ItemFlag.ItemIsEnabled
                and index.flags() & Qt.ItemFlag.ItemIsUserCheckable):
            return False
        if event.type() in (QEvent.Type.MouseButtonPress, QEvent.Type.MouseButtonRelease,
                            QEvent.Type.MouseButtonDblClick):
            rect = option.widget.horizontalHeader()._check_rect(option.rect)
            if event.button() != Qt.MouseButton.LeftButton or not rect.contains(event.position().toPoint()):
                return False
            if event.type() != QEvent.Type.MouseButtonRelease:
                option.widget.setCurrentIndex(index)
                return True
        elif event.type() == QEvent.Type.KeyPress:
            if event.key() not in (Qt.Key.Key_Space, Qt.Key.Key_Select):
                return False
        else:
            return False
        state = index.data(Qt.ItemDataRole.CheckStateRole)
        return model.setData(
            index, Qt.CheckState.Unchecked if state == Qt.CheckState.Checked else Qt.CheckState.Checked,
            Qt.ItemDataRole.CheckStateRole,
        )


class KeyFieldTable(QTableWidget):
    """엑셀 헤더 전체를 3행 높이의 복수 선택 목록으로 보여준다."""

    checkedKeyChanged = Signal()

    def __init__(self, parent=None):
        super().__init__(0, 1, parent)
        self._updating = False
        self.setObjectName("keyFieldTable")
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setStyleSheet("QTableWidget#keyFieldTable { border: 0; }")
        self.horizontalHeader().hide()
        self.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.verticalHeader().setDefaultSectionSize(27)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOn)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.setMinimumWidth(185)
        self.setMaximumWidth(194)
        self.setFixedHeight(self.verticalHeader().defaultSectionSize() * 3)
        self.itemChanged.connect(self._item_changed)

    def set_headers(self, headers: list[str], preferred: str | list[str] = "") -> None:
        self._updating = True
        try:
            self.clearContents()
            self.setRowCount(len(headers))
            preferred_values = [preferred] if isinstance(preferred, str) else preferred
            selected = {value for value in preferred_values if value in headers}
            for row, header in enumerate(headers):
                item = QTableWidgetItem(header)
                item.setToolTip(f"{header}\n선택한 항목의 조합으로 행을 식별합니다. 값 열을 하나 이상 남기십시오.")
                item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsUserCheckable)
                item.setCheckState(
                    Qt.CheckState.Checked if header in selected else Qt.CheckState.Unchecked
                )
                self.setItem(row, 0, item)
        finally:
            self._updating = False

    def selected_keys(self) -> list[str]:
        selected: list[str] = []
        for row in range(self.rowCount()):
            item = self.item(row, 0)
            if item and item.checkState() == Qt.CheckState.Checked:
                selected.append(item.text())
        return selected

    def _item_changed(self, changed: QTableWidgetItem) -> None:
        if self._updating or changed.column() != 0:
            return
        self.checkedKeyChanged.emit()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} {APP_VERSION}")
        self.resize(880, 780)
        self.settings = QSettings()
        self.folder_path: Path | None = None
        self.available_files: list[Path] = []
        self.base_file_path: Path | None = None
        self.validation_result: ValidationResult | None = None
        self._thread: QThread | None = None
        self._worker: BaseInspectionWorker | ValidationWorker | MergeWorker | None = None
        self._close_pending = False
        self._inspection_auto = False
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
        folder_row.setSpacing(5)
        folder_row.addWidget(QLabel("취합 폴더"))
        folder_row.addSpacing(6)
        self.folder_edit = QLineEdit()
        self.folder_edit.setReadOnly(True)
        self.folder_edit.setPlaceholderText("원본 파일과 제출 파일이 들어 있는 폴더를 선택하십시오.")
        folder_row.addWidget(self.folder_edit, 1)
        self.btn_folder = QPushButton("폴더 선택...")
        self.btn_folder.clicked.connect(self.select_folder)
        folder_row.addWidget(self.btn_folder)
        self.btn_refresh = QPushButton("새로 고침")
        self.btn_refresh.setToolTip("현재 취합 폴더의 Excel 파일 목록을 다시 불러옵니다.")
        self.btn_refresh.clicked.connect(self.refresh_folder)
        folder_row.addWidget(self.btn_refresh)
        folder_row.addSpacing(4)
        self.btn_open_folder = QPushButton("폴더 열기")
        self.btn_open_folder.setToolTip("현재 취합 폴더를 Windows 탐색기에서 엽니다.")
        self.btn_open_folder.setEnabled(False)
        self.btn_open_folder.clicked.connect(self.open_folder)
        folder_row.addWidget(self.btn_open_folder)
        root.addLayout(folder_row)

        setup_box = QGroupBox("병합 설정")
        setup_layout = QHBoxLayout(setup_box)
        setup_layout.setContentsMargins(8, 4, 8, 10)
        settings_column = QVBoxLayout()
        settings_column.setContentsMargins(0, 0, 0, 6)
        mode_row = QHBoxLayout()
        mode_row.addWidget(QLabel("병합 방식"))
        self.radio_union = QRadioButton("상하로 합치기")
        self.radio_left = QRadioButton("좌우로 합치기")
        self.radio_left.setChecked(True)
        self.mode_group = QButtonGroup(self)
        self.mode_group.addButton(self.radio_union)
        self.mode_group.addButton(self.radio_left)
        mode_row.addWidget(self.radio_union)
        mode_row.addWidget(self.radio_left)
        mode_row.addStretch()
        settings_column.addLayout(mode_row)

        source_row = QHBoxLayout()
        source_row.addWidget(QLabel("원본 파일"))
        self.base_combo = QComboBox()
        self.base_combo.setMinimumWidth(240)
        self.base_combo.setMinimumContentsLength(20)
        self.base_combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        source_row.addWidget(self.base_combo, 1)
        settings_column.addLayout(source_row)

        error_row = QHBoxLayout()
        error_row.addWidget(QLabel("병합 규칙"))
        # self.radio_all_normal = QRadioButton("모든 선택 파일이 정상일 때만 병합")
        # self.radio_partial = QRadioButton("오류 파일은 제외하고 정상 파일만 병합")
        self.radio_all_normal = QRadioButton("모두 정상일 때 병합")
        self.radio_partial = QRadioButton("오류 파일 제외 후 병합")
        self.radio_all_normal.setChecked(True)
        self.error_group = QButtonGroup(self)
        self.error_group.addButton(self.radio_all_normal)
        self.error_group.addButton(self.radio_partial)
        error_row.addWidget(self.radio_all_normal)
        error_row.addWidget(self.radio_partial)
        error_row.addStretch()
        settings_column.addLayout(error_row)
        setup_layout.addLayout(settings_column, 1)

        key_frame = QFrame()
        key_frame.setObjectName("keySelectionFrame")
        key_frame.setFrameShape(QFrame.Shape.Box)
        key_frame.setFrameShadow(QFrame.Shadow.Plain)
        key_frame.setLineWidth(1)
        key_frame.setStyleSheet("QFrame#keySelectionFrame { border: 1px solid #8f8f8f; }")
        key_area = QHBoxLayout(key_frame)
        key_area.setContentsMargins(6, 3, 6, 3)
        key_area.setSpacing(6)

        key_controls = QWidget()
        key_controls_layout = QHBoxLayout(key_controls)
        key_controls_layout.setContentsMargins(0, 0, 0, 6)
        key_controls_layout.setSpacing(6)
        key_controls_layout.addWidget(QLabel("헤더 행"))
        self.header_combo = QComboBox()
        self.header_combo.addItems([f"{number}행" for number in range(1, 6)])
        key_controls_layout.addWidget(self.header_combo)
        key_controls_layout.addSpacing(12)
        self.key_label = QLabel("기준 항목")
        key_controls_layout.addWidget(self.key_label)
        key_area.addWidget(key_controls, 0, Qt.AlignmentFlag.AlignVCenter)

        self.key_list_frame = QFrame()
        self.key_list_frame.setObjectName("keyListFrame")
        self.key_list_frame.setFrameShape(QFrame.Shape.Box)
        self.key_list_frame.setFrameShadow(QFrame.Shadow.Plain)
        self.key_list_frame.setLineWidth(1)
        self.key_list_frame.setStyleSheet(
            "QFrame#keyListFrame { border: 1px solid #6f6f6f; }"
            "QLabel#keyHintLabel { color: #555555; border: 0; }"
        )
        key_list_layout = QVBoxLayout(self.key_list_frame)
        key_list_layout.setContentsMargins(7, 4, 0, 4)
        key_list_layout.setSpacing(3)
        self.key_hint = QLabel("기준 항목을 확인하십시오.")
        self.key_hint.setObjectName("keyHintLabel")
        key_list_layout.addWidget(self.key_hint)
        self.key_table = KeyFieldTable()
        key_list_layout.addWidget(self.key_table)
        self.key_list_frame.setMinimumWidth(200)
        self.key_list_frame.setMaximumWidth(206)
        key_area.addWidget(self.key_list_frame)
        setup_layout.addWidget(key_frame)
        root.addWidget(setup_box)

        file_summary_row = QHBoxLayout()
        self.file_count_label = QLabel("전체 0개 / 선택 0개")
        file_summary_row.addWidget(self.file_count_label)
        file_summary_row.addSpacing(32)
        self.merge_description_label = QLabel()
        file_summary_row.addWidget(self.merge_description_label)
        file_summary_row.addStretch()
        root.addLayout(file_summary_row)

        self.file_model = FileTableModel(self)
        self.file_model.checkedChanged.connect(self._selection_changed)
        self.table = QTableView()
        self.table.setStyleSheet(
            "QTableView { background-color: #ffffff; color: #202020;"
            " gridline-color: #c8c8c8; border: 1px solid #b8b8b8;"
            " selection-background-color: #dcecff; selection-color: #202020; }"
            "QTableView::item { padding: 4px; }"
            "QHeaderView::section { background-color: #f0f0f0; color: #202020;"
            " border: none; padding: 5px 8px; }"
        )
        self.table.setModel(self.file_model)
        self.table.setItemDelegateForColumn(0, CenteredCheckBoxDelegate(self.table))
        self.table.setAlternatingRowColors(False)
        self.table.setShowGrid(True)
        self.table.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOn)
        self.table.verticalHeader().show()
        self.table.verticalHeader().setMinimumWidth(32)
        self.table.verticalHeader().setDefaultAlignment(Qt.AlignmentFlag.AlignCenter)
        self.table.verticalHeader().setDefaultSectionSize(30)
        self.table.setSelectionBehavior(QTableView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QTableView.EditTrigger.NoEditTriggers)
        self.table.doubleClicked.connect(self._open_file_from_name)
        self.table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._show_file_menu)
        header = CheckBoxHeader(self.file_model, self.table)
        header.toggleRequested.connect(self.file_model.set_all_checked)
        self.table.setHorizontalHeader(header)
        header.setFixedHeight(30)
        header.setMinimumSectionSize(40)
        header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        header.resizeSection(0, 40)
        # Keep the filename width from the previous 1080px layout.
        row_count_width = max(80, self.table.fontMetrics().horizontalAdvance("1,048,575") + 16)
        for section, width in ((1, 380), (2, 117), (3, 68), (4, row_count_width)):
            header.resizeSection(section, width)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        self.result_splitter = QSplitter(Qt.Orientation.Vertical)
        file_pane = QWidget()
        file_layout = QVBoxLayout(file_pane)
        file_layout.setContentsMargins(0, 0, 0, 0)
        file_layout.addWidget(self.table, 1)
        self.result_splitter.addWidget(file_pane)
        root.addWidget(self.result_splitter, 1)

        progress_row = QHBoxLayout()
        self.progress_label = QLabel("대기")
        progress_row.addWidget(self.progress_label)
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        progress_row.addWidget(self.progress, 1)

        self.btn_cancel = QPushButton("취소")
        self.btn_cancel.setEnabled(False)
        self.btn_cancel.setHidden(True)
        self.btn_cancel.clicked.connect(self.cancel_work)

        progress_row.addSpacing(8)
        self.btn_validate = QPushButton("파일검증")
        self.btn_validate.clicked.connect(self.start_validation)
        progress_row.addWidget(self.btn_validate)
        self.btn_merge = QPushButton("병합하기")
        self.btn_merge.setEnabled(False)
        self.btn_merge.clicked.connect(self.start_merge)
        progress_row.addWidget(self.btn_merge)
        file_layout.addLayout(progress_row)

        log_box = QGroupBox("파일검증 및 병합 결과")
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
        log_box.setMinimumHeight(120)
        self.result_splitter.addWidget(log_box)
        self.result_splitter.setChildrenCollapsible(False)
        self.result_splitter.setSizes([360, 220])

        self.radio_union.toggled.connect(self._configuration_changed)
        self.radio_left.toggled.connect(self._configuration_changed)
        self.radio_all_normal.toggled.connect(self._configuration_changed)
        self.radio_partial.toggled.connect(self._configuration_changed)
        self.base_combo.currentIndexChanged.connect(self._base_changed)
        self.header_combo.currentIndexChanged.connect(self._header_changed)
        self.key_table.checkedKeyChanged.connect(self._configuration_changed)

    def _restore_settings(self) -> None:
        geometry = self.settings.value("window/geometry")
        if geometry:
            self.restoreGeometry(geometry)
        if not self.settings.value("window/narrow_width_applied", False, type=bool):
            self.resize(min(self.width(), 880), self.height())
            self.settings.setValue("window/narrow_width_applied", True)
        if not self.settings.value("window/log_height_780_applied", False, type=bool):
            self.resize(self.width(), 780)
            self.settings.setValue("window/log_height_780_applied", True)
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
            if self._close_pending:
                event.ignore()
                return
            answer = QMessageBox.question(self, "작업 중", "현재 작업을 취소하고 프로그램을 종료하시겠습니까?", QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No)
            if answer != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
            self._close_pending = True
            self.cancel_work()
            event.ignore()
            if not self._thread or not self._thread.isRunning():
                self._thread_finished()
            return
        self.settings.setValue("window/geometry", self.saveGeometry())
        event.accept()

    def select_folder(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "취합 폴더 선택", str(self.folder_path or Path.home()))
        if not folder:
            return
        self.log.clear()
        self.folder_path = Path(folder)
        self.folder_edit.setText(folder)
        self.settings.setValue("paths/input_folder", folder)
        self.load_folder()

    def refresh_folder(self) -> None:
        if not self.folder_path or not self.folder_path.is_dir():
            QMessageBox.warning(self, "확인", "먼저 취합 폴더를 선택하십시오.")
            return
        self.log.clear()
        self.load_folder(preserve_base_selection=True)

    def open_folder(self) -> None:
        if self.folder_path is not None:
            self._open_local_path(self.folder_path, self, folder=True)

    def _open_file_from_name(self, index: QModelIndex) -> None:
        if index.column() == self.file_model.FILE_NAME_COLUMN:
            path = index.data(Qt.ItemDataRole.UserRole)
            if path:
                self._open_local_path(Path(path), self)

    def _show_file_menu(self, position: QPoint) -> None:
        path = self.table.indexAt(position).data(Qt.ItemDataRole.UserRole)
        if not path:
            return
        menu = QMenu(self.table)
        open_action = menu.addAction("파일 열기")
        if menu.exec(self.table.viewport().mapToGlobal(position)) == open_action:
            self._open_local_path(Path(path), self)

    def _open_local_path(self, path: Path, parent: QWidget, *, folder: bool = False) -> bool:
        kind = "폴더" if folder else "파일"
        try:
            exists = path.is_dir() if folder else path.is_file()
        except OSError:
            exists = False
        if not exists:
            QMessageBox.warning(parent, f"{kind} 열기", f"경로를 확인할 수 없습니다.\n{path}")
            return False
        if not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
            message = "폴더를 열 수 없습니다." if folder else "파일을 열 수 없습니다."
            QMessageBox.warning(parent, f"{kind} 열기", f"{message}\n{path}")
            return False
        return True

    def load_folder(self, preserve_base_selection: bool = False) -> None:
        if not self.folder_path:
            return
        self.btn_open_folder.setEnabled(True)
        try:
            self.available_files = discover_excel_files(self.folder_path)
        except OSError as exc:
            QMessageBox.critical(self, "폴더 오류", str(exc))
            return
        previous = self.base_file_path if preserve_base_selection else None
        self.base_file_path = previous if previous in self.available_files else None
        self._loading_ui = True
        try:
            self.base_combo.clear()
            self.base_combo.addItem("원본 엑셀을 선택하세요.", None)
            for path in self.available_files:
                self.base_combo.addItem(path.name, str(path))
            selected = self.base_combo.findData(str(self.base_file_path)) if self.base_file_path else 0
            self.base_combo.setCurrentIndex(max(0, selected))
            if self.base_file_path is None:
                self.merge_description_label.clear()
                self.merge_description_label.hide()
                self.key_table.set_headers([])
        finally:
            self._loading_ui = False
        self._refresh_file_records()
        message = "취합 폴더를 새로 고침했습니다." if preserve_base_selection else "취합 폴더를 불러왔습니다."
        self._invalidate_validation(message)
        self._log(f"Excel 파일 {len(self.available_files):,}개를 찾았습니다.")
        if preserve_base_selection and self.base_file_path:
            self._log(f"원본 파일 선택 유지: {self.base_file_path.name}")

    def _refresh_file_records(self) -> None:
        paths = [path for path in self.available_files if not self.base_file_path or path.resolve() != self.base_file_path.resolve()]
        self.file_model.set_records(paths)
        self._update_counts()

    def _base_changed(self, _index: int) -> None:
        if self._loading_ui:
            return
        data = self.base_combo.currentData()
        self.base_file_path = Path(data) if data else None
        self.key_table.set_headers([])
        if not self.base_file_path:
            self._refresh_file_records()
            self._invalidate_validation("원본 파일을 선택하십시오.")
            return
        self._refresh_file_records()
        self._invalidate_validation("원본 파일이 변경되었습니다.")
        self._start_base_inspection(None, auto_detect=True)

    def _header_changed(self, _index: int) -> None:
        if self._loading_ui or not self.base_file_path:
            return
        self._invalidate_validation("헤더 행이 변경되었습니다.")
        self._start_base_inspection(
            self.header_combo.currentIndex() + 1, auto_detect=False
        )

    def _start_base_inspection(
        self, forced_header_row: int | None, auto_detect: bool
    ) -> None:
        if not self.base_file_path or (self._thread and self._thread.isRunning()):
            return
        self._inspection_auto = auto_detect
        self._start_worker(
            BaseInspectionWorker(self.base_file_path, forced_header_row),
            self._inspection_completed, self._inspection_failed,
        )

    def _start_worker(self, worker, completed, failed=None) -> None:
        self._set_busy(True)
        self._thread = QThread(self)
        self._worker = worker
        worker.moveToThread(self._thread)
        self._thread.started.connect(worker.run)
        worker.progress.connect(self._progress_updated)
        worker.completed.connect(completed)
        worker.failed.connect(failed or self._work_failed)
        worker.finished.connect(self._thread.quit)
        self._thread.finished.connect(worker.deleteLater)
        self._thread.finished.connect(self._thread_finished)
        self._thread.start()

    @Slot(object)
    def _inspection_completed(self, inspection: BaseInspection) -> None:
        if self._close_pending:
            return
        self._loading_ui = True
        try:
            if self._inspection_auto:
                self.header_combo.setCurrentIndex(inspection.detected_header_row - 1)
                self.key_table.set_headers(
                    inspection.headers, list(inspection.recommended_keys)
                )
                self._log(
                    f"원본 파일: {self.base_file_path.name} / "
                    f"자동판별 헤더: {inspection.detected_header_row}행"
                )
            else:
                self.key_table.set_headers(
                    inspection.headers, list(inspection.recommended_keys)
                )
        finally:
            self._loading_ui = False
        if inspection.recommended_keys:
            self._log(
                "자동판별 기준 항목: " + " + ".join(inspection.recommended_keys)
            )
        else:
            self._log("자동판별 기준 항목: 찾지 못함 — 기준 항목을 직접 선택하십시오.")
        if inspection.warning:
            self._log(f"[경고] {inspection.warning}")

    @Slot(str)
    def _inspection_failed(self, message: str) -> None:
        if self._close_pending:
            return
        if self._worker and self._worker.was_cancelled:
            self._work_failed(message)
            return
        if self._inspection_auto:
            self._loading_ui = True
            try:
                self.base_file_path = None
                self.base_combo.setCurrentIndex(0)
            finally:
                self._loading_ui = False
            self._refresh_file_records()
            QMessageBox.critical(self, "원본 파일 오류", message)
        else:
            QMessageBox.warning(self, "헤더 행 오류", message)

    def _configuration_changed(self, _checked=False) -> None:
        if self._loading_ui:
            return
        self._update_mode_ui()
        self._update_counts()
        self.settings.setValue("merge/left_mode", self.radio_left.isChecked())
        self.settings.setValue("merge/allow_partial", self.radio_partial.isChecked())
        self._invalidate_validation("병합 설정이 변경되었습니다.")

    def _selection_changed(self) -> None:
        self._update_counts()
        if not self._loading_ui:
            self._invalidate_validation("선택 파일이 변경되었습니다.")

    def _update_mode_ui(self) -> None:
        left = self.radio_left.isChecked()
        self.key_label.setEnabled(left)
        self.key_hint.setEnabled(left)
        self.key_table.setEnabled(left)

    def _update_counts(self) -> None:
        selected_count = len(self.file_model.checked_paths())
        self.file_count_label.setText(
            f"전체 {len(self.file_model.records):,}개 / 선택 {selected_count:,}개"
        )
        has_base_file = self.base_file_path is not None and bool(self.base_combo.currentData())
        self.merge_description_label.setVisible(has_base_file)
        if not has_base_file:
            self.merge_description_label.clear()
            return
        direction = "좌우" if self.radio_left.isChecked() else "아래 위"
        self.merge_description_label.setText(
            f"선택된 {selected_count:,}개 파일의 행들을 {direction}로 합쳐서 파일을 생성합니다."
        )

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
            QMessageBox.warning(self, "확인", "원본 파일을 선택하십시오.")
            return
        files = self.file_model.checked_paths()
        if not files:
            QMessageBox.warning(self, "확인", "검증할 제출 파일을 하나 이상 선택하십시오.")
            return
        if self.radio_left.isChecked() and not self.key_table.selected_keys():
            QMessageBox.warning(self, "확인", "기준 항목을 하나 이상 선택하십시오.")
            return
        if self.radio_left.isChecked() and len(self.key_table.selected_keys()) == self.key_table.rowCount():
            QMessageBox.warning(self, "값 열 없음", "전체 열이 기준 항목입니다. 값을 입력할 열을 하나 이상 남기십시오.")
            return
        self.validation_result = None
        self.btn_merge.setEnabled(False)
        self.log.clear()
        self._log("===== 파일검증 시작 =====")
        self._start_worker(
            ValidationWorker("left" if self.radio_left.isChecked() else "union",
                             self.base_file_path, files, self.header_combo.currentIndex() + 1,
                             self.key_table.selected_keys() if self.radio_left.isChecked() else None),
            self._validation_completed,
        )

    @Slot(object)
    def _validation_completed(self, result: ValidationResult) -> None:
        if self._close_pending:
            return
        self.validation_result = result
        self.file_model.apply_validation(result.file_results)
        self._log_issues(result.issues)
        self._log(f"선택 파일: {len(result.files):,}개")
        self._log(f"정상 파일: {len(result.normal_paths):,}개")
        self._log(f"경고 파일: {len(result.warning_paths):,}개")
        self._log(f"오류 파일: {len(result.error_paths):,}개")
        self._log(f"검증 시간: {result.elapsed:.2f}초")
        self._log("===== 파일검증 종료 =====")
        self.btn_merge.setEnabled(self._can_merge(result))
        if not result.base_ok:
            QMessageBox.critical(self, "원본 파일 오류", "원본 파일 검증에 실패했습니다. 로그를 확인하십시오.")
        elif not result.normal_paths:
            QMessageBox.warning(self, "검증 실패", "정상으로 병합할 제출 파일이 없습니다.")
        elif result.error_paths and self.radio_all_normal.isChecked():
            QMessageBox.warning(self, "오류 파일 발견", "오류 파일이 있어 현재 정책으로는 병합할 수 없습니다.\n오류를 수정하거나 제외 정책을 선택한 뒤 다시 검증하십시오.")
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
            QMessageBox.warning(self, "재검증 필요", "검증 후 원본 파일 또는 제출 파일이 변경되었습니다. 다시 검증하십시오.")
            return
        paths = result.normal_paths
        if result.error_paths:
            names = "\n".join(f"- {path.name}" for path in result.error_paths[:20])
            answer = QMessageBox.question(self, "오류 파일 제외 확인", f"정상 파일 {len(paths):,}개만 병합하고 오류 파일 {len(result.error_paths):,}개를 제외하시겠습니까?\n\n{names}", QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No)
            if answer != QMessageBox.StandardButton.Yes:
                return
        output = result_path_for(result.base_path)
        if output.exists():
            answer = QMessageBox.question(self, "결과 파일 덮어쓰기", f"기존 결과 파일을 덮어쓰시겠습니까?\n\n{output}", QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No)
            if answer != QMessageBox.StandardButton.Yes:
                return
        if not self._validation_still_current(result):
            self._invalidate_validation("확인 중 파일이 변경되었습니다.")
            QMessageBox.warning(self, "재검증 필요", "확인 중 파일이 변경되었습니다. 다시 검증하십시오.")
            return
        self._log("===== 병합 시작 =====")
        self._start_worker(MergeWorker(result, paths, output), self._merge_completed)

    def _validation_still_current(self, result: ValidationResult) -> bool:
        if self.base_file_path != result.base_path or self.file_model.checked_paths() != result.files:
            return False
        if ("left" if self.radio_left.isChecked() else "union") != result.mode:
            return False
        if self.header_combo.currentIndex() + 1 != result.header_row:
            return False
        if result.mode == "left" and tuple(self.key_table.selected_keys()) != result.key:
            return False
        return validation_files_current(result)

    @Slot(object)
    def _merge_completed(self, summary: MergeSummary) -> None:
        if self._close_pending:
            return
        self._log(f"결과 파일: {summary.output_path}")
        self._log(f"병합 파일: {summary.file_count:,}개")
        self._log(f"결과 행: {summary.row_count:,}행")
        if summary.warning_count:
            self._log(f"기준값 변경: {summary.warning_count:,}셀")
        self._log(f"처리 시간: {summary.elapsed:.2f}초")
        self._log("===== 병합 종료 =====")
        dialog = QDialog(self)
        dialog.setWindowTitle("병합 완료")
        dialog.setMinimumWidth(440)
        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(10)

        heading = QLabel("Excel 병합이 완료되었습니다.")
        heading_font = heading.font()
        heading_font.setBold(True)
        heading.setFont(heading_font)
        layout.addWidget(heading)

        details = QLabel(
            f"결과: {summary.output_path}\n"
            f"파일 {summary.file_count:,}개 · 결과 {summary.row_count:,}행 · "
            f"처리 시간 {summary.elapsed:.2f}초"
        )
        details.setTextFormat(Qt.TextFormat.PlainText)
        details.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        details.setWordWrap(True)
        layout.addWidget(details)

        buttons = QHBoxLayout()
        buttons.addStretch()
        open_result = QPushButton("결과 열기")
        open_result.setDefault(True)
        open_result.setStyleSheet(
            "QPushButton { background: #0968b8; color: white; border: 1px solid #0968b8;"
            " border-radius: 4px; padding: 5px 14px; font-weight: bold; }"
            "QPushButton:hover { background: #07599d; }"
            "QPushButton:pressed { background: #064981; }"
            "QPushButton:focus { border: 2px solid #00345c; padding: 4px 13px; }"
        )
        close = QPushButton("닫기")
        close.setAutoDefault(False)

        def open_output() -> None:
            if self._open_local_path(summary.output_path, dialog):
                dialog.accept()

        open_result.clicked.connect(open_output)
        close.clicked.connect(dialog.reject)
        buttons.addWidget(open_result)
        buttons.addWidget(close)
        layout.addLayout(buttons)
        dialog.exec()

    @Slot(str)
    def _work_failed(self, message: str) -> None:
        self._log(f"[오류] {message}")
        if self._close_pending:
            return
        cancelled = bool(self._worker and self._worker.was_cancelled)
        QMessageBox.warning(self, "작업 취소" if cancelled else "작업 오류", message)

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
        if self._close_pending:
            self.close()

    def cancel_work(self) -> None:
        if self._worker:
            self.progress_label.setText("취소 요청 중...")
            self._worker.cancel()
            self.btn_cancel.setEnabled(False)

    def _set_busy(self, busy: bool) -> None:
        widgets = (self.btn_folder, self.btn_refresh, self.base_combo, self.header_combo, self.key_table, self.radio_union, self.radio_left, self.radio_all_normal, self.radio_partial, self.table, self.btn_validate, self.btn_merge, self.btn_save_log)
        for widget in widgets:
            widget.setEnabled(not busy)
        self.btn_open_folder.setEnabled(not busy and self.folder_path is not None)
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
        for issue in issues:
            if issue.item.startswith((
                "제출 파일 간 기준 항목 중복",
                "원본파일에 없는 기준항목",
            )):
                self._log(f"[{issue.severity}] {issue.item}")
                self._log(issue.detail)
                if issue.action:
                    self._log(f"조치: {issue.action}")
                continue
            line = f"[{issue.severity}] {issue.file_name} | {issue.item} | {issue.detail}"
            if issue.sheet_name:
                line += f" | 시트: {issue.sheet_name}"
            if issue.cell_address:
                line += f" | 위치: {issue.cell_address}"
            if issue.expected_value:
                line += f" | 기준값: {issue.expected_value}"
            if issue.actual_value:
                line += f" | 제출값: {issue.actual_value}"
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
        lines = [line for line in text.splitlines() if line.strip()]
        if lines:
            self.log.appendPlainText("\n".join(lines))



def main() -> None:
    app = QApplication(sys.argv)
    default_font = app.font()
    default_font.setPointSize(10)
    app.setFont(default_font)
    app.setOrganizationName(ORGANIZATION_NAME)
    app.setApplicationName(APP_NAME)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
