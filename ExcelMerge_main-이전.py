import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from PySide6.QtCore import QObject, QSettings, QSignalBlocker, QThread, Signal, Slot, Qt
from PySide6.QtWidgets import (
    QApplication, QButtonGroup, QComboBox, QFileDialog, QGroupBox,
    QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMainWindow, QMessageBox,
    QPlainTextEdit, QPushButton, QRadioButton, QTableWidget,
    QTableWidgetItem, QVBoxLayout, QWidget,
)

APP_NAME = "ExcelMerge"
ORGANIZATION_NAME = "JungJun-hwa"
EXCEL_PATTERNS = ("*.xlsx", "*.xlsm")


def is_blank(value) -> bool:
    if pd.isna(value):
        return True
    return str(value).strip() == ""


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(col).strip() for col in df.columns]
    return df


def normalize_key(value) -> str | None:
    """Excel 식별값을 비교 가능한 문자열로 정규화합니다."""
    if is_blank(value):
        return None
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def active_row_mask(df: pd.DataFrame, columns: list[str]) -> pd.DataFrame:
    """업무 열 중 하나라도 값이 있는 행을 벡터 연산으로 찾습니다."""
    values = df[columns]
    return values.notna() & values.astype(str).apply(lambda col: col.str.strip().ne(""))


def build_merge_result(
    union_mode: bool,
    frames: list[pd.DataFrame],
    base_df: pd.DataFrame | None,
    key: str | None,
) -> pd.DataFrame:
    if union_mode:
        return pd.concat(frames, ignore_index=True)

    result = base_df.copy()
    value_columns = [col for col in result.columns if col != key]
    key_to_index = {
        normalized: idx
        for idx, value in result[key].items()
        if (normalized := normalize_key(value)) is not None
    }
    for df in frames:
        active_df = df.loc[active_row_mask(df, value_columns).any(axis=1)]
        for _, submit_row in active_df.iterrows():
            key_value = normalize_key(submit_row[key])
            base_index = key_to_index.get(key_value)
            if base_index is None:
                continue
            for col in value_columns:
                value = submit_row[col]
                if not is_blank(value):
                    result.at[base_index, col] = value
    return result


class MergeWorker(QObject):
    completed = Signal(object)
    failed = Signal(str)
    finished = Signal()

    def __init__(self, union_mode, frames, base_df, key, output_path):
        super().__init__()
        self.union_mode = union_mode
        self.frames = frames
        self.base_df = base_df
        self.key = key
        self.output_path = output_path

    @Slot()
    def run(self):
        try:
            result = build_merge_result(
                self.union_mode, self.frames, self.base_df, self.key
            )
            result.to_excel(self.output_path, index=False, engine="openpyxl")
            self.completed.emit((result, self.output_path))
        except Exception as exc:
            self.failed.emit(str(exc))
        finally:
            self.finished.emit()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} 1.0.0")
        self.resize(1050, 720)

        self.folder_path: Path | None = None
        self.base_file_path: Path | None = None
        self.settings = QSettings()
        self._validated_frames: dict[Path, pd.DataFrame] = {}
        self._validated_base_df: pd.DataFrame | None = None
        self._merge_thread: QThread | None = None
        self._merge_worker: MergeWorker | None = None

        self._build_ui()
        self._restore_settings()
        self._update_mode_ui()

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(16, 16, 16, 16)
        root.setSpacing(12)

        # 취합 방식
        mode_box = QGroupBox("취합 방식")
        mode_layout = QHBoxLayout(mode_box)
        self.radio_union = QRadioButton("제출자료 이어붙이기")
        self.radio_left = QRadioButton("기준목록 유지 후 제출값 병합")
        self.radio_left.setChecked(True)

        self.mode_group = QButtonGroup(self)
        self.mode_group.addButton(self.radio_union)
        self.mode_group.addButton(self.radio_left)
        mode_layout.addWidget(self.radio_union)
        mode_layout.addWidget(self.radio_left)
        mode_layout.addStretch()

        self.radio_left.toggled.connect(self._mode_toggled)
        root.addWidget(mode_box)

        # 취합 대상 폴더
        folder_row = QHBoxLayout()
        folder_row.addWidget(QLabel("취합 대상 폴더"))
        self.folder_edit = QLineEdit()
        self.folder_edit.setReadOnly(True)
        self.folder_edit.setPlaceholderText("관서별 제출 Excel 파일이 들어 있는 폴더를 선택하십시오.")
        folder_row.addWidget(self.folder_edit, 1)
        self.btn_folder = QPushButton("폴더 선택...")
        self.btn_folder.clicked.connect(self.select_folder)
        folder_row.addWidget(self.btn_folder)
        root.addLayout(folder_row)

        # 기준 파일 + 식별 열
        base_row = QHBoxLayout()
        self.base_label = QLabel("기준 파일")
        base_row.addWidget(self.base_label)
        self.base_edit = QLineEdit()
        self.base_edit.setReadOnly(True)
        self.base_edit.setPlaceholderText("LEFT JOIN의 왼쪽 기준이 될 Excel 파일을 선택하십시오.")
        base_row.addWidget(self.base_edit, 1)
        self.btn_base = QPushButton("기준 파일 선택...")
        self.btn_base.clicked.connect(self.select_base_file)
        base_row.addWidget(self.btn_base)
        self.key_label = QLabel("식별 열")
        base_row.addWidget(self.key_label)
        self.key_combo = QComboBox()
        self.key_combo.setMinimumWidth(150)
        base_row.addWidget(self.key_combo)
        root.addLayout(base_row)

        # 전체선택/해제
        select_row = QHBoxLayout()
        self.file_count_label = QLabel("전체 0개 / 선택 0개")
        select_row.addWidget(self.file_count_label)
        select_row.addStretch()
        self.btn_select_all = QPushButton("전체 선택")
        self.btn_select_all.clicked.connect(lambda: self.set_all_checked(True))
        select_row.addWidget(self.btn_select_all)
        self.btn_select_none = QPushButton("전체 해제")
        self.btn_select_none.clicked.connect(lambda: self.set_all_checked(False))
        select_row.addWidget(self.btn_select_none)
        root.addLayout(select_row)

        # 파일 목록
        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels(["선택", "파일명", "크기", "수정일시", "행 수", "상태"])
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)

        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)

        self.table.itemChanged.connect(self._table_item_changed)
        root.addWidget(self.table, 1)

        # 실행 버튼
        action_row = QHBoxLayout()
        action_row.addStretch()
        self.btn_validate = QPushButton("자료 검증")
        self.btn_validate.clicked.connect(self.validate_files)
        action_row.addWidget(self.btn_validate)
        self.btn_merge = QPushButton("머지 실행")
        self.btn_merge.clicked.connect(self.merge_files)
        action_row.addWidget(self.btn_merge)
        root.addLayout(action_row)

        # 로그
        log_box = QGroupBox("처리 결과")
        log_layout = QVBoxLayout(log_box)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setPlaceholderText("폴더를 선택하면 Excel 파일 목록이 표시됩니다.")
        log_layout.addWidget(self.log)
        root.addWidget(log_box)

    def _mode_toggled(self, _checked: bool):
        self._update_mode_ui()
        self.settings.setValue("merge/left_mode", self.radio_left.isChecked())

    def _restore_settings(self):
        geometry = self.settings.value("window/geometry")
        if geometry:
            self.restoreGeometry(geometry)
        self.radio_left.setChecked(
            self.settings.value("merge/left_mode", True, type=bool)
        )
        last_folder = self.settings.value("paths/input_folder", "", type=str)
        if last_folder and Path(last_folder).is_dir():
            self.folder_path = Path(last_folder)
            self.folder_edit.setText(last_folder)
            self.load_excel_file_list()

    def closeEvent(self, event):
        if self._merge_thread and self._merge_thread.isRunning():
            QMessageBox.information(self, "작업 중", "머지 작업이 끝난 뒤 프로그램을 종료하십시오.")
            event.ignore()
            return
        self.settings.setValue("window/geometry", self.saveGeometry())
        event.accept()

    def _update_mode_ui(self):
        left_mode = self.radio_left.isChecked()
        self.base_label.setEnabled(left_mode)
        self.base_edit.setEnabled(left_mode)
        self.btn_base.setEnabled(left_mode)
        self.key_label.setEnabled(left_mode)
        self.key_combo.setEnabled(left_mode)

        if hasattr(self, "log"):
            if left_mode:
                self._log("취합 방식: 기준목록 유지 후 제출값 병합")
            else:
                self._log("취합 방식: 제출자료 이어붙이기")

    def select_folder(self):
        folder = QFileDialog.getExistingDirectory(
            self,
            "취합 대상 폴더 선택",
            str(self.folder_path or Path.home()),
        )
        if not folder:
            return

        self.folder_path = Path(folder)
        self.settings.setValue("paths/input_folder", str(self.folder_path))
        self.folder_edit.setText(str(self.folder_path))
        self.load_excel_file_list()

    def select_base_file(self):
        start_dir = str(self.folder_path or Path.home())
        filename, _ = QFileDialog.getOpenFileName(
            self,
            "기준 Excel 파일 선택",
            start_dir,
            "Excel 파일 (*.xlsx *.xlsm)",
        )
        if not filename:
            return

        self.base_file_path = Path(filename)
        self.settings.setValue("paths/base_folder", str(self.base_file_path.parent))
        self.base_edit.setText(str(self.base_file_path))

        # try:
        df = self.read_excel(self.base_file_path)
        #except Exception as exc:
        #    QMessageBox.critical(self, "기준 파일 오류", f"기준 파일을 읽을 수 없습니다.\n\n{exc}")
        #    self.base_file_path = None
        #    self.base_edit.clear()
        #    self.key_combo.clear()
        #    return

        self.key_combo.clear()
        self.key_combo.addItems([str(col) for col in df.columns])

        # 열 이름이 IP이면 자동 선택
        for index in range(self.key_combo.count()):
            if self.key_combo.itemText(index).strip().lower() == "ip":
                self.key_combo.setCurrentIndex(index)
                break

        self._uncheck_base_file_if_listed()
        self._log(f"기준 파일 선택: {self.base_file_path.name} ({len(df):,}행 / {len(df.columns):,}열)")

    def load_excel_file_list(self):
        blocker = QSignalBlocker(self.table)
        self.table.setRowCount(0)

        files: list[Path] = []
        for pattern in EXCEL_PATTERNS:
            files.extend(self.folder_path.glob(pattern))

        # Excel 임시파일과 ExcelMerge 결과파일은 자동 제외
        files = sorted(
            {
                p.resolve()
                for p in files
                if not p.name.startswith("~$")
                and not p.name.lower().startswith("excelmerge_")
            },
            key=lambda p: p.name.lower(),
        )

        for path in files:
            row = self.table.rowCount()
            self.table.insertRow(row)

            check_item = QTableWidgetItem()
            check_item.setFlags(
                Qt.ItemFlag.ItemIsEnabled
                | Qt.ItemFlag.ItemIsSelectable
                | Qt.ItemFlag.ItemIsUserCheckable
            )
            check_item.setCheckState(Qt.CheckState.Checked)
            check_item.setData(Qt.ItemDataRole.UserRole, str(path))
            self.table.setItem(row, 0, check_item)

            self.table.setItem(row, 1, QTableWidgetItem(path.name))
            try:
                file_stat = path.stat()
                size_text = self.format_size(file_stat.st_size)
                modified = datetime.fromtimestamp(file_stat.st_mtime).strftime("%Y-%m-%d %H:%M")
                initial_status = "대기"
            except OSError as exc:
                size_text, modified = "-", "-"
                initial_status = f"파일 정보 오류: {exc}"
            self.table.setItem(row, 2, QTableWidgetItem(size_text))
            self.table.setItem(row, 3, QTableWidgetItem(modified))
            self.table.setItem(row, 4, QTableWidgetItem("-"))
            self.table.setItem(row, 5, QTableWidgetItem(initial_status))

        del blocker
        self._uncheck_base_file_if_listed()
        self.update_file_count()
        self._log(f"폴더에서 Excel 파일 {len(files)}개를 찾았습니다.")

    def _uncheck_base_file_if_listed(self):
        if not self.base_file_path:
            return

        base_resolved = self.base_file_path.resolve()
        with QSignalBlocker(self.table):
            for row in range(self.table.rowCount()):
                item = self.table.item(row, 0)
                file_path = Path(item.data(Qt.ItemDataRole.UserRole))
                if file_path.resolve() == base_resolved:
                    item.setCheckState(Qt.CheckState.Unchecked)
                    self.table.item(row, 5).setText("기준 파일 - 취합 대상 제외")
        self.update_file_count()

    def _table_item_changed(self, item):
        if item.column() == 0:
            self.update_file_count()

    def set_all_checked(self, checked: bool):
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        with QSignalBlocker(self.table):
            for row in range(self.table.rowCount()):
                item = self.table.item(row, 0)
                path = Path(item.data(Qt.ItemDataRole.UserRole))

                if (
                    checked
                    and self.radio_left.isChecked()
                    and self.base_file_path
                    and path.resolve() == self.base_file_path.resolve()
                ):
                    item.setCheckState(Qt.CheckState.Unchecked)
                    continue

                item.setCheckState(state)

        self.update_file_count()

    def update_file_count(self):
        self.file_count_label.setText(
            f"전체 {self.table.rowCount()}개 / 선택 {len(self.get_checked_files())}개"
        )

    def get_checked_files(self) -> list[Path]:
        result = []
        for row in range(self.table.rowCount()):
            item = self.table.item(row, 0)
            if item and item.checkState() == Qt.CheckState.Checked:
                result.append(Path(item.data(Qt.ItemDataRole.UserRole)))
        return result

    @staticmethod
    def read_excel(path: Path) -> pd.DataFrame:
        # 첫 번째 시트를 사용합니다.
        return normalize_columns(pd.read_excel(path, dtype=object))

    def validate_files(self) -> bool:
        self._validated_frames.clear()
        self._validated_base_df = None
        files = self.get_checked_files()
        if not files:
            QMessageBox.warning(self, "확인", "머지할 Excel 파일을 하나 이상 선택하십시오.")
            return False

        self._log("")
        self._log("===== 자료 검증 시작 =====")
        ok = self.validate_union(files) if self.radio_union.isChecked() else self.validate_left_merge(files)
        self._log("===== 자료 검증 종료 =====")
        return ok

    def validate_union(self, files: list[Path]) -> bool:
        reference_columns = None
        error_count = 0
        total_rows = 0

        for path in files:
            try:
                df = self.read_excel(path)
                self._validated_frames[path.resolve()] = df
                total_rows += len(df)
                columns = list(df.columns)

                if reference_columns is None:
                    reference_columns = columns
                    status = "정상"
                elif columns != reference_columns:
                    status = "열 구조 불일치"
                    error_count += 1
                else:
                    status = "정상"

                self._set_file_status(path, len(df), status)
            except Exception as exc:
                error_count += 1
                self._set_file_status(path, "-", f"오류: {exc}")

        self._log(f"선택 파일: {len(files):,}개")
        self._log(f"전체 행 수: {total_rows:,}행")
        self._log(f"오류/불일치: {error_count:,}개")

        if error_count:
            QMessageBox.warning(
                self, "검증 결과",
                "열 구조가 다른 파일 또는 읽기 오류가 있습니다.\n파일 목록의 상태를 확인하십시오."
            )
            return False

        QMessageBox.information(self, "검증 완료", "이어붙이기 자료 검증이 완료되었습니다.")
        return True

    def validate_left_merge(self, files: list[Path]) -> bool:
        if not self.base_file_path:
            QMessageBox.warning(self, "확인", "먼저 기준 Excel 파일을 선택하십시오.")
            return False
        if not self.key_combo.currentText():
            QMessageBox.warning(self, "확인", "식별 열을 선택하십시오.")
            return False

        key = self.key_combo.currentText().strip()

        try:
            base_df = self.read_excel(self.base_file_path)
            self._validated_base_df = base_df
        except Exception as exc:
            QMessageBox.critical(self, "기준 파일 오류", str(exc))
            return False

        if key not in base_df.columns:
            QMessageBox.warning(self, "식별 열 오류", f"기준 파일에 '{key}' 열이 없습니다.")
            return False

        base_keys = base_df[key].map(normalize_key).dropna()
        duplicated_base = base_keys[base_keys.duplicated(keep=False)]

        if not duplicated_base.empty:
            QMessageBox.warning(
                self, "기준 파일 오류",
                f"기준 파일의 식별 열 '{key}'에 중복값이 {duplicated_base.nunique():,}개 있습니다.\n"
                "기준목록은 식별값이 유일해야 합니다."
            )
            return False

        base_key_set = set(base_keys)
        active_key_sources: dict[str, list[str]] = {}
        total_active = 0
        unknown_key_count = 0
        error_count = 0

        for path in files:
            try:
                df = self.read_excel(path)
                self._validated_frames[path.resolve()] = df

                if key not in df.columns:
                    error_count += 1
                    self._set_file_status(path, len(df), f"식별 열 '{key}' 없음")
                    continue

                value_columns = [col for col in base_df.columns if col != key]
                missing_columns = [col for col in value_columns if col not in df.columns]
                if missing_columns:
                    error_count += 1
                    self._set_file_status(path, len(df), "열 누락: " + ", ".join(missing_columns[:3]))
                    continue

                # 식별 열을 제외한 업무 열 중 하나라도 값이 있는 행만 실제 작성행으로 판단
                active_mask = active_row_mask(df, value_columns).any(axis=1)
                active_df = df.loc[active_mask].copy()
                total_active += len(active_df)
                unknown_in_file = 0

                for _, row in active_df.iterrows():
                    raw_key = row[key]
                    if is_blank(raw_key):
                        unknown_in_file += 1
                        continue

                    key_value = normalize_key(raw_key)
                    if key_value not in base_key_set:
                        unknown_in_file += 1
                        continue

                    active_key_sources.setdefault(key_value, []).append(path.name)

                unknown_key_count += unknown_in_file
                status = (
                    f"경고 - 기준 외/빈 식별값 {unknown_in_file}건"
                    if unknown_in_file
                    else f"정상 - 작성 {len(active_df)}건"
                )
                self._set_file_status(path, len(df), status)

            except Exception as exc:
                error_count += 1
                self._set_file_status(path, "-", f"오류: {exc}")

        # 같은 IP 등에 두 파일 이상이 실제 값을 입력했다면 자동 덮어쓰지 않음
        conflicts = {
            key_value: sources
            for key_value, sources in active_key_sources.items()
            if len(sources) > 1
        }

        unique_written = len(active_key_sources)
        missing_count = max(len(base_key_set) - unique_written, 0)

        self._log(f"기준 식별값: {len(base_key_set):,}건")
        self._log(f"제출 파일: {len(files):,}개")
        self._log(f"실제 작성 행: {total_active:,}건")
        self._log(f"작성된 고유 식별값: {unique_written:,}건")
        self._log(f"미작성 식별값: {missing_count:,}건")
        self._log(f"기준 외/빈 식별값: {unknown_key_count:,}건")
        self._log(f"중복 작성 식별값: {len(conflicts):,}건")
        self._log(f"파일 구조 오류: {error_count:,}개")

        if conflicts:
            self._log("")
            self._log("[중복 작성 식별값 예시]")
            for key_value, sources in list(conflicts.items())[:20]:
                self._log(f"{key_value} -> {', '.join(sources)}")

        if error_count:
            QMessageBox.warning(
                self, "검증 실패",
                "식별 열 또는 열 구조가 맞지 않는 파일이 있습니다.\n파일 목록의 상태를 확인하십시오."
            )
            return False

        if conflicts:
            QMessageBox.warning(
                self, "중복 작성 발견",
                f"동일한 '{key}'에 둘 이상의 제출 파일이 값을 작성한 경우가 {len(conflicts):,}건 있습니다.\n\n"
                "값을 임의로 덮어쓰지 않도록 머지를 중단합니다.\n제출 자료를 확인한 뒤 다시 실행하십시오."
            )
            return False

        QMessageBox.information(
            self, "검증 완료",
            f"기준 {len(base_key_set):,}건을 유지하여 병합할 수 있습니다.\n"
            f"작성 {unique_written:,}건 / 미작성 {missing_count:,}건"
        )
        return True

    def merge_files(self):
        if not self.validate_files():
            return

        files = self.get_checked_files()
        default_dir = self.folder_path or Path.home()
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        default_name = default_dir / f"ExcelMerge_{timestamp}.xlsx"

        output, _ = QFileDialog.getSaveFileName(
            self, "머지 결과 저장", str(default_name), "Excel 파일 (*.xlsx)"
        )
        if not output:
            return

        output_path = Path(output)
        if output_path.suffix.lower() != ".xlsx":
            output_path = output_path.with_suffix(".xlsx")
        self.settings.setValue("paths/output_folder", str(output_path.parent))
        frames = [self._validated_frames[path.resolve()] for path in files]
        self._set_busy(True)
        self._log("머지 및 Excel 저장을 시작합니다...")
        self._merge_thread = QThread(self)
        self._merge_worker = MergeWorker(
            self.radio_union.isChecked(),
            frames,
            self._validated_base_df,
            None if self.radio_union.isChecked() else self.key_combo.currentText().strip(),
            output_path,
        )
        self._merge_worker.moveToThread(self._merge_thread)
        self._merge_thread.started.connect(self._merge_worker.run)
        self._merge_worker.completed.connect(self._merge_completed)
        self._merge_worker.failed.connect(self._merge_failed)
        self._merge_worker.finished.connect(self._merge_thread.quit)
        self._merge_worker.finished.connect(self._merge_worker.deleteLater)
        self._merge_thread.finished.connect(self._merge_finished)
        self._merge_thread.start()

    def _set_busy(self, busy: bool):
        for widget in (
            self.btn_folder, self.btn_base, self.btn_validate, self.btn_merge,
            self.btn_select_all, self.btn_select_none, self.radio_union,
            self.radio_left, self.table, self.key_combo,
        ):
            widget.setEnabled(not busy)
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor) if busy else QApplication.restoreOverrideCursor()

    @Slot(object)
    def _merge_completed(self, payload):
        result, output_path = payload
        self._log("")
        self._log(f"머지 완료: {output_path}")
        self._log(f"결과 행 수: {len(result):,}행")
        QMessageBox.information(
            self, "완료",
            f"Excel 취합이 완료되었습니다.\n\n결과: {output_path}\n행 수: {len(result):,}행"
        )

    @Slot(str)
    def _merge_failed(self, message: str):
        self._log(f"머지 실패: {message}")
        QMessageBox.critical(self, "머지 오류", f"머지 중 오류가 발생했습니다.\n\n{message}")

    @Slot()
    def _merge_finished(self):
        self._set_busy(False)
        if self._merge_thread:
            self._merge_thread.deleteLater()
        self._merge_thread = None
        self._merge_worker = None

    def merge_union(self, files: list[Path]) -> pd.DataFrame:
        frames = [self.read_excel(path) for path in files]
        return pd.concat(frames, ignore_index=True)

    def merge_left(self, files: list[Path]) -> pd.DataFrame:
        """
        기준 파일의 행 수와 순서를 그대로 유지합니다.
        제출 파일에서 식별 열 외에 값이 입력된 행만 찾아,
        같은 식별값의 기준 행에 제출값을 채웁니다.
        """
        key = self.key_combo.currentText().strip()
        base_df = self.read_excel(self.base_file_path).copy()
        value_columns = [col for col in base_df.columns if col != key]

        key_to_index = {}
        for idx, value in base_df[key].items():
            key_value = normalize_key(value)
            if key_value is not None:
                key_to_index[key_value] = idx

        for path in files:
            df = self.read_excel(path)
            active_mask = active_row_mask(df, value_columns).any(axis=1)
            active_df = df.loc[active_mask]

            for _, submit_row in active_df.iterrows():
                raw_key = submit_row[key]
                if is_blank(raw_key):
                    continue

                key_value = normalize_key(raw_key)
                base_index = key_to_index.get(key_value)

                # 기준에 없는 식별값은 기준 모수를 늘리지 않음
                if base_index is None:
                    continue

                for col in value_columns:
                    value = submit_row[col]
                    if not is_blank(value):
                        base_df.at[base_index, col] = value

        return base_df

    def _set_file_status(self, path: Path, row_count, status: str):
        target = path.resolve()
        for row in range(self.table.rowCount()):
            item = self.table.item(row, 0)
            item_path = Path(item.data(Qt.ItemDataRole.UserRole)).resolve()
            if item_path == target:
                self.table.item(row, 4).setText(str(row_count))
                self.table.item(row, 5).setText(status)
                break

    def _log(self, text: str):
        if hasattr(self, "log"):
            self.log.appendPlainText(text)

    @staticmethod
    def format_size(size: int) -> str:
        if size < 1024:
            return f"{size} B"
        if size < 1024 * 1024:
            return f"{size / 1024:.1f} KB"
        return f"{size / (1024 * 1024):.1f} MB"


def main():
    app = QApplication(sys.argv)
    app.setOrganizationName(ORGANIZATION_NAME)
    app.setApplicationName(APP_NAME)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
