"""CSV -> UTF-8 BOM 변환기 GUI (PySide6).

macOS / Windows에서 동일하게 동작하며, CSV 파일을 드래그앤드롭하거나
파일 선택 버튼으로 골라 UTF-8 with BOM 형식으로 변환해 저장한다.
"""
from __future__ import annotations

import os
import subprocess
import sys
from datetime import datetime

from PySide6.QtCore import Qt, QSettings, QThread, Signal
from PySide6.QtGui import QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from converter import HAS_OPENPYXL, ConversionError, convert_csv_file, convert_csv_to_xlsx

ORG_NAME = "NextLab"
APP_NAME = "CSVEncodingFixer"


class ConversionWorker(QThread):
    """GUI가 멈추지 않도록 백그라운드 스레드에서 변환을 수행한다."""

    file_succeeded = Signal(str, str, str, str)  # source, format_label, encoding, output
    file_failed = Signal(str, str, str)  # source, format_label, reason
    finished_all = Signal()

    def __init__(self, paths, output_dir: str | None = None, also_xlsx: bool = False):
        super().__init__()
        self._paths = paths
        self._output_dir = output_dir
        self._also_xlsx = also_xlsx

    def run(self):
        for path in self._paths:
            self._convert_one(path, "CSV (UTF-8 BOM)", convert_csv_file)
            if self._also_xlsx:
                self._convert_one(path, "Excel (xlsx)", convert_csv_to_xlsx)
        self.finished_all.emit()

    def _convert_one(self, path: str, format_label: str, converter_fn) -> None:
        try:
            result = converter_fn(path, output_dir=self._output_dir)
            self.file_succeeded.emit(
                result.source_path, format_label, result.encoding_used, result.output_path
            )
        except ConversionError as exc:
            self.file_failed.emit(path, format_label, str(exc))
        except Exception as exc:  # 예상 못한 오류도 GUI를 죽이지 않고 표시
            self.file_failed.emit(path, format_label, f"알 수 없는 오류: {exc}")


class DropArea(QLabel):
    """CSV 파일을 드래그앤드롭할 수 있는 영역."""

    files_dropped = Signal(list)

    def __init__(self):
        super().__init__("CSV 파일을 여기에\n드래그앤드롭 하세요\n\n(여러 개 동시 가능)")
        self.setAlignment(Qt.AlignCenter)
        self.setAcceptDrops(True)
        self.setMinimumHeight(220)
        self.setStyleSheet(
            "QLabel {"
            " border: 2px dashed #888;"
            " border-radius: 12px;"
            " font-size: 16px;"
            " color: #555;"
            " background-color: #fafafa;"
            "}"
        )

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent):
        paths = [url.toLocalFile() for url in event.mimeData().urls() if url.isLocalFile()]
        event.acceptProposedAction()
        if paths:
            self.files_dropped.emit(paths)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("CSV 인코딩 변환기 (UTF-8 BOM)")
        self.resize(640, 480)

        self.settings = QSettings(ORG_NAME, APP_NAME)
        self.last_output_dir = self.settings.value("last_output_dir", "") or ""
        self.custom_output_dir = self.settings.value("custom_output_dir", "") or ""
        use_same_folder = self.settings.value("use_same_folder", True)
        if isinstance(use_same_folder, str):  # QSettings는 bool을 문자열로 되돌리기도 함
            use_same_folder = use_same_folder.lower() == "true"

        self.drop_area = DropArea()
        self.drop_area.files_dropped.connect(self.handle_files)

        self.select_button = QPushButton("파일 선택")
        self.select_button.clicked.connect(self.on_select_files)

        self.open_folder_button = QPushButton("출력 폴더 열기")
        self.open_folder_button.clicked.connect(self.on_open_output_folder)
        self.open_folder_button.setEnabled(bool(self.last_output_dir))

        self.same_folder_checkbox = QCheckBox("원본 파일과 같은 폴더에 저장")
        self.same_folder_checkbox.setChecked(use_same_folder)
        self.same_folder_checkbox.toggled.connect(self.on_same_folder_toggled)

        self.output_dir_edit = QLineEdit(self.custom_output_dir)
        self.output_dir_edit.setReadOnly(True)
        self.output_dir_edit.setPlaceholderText("저장할 폴더를 선택하세요...")

        self.browse_button = QPushButton("찾아보기...")
        self.browse_button.clicked.connect(self.on_browse_output_dir)

        also_xlsx = self.settings.value("also_xlsx", False)
        if isinstance(also_xlsx, str):
            also_xlsx = also_xlsx.lower() == "true"

        self.xlsx_checkbox = QCheckBox("Excel(.xlsx) 파일로도 저장")
        self.xlsx_checkbox.setChecked(also_xlsx and HAS_OPENPYXL)
        self.xlsx_checkbox.toggled.connect(self.on_xlsx_toggled)
        if not HAS_OPENPYXL:
            self.xlsx_checkbox.setEnabled(False)
            self.xlsx_checkbox.setToolTip("openpyxl 패키지가 설치되어 있지 않습니다. (pip install openpyxl)")

        self.log_area = QTextEdit()
        self.log_area.setReadOnly(True)

        button_row = QHBoxLayout()
        button_row.addWidget(self.select_button)
        button_row.addWidget(self.open_folder_button)

        output_dir_row = QHBoxLayout()
        output_dir_row.addWidget(self.output_dir_edit)
        output_dir_row.addWidget(self.browse_button)

        layout = QVBoxLayout()
        layout.addWidget(self.drop_area, stretch=2)
        layout.addLayout(button_row)
        layout.addWidget(self.same_folder_checkbox)
        layout.addLayout(output_dir_row)
        layout.addWidget(self.xlsx_checkbox)
        layout.addWidget(QLabel("변환 로그"))
        layout.addWidget(self.log_area, stretch=3)

        central = QWidget()
        central.setLayout(layout)
        self.setCentralWidget(central)

        self._worker: ConversionWorker | None = None

        self._update_output_dir_row_enabled(use_same_folder)

        if self.last_output_dir:
            self.log(f"이전 변환 결과 폴더: {self.last_output_dir}")

    def log(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_area.append(f"[{timestamp}] {message}")

    def on_select_files(self) -> None:
        paths, _ = QFileDialog.getOpenFileNames(
            self, "CSV 파일 선택", "", "CSV 파일 (*.csv);;모든 파일 (*)"
        )
        if paths:
            self.handle_files(paths)

    def on_same_folder_toggled(self, checked: bool) -> None:
        self.settings.setValue("use_same_folder", checked)
        self._update_output_dir_row_enabled(checked)

    def _update_output_dir_row_enabled(self, use_same_folder: bool) -> None:
        self.output_dir_edit.setEnabled(not use_same_folder)
        self.browse_button.setEnabled(not use_same_folder)

    def on_browse_output_dir(self) -> None:
        directory = QFileDialog.getExistingDirectory(self, "출력 폴더 선택", self.custom_output_dir)
        if directory:
            self.custom_output_dir = directory
            self.output_dir_edit.setText(directory)
            self.settings.setValue("custom_output_dir", directory)

    def on_xlsx_toggled(self, checked: bool) -> None:
        self.settings.setValue("also_xlsx", checked)

    def handle_files(self, paths: list[str]) -> None:
        csv_paths = []
        for path in paths:
            if os.path.splitext(path)[1].lower() == ".csv":
                csv_paths.append(path)
            else:
                self.log(f"건너뜀: {os.path.basename(path)} - CSV 파일이 아닙니다.")

        if not csv_paths:
            QMessageBox.information(self, "안내", "CSV 파일만 지원합니다.")
            return

        output_dir = None
        if not self.same_folder_checkbox.isChecked():
            if not self.custom_output_dir:
                QMessageBox.warning(self, "안내", "먼저 출력 폴더를 선택해주세요.")
                return
            if not os.path.isdir(self.custom_output_dir):
                QMessageBox.warning(self, "안내", "선택한 출력 폴더를 찾을 수 없습니다.")
                return
            output_dir = self.custom_output_dir

        if self._worker is not None and self._worker.isRunning():
            QMessageBox.information(self, "안내", "이전 변환이 아직 진행 중입니다. 잠시 후 다시 시도하세요.")
            return

        also_xlsx = self.xlsx_checkbox.isChecked() and HAS_OPENPYXL

        self.select_button.setEnabled(False)
        self._worker = ConversionWorker(csv_paths, output_dir=output_dir, also_xlsx=also_xlsx)
        self._worker.file_succeeded.connect(self.on_file_succeeded)
        self._worker.file_failed.connect(self.on_file_failed)
        self._worker.finished_all.connect(self.on_all_finished)
        self._worker.start()

    def on_file_succeeded(self, source: str, format_label: str, encoding: str, output: str) -> None:
        self.log(
            f"성공: {os.path.basename(source)}  |  형식: {format_label}  |  "
            f"감지된 인코딩: {encoding}  |  저장 위치: {output}"
        )
        self.last_output_dir = os.path.dirname(output)
        self.settings.setValue("last_output_dir", self.last_output_dir)
        self.settings.setValue("last_output_file", output)
        self.open_folder_button.setEnabled(True)

    def on_file_failed(self, source: str, format_label: str, reason: str) -> None:
        self.log(f"실패: {os.path.basename(source)}  |  형식: {format_label}  |  사유: {reason}")

    def on_all_finished(self) -> None:
        self.select_button.setEnabled(True)

    def on_open_output_folder(self) -> None:
        folder = self.last_output_dir
        if not folder or not os.path.isdir(folder):
            QMessageBox.information(self, "안내", "아직 변환된 파일이 없습니다.")
            return
        if sys.platform == "darwin":
            subprocess.run(["open", folder], check=False)
        elif sys.platform.startswith("win"):
            os.startfile(folder)  # type: ignore[attr-defined]
        else:
            subprocess.run(["xdg-open", folder], check=False)


def main() -> None:
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
