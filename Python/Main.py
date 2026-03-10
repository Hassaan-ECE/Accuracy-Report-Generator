"""
Main.py - Entry point for the Accuracy Report Generator application.

Creates the main menu window with buttons for each report type.
Report-processing modules are lazily imported to keep startup fast.
"""

import os
import sys
import importlib

from PySide6.QtCore import QTimer, Qt
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QPushButton,
    QVBoxLayout,
    QWidget,
)


def get_resource_dir():
    """
    Return the directory where bundled resource files (icons, etc.) live.

    - Normal .py:  same folder as the script
    - PyInstaller: sys._MEIPASS (temp folder where --add-data files unpack)
    """
    if getattr(sys, "frozen", False):
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))


class MainWindow(QMainWindow):
    """Main menu window with buttons to launch each report type."""

    _REPORT_CONFIG = {
        "system_208": {
            "module": "system_208V",
            "title": "208V System Report",
            "section_candidates": ["Test Data System_208", "Test Data_BI_System_208"],
        },
        "subfeed_208": {
            "module": "subfeed_208V",
            "title": "208V Sub-feed Report",
            "section_candidates": ["Test Data CB1-8_208", "Test Data_BI_CB1-8_208"],
        },
        "system_415": {
            "module": "system_415V",
            "title": "415V System Report",
            "section_candidates": ["Test Data System_415", "Test Data_BI_System_415"],
        },
        "subfeed_415": {
            "module": "subfeed_415V",
            "title": "415V Sub-feed Report",
            "section_candidates": ["Test Data CB1-8_415", "Test Data_BI_CB1-8_415"],
        },
    }

    def __init__(self):
        super().__init__()

        self.setWindowTitle("Accuracy Report Generator")
        self.resize(520, 320)

        icon_path = os.path.join(get_resource_dir(), "app_icon.ico")
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))

        central_widget = QWidget()
        layout = QVBoxLayout()
        layout.setSpacing(15)
        layout.setContentsMargins(20, 20, 20, 20)

        self._data_folder = ""
        self._report_input_dirs = {}
        self._report_output_dirs = {}
        self.data_folder_input = QLineEdit()
        self.data_folder_input.setPlaceholderText("Select Data Folder...")
        self.data_folder_input.textChanged.connect(self._on_data_folder_changed)

        btn_data_folder = QPushButton("Browse")
        btn_data_folder.setStyleSheet("padding: 8px; font-size: 10pt;")
        btn_data_folder.clicked.connect(self._browse_data_folder)

        self._folder_status = QLabel("Data Folder: Not selected")
        self._folder_status.setStyleSheet("color: gray;")
        self._folder_status.setWordWrap(True)

        folder_layout = QHBoxLayout()
        folder_layout.addWidget(self.data_folder_input)
        folder_layout.addWidget(btn_data_folder)
        layout.addLayout(folder_layout)

        self._add_menu_button(layout, "208V - System", self._open_208v_system)
        self._add_menu_button(layout, "208V - Sub-feed", self._open_208v_subfeed)
        self._add_menu_button(layout, "415V - System", self._open_415v_system)
        self._add_menu_button(layout, "415V - Sub-feed", self._open_415v_subfeed)

        layout.addStretch()
        layout.addWidget(self._folder_status)

        central_widget.setLayout(layout)
        self.setCentralWidget(central_widget)

        self._child_windows = []

    def _add_menu_button(self, layout, text, callback):
        """Create a styled menu button and add it to the layout."""
        btn = QPushButton(text)
        btn.setStyleSheet("padding: 10px; font-size: 11pt;")
        btn.clicked.connect(callback)
        layout.addWidget(btn)

    def _show_report_window(self, report_key, module):
        """Create and show a FileProcessorWindow for *module*."""
        # Delayed import to keep startup light and window draw immediate.
        from common_window import FileProcessorWindow

        self._child_windows = [w for w in self._child_windows if w.isVisible()]

        cfg = self._REPORT_CONFIG[report_key]
        initial_data_dir = (
            self._report_input_dirs.get(report_key)
            or self._data_folder
            or None
        )
        preferred_report_dir = self._report_output_dirs.get(report_key) or None

        win = FileProcessorWindow(
            title=cfg["title"],
            process_callback=module.run_processing,
            path_checker_func=module.get_proposed_output_path,
            initial_data_dir=initial_data_dir,
            preferred_report_dir=preferred_report_dir,
        )
        win.show()
        self._child_windows.append(win)

    def _resolve_section_base_dir(self, root_dir, candidates):
        """Pick existing section dir under root, else default to first candidate."""
        for name in candidates:
            candidate = os.path.join(root_dir, name)
            if os.path.isdir(candidate):
                return candidate
        return os.path.join(root_dir, candidates[0])

    def _prepare_report_folders(self):
        """
        Resolve section folders and ensure per-section report folders exist.

        Called after the user selects a root data folder.
        """
        self._report_input_dirs = {}
        self._report_output_dirs = {}

        if not self._data_folder:
            return []

        errors = []
        for report_key, cfg in self._REPORT_CONFIG.items():
            module_name = cfg["module"]
            try:
                module = importlib.import_module(module_name)
                section_base = self._resolve_section_base_dir(
                    self._data_folder, cfg["section_candidates"]
                )
                os.makedirs(section_base, exist_ok=True)
                self._report_input_dirs[report_key] = section_base

                subfolder_name = getattr(module, "SUBFOLDER_NAME", "Accuracy_Reports")
                report_folder = os.path.join(section_base, subfolder_name)
                os.makedirs(report_folder, exist_ok=True)
                self._report_output_dirs[report_key] = report_folder
            except Exception as e:
                errors.append(f"{cfg['title']}: {e}")

        if errors:
            return errors
        return []

    def _browse_data_folder(self):
        """Pick a root data folder used as the default browse location."""
        start_dir = self._data_folder if os.path.isdir(self._data_folder) else ""
        selected = QFileDialog.getExistingDirectory(
            self,
            "Select Data Folder",
            start_dir,
        )
        if selected:
            self.data_folder_input.setText(selected)

    def _on_data_folder_changed(self):
        """Validate selected data folder and prepare section report folders."""
        selected = self.data_folder_input.text().strip()
        if not selected:
            self._data_folder = ""
            self._report_input_dirs = {}
            self._report_output_dirs = {}
            self._folder_status.setText("Data Folder: Not selected")
            self._folder_status.setStyleSheet("color: gray;")
            return

        if not os.path.isdir(selected):
            self._data_folder = selected
            self._report_input_dirs = {}
            self._report_output_dirs = {}
            self._folder_status.setText("Data Folder: Path does not exist.")
            self._folder_status.setStyleSheet("color: #B71C1C;")
            return

        self._data_folder = selected
        errors = self._prepare_report_folders()
        if errors:
            self._folder_status.setText(
                "Data Folder selected, but some section folders failed to prepare."
            )
            self._folder_status.setStyleSheet("color: #B71C1C;")
        else:
            self._folder_status.setText(f"Data Folder: {selected}")
            self._folder_status.setStyleSheet("color: #2E7D32;")

    def _open_208v_system(self):
        import system_208V

        self._show_report_window("system_208", system_208V)

    def _open_208v_subfeed(self):
        import subfeed_208V

        self._show_report_window("subfeed_208", subfeed_208V)

    def _open_415v_system(self):
        import system_415V

        self._show_report_window("system_415", system_415V)

    def _open_415v_subfeed(self):
        import subfeed_415V

        self._show_report_window("subfeed_415", subfeed_415V)

    def closeEvent(self, event):
        """Close every child window before the main window exits."""
        for win in self._child_windows:
            if win.isVisible():
                win.close()
        event.accept()


class LoadingWindow(QWidget):
    """Small startup window shown while the main UI is initializing."""

    def __init__(self):
        super().__init__()
        self.setWindowTitle("Accuracy Report Generator")
        self.setFixedSize(320, 120)

        layout = QVBoxLayout()
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(8)

        title = QLabel("Accuracy Report Generator")
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("font-size: 12pt; font-weight: bold;")

        loading = QLabel("Loading...")
        loading.setAlignment(Qt.AlignCenter)
        loading.setStyleSheet("color: gray; font-size: 10pt;")

        layout.addStretch()
        layout.addWidget(title)
        layout.addWidget(loading)
        layout.addStretch()

        self.setLayout(layout)


if __name__ == "__main__":
    app = QApplication(sys.argv)

    icon_path = os.path.join(get_resource_dir(), "app_icon.ico")
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))

    # Show a lightweight window immediately so launch feels instant.
    loading_window = LoadingWindow()
    if os.path.exists(icon_path):
        loading_window.setWindowIcon(QIcon(icon_path))
    loading_window.show()
    app.processEvents()

    startup_refs = {"main_window": None}

    def _finish_startup():
        window = MainWindow()
        window.show()
        loading_window.close()
        startup_refs["main_window"] = window

    QTimer.singleShot(0, _finish_startup)
    sys.exit(app.exec())
