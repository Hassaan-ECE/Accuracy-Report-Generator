"""
common_window.py - Shared UI components for all report types.

Provides:
  - FileProcessorWindow:  Reusable window with file inputs, mode selection,
                           and a Generate button that runs processing on a
                           background thread.
  - ReportWorker:          QObject that executes a processing function off
                           the main thread.
"""

import sys, os, subprocess
from PySide6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QLineEdit, QPushButton, QFileDialog, QMessageBox,
    QGridLayout, QSpinBox, QRadioButton, QButtonGroup,
)
from PySide6.QtCore import QThread, Signal, QObject, Qt
from PySide6.QtGui import QIcon


def _get_resource_dir():
    """
    Return the directory where bundled resource files live.

    - Normal .py:    same folder as this script
    - PyInstaller:   sys._MEIPASS (temp unpack folder for --add-data files)
    """
    if getattr(sys, "frozen", False):
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))


# Stores the latest successful report path across all report windows.
_LATEST_REPORT_PATH = None


def _open_with_default_app(path):
    """Open *path* with the operating system's default application."""
    if hasattr(os, "startfile"):
        os.startfile(path)
        return
    if sys.platform == "darwin":
        subprocess.run(["open", path], check=False)
    else:
        subprocess.run(["xdg-open", path], check=False)


# ═════════════════════════════════════════════════════════════
#  Background Worker
# ═════════════════════════════════════════════════════════════

class ReportWorker(QObject):
    """
    Runs a report-processing function on a background QThread.

    Signals
    -------
    finished(str)
        Emitted with a success message when processing completes.
    error(str)
        Emitted with a traceback string if processing fails.
    """

    finished = Signal(str)
    error = Signal(str)

    def __init__(self, process_func, file1, file2,
                 skip_start, skip_end, points_param, mode_fixed_window):
        super().__init__()
        self.func = process_func
        self.file1 = file1
        self.file2 = file2
        self.skip_start = skip_start
        self.skip_end = skip_end
        self.points_param = points_param
        self.mode_fixed_window = mode_fixed_window

    def run(self):
        """Execute the processing callback and emit the result."""
        try:
            output_path = self.func(
                self.file1,
                self.file2,
                self.skip_start,
                self.skip_end,
                self.points_param,
                self.mode_fixed_window,
            )
            self.finished.emit(f"Success! Saved to:\n{output_path}")
        except Exception as e:
            import traceback
            self.error.emit(f"{e}\n\n{traceback.format_exc()}")


# ═════════════════════════════════════════════════════════════
#  File-Processor Window
# ═════════════════════════════════════════════════════════════

class FileProcessorWindow(QWidget):
    """
    Reusable window that lets the user:

      1. Select two CSV files (Meter and Auto).
      2. Choose a processing mode (Trim Edges or Fixed Window).
      3. Adjust numeric parameters via spin boxes.
      4. Generate a report on a background thread.

    Parameters
    ----------
    title : str
        Window title text.
    process_callback : callable
        Function called to generate the report.
    path_checker_func : callable or None
        Optional function that returns the proposed output path
        so the UI can warn about overwrites before processing starts.
    initial_data_dir : str or None
        Optional default folder used when opening file dialogs.
    preferred_report_dir : str or None
        Optional section-specific output folder used by
        "Open Report Folder".
    """

    def __init__(
        self,
        title,
        process_callback,
        path_checker_func=None,
        initial_data_dir=None,
        preferred_report_dir=None,
    ):
        super().__init__()

        # --- Window setup ---
        self.setWindowTitle(title)
        self.resize(550, 280)

        # Load icon from the resource directory (works for both .py and .exe)
        icon_path = os.path.join(_get_resource_dir(), "app_icon.ico")
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))

        self.process_callback = process_callback
        self.path_checker_func = path_checker_func
        self._data_dir = (
            initial_data_dir if initial_data_dir and os.path.isdir(initial_data_dir) else ""
        )
        self._preferred_report_dir = (
            preferred_report_dir
            if preferred_report_dir and os.path.isdir(preferred_report_dir)
            else ""
        )

        # Thread references — managed carefully to avoid accessing
        # deleted C++ objects (see _on_thread_finished)
        self._thread = None
        self._worker = None

        # Per-mode stored spin-box values so switching modes doesn't
        # destroy the user's previous input
        self._mode_values = {"trim": 2, "window": 20}
        self._current_mode = "trim"
        self._latest_report_path = None

        self._init_ui()

    # ─────────────────────────────────────────────────
    #  UI Construction
    # ─────────────────────────────────────────────────

    def _init_ui(self):
        """Create and lay out every widget."""
        layout = QGridLayout()
        layout.setSpacing(10)

        # ── Row 0: Meter file ──
        self.meter_input = QLineEdit()
        self.meter_input.setPlaceholderText("Select Meter CSV...")
        btn_meter = QPushButton("Browse")
        btn_meter.clicked.connect(lambda: self._browse_file(self.meter_input))

        layout.addWidget(QLabel("Meter File:"), 0, 0)
        layout.addWidget(self.meter_input, 0, 1)
        layout.addWidget(btn_meter, 0, 2)

        # ── Row 1: Auto file ──
        self.auto_input = QLineEdit()
        self.auto_input.setPlaceholderText("Select Auto CSV...")
        btn_auto = QPushButton("Browse")
        btn_auto.clicked.connect(lambda: self._browse_file(self.auto_input))

        layout.addWidget(QLabel("Auto File:"), 1, 0)
        layout.addWidget(self.auto_input, 1, 1)
        layout.addWidget(btn_auto, 1, 2)

        # ── Row 2: Mode selection ──
        mode_layout = QHBoxLayout()

        self.rb_trim = QRadioButton("Mode A: Standard Trim")
        self.rb_trim.setChecked(True)
        self.rb_trim.setToolTip(
            "Skip X rows from the start and Y from the end, then average the rest."
        )

        self.rb_window = QRadioButton("Mode B: Fixed Window")
        self.rb_window.setToolTip(
            "Skip Y rows from the end, then take exactly X points backwards."
        )

        self.mode_group = QButtonGroup(self)
        self.mode_group.addButton(self.rb_trim)
        self.mode_group.addButton(self.rb_window)

        mode_layout.addWidget(QLabel("Method:"))
        mode_layout.addWidget(self.rb_trim)
        mode_layout.addWidget(self.rb_window)
        mode_layout.addStretch()

        layout.addLayout(mode_layout, 2, 0, 1, 3)

        # ── Row 3: Parameter spin boxes ──
        controls_layout = QHBoxLayout()

        # Left box — meaning changes with the active mode
        left_box = QVBoxLayout()
        self.lbl_left = QLabel("Skip Start")
        self.lbl_left.setAlignment(Qt.AlignCenter)
        self.lbl_left.setStyleSheet("font-weight: bold;")

        self.spin_left = QSpinBox()
        self.spin_left.setRange(0, 500)
        self.spin_left.setValue(self._mode_values["trim"])
        self.spin_left.setAlignment(Qt.AlignCenter)
        self.spin_left.setStyleSheet("padding: 5px; font-size: 11pt;")

        left_box.addWidget(self.lbl_left)
        left_box.addWidget(self.spin_left)

        # Right box — always "Skip End"
        right_box = QVBoxLayout()
        self.lbl_right = QLabel("Skip End")
        self.lbl_right.setAlignment(Qt.AlignCenter)
        self.lbl_right.setStyleSheet("font-weight: bold;")

        self.spin_right = QSpinBox()
        self.spin_right.setRange(0, 500)
        self.spin_right.setValue(2)
        self.spin_right.setAlignment(Qt.AlignCenter)
        self.spin_right.setStyleSheet("padding: 5px; font-size: 11pt;")

        right_box.addWidget(self.lbl_right)
        right_box.addWidget(self.spin_right)

        controls_layout.addStretch()
        controls_layout.addLayout(left_box)
        controls_layout.addSpacing(30)
        controls_layout.addLayout(right_box)
        controls_layout.addStretch()

        layout.addLayout(controls_layout, 3, 0, 1, 3)

        # ── Row 4: Generate button ──
        self.btn_generate = QPushButton("Generate Report")
        self.btn_generate.setStyleSheet(
            "background-color: #4CAF50; color: white; "
            "font-weight: bold; padding: 10px; font-size: 11pt;"
        )
        self.btn_generate.clicked.connect(self._start_processing)
        self.btn_open_folder = QPushButton("Open Report Folder")
        self.btn_open_folder.setStyleSheet("padding: 10px; font-size: 11pt;")
        self.btn_open_folder.clicked.connect(self._open_report_folder)
        self.btn_open_folder.setEnabled(False)

        actions_layout = QHBoxLayout()
        actions_layout.addWidget(self.btn_generate, 2)
        actions_layout.addWidget(self.btn_open_folder, 1)
        layout.addLayout(actions_layout, 4, 0, 1, 3)

        # ── Row 5: Status label ──
        self.status_label = QLabel("Ready")
        self.status_label.setStyleSheet("color: gray;")
        layout.addWidget(self.status_label, 5, 0, 1, 3)

        self.setLayout(layout)

        # --- Connect signals AFTER all widgets are created ---
        self.meter_input.textChanged.connect(self._check_inputs)
        self.auto_input.textChanged.connect(self._check_inputs)
        self.rb_trim.toggled.connect(self._on_mode_changed)
        self.rb_window.toggled.connect(self._on_mode_changed)

        # Initial state
        self._check_inputs()
        self._update_left_label()
        self._refresh_open_folder_button()

    # ─────────────────────────────────────────────────
    #  Mode Switching
    # ─────────────────────────────────────────────────

    def _on_mode_changed(self):
        """
        Handle radio-button toggling.

        Saves the current spin-box value under the old mode and
        restores the stored value for the new mode, so the user's
        input is never silently lost.
        """
        new_mode = "window" if self.rb_window.isChecked() else "trim"

        # Qt fires toggled for both buttons; only act on a real change
        if new_mode == self._current_mode:
            return

        # Preserve the value the user had entered for the mode we're leaving
        self._mode_values[self._current_mode] = self.spin_left.value()

        # Switch to the new mode and restore its last-known value
        self._current_mode = new_mode
        self.spin_left.setValue(self._mode_values[new_mode])

        self._update_left_label()

    def _update_left_label(self):
        """Set the left spin-box label and tooltip for the active mode."""
        if self._current_mode == "window":
            self.lbl_left.setText("Window Size")
            self.lbl_left.setToolTip("How many data points to capture.")
        else:
            self.lbl_left.setText("Skip Start")
            self.lbl_left.setToolTip("How many rows to ignore from the beginning.")

    # ─────────────────────────────────────────────────
    #  File Browsing & Validation
    # ─────────────────────────────────────────────────

    def _browse_file(self, line_edit):
        """Open a file dialog and write the chosen path into *line_edit*."""
        start_dir = self._data_dir if os.path.isdir(self._data_dir) else ""
        path, _ = QFileDialog.getOpenFileName(
            self, "Select CSV", start_dir, "CSV Files (*.csv)"
        )
        if path:
            line_edit.setText(path)

    def _check_inputs(self):
        """Enable the Generate button only when both path fields are filled."""
        has_files = bool(self.meter_input.text() and self.auto_input.text())
        self.btn_generate.setEnabled(has_files)
        self._refresh_open_folder_button()

    def _extract_output_path(self, success_msg):
        """
        Extract output path from the worker success message.

        Expected format:
            "Success! Saved to:\\n<output_path>"
        """
        lines = [ln.strip() for ln in str(success_msg).splitlines() if ln.strip()]
        if not lines:
            return None
        candidate = lines[-1]
        return candidate if os.path.exists(candidate) else None

    def _latest_report_candidate(self):
        """Return the best available latest report path for this window."""
        if self._latest_report_path and os.path.exists(self._latest_report_path):
            return self._latest_report_path
        global _LATEST_REPORT_PATH
        if _LATEST_REPORT_PATH and os.path.exists(_LATEST_REPORT_PATH):
            return _LATEST_REPORT_PATH
        return None

    def _report_folder_candidate(self):
        """
        Return the best report folder candidate for this window.

        Priority:
          1. Folder of latest generated report path
          2. Section-specific preferred report folder (from main window)
          3. Folder of proposed output path (if meter path is filled)
        """
        latest_path = self._latest_report_candidate()
        if latest_path:
            latest_dir = os.path.dirname(latest_path)
            if os.path.isdir(latest_dir):
                return latest_dir

        if self._preferred_report_dir and os.path.isdir(self._preferred_report_dir):
            return self._preferred_report_dir

        if self.path_checker_func and self.meter_input.text():
            try:
                proposed = self.path_checker_func(self.meter_input.text())
                proposed_dir = os.path.dirname(proposed)
                if os.path.isdir(proposed_dir):
                    return proposed_dir
            except Exception:
                pass
        if self._data_dir and os.path.isdir(self._data_dir):
            return self._data_dir
        return None

    def _refresh_open_folder_button(self):
        """Enable/disable Open Report Folder button based on availability."""
        can_open = self._report_folder_candidate() is not None
        if hasattr(self, "btn_open_folder"):
            self.btn_open_folder.setEnabled(can_open)

    def _open_report_folder(self):
        """Open the report output folder in the system file explorer."""
        folder = self._report_folder_candidate()
        if not folder:
            QMessageBox.information(
                self,
                "No Folder Yet",
                "No report folder exists yet. Generate a report first.",
            )
            self._refresh_open_folder_button()
            return
        try:
            _open_with_default_app(folder)
        except Exception as e:
            QMessageBox.critical(
                self,
                "Open Failed",
                f"Couldn't open folder:\n{folder}\n\n{e}",
            )

    # ─────────────────────────────────────────────────
    #  Thread Management
    # ─────────────────────────────────────────────────

    def _is_thread_running(self):
        """
        Safely check whether our background thread is still active.

        Returns False if the thread was already deleted by Qt
        (C++ object gone) or was never created.
        """
        if self._thread is None:
            return False
        try:
            return self._thread.isRunning()
        except RuntimeError:
            # C++ object already deleted — clean up the stale reference
            self._thread = None
            self._worker = None
            return False

    def _on_thread_finished(self):
        """
        Called when the background thread's ``finished`` signal fires.

        Clears our Python references so we never try to call methods
        on a deleted C++ QThread object (which causes the RuntimeError
        seen on window close).
        """
        self._thread = None
        self._worker = None

    # ─────────────────────────────────────────────────
    #  Processing
    # ─────────────────────────────────────────────────

    def _start_processing(self):
        """Validate inputs, then launch report generation on a worker thread."""

        # Guard: prevent double-clicks while already running
        if self._is_thread_running():
            return

        file1 = self.meter_input.text()
        file2 = self.auto_input.text()

        # --- Validate that both files actually exist on disk ---
        if not os.path.isfile(file1) or not os.path.isfile(file2):
            QMessageBox.warning(
                self,
                "Missing File",
                "One or both selected files do not exist.\n"
                "Please check the file paths and try again.",
            )
            return

        # --- Map UI values to processing arguments ---
        left_val = self.spin_left.value()
        right_val = self.spin_right.value()
        is_fixed_mode = self.rb_window.isChecked()

        if is_fixed_mode:
            # Mode B: Fixed Window
            skip_start = 0            # Not used in window logic
            skip_end = right_val      # Right box → Skip End
            points_param = left_val   # Left box  → Window Size
        else:
            # Mode A: Trim Edges
            skip_start = left_val     # Left box  → Skip Start
            skip_end = right_val      # Right box → Skip End
            points_param = 1          # Min-points threshold (1 = allow any)

        # --- Warn if the output file already exists ---
        if self.path_checker_func:
            try:
                target_path = self.path_checker_func(file1)
                if os.path.exists(target_path):
                    reply = QMessageBox.question(
                        self,
                        "File Exists",
                        f"The report already exists:\n\n"
                        f"{os.path.basename(target_path)}\n\n"
                        f"Overwrite it?",
                        QMessageBox.Yes | QMessageBox.No,
                    )
                    if reply == QMessageBox.No:
                        self.status_label.setText("Cancelled.")
                        return
            except Exception:
                pass  # Non-critical — proceed with generation

        # --- Disable button and launch worker ---
        self.btn_generate.setEnabled(False)
        self.btn_open_folder.setEnabled(False)
        self.status_label.setText("Processing...")

        self._thread = QThread()
        self._worker = ReportWorker(
            self.process_callback,
            file1, file2,
            skip_start, skip_end,
            points_param, is_fixed_mode,
        )
        self._worker.moveToThread(self._thread)

        # Wire signals
        self._thread.started.connect(self._worker.run)
        self._worker.finished.connect(self._on_success)
        self._worker.error.connect(self._on_error)

        # Cleanup chain:
        #   1. Worker done/error → tell thread to quit
        #   2. Thread finished   → clear our Python references (prevents crash)
        #   3. Thread finished   → schedule C++ deletion of worker and thread
        self._worker.finished.connect(self._thread.quit)
        self._worker.error.connect(self._thread.quit)
        self._thread.finished.connect(self._on_thread_finished)
        self._thread.finished.connect(self._worker.deleteLater)
        self._thread.finished.connect(self._thread.deleteLater)

        self._thread.start()

    def _on_success(self, msg):
        """Called when the worker emits *finished*."""
        output_path = self._extract_output_path(msg)
        if output_path:
            self._latest_report_path = output_path
            global _LATEST_REPORT_PATH
            _LATEST_REPORT_PATH = output_path

        self.status_label.setText("Done.")
        QMessageBox.information(self, "Success", msg)
        self.btn_generate.setEnabled(True)
        self._refresh_open_folder_button()

    def _on_error(self, err_msg):
        """Called when the worker emits *error*."""
        self.status_label.setText("Error occurred.")
        QMessageBox.critical(self, "Error", err_msg)
        self.btn_generate.setEnabled(True)
        self._refresh_open_folder_button()

    # ─────────────────────────────────────────────────
    #  Window Close
    # ─────────────────────────────────────────────────

    def closeEvent(self, event):
        """
        Stop any running background thread before closing the window.

        Uses _is_thread_running() which safely handles the case where
        the C++ QThread object has already been deleted.
        """
        if self._is_thread_running():
            self._thread.quit()
            self._thread.wait(3000)  # Wait up to 3 seconds for clean shutdown
        event.accept()
