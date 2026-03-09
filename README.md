# Accuracy Report Generator

PySide6 desktop app for generating meter accuracy Excel reports, with a Rust backend for faster CSV/Excel processing.

## What This Project Is

- GUI: Python + PySide6
- Processing engine: Rust CLI (`Python/rust_backend`)
- Packaging: PyInstaller via `Python/build.py`

The GUI remains Python, but report generation work runs in Rust through `Python/rust_bridge.py`.

## Repository Layout

```text
Python_to_Rust/
  README.md
  .gitignore
  Python/
    Main.py
    common_window.py
    build.py
    rust_bridge.py
    system_208V.py
    subfeed_208V.py
    system_415V.py
    subfeed_415V.py
    rust_backend/
      Cargo.toml
      Cargo.lock
      src/
```

## Features

- 4 report modes:
  - 208V System
  - 208V Sub-feed
  - 415V System
  - 415V Sub-feed
- Fast startup loading window
- Root Data Folder selector on main window
- Auto-preparation of section report folders when data root is selected
- `Open Report Folder` button in report window (section-specific)
- Background processing thread for responsive GUI
- Rust backend with Excel output generation

## Requirements

- Windows
- Python 3.14 (regular build, not `3.14t`)
- Rust toolchain (`cargo`) on PATH
- Python packages:
  - `PySide6`
  - `openpyxl`
  - `pyinstaller` (for packaged build)

## Run From Source

From repo root:

```powershell
python Python/Main.py
```

Or from the `Python` folder:

```powershell
cd Python
python Main.py
```

## Build EXE (PyInstaller)

```powershell
cd Python
python build.py
```

`build.py` will:

1. Build Rust backend in release mode
2. Bundle `rust_backend.exe` into the app package
3. Produce:
   - `Python/dist/AccuracyReportGenerator/AccuracyReportGenerator.exe`

## Data Folder Workflow

1. Click **Browse** next to **Data Folder** on the main window
2. Select your root folder (example: `253943000041_10072025`)
3. App resolves section folders like:
   - `Test Data System_208`
   - `Test Data CB1-8_208`
   - `Test Data System_415`
   - `Test Data CB1-8_415`
4. App creates each section report folder if missing
5. Each report window opens CSV dialogs in that section
6. **Open Report Folder** opens that report’s own section folder

## Notes

- Current report modules share the same `SUBFOLDER_NAME` value in source (`208V_Subfeed_Accuracy_Reports`), so each section uses that subfolder name under its own section directory.
- Rust CSV parser is configured to accept variable field counts (matching Python behavior).

## Troubleshooting

- `ModuleNotFoundError: No module named 'PySide6'`
  - Use the same Python interpreter where `PySide6` is installed
  - Avoid mixing `python.exe` and `python3.14t.exe` environments

- `Cargo was not found`
  - Install Rust and ensure `cargo` is on PATH

- EXE launches but report generation fails
  - Rebuild with `python build.py` to ensure latest Rust backend is bundled

