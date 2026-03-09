"""
build.py - Automates PyInstaller .exe creation.

Run with:   python build.py
Output in:  dist/AccuracyReportGenerator/
"""

import os
import subprocess
import sys

APP_NAME = "AccuracyReportGenerator"
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

MAIN_SCRIPT = os.path.join(SCRIPT_DIR, "Main.py")
ICON_FILE = os.path.join(SCRIPT_DIR, "app_icon.ico")

RUST_BACKEND_DIR = os.path.join(SCRIPT_DIR, "rust_backend")
RUST_MANIFEST = os.path.join(RUST_BACKEND_DIR, "Cargo.toml")
RUST_EXE = "rust_backend.exe" if sys.platform == "win32" else "rust_backend"
RUST_RELEASE_EXE = os.path.join(RUST_BACKEND_DIR, "target", "release", RUST_EXE)

SEP = ";" if sys.platform == "win32" else ":"


def _build_rust_backend(pyinstaller_cmd):
    if not os.path.exists(RUST_MANIFEST):
        return

    print("Building Rust backend (release)...")
    try:
        subprocess.run(
            ["cargo", "build", "--release", "--manifest-path", RUST_MANIFEST],
            check=True,
            cwd=SCRIPT_DIR,
        )
    except FileNotFoundError as exc:
        raise RuntimeError(
            "Cargo was not found. Install Rust and ensure `cargo` is on PATH."
        ) from exc

    if not os.path.exists(RUST_RELEASE_EXE):
        raise RuntimeError(
            "Rust backend build finished but executable was not found: "
            f"{RUST_RELEASE_EXE}"
        )

    pyinstaller_cmd.extend(["--add-data", f"{RUST_RELEASE_EXE}{SEP}."])


def main():
    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--name",
        APP_NAME,
        "--windowed",
        "--noconfirm",
        "--hidden-import",
        "system_208V",
        "--hidden-import",
        "subfeed_208V",
        "--hidden-import",
        "system_415V",
        "--hidden-import",
        "subfeed_415V",
        "--hidden-import",
        "common_window",
        "--hidden-import",
        "rust_bridge",
        "--hidden-import",
        "openpyxl",
        "--hidden-import",
        "openpyxl.styles",
        "--hidden-import",
        "openpyxl.utils",
    ]

    _build_rust_backend(cmd)

    if ICON_FILE and os.path.exists(ICON_FILE):
        cmd.extend(["--icon", ICON_FILE])
        cmd.extend(["--add-data", f"{ICON_FILE}{SEP}."])

    cmd.append(MAIN_SCRIPT)

    print("=" * 60)
    print(f"Building {APP_NAME}")
    print("=" * 60)
    print()
    print("Command:")
    print(" ".join(cmd))
    print()

    subprocess.run(cmd, check=True, cwd=SCRIPT_DIR)

    print()
    print("=" * 60)
    print(f"Done! Your app is in:  dist/{APP_NAME}/")
    print(f"Run it:  dist/{APP_NAME}/{APP_NAME}.exe")
    print("=" * 60)


if __name__ == "__main__":
    main()
