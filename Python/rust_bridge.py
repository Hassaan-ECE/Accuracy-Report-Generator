"""
rust_bridge.py - Python bridge for invoking the local Rust report backend.

This keeps the existing PySide6 GUI while moving heavy CSV/Excel processing
to Rust for speed.
"""

from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path
from threading import Lock


_BUILD_LOCK = Lock()
_REPORT_KINDS = {
    "system_208",
    "subfeed_208",
    "system_415",
    "subfeed_415",
}


def _python_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
    return Path(__file__).resolve().parent


def _backend_project_dir() -> Path:
    return _python_dir() / "rust_backend"


def _backend_manifest() -> Path:
    return _backend_project_dir() / "Cargo.toml"


def _backend_exe_name() -> str:
    return "rust_backend.exe" if os.name == "nt" else "rust_backend"


def _release_binary_path() -> Path:
    return _backend_project_dir() / "target" / "release" / _backend_exe_name()


def _resolve_existing_binary() -> Path | None:
    env_override = os.environ.get("ACCURACY_REPORT_RUST_BACKEND")
    if env_override:
        candidate = Path(env_override).expanduser()
        if candidate.exists():
            return candidate

    candidates = [
        _python_dir() / _backend_exe_name(),
        _release_binary_path(),
        _backend_project_dir() / "target" / "debug" / _backend_exe_name(),
    ]
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return None


def _ensure_backend_binary() -> Path:
    found = _resolve_existing_binary()
    if found:
        return found

    manifest = _backend_manifest()
    if not manifest.exists():
        raise RuntimeError(
            "Rust backend project not found. Expected: "
            f"{manifest}"
        )

    with _BUILD_LOCK:
        found = _resolve_existing_binary()
        if found:
            return found

        cmd = ["cargo", "build", "--release", "--manifest-path", str(manifest)]
        try:
            proc = subprocess.run(
                cmd,
                cwd=str(_backend_project_dir()),
                capture_output=True,
                text=True,
                check=False,
            )
        except FileNotFoundError as exc:
            raise RuntimeError(
                "Cargo is not installed or not on PATH. "
                "Install Rust toolchain to enable the Rust backend."
            ) from exc

        if proc.returncode != 0:
            stderr = (proc.stderr or "").strip()
            stdout = (proc.stdout or "").strip()
            detail = stderr or stdout or "Unknown cargo build error."
            raise RuntimeError(f"Failed to build Rust backend:\n{detail}")

        built = _release_binary_path()
        if not built.exists():
            raise RuntimeError(
                "Rust backend build completed but executable was not found at "
                f"{built}"
            )
        return built


def _run_backend_command(args: list[str]) -> str:
    binary = _ensure_backend_binary()
    cmd = [str(binary), *args]
    cwd = _backend_project_dir()
    if not cwd.exists():
        cwd = binary.parent
    proc = subprocess.run(
        cmd,
        cwd=str(cwd),
        capture_output=True,
        text=True,
        check=False,
    )
    if proc.returncode != 0:
        stderr = (proc.stderr or "").strip()
        stdout = (proc.stdout or "").strip()
        detail = stderr or stdout or f"Rust backend exited with code {proc.returncode}."
        raise RuntimeError(detail)

    lines = [line.strip() for line in (proc.stdout or "").splitlines() if line.strip()]
    if not lines:
        raise RuntimeError("Rust backend returned no output path.")
    return lines[-1]


def run_rust_report(
    report_kind: str,
    meter_path: str,
    auto_path: str,
    skip_start: int,
    skip_end: int,
    points_param: int,
    is_fixed_window: bool,
) -> str:
    """
    Run report processing in Rust and return the output Excel path.
    """
    if report_kind not in _REPORT_KINDS:
        raise ValueError(f"Invalid report_kind '{report_kind}'.")

    args = [
        "process",
        report_kind,
        str(meter_path),
        str(auto_path),
        str(int(skip_start)),
        str(int(skip_end)),
        str(int(points_param)),
        "1" if is_fixed_window else "0",
    ]
    return _run_backend_command(args)


def get_rust_proposed_output_path(report_kind: str, meter_path: str) -> str:
    """
    Ask the Rust backend for the proposed output path.
    """
    if report_kind not in _REPORT_KINDS:
        raise ValueError(f"Invalid report_kind '{report_kind}'.")
    args = [
        "proposed-output",
        report_kind,
        str(meter_path),
    ]
    return _run_backend_command(args)
