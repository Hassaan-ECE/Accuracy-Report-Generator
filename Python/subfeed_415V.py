"""
subfeed_208V.py — Processing logic for 208V Sub-feed Accuracy Reports.

Pure Python + openpyxl implementation (no pandas dependency).

Pipeline:
  1. Read Meter and Auto CSV files (one read each, via csv.reader).
  2. Group consecutive meter rows by current-range classification.
  3. Trim or window each group, compute column averages.
  4. Write + style Excel report in a single pass (one save).
"""

import csv
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter


# ─────────────────────────────────────────────────────────────
# 1. CONFIGURATION
# ─────────────────────────────────────────────────────────────

# 0-based column index containing the current values used for grouping
TARGET_COLUMN_INDEX = 9  # Column J in the CSV

# Subfolder created next to the input file for output reports
SUBFOLDER_NAME = "208V_Subfeed_Accuracy_Reports"

# (low_bound, high_bound, display_label)
# First match wins when classifying a row.
TARGET_RANGES = [
    (390, 410, "Averaged Data - 400A"),
    (190, 210, "Averaged Data - 200A"),
    (70,  90,  "Averaged Data - 80A"),
]

# Internal row-status markers (used during processing, never written to Excel)
_USED    = "USED"
_SKIPPED = "SKIPPED"
_AVERAGE = "AVERAGE"
_ERROR   = "ERROR"
_NONE    = ""  # Non-target rows, blank separators


# ─────────────────────────────────────────────────────────────
# 2. HELPER FUNCTIONS
# ─────────────────────────────────────────────────────────────

def _safe_float(value):
    """Convert *value* to float, returning ``None`` on failure."""
    try:
        return float(value)
    except (ValueError, TypeError):
        return None


def _get_range_label(value):
    """
    Return the display label for the target range that *value* falls
    into, or ``None`` if it doesn't match any range.
    """
    val = _safe_float(value)
    if val is None:
        return None
    for low, high, label in TARGET_RANGES:
        if low <= val <= high:
            return label
    return None


def extract_meter_name(filepath):
    """
    Parse the meter name from a filename shaped like::

        SomePrefix(ID, MeterName).csv

    Returns *MeterName* with spaces replaced by underscores,
    or ``'Unknown_Meter'`` if parsing fails.
    """
    filename = Path(filepath).name
    try:
        if "(" in filename and ")" in filename:
            content = filename.split("(")[1].split(")")[0]
            parts = content.split(",")
            if len(parts) >= 2:
                return parts[1].strip().replace(" ", "_")
    except (IndexError, ValueError):
        pass
    return "Unknown_Meter"


def get_proposed_output_path(meter_path):
    """
    Build the output Excel path from the meter file's location and name.

    Called by the UI *before* processing to check for existing files.
    """
    meter_path = Path(meter_path)
    output_folder = meter_path.parent / SUBFOLDER_NAME
    meter_name = extract_meter_name(meter_path)
    filename = f"208V_Subfeed_{meter_name}_Accuracy_Report.xlsx"
    return str(output_folder / filename)


# ─────────────────────────────────────────────────────────────
# 3. CSV READING
# ─────────────────────────────────────────────────────────────

def _read_csv(filepath):
    """
    Read a CSV file into ``(header, data_rows)``.

    Every row is normalised to the same length as the header:
    short rows are padded with empty strings, long rows are trimmed.
    This guarantees downstream code can safely index any column.
    """
    with open(filepath, mode="r", encoding="utf-8-sig", newline="") as f:
        raw_rows = list(csv.reader(f))

    if not raw_rows:
        raise ValueError(f"File is empty: {filepath}")

    header = raw_rows[0]
    n_cols = len(header)

    data_rows = []
    for row in raw_rows[1:]:
        # Normalise to exactly n_cols elements
        if len(row) < n_cols:
            row = row + [""] * (n_cols - len(row))
        elif len(row) > n_cols:
            row = row[:n_cols]
        data_rows.append(row)

    return header, data_rows


# ─────────────────────────────────────────────────────────────
# 4. DATA PROCESSING
# ─────────────────────────────────────────────────────────────

def _process_meter_data(header, data_rows, skip_start, skip_end,
                        points_param, is_fixed_window):
    """
    Group consecutive rows by target-range label, trim or window
    each group, and compute column-wise averages.

    Returns
    -------
    list[list]
        Each inner list is ``[val_0, val_1, ..., val_N-1, status]``
        where *status* is one of the module-level constants
        (_USED, _SKIPPED, _AVERAGE, _ERROR, _NONE).
    """
    n_cols = len(header)
    output = []

    # Buffer for the current consecutive group
    current_group = []
    prev_label = None

    for row in data_rows:
        # Classify this row's target column
        if n_cols > TARGET_COLUMN_INDEX:
            label = _get_range_label(row[TARGET_COLUMN_INDEX])
        else:
            label = None

        # When the label changes, flush the accumulated group
        if label != prev_label:
            if current_group:
                output.extend(
                    _process_group(n_cols, current_group, prev_label,
                                   skip_start, skip_end, points_param,
                                   is_fixed_window)
                )
            current_group = []
            prev_label = label

        current_group.append(row)

    # Flush the final group
    if current_group:
        output.extend(
            _process_group(n_cols, current_group, prev_label,
                           skip_start, skip_end, points_param,
                           is_fixed_window)
        )

    return output


def _process_group(n_cols, rows, label, skip_start, skip_end,
                   points_param, is_fixed_window):
    """
    Process a single consecutive group of rows sharing the same *label*.

    Non-target groups (label is None) pass through without modification.
    Target groups get USED/SKIPPED markers, plus a summary row with
    computed averages (or an error row if insufficient data).
    """
    chunk = []

    # ── Non-target rows: pass through unchanged ──
    if label is None:
        for row in rows:
            chunk.append(row + [_NONE])
        return chunk

    # ── Target-range group: compute trim/window boundaries ──
    n = len(rows)
    is_valid = False
    msg_detail = ""
    trim_start = 0
    trim_end = 0

    if is_fixed_window:
        # Mode B: take exactly *points_param* points,
        #         ending *skip_end* rows from the end
        window_size = points_param
        end_local = n - skip_end
        start_local = end_local - window_size

        if start_local >= 0 and end_local <= n and start_local < end_local:
            is_valid = True
            trim_start = start_local
            trim_end = end_local
        else:
            available = max(end_local, 0)
            msg_detail = f"(Need {window_size} pts, available {available})"
    else:
        # Mode A: remove *skip_start* from front, *skip_end* from back
        start_local = max(skip_start, 0)
        end_local = min(n - skip_end, n)

        if start_local < end_local:
            actual = end_local - start_local
            if actual >= points_param:
                is_valid = True
                trim_start = start_local
                trim_end = end_local
            else:
                msg_detail = f"(Found {actual}, need {points_param})"
        else:
            msg_detail = "(Trimming removed all data)"

    # ── Emit data rows with USED / SKIPPED status ──
    for i, row in enumerate(rows):
        if is_valid and trim_start <= i < trim_end:
            chunk.append(row + [_USED])
        else:
            chunk.append(row + [_SKIPPED])

    # ── Build summary row ──
    summary = [""] * n_cols
    status = _NONE

    if is_valid:
        subset = rows[trim_start:trim_end]

        # Column-wise average of numeric values
        for col_idx in range(n_cols):
            values = []
            for r in subset:
                val = _safe_float(r[col_idx])
                if val is not None:
                    values.append(val)
            if values:
                summary[col_idx] = sum(values) / len(values)

        # First column gets the descriptive label (overwrites any average)
        pts_used = trim_end - trim_start
        mode_str = "Window" if is_fixed_window else "Trimmed"
        summary[0] = f"{label} ({mode_str}: Used {pts_used} pts)"
        status = _AVERAGE
    else:
        # Error row: placeholder dashes in every column
        summary = ["---"] * n_cols
        summary[0] = f"Insufficient Data: {label} {msg_detail}"
        status = _ERROR

    # Blank separator → summary → blank separator
    # Each blank is a fresh list to prevent aliasing
    chunk.append([""] * n_cols + [_NONE])
    chunk.append(summary + [status])
    chunk.append([""] * n_cols + [_NONE])

    return chunk


# ─────────────────────────────────────────────────────────────
# 5. EXCEL OUTPUT (combined write + style — single save)
# ─────────────────────────────────────────────────────────────

def _to_excel_value(val):
    """
    Convert a raw value for Excel cell writing.

    - Already numeric      → pass through
    - Numeric string       → float  (so Excel treats it as a number)
    - Empty / whitespace   → None   (empty cell)
    - Any other string     → string
    """
    if isinstance(val, (int, float)):
        return val
    if isinstance(val, str):
        stripped = val.strip()
        if not stripped:
            return None
        as_float = _safe_float(stripped)
        return as_float if as_float is not None else stripped
    return val


def _write_styled_excel(output_path, meter_header, meter_rows,
                        auto_header, auto_rows):
    """
    Write meter and auto data to a styled Excel workbook.

    All styling (fills, fonts, number formats, alignment, column widths)
    is applied during the write pass so the workbook is saved exactly
    **once** — no re-open required.

    Row colours on the Meter sheet:

    ========  ==============  ========================================
    Status    Fill colour     Meaning
    ========  ==============  ========================================
    AVERAGE   Yellow          Computed average row
    ERROR     Light red       Insufficient data for average
    USED      Light green     Data row included in average
    SKIPPED   Light orange    Data row excluded by trim/window
    ========  ==============  ========================================
    """
    wb = openpyxl.Workbook()

    # ── Style palette (created once, reused for every cell) ──
    fills = {
        _AVERAGE: PatternFill(fill_type="solid", fgColor="FFFF00"),
        _ERROR:   PatternFill(fill_type="solid", fgColor="FFCCCC"),
        _USED:    PatternFill(fill_type="solid", fgColor="E2EFDA"),
        _SKIPPED: PatternFill(fill_type="solid", fgColor="FCE4D6"),
    }
    bold_statuses = {_AVERAGE, _ERROR}
    bold_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")
    decimal_fmt = "0.000"

    # ── Inner helper: write one complete sheet ──
    def _write_sheet(ws, header, rows, has_status):
        """
        Write *header* + *rows* to *ws*, applying styles inline.

        Parameters
        ----------
        ws : openpyxl.worksheet.Worksheet
        header : list[str]
        rows : list[list]
            If *has_status* is True, the last element of each row
            is a status string that drives styling but is NOT written.
        has_status : bool
        """
        n_cols = len(header)

        # Track the widest content per column for auto-sizing
        col_widths = [len(str(h)) for h in header]

        # -- Header row --
        ws.append(header)
        for j in range(n_cols):
            cell = ws.cell(row=1, column=j + 1)
            cell.font = bold_font
            cell.alignment = center

        # -- Data rows --
        for row in rows:
            # Separate data from status
            if has_status and len(row) > n_cols:
                data_values = row[:n_cols]
                status = row[n_cols]
            else:
                data_values = row[:n_cols]
                status = _NONE

            # Convert strings to proper Excel types
            excel_vals = [_to_excel_value(v) for v in data_values]
            ws.append(excel_vals)

            row_num = ws.max_row
            fill = fills.get(status)
            is_bold = status in bold_statuses

            for j in range(n_cols):
                cell = ws.cell(row=row_num, column=j + 1)
                cell.alignment = center

                # Row-level fill and font
                if fill:
                    cell.fill = fill
                if is_bold:
                    cell.font = bold_font

                # Number format for data columns (skip first / label column)
                if j > 0 and isinstance(cell.value, (int, float)):
                    cell.number_format = decimal_fmt

                # Track column width for auto-sizing
                if cell.value is not None:
                    try:
                        display = (
                            f"{cell.value:.3f}"
                            if isinstance(cell.value, float)
                            else str(cell.value)
                        )
                        col_widths[j] = max(col_widths[j], len(display))
                    except (ValueError, TypeError):
                        pass

        # -- Apply final column widths --
        for j in range(n_cols):
            letter = get_column_letter(j + 1)
            ws.column_dimensions[letter].width = min(col_widths[j] + 2, 60)

    # ── Sheet 1: Meter Avg. Data ──
    ws_meter = wb.active
    ws_meter.title = "Meter Avg. Data"
    _write_sheet(ws_meter, meter_header, meter_rows, has_status=True)

    # ── Sheet 2: WM Avg. Data ──
    ws_auto = wb.create_sheet("WM Avg. Data")
    _write_sheet(ws_auto, auto_header, auto_rows, has_status=False)

    # Single save — no re-open needed
    wb.save(output_path)


# ─────────────────────────────────────────────────────────────
# 6. MAIN PIPELINE
# ─────────────────────────────────────────────────────────────

def run_processing(meter_path, auto_path, skip_start, skip_end,
                   points_param, is_fixed_window):
    """
    Generate a 208V Sub-feed Accuracy Report.

    Reads both CSVs once, processes entirely in memory, then writes
    and styles the Excel output in a single save.

    Parameters
    ----------
    meter_path : str
        Path to the Meter CSV file.
    auto_path : str
        Path to the Auto CSV file.
    skip_start : int
        Rows to skip from the start of each group (Mode A only).
    skip_end : int
        Rows to skip from the end of each group (both modes).
    points_param : int
        Minimum usable points (Mode A) or window size (Mode B).
    is_fixed_window : bool
        ``True`` for Mode B (Fixed Window), ``False`` for Mode A (Trim).

    Returns
    -------
    str
        Path to the generated Excel report.
    """
    output_path = get_proposed_output_path(meter_path)
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)

    # ── 1. READ (one read per file) ──
    try:
        m_header, m_rows = _read_csv(meter_path)
        a_header, a_rows = _read_csv(auto_path)
    except Exception as e:
        raise Exception(f"Error reading CSV files: {e}")

    if len(m_header) <= TARGET_COLUMN_INDEX:
        raise Exception(
            f"Meter file does not have enough columns. "
            f"Expected at least {TARGET_COLUMN_INDEX + 1}, "
            f"found {len(m_header)}."
        )

    # ── 2. PROCESS (in memory, no intermediate files) ──
    processed = _process_meter_data(
        m_header, m_rows,
        skip_start, skip_end,
        points_param, is_fixed_window,
    )

    # ── 3. WRITE + STYLE (single save) ──
    try:
        _write_styled_excel(
            output_path,
            m_header, processed,
            a_header, a_rows,
        )
    except Exception as e:
        raise Exception(f"File save error (is it open in Excel?): {e}")

    return str(output_path)
# --- Rust backend override ---
def run_processing(meter_path, auto_path, skip_start, skip_end,
                   points_param, is_fixed_window):
    """Delegate report processing to Rust backend for speed."""
    from rust_bridge import run_rust_report
    return run_rust_report(
        report_kind="subfeed_415",
        meter_path=meter_path,
        auto_path=auto_path,
        skip_start=skip_start,
        skip_end=skip_end,
        points_param=points_param,
        is_fixed_window=is_fixed_window,
    )
