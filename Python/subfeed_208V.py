"""
subfeed_208V.py — Processing logic for 208V Sub-feed Accuracy Reports.

Pure Python + openpyxl implementation.

Pipeline:
  1. Read Meter and Auto CSV files (one read each).
  2. Transform Auto instrument data to match Meter column structure.
  3. Group rows by current range, trim/window, compute averages.
  4. Write Meter Detail, WM Detail, and Comparison sheets (single save).
"""

import csv
import math
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter


# ─────────────────────────────────────────────────────────────
# 1. CONFIGURATION
# ─────────────────────────────────────────────────────────────

TARGET_COLUMN_INDEX = 9  # IA(A) — 0-based column index

SUBFOLDER_NAME = "208V_Subfeed_Accuracy_Reports"

# (low_bound, high_bound, display_label)
TARGET_RANGES = [
    (390, 410, "Averaged Data - 400A"),
    (190, 210, "Averaged Data - 200A"),
    (70,  90,  "Averaged Data - 80A"),
]

# ── Auto Instrument Channel Mapping ──
# The auto instrument (e.g. WM3080) has 6 measurement channels.
# For the 208V subfeed test:
#   Channels 1-3: Main system measurements (ignored for subfeed)
#   Channels 4-6: Subfeed Phase A, B, C
# Change these if the instrument is wired differently.
_CH_A     = "4"      # Phase A channel suffix
_CH_B     = "5"      # Phase B channel suffix
_CH_C     = "6"      # Phase C channel suffix
_CH_TOTAL = "SIGMB"  # Average/total of channels 4-6

# Row-status markers (internal, never written to Excel)
_USED    = "USED"
_SKIPPED = "SKIPPED"
_AVERAGE = "AVERAGE"
_ERROR   = "ERROR"
_NONE    = ""


# ─────────────────────────────────────────────────────────────
# 2. HELPER FUNCTIONS
# ─────────────────────────────────────────────────────────────

def _calc_float(value):
    """
    Convert *value* to float for arithmetic.

    Returns 0.0 on failure — safe for formulas where a missing
    value should contribute nothing (e.g. P-4 / 1000).
    """
    try:
        return float(value)
    except (ValueError, TypeError):
        return 0.0


def _try_float(value):
    """
    Convert *value* to float for averaging.

    Returns None on failure so non-numeric values (timestamps,
    labels) are excluded from mean calculations.
    """
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(value)
    except (ValueError, TypeError):
        return None


def _get_range_label(value):
    """Return the target-range label for *value*, or None."""
    val = _try_float(value)
    if val is None:
        return None
    for low, high, label in TARGET_RANGES:
        if low <= val <= high:
            return label
    return None


def _calc_reactive(apparent, real):
    """
    Compute reactive power: Q = √(|S² - P²|)

    NOTE: This is an approximation. The meter measures Q directly
    using instantaneous voltage/current sampling, which accounts
    for harmonics and phase angles. This formula assumes a purely
    sinusoidal system and will differ from the meter's Q value,
    especially at low power factors or with harmonic distortion.
    It's the best we can do since the auto instrument doesn't
    measure Q directly.
    """
    return math.sqrt(abs(apparent ** 2 - real ** 2))


def _calc_unbalance(a, b, c):
    """
    Calculate voltage or current unbalance percentage (NEMA definition).

    Unbalance% = (max deviation from average) / average × 100

    Example:
      phases = 125.53, 126.17, 125.73
      average = 125.81
      max deviation = |126.17 - 125.81| = 0.36
      unbalance = 0.36 / 125.81 × 100 = 0.286%

    Returns 0.0 if the average is zero (avoids division by zero).
    """
    avg = (a + b + c) / 3.0
    if avg == 0:
        return 0.0
    max_dev = max(abs(a - avg), abs(b - avg), abs(c - avg))
    return (max_dev / avg) * 100.0


def _calc_neutral_current(ia, ib, ic):
    """
    Estimate neutral current from phase currents.

    In a perfectly balanced 3-phase system, IN = 0.
    For an unbalanced system, the vector sum would require phase
    angles which we don't have. This uses the simple approximation:

      IN ≈ max(IA, IB, IC) - min(IA, IB, IC)

    NOTE: This is a rough estimate. The meter measures IN directly
    via a CT on the neutral conductor. Without phase angle data,
    any calculation is approximate. Set to 0.0 if you prefer not
    to estimate.
    """
    # Simple estimation — for a nearly balanced system this gives
    # a small value close to the true IN.
    if ia == 0 and ib == 0 and ic == 0:
        return 0.0
    return max(ia, ib, ic) - min(ia, ib, ic)


def extract_meter_name(filepath):
    """Parse meter name from filename like 'Prefix(ID, MeterName).csv'."""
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
    """Build the output Excel path from the meter file's location."""
    meter_path = Path(meter_path)
    output_folder = meter_path.parent / SUBFOLDER_NAME
    meter_name = extract_meter_name(meter_path)
    filename = f"208V_Subfeed_{meter_name}_Accuracy_Report.xlsx"
    return str(output_folder / filename)


def _get_gradient_fill(value):
    """
    Return a PatternFill with a Green → Yellow → Red gradient
    based on the absolute error percentage.

      0.00%  → Green  (#A9F5A9)
      0.25%  → Yellow (#FFFF99)
      0.50%+ → Red    (#FF9999)
    """
    v = abs(value)
    limit = 0.5
    mid = limit / 2

    c_green = (169, 245, 169)
    c_yell  = (255, 255, 153)
    c_red   = (255, 153, 153)

    if v >= limit:
        return PatternFill("solid", fgColor="FF9999")

    if v < mid:
        ratio = v / mid if mid > 0 else 0
        r = c_green[0] + (c_yell[0] - c_green[0]) * ratio
        g = c_green[1] + (c_yell[1] - c_green[1]) * ratio
        b = c_green[2] + (c_yell[2] - c_green[2]) * ratio
    else:
        denom = limit - mid
        ratio = (v - mid) / denom if denom > 0 else 0
        r = c_yell[0] + (c_red[0] - c_yell[0]) * ratio
        g = c_yell[1] + (c_red[1] - c_yell[1]) * ratio
        b = c_yell[2] + (c_red[2] - c_yell[2]) * ratio

    hex_code = f"{int(r):02X}{int(g):02X}{int(b):02X}"
    return PatternFill("solid", fgColor=hex_code)


# ─────────────────────────────────────────────────────────────
# 3. CSV READING & TRANSFORMATION
# ─────────────────────────────────────────────────────────────

def _read_csv(filepath):
    """
    Read CSV into (header, data_rows).

    Every data row is normalised to exactly the same length as
    the header so downstream code can safely index any column.
    """
    with open(filepath, mode="r", encoding="utf-8-sig", newline="") as f:
        raw_rows = list(csv.reader(f))

    if not raw_rows:
        raise ValueError(f"File is empty: {filepath}")

    header = [h.strip() for h in raw_rows[0]]
    n_cols = len(header)

    data_rows = []
    for row in raw_rows[1:]:
        if len(row) < n_cols:
            row = row + [""] * (n_cols - len(row))
        elif len(row) > n_cols:
            row = row[:n_cols]
        data_rows.append(row)

    return header, data_rows


def _transform_auto_data(original_header, original_rows):
    """
    Transform raw Auto instrument CSV data into the Meter column format.

    The Auto instrument exports its own proprietary layout with
    different column names, units, and channel numbering:

      Auto Column    →  Meter Column   Notes
      ───────────────────────────────────────────────────────
      Uac-{CH}  (V)  →  UA/UB/UC (V)  Line-to-neutral, direct map
      (computed)      →  UAB/UBC/UCA   Approximated as V_LN × √3 ⚠️
      Iac-{CH}  (A)  →  IA/IB/IC (A)  Direct map (handles sci notation)
      P-{CH}    (W)  →  PA/PB/PC (kW) Divided by 1000
      S-{CH}    (VA) →  SA/SB/SC (kVA) Divided by 1000
      (computed)      →  QA/QB/QC      √(S²-P²) approximation ⚠️
      PF-{CH}        →  PFA/PFB/PFC   Direct map
      FreqU-{CH}     →  FREQ(Hz)      From Phase A channel
      (computed)      →  IN(A)         Estimated from phase imbalance ⚠️
      (computed)      →  U_UNBL(%)     NEMA unbalance formula
      (computed)      →  I_UNBL(%)     NEMA unbalance formula

    ⚠️ Approximations:
      - UAB = UA × √3 assumes a perfectly balanced Wye system.
        The meter measures actual L-L voltage, so small differences
        are expected (~0.2%).
      - Q = √(S²-P²) ignores harmonics. The meter samples Q directly,
        so reactive power will differ more than other values.
    """
    # Build column name → index lookup from the auto file's header
    col_map = {name: i for i, name in enumerate(original_header)}

    def get_val(row, col_name):
        """Get numeric value by column name, default 0.0."""
        idx = col_map.get(col_name)
        if idx is not None and idx < len(row):
            return _calc_float(row[idx])
        return 0.0

    def get_str(row, col_name):
        """Get string value by column name, default empty."""
        idx = col_map.get(col_name)
        if idx is not None and idx < len(row):
            return row[idx].strip()
        return ""

    # Output column structure (must match the Meter CSV exactly)
    new_header = [
        "Time",
        "UA(V)", "UB(V)", "UC(V)", "ULN(V)",
        "UAB(V)", "UBC(V)", "UCA(V)", "ULL(V)",
        "IA(A)", "IB(A)", "IC(A)", "I(A)",
        "PA(kW)", "PB(kW)", "PC(kW)", "P(kW)",
        "QA(kvar)", "QB(kvar)", "QC(kvar)", "Q(kvar)",
        "SA(kVA)", "SB(kVA)", "SC(kVA)", "S(kVA)",
        "PFA", "PFB", "PFC", "PF",
        "FREQ(Hz)", "IN(A)", "U_UNBL(%)", "I_UNBL(%)",
    ]

    sqrt3 = math.sqrt(3)
    new_rows = []

    for row in original_rows:
        # ────────────────────────────────────────────
        # TIMESTAMP
        # Auto format:  "2025/10/07" + "16:38:20"
        # Meter format: "10/7/2025 4:38:10 PM"
        # ────────────────────────────────────────────
        d_str = get_str(row, "Date")
        t_str = get_str(row, "Time")
        formatted_time = f"{d_str} {t_str}"
        try:
            dt_obj = datetime.strptime(formatted_time, "%Y/%m/%d %H:%M:%S")
            # %#m removes zero-padding (Windows only; use %-m on Linux/Mac)
            formatted_time = dt_obj.strftime("%#m/%#d/%Y %#I:%M:%S %p")
        except ValueError:
            pass  # Keep original if parsing fails

        # ────────────────────────────────────────────
        # VOLTAGES (Line-to-Neutral)
        # Auto:  Uac-4, Uac-5, Uac-6 (V, L-N)
        # Meter: UA(V), UB(V), UC(V)  (V, L-N)
        # Direct mapping — both measure the same thing.
        # ────────────────────────────────────────────
        ua = get_val(row, f"Uac-{_CH_A}")
        ub = get_val(row, f"Uac-{_CH_B}")
        uc = get_val(row, f"Uac-{_CH_C}")
        uln = (ua + ub + uc) / 3.0 if (ua + ub + uc) != 0 else 0.0

        # ────────────────────────────────────────────
        # VOLTAGES (Line-to-Line) — APPROXIMATION
        # The Auto instrument only measures L-N voltages.
        # The Meter measures actual L-L voltages directly.
        #
        # For a balanced Wye system: V_LL = V_LN × √3
        # This introduces ~0.2% error vs the meter's direct
        # L-L measurement when phases aren't perfectly balanced.
        # ────────────────────────────────────────────
        uab = ua * sqrt3
        ubc = ub * sqrt3
        uca = uc * sqrt3
        ull = (uab + ubc + uca) / 3.0 if (uab + ubc + uca) != 0 else 0.0

        # ────────────────────────────────────────────
        # CURRENTS
        # Auto:  Iac-4, Iac-5, Iac-6 (A, may be sci notation like "0.39866E+03")
        # Meter: IA(A), IB(A), IC(A) (A)
        # Auto total: Iac-SIGMB = average of channels 4-6
        # Meter total: I(A) = average of 3 phases
        # ────────────────────────────────────────────
        ia = get_val(row, f"Iac-{_CH_A}")
        ib = get_val(row, f"Iac-{_CH_B}")
        ic = get_val(row, f"Iac-{_CH_C}")
        i_total = get_val(row, f"Iac-{_CH_TOTAL}")
        if i_total == 0 and (ia + ib + ic) != 0:
            i_total = (ia + ib + ic) / 3.0  # Fallback if SIGMB missing

        # ────────────────────────────────────────────
        # REAL POWER (W → kW)
        # Auto:  P-4 etc. in Watts (e.g. 49.978E+03 = 49978 W)
        # Meter: PA(kW) etc. in kilowatts (e.g. 49.9595)
        # ────────────────────────────────────────────
        pa = get_val(row, f"P-{_CH_A}") / 1000.0
        pb = get_val(row, f"P-{_CH_B}") / 1000.0
        pc = get_val(row, f"P-{_CH_C}") / 1000.0
        p_total = get_val(row, f"P-{_CH_TOTAL}") / 1000.0

        # ────────────────────────────────────────────
        # APPARENT POWER (VA → kVA)
        # Auto:  S-4 etc. in VA (e.g. 50.037E+03 = 50037 VA)
        # Meter: SA(kVA) etc. in kilovolt-amps (e.g. 50.0225)
        # ────────────────────────────────────────────
        sa = get_val(row, f"S-{_CH_A}") / 1000.0
        sb = get_val(row, f"S-{_CH_B}") / 1000.0
        sc = get_val(row, f"S-{_CH_C}") / 1000.0
        s_total = get_val(row, f"S-{_CH_TOTAL}") / 1000.0

        # ────────────────────────────────────────────
        # REACTIVE POWER — APPROXIMATION
        # The Auto instrument does NOT measure Q directly.
        # We approximate using: Q = √(|S² - P²|)
        #
        # The Meter samples Q from instantaneous V×I, which
        # accounts for harmonics and actual phase angles.
        # Expect larger differences here than other values.
        # ────────────────────────────────────────────
        qa = _calc_reactive(sa, pa)
        qb = _calc_reactive(sb, pb)
        qc = _calc_reactive(sc, pc)
        q_total = _calc_reactive(s_total, p_total)

        # ────────────────────────────────────────────
        # POWER FACTOR & FREQUENCY
        # Auto:  PF-4 etc. (unitless, 0-1 range)
        # Meter: PFA etc. (unitless, 0-1 range)
        # Direct mapping.
        # ────────────────────────────────────────────
        pfa = get_val(row, f"PF-{_CH_A}")
        pfb = get_val(row, f"PF-{_CH_B}")
        pfc = get_val(row, f"PF-{_CH_C}")
        pf_total = get_val(row, f"PF-{_CH_TOTAL}")
        freq = get_val(row, f"FreqU-{_CH_A}")

        # ────────────────────────────────────────────
        # NEUTRAL CURRENT — ESTIMATED
        # The Auto instrument doesn't measure neutral current.
        # We estimate it from the phase current imbalance.
        # The Meter measures IN directly via a neutral CT.
        # ────────────────────────────────────────────
        i_neutral = _calc_neutral_current(ia, ib, ic)

        # ────────────────────────────────────────────
        # UNBALANCE — CALCULATED (NEMA definition)
        # Previously hardcoded as 0.3% and 0.6%.
        # Now computed per-row from actual phase values:
        #   Unbal% = max_deviation_from_avg / avg × 100
        # ────────────────────────────────────────────
        u_unbal = _calc_unbalance(ua, ub, uc)
        i_unbal = _calc_unbalance(ia, ib, ic)

        new_row = [
            formatted_time,
            ua, ub, uc, uln,
            uab, ubc, uca, ull,
            ia, ib, ic, i_total,
            pa, pb, pc, p_total,
            qa, qb, qc, q_total,
            sa, sb, sc, s_total,
            pfa, pfb, pfc, pf_total,
            freq, i_neutral, u_unbal, i_unbal,
        ]
        new_rows.append(new_row)

    return new_header, new_rows


# ─────────────────────────────────────────────────────────────
# 4. PROCESSING LOGIC
# ─────────────────────────────────────────────────────────────

def _process_data_by_groups(header, data_rows, skip_start, skip_end,
                            points_param, is_fixed_window):
    """
    Group consecutive rows by target-range label, then trim/window
    each group and compute column-wise averages.

    Returns a list of rows, each with a status marker appended:
      [val_0, val_1, ..., val_N, status]
    """
    n_cols = len(header)
    output = []
    current_group = []
    prev_label = None

    for row in data_rows:
        if n_cols > TARGET_COLUMN_INDEX:
            label = _get_range_label(row[TARGET_COLUMN_INDEX])
        else:
            label = None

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
    Process one consecutive group of rows sharing the same label.

    Non-target groups (label is None) pass through unchanged.
    Target groups get USED/SKIPPED markers plus a summary row.
    """
    chunk = []

    # Non-target rows pass through
    if label is None:
        for row in rows:
            chunk.append(row + [_NONE])
        return chunk

    # ── Determine trim/window boundaries ──
    n = len(rows)
    is_valid = False
    msg_detail = ""
    trim_start = 0
    trim_end = 0

    if is_fixed_window:
        # Mode B: take exactly *points_param* points from end
        end_local = n - skip_end
        start_local = end_local - points_param
        if start_local >= 0 and end_local <= n and start_local < end_local:
            is_valid = True
            trim_start = start_local
            trim_end = end_local
        else:
            available = max(end_local, 0)
            msg_detail = f"(Need {points_param} pts, available {available})"
    else:
        # Mode A: trim edges
        start_local = max(skip_start, 0)
        end_local = min(n - skip_end, n)
        if start_local < end_local and (end_local - start_local) >= points_param:
            is_valid = True
            trim_start = start_local
            trim_end = end_local
        else:
            actual = max(end_local - start_local, 0)
            msg_detail = f"(Found {actual}, need {points_param})"

    # ── Mark each row ──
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

        for col_idx in range(n_cols):
            values = []
            for r in subset:
                val = _try_float(r[col_idx])
                if val is not None:
                    values.append(val)
            if values:
                summary[col_idx] = sum(values) / len(values)

        pts_used = trim_end - trim_start
        mode_str = "Window" if is_fixed_window else "Trimmed"
        summary[0] = f"{label} ({mode_str}: Used {pts_used} pts)"
        status = _AVERAGE
    else:
        summary = ["---"] * n_cols
        summary[0] = f"Insufficient Data: {label} {msg_detail}"
        status = _ERROR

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

    - Already numeric   → pass through
    - Numeric string    → float
    - Empty/whitespace  → None (empty cell)
    - Any other string  → string
    """
    if isinstance(val, (int, float)):
        return val
    if isinstance(val, str):
        stripped = val.strip()
        if not stripped:
            return None
        f = _try_float(stripped)
        return f if f is not None else stripped
    return val


def _write_styled_excel(output_path, meter_header, meter_rows,
                        auto_header, auto_rows):
    """
    Write all three sheets and save the workbook once.

    Sheets:
      1. Meter Detail  — grouped meter data with colour coding
      2. WM Detail     — transformed + grouped auto data
      3. Comparison    — side-by-side averages with error % gradient
    """
    wb = openpyxl.Workbook()

    # ── Style palette ──
    fills = {
        _AVERAGE: PatternFill("solid", fgColor="FFFF00"),
        _ERROR:   PatternFill("solid", fgColor="FFCCCC"),
        _USED:    PatternFill("solid", fgColor="E2EFDA"),
        _SKIPPED: PatternFill("solid", fgColor="FCE4D6"),
    }
    FILL_HEADER   = PatternFill("solid", fgColor="EEEEEE")
    FILL_AUTO     = PatternFill("solid", fgColor="DDEBF7")
    FILL_METER    = PatternFill("solid", fgColor="E2EFDA")
    FILL_DIFF_LBL = PatternFill("solid", fgColor="FFFF00")

    bold_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")

    # ── Generic detail sheet writer ──
    def _write_detail_sheet(ws, col_header, rows):
        """Write header + data rows with status-based styling."""
        n_cols = len(col_header)
        col_widths = [len(str(h)) for h in col_header]

        # Header row
        ws.append(col_header)
        for j in range(n_cols):
            cell = ws.cell(1, j + 1)
            cell.font = bold_font
            cell.alignment = center

        # Data rows
        for row in rows:
            data_values = row[:n_cols]
            status = row[n_cols] if len(row) > n_cols else _NONE

            excel_vals = [_to_excel_value(v) for v in data_values]
            ws.append(excel_vals)

            row_num = ws.max_row
            fill = fills.get(status)

            for j in range(n_cols):
                cell = ws.cell(row_num, j + 1)
                cell.alignment = center

                if fill:
                    cell.fill = fill
                if status in {_AVERAGE, _ERROR}:
                    cell.font = bold_font

                if isinstance(cell.value, (int, float)) and j > 0:
                    cell.number_format = "0.000"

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

        for j in range(n_cols):
            letter = get_column_letter(j + 1)
            ws.column_dimensions[letter].width = min(col_widths[j] + 2, 60)

    # ── Sheet 1: Meter Detail ──
    ws_meter = wb.active
    ws_meter.title = "Meter Detail"
    _write_detail_sheet(ws_meter, meter_header, meter_rows)

    # ── Sheet 2: WM Detail (uses auto_header) ──
    ws_auto = wb.create_sheet("WM Detail")
    _write_detail_sheet(ws_auto, auto_header, auto_rows)

    # ── Sheet 3: Comparison ──
    ws_comp = wb.create_sheet("Comparison")

    # Use meter header for comparison columns (skip Time)
    comp_header = ["Source"] + meter_header[1:]
    n_comp_cols = len(comp_header)
    col_widths = [len(str(h)) for h in comp_header]

    def _find_avg_row(dataset, search_label):
        """Find the AVERAGE summary row matching a label."""
        for r in dataset:
            if (len(r) > 0
                    and r[-1] == _AVERAGE
                    and str(r[0]).startswith(search_label)):
                return r[:-1]  # Strip status
        return None

    def _pad_row(row_data, target_len):
        """Ensure a row is exactly target_len elements."""
        result = list(row_data)
        if len(result) < target_len:
            result += [""] * (target_len - len(result))
        return result[:target_len]

    comp_rows_to_write = []

    for _, _, label in TARGET_RANGES:
        meter_avg = _find_avg_row(meter_rows, label)
        auto_avg = _find_avg_row(auto_rows, label)

        if meter_avg is None or auto_avg is None:
            continue

        # Blank separator
        comp_rows_to_write.append(
            ([""] * n_comp_cols, None)
        )

        # Section header
        comp_rows_to_write.append(
            (_pad_row([f"--- {label} ---"], n_comp_cols), "HEADER")
        )

        # Auto and Meter average rows (skip Time = index 0)
        auto_data = _pad_row(["WM AUTO"] + list(auto_avg[1:]), n_comp_cols)
        meter_data = _pad_row(["METER"] + list(meter_avg[1:]), n_comp_cols)
        comp_rows_to_write.append((auto_data, "AUTO"))
        comp_rows_to_write.append((meter_data, "METER"))

        # Error % row
        diff_values = ["Error %"]
        # Compare up to the shorter of the two rows
        n_compare = min(len(meter_avg), len(auto_avg), n_comp_cols)

        for k in range(1, n_compare):
            val_a = _to_excel_value(auto_avg[k])
            val_m = _to_excel_value(meter_avg[k])

            if (isinstance(val_a, (int, float))
                    and isinstance(val_m, (int, float))):
                if val_a != 0:
                    pct_err = ((val_m - val_a) / val_a) * 100.0
                else:
                    pct_err = 0.0
                diff_values.append(pct_err)
            else:
                diff_values.append("")

        comp_rows_to_write.append(
            (_pad_row(diff_values, n_comp_cols), "DIFF")
        )

    # Write comparison header
    ws_comp.append(comp_header)
    for j in range(n_comp_cols):
        cell = ws_comp.cell(1, j + 1)
        cell.font = bold_font
        cell.alignment = center
        cell.fill = PatternFill("solid", fgColor="DDDDDD")

    # Write comparison data rows
    row_type_fills = {
        "AUTO":   FILL_AUTO,
        "METER":  FILL_METER,
        "DIFF":   FILL_DIFF_LBL,
        "HEADER": FILL_HEADER,
    }

    for row_data, row_type in comp_rows_to_write:
        ws_comp.append(row_data)
        row_num = ws_comp.max_row
        base_fill = row_type_fills.get(row_type)

        for j in range(min(len(row_data), n_comp_cols)):
            cell = ws_comp.cell(row_num, j + 1)
            cell.alignment = center

            if base_fill:
                cell.fill = base_fill
            if row_type in {"DIFF", "HEADER"}:
                cell.font = bold_font

            if isinstance(cell.value, (int, float)) and j > 0:
                cell.number_format = "0.000"

            # Gradient overrides base fill for error % data cells
            if (row_type == "DIFF" and j > 0
                    and isinstance(cell.value, (int, float))):
                cell.fill = _get_gradient_fill(cell.value)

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

    for j in range(n_comp_cols):
        letter = get_column_letter(j + 1)
        ws_comp.column_dimensions[letter].width = min(col_widths[j] + 2, 60)

    # Single save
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
    """
    output_path = get_proposed_output_path(meter_path)
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)

    # ── 1. READ ──
    try:
        m_header, m_rows = _read_csv(meter_path)
        raw_a_header, raw_a_rows = _read_csv(auto_path)
    except Exception as e:
        raise Exception(f"Error reading CSV files: {e}")

    if len(m_header) <= TARGET_COLUMN_INDEX:
        raise Exception(
            f"Meter file missing required columns. "
            f"Expected at least {TARGET_COLUMN_INDEX + 1}, "
            f"found {len(m_header)}."
        )

    # ── 2. TRANSFORM & PROCESS ──
    a_header, a_transformed = _transform_auto_data(raw_a_header, raw_a_rows)

    processed_meter = _process_data_by_groups(
        m_header, m_rows,
        skip_start, skip_end, points_param, is_fixed_window,
    )
    processed_auto = _process_data_by_groups(
        a_header, a_transformed,
        skip_start, skip_end, points_param, is_fixed_window,
    )

    # ── 3. WRITE + STYLE ──
    try:
        _write_styled_excel(
            output_path,
            m_header, processed_meter,
            a_header, processed_auto,
        )
    except Exception as e:
        raise Exception(f"File save error (is it open?): {e}")

    return str(output_path)
# --- Rust backend override ---
def run_processing(meter_path, auto_path, skip_start, skip_end,
                   points_param, is_fixed_window):
    """Delegate report processing to Rust backend for speed."""
    from rust_bridge import run_rust_report
    return run_rust_report(
        report_kind="subfeed_208",
        meter_path=meter_path,
        auto_path=auto_path,
        skip_start=skip_start,
        skip_end=skip_end,
        points_param=points_param,
        is_fixed_window=is_fixed_window,
    )
