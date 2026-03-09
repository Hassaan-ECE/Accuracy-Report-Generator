use std::path::{Path, PathBuf};

use chrono::{Datelike, NaiveDateTime, Timelike};
use rust_xlsxwriter::{Color, Format, FormatAlign, FormatPattern, Workbook, Worksheet};

use crate::common::{
    RowStatus, StatusRow, TARGET_COLUMN_INDEX, TARGET_RANGES, ensure_parent_dir,
    get_default_output_path, get_range_label, parse_float_opt, parse_float_or_zero, read_csv,
    to_trimmed_or_blank,
};
use crate::error::{ReportError, Result};

const CH_A: &str = "4";
const CH_B: &str = "5";
const CH_C: &str = "6";
const CH_TOTAL: &str = "SIGMB";

#[derive(Clone, Copy)]
enum CompRowType {
    Auto,
    Meter,
    Diff,
    Header,
}

enum ExcelValue {
    Empty,
    Number(f64),
    Text(String),
}

pub fn get_proposed_output_path(meter_path: &Path) -> PathBuf {
    get_default_output_path(meter_path)
}

pub fn run_processing(
    meter_path: &Path,
    auto_path: &Path,
    skip_start: u32,
    skip_end: u32,
    points_param: u32,
    is_fixed_window: bool,
) -> Result<PathBuf> {
    let output_path = get_proposed_output_path(meter_path);
    ensure_parent_dir(&output_path)?;

    let (meter_header, meter_rows) = read_csv(meter_path, false)
        .map_err(|e| ReportError::Message(format!("Error reading CSV files: {e}")))?;
    let (raw_auto_header, raw_auto_rows) = read_csv(auto_path, true)
        .map_err(|e| ReportError::Message(format!("Error reading CSV files: {e}")))?;

    if meter_header.len() <= TARGET_COLUMN_INDEX {
        return Err(ReportError::Message(format!(
            "Meter file missing required columns. Expected at least {}, found {}.",
            TARGET_COLUMN_INDEX + 1,
            meter_header.len()
        )));
    }

    let (auto_header, transformed_auto_rows) =
        transform_auto_data(&raw_auto_header, &raw_auto_rows);

    let processed_meter = process_data_by_groups(
        &meter_header,
        &meter_rows,
        skip_start as i32,
        skip_end as i32,
        points_param as i32,
        is_fixed_window,
    );
    let processed_auto = process_data_by_groups(
        &auto_header,
        &transformed_auto_rows,
        skip_start as i32,
        skip_end as i32,
        points_param as i32,
        is_fixed_window,
    );

    write_styled_excel(
        &output_path,
        &meter_header,
        &processed_meter,
        &auto_header,
        &processed_auto,
    )
    .map_err(|e| ReportError::Message(format!("File save error (is it open?): {e}")))?;

    Ok(output_path)
}

fn calc_reactive(apparent: f64, real: f64) -> f64 {
    (apparent.mul_add(apparent, -(real * real)).abs()).sqrt()
}

fn calc_unbalance(a: f64, b: f64, c: f64) -> f64 {
    let avg = (a + b + c) / 3.0;
    if avg == 0.0 {
        return 0.0;
    }
    let max_dev = (a - avg).abs().max((b - avg).abs()).max((c - avg).abs());
    (max_dev / avg) * 100.0
}

fn calc_neutral_current(ia: f64, ib: f64, ic: f64) -> f64 {
    if ia == 0.0 && ib == 0.0 && ic == 0.0 {
        return 0.0;
    }
    ia.max(ib).max(ic) - ia.min(ib).min(ic)
}

fn parse_auto_datetime(date: &str, time: &str) -> String {
    let combined = format!("{date} {time}");
    if let Ok(dt) = NaiveDateTime::parse_from_str(&combined, "%Y/%m/%d %H:%M:%S") {
        let month = dt.month();
        let day = dt.day();
        let year = dt.year();
        let hour24 = dt.hour();
        let minute = dt.minute();
        let second = dt.second();

        let ampm = if hour24 < 12 { "AM" } else { "PM" };
        let mut hour12 = hour24 % 12;
        if hour12 == 0 {
            hour12 = 12;
        }
        return format!("{month}/{day}/{year} {hour12}:{minute:02}:{second:02} {ampm}");
    }
    combined
}

fn transform_auto_data(
    original_header: &[String],
    original_rows: &[Vec<String>],
) -> (Vec<String>, Vec<Vec<String>>) {
    let mut col_map = std::collections::HashMap::<String, usize>::new();
    for (i, col) in original_header.iter().enumerate() {
        col_map.insert(col.to_owned(), i);
    }

    let get_val = |row: &[String], col_name: &str| -> f64 {
        if let Some(idx) = col_map.get(col_name) {
            return row.get(*idx).map_or(0.0, |v| parse_float_or_zero(v));
        }
        0.0
    };
    let get_str = |row: &[String], col_name: &str| -> String {
        if let Some(idx) = col_map.get(col_name) {
            return row
                .get(*idx)
                .map_or_else(String::new, |v| v.trim().to_owned());
        }
        String::new()
    };

    let new_header = vec![
        "Time",
        "UA(V)",
        "UB(V)",
        "UC(V)",
        "ULN(V)",
        "UAB(V)",
        "UBC(V)",
        "UCA(V)",
        "ULL(V)",
        "IA(A)",
        "IB(A)",
        "IC(A)",
        "I(A)",
        "PA(kW)",
        "PB(kW)",
        "PC(kW)",
        "P(kW)",
        "QA(kvar)",
        "QB(kvar)",
        "QC(kvar)",
        "Q(kvar)",
        "SA(kVA)",
        "SB(kVA)",
        "SC(kVA)",
        "S(kVA)",
        "PFA",
        "PFB",
        "PFC",
        "PF",
        "FREQ(Hz)",
        "IN(A)",
        "U_UNBL(%)",
        "I_UNBL(%)",
    ]
    .into_iter()
    .map(ToOwned::to_owned)
    .collect::<Vec<_>>();

    let sqrt3 = 3.0_f64.sqrt();
    let mut new_rows: Vec<Vec<String>> = Vec::with_capacity(original_rows.len());

    for row in original_rows {
        let date = get_str(row, "Date");
        let time = get_str(row, "Time");
        let formatted_time = parse_auto_datetime(&date, &time);

        let ua = get_val(row, &format!("Uac-{CH_A}"));
        let ub = get_val(row, &format!("Uac-{CH_B}"));
        let uc = get_val(row, &format!("Uac-{CH_C}"));
        let uln = if (ua + ub + uc) != 0.0 {
            (ua + ub + uc) / 3.0
        } else {
            0.0
        };

        let uab = ua * sqrt3;
        let ubc = ub * sqrt3;
        let uca = uc * sqrt3;
        let ull = if (uab + ubc + uca) != 0.0 {
            (uab + ubc + uca) / 3.0
        } else {
            0.0
        };

        let ia = get_val(row, &format!("Iac-{CH_A}"));
        let ib = get_val(row, &format!("Iac-{CH_B}"));
        let ic = get_val(row, &format!("Iac-{CH_C}"));
        let mut i_total = get_val(row, &format!("Iac-{CH_TOTAL}"));
        if i_total == 0.0 && (ia + ib + ic) != 0.0 {
            i_total = (ia + ib + ic) / 3.0;
        }

        let pa = get_val(row, &format!("P-{CH_A}")) / 1000.0;
        let pb = get_val(row, &format!("P-{CH_B}")) / 1000.0;
        let pc = get_val(row, &format!("P-{CH_C}")) / 1000.0;
        let p_total = get_val(row, &format!("P-{CH_TOTAL}")) / 1000.0;

        let sa = get_val(row, &format!("S-{CH_A}")) / 1000.0;
        let sb = get_val(row, &format!("S-{CH_B}")) / 1000.0;
        let sc = get_val(row, &format!("S-{CH_C}")) / 1000.0;
        let s_total = get_val(row, &format!("S-{CH_TOTAL}")) / 1000.0;

        let qa = calc_reactive(sa, pa);
        let qb = calc_reactive(sb, pb);
        let qc = calc_reactive(sc, pc);
        let q_total = calc_reactive(s_total, p_total);

        let pfa = get_val(row, &format!("PF-{CH_A}"));
        let pfb = get_val(row, &format!("PF-{CH_B}"));
        let pfc = get_val(row, &format!("PF-{CH_C}"));
        let pf_total = get_val(row, &format!("PF-{CH_TOTAL}"));
        let freq = get_val(row, &format!("FreqU-{CH_A}"));

        let i_neutral = calc_neutral_current(ia, ib, ic);
        let u_unbal = calc_unbalance(ua, ub, uc);
        let i_unbal = calc_unbalance(ia, ib, ic);

        let mut out = Vec::with_capacity(new_header.len());
        out.push(formatted_time);
        out.extend(
            [
                ua, ub, uc, uln, uab, ubc, uca, ull, ia, ib, ic, i_total, pa, pb, pc, p_total, qa,
                qb, qc, q_total, sa, sb, sc, s_total, pfa, pfb, pfc, pf_total, freq, i_neutral,
                u_unbal, i_unbal,
            ]
            .iter()
            .map(ToString::to_string),
        );

        new_rows.push(out);
    }

    (new_header, new_rows)
}

fn process_data_by_groups(
    header: &[String],
    data_rows: &[Vec<String>],
    skip_start: i32,
    skip_end: i32,
    points_param: i32,
    is_fixed_window: bool,
) -> Vec<StatusRow> {
    let n_cols = header.len();
    let mut output: Vec<StatusRow> = Vec::new();
    let mut current_group: Vec<Vec<String>> = Vec::new();
    let mut prev_label: Option<&'static str> = None;

    for row in data_rows {
        let label = if n_cols > TARGET_COLUMN_INDEX {
            get_range_label(&row[TARGET_COLUMN_INDEX])
        } else {
            None
        };

        if label != prev_label {
            if !current_group.is_empty() {
                output.extend(process_group(
                    n_cols,
                    &current_group,
                    prev_label,
                    skip_start,
                    skip_end,
                    points_param,
                    is_fixed_window,
                ));
            }
            current_group.clear();
            prev_label = label;
        }

        current_group.push(row.clone());
    }

    if !current_group.is_empty() {
        output.extend(process_group(
            n_cols,
            &current_group,
            prev_label,
            skip_start,
            skip_end,
            points_param,
            is_fixed_window,
        ));
    }

    output
}

fn process_group(
    n_cols: usize,
    rows: &[Vec<String>],
    label: Option<&'static str>,
    skip_start: i32,
    skip_end: i32,
    points_param: i32,
    is_fixed_window: bool,
) -> Vec<StatusRow> {
    let mut chunk: Vec<StatusRow> = Vec::new();

    if label.is_none() {
        for row in rows {
            chunk.push(StatusRow {
                values: row.clone(),
                status: RowStatus::None,
            });
        }
        return chunk;
    }

    let label = label.unwrap_or_default();
    let n = rows.len() as i32;
    let mut is_valid = false;
    let mut msg_detail = String::new();
    let mut trim_start = 0_i32;
    let mut trim_end = 0_i32;

    if is_fixed_window {
        let end_local = n - skip_end;
        let start_local = end_local - points_param;
        if start_local >= 0 && end_local <= n && start_local < end_local {
            is_valid = true;
            trim_start = start_local;
            trim_end = end_local;
        } else {
            let available = if end_local > 0 { end_local } else { 0 };
            msg_detail = format!("(Need {points_param} pts, available {available})");
        }
    } else {
        let start_local = if skip_start > 0 { skip_start } else { 0 };
        let mut end_local = n - skip_end;
        if end_local > n {
            end_local = n;
        }
        if start_local < end_local && (end_local - start_local) >= points_param {
            is_valid = true;
            trim_start = start_local;
            trim_end = end_local;
        } else {
            let actual = (end_local - start_local).max(0);
            msg_detail = format!("(Found {actual}, need {points_param})");
        }
    }

    for (i, row) in rows.iter().enumerate() {
        let i = i as i32;
        let status = if is_valid && i >= trim_start && i < trim_end {
            RowStatus::Used
        } else {
            RowStatus::Skipped
        };
        chunk.push(StatusRow {
            values: row.clone(),
            status,
        });
    }

    let mut summary = vec![String::new(); n_cols];
    let status;
    if is_valid {
        let subset = &rows[trim_start as usize..trim_end as usize];
        for col_idx in 0..n_cols {
            let mut values: Vec<f64> = Vec::new();
            for row in subset {
                if let Some(v) = parse_float_opt(&row[col_idx]) {
                    values.push(v);
                }
            }
            if !values.is_empty() {
                let avg = values.iter().sum::<f64>() / values.len() as f64;
                summary[col_idx] = avg.to_string();
            }
        }
        let pts_used = trim_end - trim_start;
        let mode_str = if is_fixed_window { "Window" } else { "Trimmed" };
        summary[0] = format!("{label} ({mode_str}: Used {pts_used} pts)");
        status = RowStatus::Average;
    } else {
        summary.fill("---".to_owned());
        summary[0] = format!("Insufficient Data: {label} {msg_detail}");
        status = RowStatus::Error;
    }

    chunk.push(StatusRow {
        values: vec![String::new(); n_cols],
        status: RowStatus::None,
    });
    chunk.push(StatusRow {
        values: summary,
        status,
    });
    chunk.push(StatusRow {
        values: vec![String::new(); n_cols],
        status: RowStatus::None,
    });

    chunk
}

fn parse_excel_value(raw: &str) -> ExcelValue {
    let stripped = to_trimmed_or_blank(raw);
    if stripped.is_empty() {
        return ExcelValue::Empty;
    }
    if let Ok(v) = stripped.parse::<f64>() {
        return ExcelValue::Number(v);
    }
    ExcelValue::Text(stripped)
}

fn gradient_color(value: f64) -> u32 {
    let v = value.abs();
    let limit = 0.5;
    let mid = limit / 2.0;

    let c_green = (169.0, 245.0, 169.0);
    let c_yell = (255.0, 255.0, 153.0);
    let c_red = (255.0, 153.0, 153.0);

    if v >= limit {
        return 0xFF9999;
    }

    let (r, g, b) = if v < mid {
        let ratio = if mid > 0.0 { v / mid } else { 0.0 };
        (
            c_green.0 + (c_yell.0 - c_green.0) * ratio,
            c_green.1 + (c_yell.1 - c_green.1) * ratio,
            c_green.2 + (c_yell.2 - c_green.2) * ratio,
        )
    } else {
        let denom = limit - mid;
        let ratio = if denom > 0.0 { (v - mid) / denom } else { 0.0 };
        (
            c_yell.0 + (c_red.0 - c_yell.0) * ratio,
            c_yell.1 + (c_red.1 - c_yell.1) * ratio,
            c_yell.2 + (c_red.2 - c_yell.2) * ratio,
        )
    };

    let r = r as u32;
    let g = g as u32;
    let b = b as u32;
    (r << 16) | (g << 8) | b
}

fn make_format(fill: Option<u32>, bold: bool, numeric: bool) -> Format {
    let mut fmt = Format::new()
        .set_align(FormatAlign::Center)
        .set_align(FormatAlign::VerticalCenter);

    if bold {
        fmt = fmt.set_bold();
    }
    if numeric {
        fmt = fmt.set_num_format("0.000");
    }
    if let Some(rgb) = fill {
        fmt = fmt
            .set_pattern(FormatPattern::Solid)
            .set_background_color(Color::RGB(rgb));
    }

    fmt
}

fn write_cell(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    value: &ExcelValue,
    format: &Format,
) -> Result<()> {
    match value {
        ExcelValue::Empty => {
            ws.write_blank(row, col, format)?;
        }
        ExcelValue::Number(v) => {
            ws.write_number_with_format(row, col, *v, format)?;
        }
        ExcelValue::Text(s) => {
            ws.write_string_with_format(row, col, s, format)?;
        }
    }
    Ok(())
}

fn update_col_width(widths: &mut [usize], col_idx: usize, value: &ExcelValue) {
    let len = match value {
        ExcelValue::Empty => 0,
        ExcelValue::Number(v) => format!("{v:.3}").chars().count(),
        ExcelValue::Text(s) => s.chars().count(),
    };
    if len > widths[col_idx] {
        widths[col_idx] = len;
    }
}

fn status_fill(status: RowStatus) -> Option<u32> {
    match status {
        RowStatus::Average => Some(0xFFFF00),
        RowStatus::Error => Some(0xFFCCCC),
        RowStatus::Used => Some(0xE2EFDA),
        RowStatus::Skipped => Some(0xFCE4D6),
        RowStatus::None => None,
    }
}

fn write_detail_sheet(
    ws: &mut Worksheet,
    header: &[String],
    rows: &[StatusRow],
) -> Result<Vec<usize>> {
    let n_cols = header.len();
    let mut col_widths = header.iter().map(|h| h.chars().count()).collect::<Vec<_>>();

    for (j, head) in header.iter().enumerate() {
        let fmt = make_format(None, true, false);
        ws.write_string_with_format(0, j as u16, head, &fmt)?;
    }

    for (i, row) in rows.iter().enumerate() {
        let row_idx = (i + 1) as u32;
        for j in 0..n_cols {
            let raw = row.values.get(j).map(String::as_str).unwrap_or("");
            let value = parse_excel_value(raw);
            update_col_width(&mut col_widths, j, &value);

            let numeric = j > 0 && matches!(value, ExcelValue::Number(_));
            let bold = matches!(row.status, RowStatus::Average | RowStatus::Error);
            let fmt = make_format(status_fill(row.status), bold, numeric);
            write_cell(ws, row_idx, j as u16, &value, &fmt)?;
        }
    }

    for (j, width) in col_widths.iter().enumerate() {
        let excel_width = (width + 2).min(60) as f64;
        ws.set_column_width(j as u16, excel_width)?;
    }

    Ok(col_widths)
}

fn find_avg_row(dataset: &[StatusRow], search_label: &str) -> Option<Vec<String>> {
    for row in dataset {
        if row.status == RowStatus::Average
            && row
                .values
                .first()
                .map(|x| x.starts_with(search_label))
                .unwrap_or(false)
        {
            return Some(row.values.clone());
        }
    }
    None
}

fn pad_row(row_data: &[String], target_len: usize) -> Vec<String> {
    let mut result = row_data.to_vec();
    if result.len() < target_len {
        result.resize(target_len, String::new());
    } else if result.len() > target_len {
        result.truncate(target_len);
    }
    result
}

fn write_comparison_sheet(
    ws: &mut Worksheet,
    meter_header: &[String],
    meter_rows: &[StatusRow],
    auto_rows: &[StatusRow],
) -> Result<()> {
    let mut comp_header = vec!["Source".to_owned()];
    if meter_header.len() > 1 {
        comp_header.extend(meter_header[1..].iter().cloned());
    }
    let n_comp_cols = comp_header.len();
    let mut col_widths = comp_header
        .iter()
        .map(|h| h.chars().count())
        .collect::<Vec<_>>();

    for (j, head) in comp_header.iter().enumerate() {
        let fmt = make_format(Some(0xDDDDDD), true, false);
        ws.write_string_with_format(0, j as u16, head, &fmt)?;
    }

    let mut rows_to_write: Vec<(Vec<String>, Option<CompRowType>)> = Vec::new();
    for range in TARGET_RANGES {
        let meter_avg = find_avg_row(meter_rows, range.label);
        let auto_avg = find_avg_row(auto_rows, range.label);
        if meter_avg.is_none() || auto_avg.is_none() {
            continue;
        }
        let meter_avg = meter_avg.unwrap_or_default();
        let auto_avg = auto_avg.unwrap_or_default();

        rows_to_write.push((vec![String::new(); n_comp_cols], None));
        rows_to_write.push((
            pad_row(&[format!("--- {} ---", range.label)], n_comp_cols),
            Some(CompRowType::Header),
        ));

        let auto_data = {
            let mut data = vec!["WM AUTO".to_owned()];
            if auto_avg.len() > 1 {
                data.extend(auto_avg[1..].iter().cloned());
            }
            pad_row(&data, n_comp_cols)
        };
        rows_to_write.push((auto_data, Some(CompRowType::Auto)));

        let meter_data = {
            let mut data = vec!["METER".to_owned()];
            if meter_avg.len() > 1 {
                data.extend(meter_avg[1..].iter().cloned());
            }
            pad_row(&data, n_comp_cols)
        };
        rows_to_write.push((meter_data, Some(CompRowType::Meter)));

        let mut diff_values = vec!["Error %".to_owned()];
        let n_compare = meter_avg.len().min(auto_avg.len()).min(n_comp_cols);
        for k in 1..n_compare {
            let val_a = parse_excel_value(&auto_avg[k]);
            let val_m = parse_excel_value(&meter_avg[k]);
            if let (ExcelValue::Number(a), ExcelValue::Number(m)) = (val_a, val_m) {
                let pct_err = if a != 0.0 { ((m - a) / a) * 100.0 } else { 0.0 };
                diff_values.push(pct_err.to_string());
            } else {
                diff_values.push(String::new());
            }
        }
        rows_to_write.push((pad_row(&diff_values, n_comp_cols), Some(CompRowType::Diff)));
    }

    for (i, (row_data, row_type)) in rows_to_write.iter().enumerate() {
        let row_idx = (i + 1) as u32;
        for j in 0..n_comp_cols {
            let raw = row_data.get(j).map(String::as_str).unwrap_or("");
            let value = parse_excel_value(raw);
            update_col_width(&mut col_widths, j, &value);

            let numeric = j > 0 && matches!(value, ExcelValue::Number(_));
            let (base_fill, bold) = match row_type {
                Some(CompRowType::Auto) => (Some(0xDDEBF7), false),
                Some(CompRowType::Meter) => (Some(0xE2EFDA), false),
                Some(CompRowType::Diff) => (Some(0xFFFF00), true),
                Some(CompRowType::Header) => (Some(0xEEEEEE), true),
                None => (None, false),
            };

            let fill = if matches!(row_type, Some(CompRowType::Diff)) && j > 0 {
                if let ExcelValue::Number(v) = value {
                    Some(gradient_color(v))
                } else {
                    base_fill
                }
            } else {
                base_fill
            };

            let fmt = make_format(fill, bold, numeric);
            write_cell(ws, row_idx, j as u16, &value, &fmt)?;
        }
    }

    for (j, width) in col_widths.into_iter().enumerate() {
        ws.set_column_width(j as u16, (width + 2).min(60) as f64)?;
    }

    Ok(())
}

fn write_styled_excel(
    output_path: &Path,
    meter_header: &[String],
    meter_rows: &[StatusRow],
    auto_header: &[String],
    auto_rows: &[StatusRow],
) -> Result<()> {
    let mut workbook = Workbook::new();

    {
        let ws_meter = workbook.add_worksheet();
        ws_meter.set_name("Meter Detail")?;
        write_detail_sheet(ws_meter, meter_header, meter_rows)?;
    }
    {
        let ws_auto = workbook.add_worksheet();
        ws_auto.set_name("WM Detail")?;
        write_detail_sheet(ws_auto, auto_header, auto_rows)?;
    }
    {
        let ws_comp = workbook.add_worksheet();
        ws_comp.set_name("Comparison")?;
        write_comparison_sheet(ws_comp, meter_header, meter_rows, auto_rows)?;
    }

    workbook.save(output_path)?;
    Ok(())
}
