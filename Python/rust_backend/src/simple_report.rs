use std::path::{Path, PathBuf};

use rust_xlsxwriter::{Color, Format, FormatAlign, FormatPattern, Workbook, Worksheet};

use crate::common::{
    RowStatus, StatusRow, TARGET_COLUMN_INDEX, ensure_parent_dir, get_default_output_path,
    get_range_label, parse_float_opt, read_csv, to_trimmed_or_blank,
};
use crate::error::{ReportError, Result};

#[derive(Clone, Copy)]
struct ProcessConfig {
    trim_empty_message: bool,
}

const SIMPLE_CONFIG: ProcessConfig = ProcessConfig {
    trim_empty_message: true,
};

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
    let (auto_header, auto_rows) = read_csv(auto_path, false)
        .map_err(|e| ReportError::Message(format!("Error reading CSV files: {e}")))?;

    if meter_header.len() <= TARGET_COLUMN_INDEX {
        return Err(ReportError::Message(format!(
            "Meter file does not have enough columns. Expected at least {}, found {}.",
            TARGET_COLUMN_INDEX + 1,
            meter_header.len()
        )));
    }

    let processed_meter = process_meter_data(
        &meter_header,
        &meter_rows,
        skip_start as i32,
        skip_end as i32,
        points_param as i32,
        is_fixed_window,
        SIMPLE_CONFIG,
    );

    let auto_status_rows = auto_rows
        .into_iter()
        .map(|values| StatusRow {
            values,
            status: RowStatus::None,
        })
        .collect::<Vec<_>>();

    write_styled_excel(
        &output_path,
        &meter_header,
        &processed_meter,
        &auto_header,
        &auto_status_rows,
    )
    .map_err(|e| ReportError::Message(format!("File save error (is it open in Excel?): {e}")))?;

    Ok(output_path)
}

fn process_meter_data(
    header: &[String],
    data_rows: &[Vec<String>],
    skip_start: i32,
    skip_end: i32,
    points_param: i32,
    is_fixed_window: bool,
    config: ProcessConfig,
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
                    config,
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
            config,
        ));
    }

    output
}

#[allow(clippy::too_many_arguments)]
fn process_group(
    n_cols: usize,
    rows: &[Vec<String>],
    label: Option<&'static str>,
    skip_start: i32,
    skip_end: i32,
    points_param: i32,
    is_fixed_window: bool,
    config: ProcessConfig,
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
        let window_size = points_param;
        let end_local = n - skip_end;
        let start_local = end_local - window_size;
        if start_local >= 0 && end_local <= n && start_local < end_local {
            is_valid = true;
            trim_start = start_local;
            trim_end = end_local;
        } else {
            let available = if end_local > 0 { end_local } else { 0 };
            msg_detail = format!("(Need {window_size} pts, available {available})");
        }
    } else {
        let start_local = if skip_start > 0 { skip_start } else { 0 };
        let mut end_local = n - skip_end;
        if end_local > n {
            end_local = n;
        }
        if start_local < end_local {
            let actual = end_local - start_local;
            if actual >= points_param {
                is_valid = true;
                trim_start = start_local;
                trim_end = end_local;
            } else {
                msg_detail = format!("(Found {actual}, need {points_param})");
            }
        } else if config.trim_empty_message {
            msg_detail = "(Trimming removed all data)".to_owned();
        } else {
            msg_detail = format!("(Found {}, need {points_param})", 0);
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
        let start = trim_start as usize;
        let end = trim_end as usize;
        let subset = &rows[start..end];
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

fn make_format(status: RowStatus, numeric: bool, is_header: bool) -> Format {
    let mut fmt = Format::new()
        .set_align(FormatAlign::Center)
        .set_align(FormatAlign::VerticalCenter);

    if is_header || matches!(status, RowStatus::Average | RowStatus::Error) {
        fmt = fmt.set_bold();
    }
    if numeric {
        fmt = fmt.set_num_format("0.000");
    }

    let color = match status {
        RowStatus::Average => Some(0xFFFF00),
        RowStatus::Error => Some(0xFFCCCC),
        RowStatus::Used => Some(0xE2EFDA),
        RowStatus::Skipped => Some(0xFCE4D6),
        RowStatus::None => None,
    };

    if let Some(rgb) = color {
        fmt = fmt
            .set_pattern(FormatPattern::Solid)
            .set_background_color(Color::RGB(rgb));
    }

    fmt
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

fn write_row_cell(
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

fn write_sheet(ws: &mut Worksheet, header: &[String], rows: &[StatusRow]) -> Result<()> {
    let n_cols = header.len();
    let mut col_widths = header.iter().map(|h| h.chars().count()).collect::<Vec<_>>();

    for (j, head) in header.iter().enumerate() {
        let fmt = make_format(RowStatus::None, false, true);
        ws.write_string_with_format(0, j as u16, head, &fmt)?;
    }

    for (i, row) in rows.iter().enumerate() {
        let row_idx = (i + 1) as u32;
        for j in 0..n_cols {
            let raw = row.values.get(j).map(String::as_str).unwrap_or("");
            let excel_val = parse_excel_value(raw);
            update_col_width(&mut col_widths, j, &excel_val);

            let numeric = j > 0 && matches!(excel_val, ExcelValue::Number(_));
            let fmt = make_format(row.status, numeric, false);
            write_row_cell(ws, row_idx, j as u16, &excel_val, &fmt)?;
        }
    }

    for (j, width) in col_widths.into_iter().enumerate() {
        let excel_width = (width + 2).min(60) as f64;
        ws.set_column_width(j as u16, excel_width)?;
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
        ws_meter.set_name("Meter Avg. Data")?;
        write_sheet(ws_meter, meter_header, meter_rows)?;
    }
    {
        let ws_auto = workbook.add_worksheet();
        ws_auto.set_name("WM Avg. Data")?;
        write_sheet(ws_auto, auto_header, auto_rows)?;
    }

    workbook.save(output_path)?;
    Ok(())
}
