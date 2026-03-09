use std::path::{Path, PathBuf};

use csv::ReaderBuilder;

use crate::error::{ReportError, Result};

pub const TARGET_COLUMN_INDEX: usize = 9;
pub const SUBFOLDER_NAME: &str = "208V_Subfeed_Accuracy_Reports";

#[derive(Clone, Copy, Debug)]
pub struct TargetRange {
    pub low: f64,
    pub high: f64,
    pub label: &'static str,
}

pub const TARGET_RANGES: [TargetRange; 3] = [
    TargetRange {
        low: 390.0,
        high: 410.0,
        label: "Averaged Data - 400A",
    },
    TargetRange {
        low: 190.0,
        high: 210.0,
        label: "Averaged Data - 200A",
    },
    TargetRange {
        low: 70.0,
        high: 90.0,
        label: "Averaged Data - 80A",
    },
];

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum RowStatus {
    None,
    Used,
    Skipped,
    Average,
    Error,
}

#[derive(Clone, Debug)]
pub struct StatusRow {
    pub values: Vec<String>,
    pub status: RowStatus,
}

pub fn parse_float_opt(value: &str) -> Option<f64> {
    let trimmed = value.trim();
    if trimmed.is_empty() {
        return None;
    }
    trimmed.parse::<f64>().ok()
}

pub fn parse_float_or_zero(value: &str) -> f64 {
    parse_float_opt(value).unwrap_or(0.0)
}

pub fn get_range_label(value: &str) -> Option<&'static str> {
    let val = parse_float_opt(value)?;
    for r in TARGET_RANGES {
        if val >= r.low && val <= r.high {
            return Some(r.label);
        }
    }
    None
}

pub fn extract_meter_name(filepath: &Path) -> String {
    let filename = filepath
        .file_name()
        .and_then(|x| x.to_str())
        .unwrap_or_default();

    let open_idx = filename.find('(');
    let close_idx = filename.find(')');
    if let (Some(open), Some(close)) = (open_idx, close_idx) {
        if open < close {
            let content = &filename[open + 1..close];
            let parts: Vec<&str> = content.split(',').collect();
            if parts.len() >= 2 {
                return parts[1].trim().replace(' ', "_");
            }
        }
    }

    "Unknown_Meter".to_owned()
}

pub fn get_default_output_path(meter_path: &Path) -> PathBuf {
    let output_folder = meter_path
        .parent()
        .unwrap_or_else(|| Path::new("."))
        .join(SUBFOLDER_NAME);
    let meter_name = extract_meter_name(meter_path);
    let filename = format!("208V_Subfeed_{meter_name}_Accuracy_Report.xlsx");
    output_folder.join(filename)
}

pub fn read_csv(filepath: &Path, trim_header: bool) -> Result<(Vec<String>, Vec<Vec<String>>)> {
    let mut rdr = ReaderBuilder::new()
        .has_headers(false)
        // Match Python csv.reader behavior: allow variable field counts per row.
        .flexible(true)
        .from_path(filepath)?;
    let mut all_rows: Vec<Vec<String>> = Vec::new();
    for record in rdr.records() {
        let record = record?;
        let row = record.iter().map(ToOwned::to_owned).collect::<Vec<_>>();
        all_rows.push(row);
    }

    if all_rows.is_empty() {
        return Err(ReportError::EmptyFile(filepath.to_path_buf()));
    }

    let mut header = all_rows.remove(0);
    if let Some(first) = header.first_mut() {
        if first.starts_with('\u{feff}') {
            *first = first.trim_start_matches('\u{feff}').to_owned();
        }
    }
    if trim_header {
        header = header.into_iter().map(|x| x.trim().to_owned()).collect();
    }

    let n_cols = header.len();
    let mut data_rows: Vec<Vec<String>> = Vec::with_capacity(all_rows.len());
    for mut row in all_rows {
        if row.len() < n_cols {
            row.resize(n_cols, String::new());
        } else if row.len() > n_cols {
            row.truncate(n_cols);
        }
        data_rows.push(row);
    }

    Ok((header, data_rows))
}

pub fn ensure_parent_dir(path: &Path) -> Result<()> {
    if let Some(parent) = path.parent() {
        std::fs::create_dir_all(parent)?;
    }
    Ok(())
}

pub fn to_trimmed_or_blank(value: &str) -> String {
    let trimmed = value.trim();
    if trimmed.is_empty() {
        String::new()
    } else {
        trimmed.to_owned()
    }
}
