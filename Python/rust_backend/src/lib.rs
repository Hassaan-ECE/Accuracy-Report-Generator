mod common;
mod error;
mod simple_report;
mod subfeed_208;

use std::path::{Path, PathBuf};

pub use error::{ReportError, Result};

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ReportKind {
    System208,
    Subfeed208,
    System415,
    Subfeed415,
}

#[derive(Clone, Debug)]
pub struct ProcessRequest {
    pub meter_path: PathBuf,
    pub auto_path: PathBuf,
    pub skip_start: u32,
    pub skip_end: u32,
    pub points_param: u32,
    pub is_fixed_window: bool,
}

pub fn get_proposed_output_path(report_kind: ReportKind, meter_path: &Path) -> Result<PathBuf> {
    let path = match report_kind {
        ReportKind::Subfeed208 => subfeed_208::get_proposed_output_path(meter_path),
        ReportKind::System208 | ReportKind::System415 | ReportKind::Subfeed415 => {
            simple_report::get_proposed_output_path(meter_path)
        }
    };
    Ok(path)
}

pub fn run_processing(report_kind: ReportKind, req: ProcessRequest) -> Result<PathBuf> {
    match report_kind {
        ReportKind::Subfeed208 => subfeed_208::run_processing(
            &req.meter_path,
            &req.auto_path,
            req.skip_start,
            req.skip_end,
            req.points_param,
            req.is_fixed_window,
        ),
        ReportKind::System208 | ReportKind::System415 | ReportKind::Subfeed415 => {
            simple_report::run_processing(
                &req.meter_path,
                &req.auto_path,
                req.skip_start,
                req.skip_end,
                req.points_param,
                req.is_fixed_window,
            )
        }
    }
}
