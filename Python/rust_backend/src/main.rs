use std::path::PathBuf;
use std::process::ExitCode;

use clap::{Parser, Subcommand, ValueEnum};
use rust_backend::{ProcessRequest, ReportKind, get_proposed_output_path, run_processing};

#[derive(Debug, Parser)]
#[command(name = "accuracy_report_cli")]
#[command(version)]
#[command(about = "Rust backend for Accuracy Report Generator")]
struct Cli {
    #[command(subcommand)]
    command: Commands,
}

#[derive(Debug, Subcommand)]
enum Commands {
    Process {
        #[arg(value_enum)]
        kind: CliReportKind,
        meter_path: PathBuf,
        auto_path: PathBuf,
        skip_start: u32,
        skip_end: u32,
        points_param: u32,
        is_fixed_window: u8,
    },
    ProposedOutput {
        #[arg(value_enum)]
        kind: CliReportKind,
        meter_path: PathBuf,
    },
}

#[derive(Debug, Clone, Copy, ValueEnum)]
enum CliReportKind {
    #[value(name = "system_208")]
    System208,
    #[value(name = "subfeed_208")]
    Subfeed208,
    #[value(name = "system_415")]
    System415,
    #[value(name = "subfeed_415")]
    Subfeed415,
}

impl From<CliReportKind> for ReportKind {
    fn from(value: CliReportKind) -> Self {
        match value {
            CliReportKind::System208 => ReportKind::System208,
            CliReportKind::Subfeed208 => ReportKind::Subfeed208,
            CliReportKind::System415 => ReportKind::System415,
            CliReportKind::Subfeed415 => ReportKind::Subfeed415,
        }
    }
}

fn main() -> ExitCode {
    let cli = Cli::parse();

    let result = match cli.command {
        Commands::Process {
            kind,
            meter_path,
            auto_path,
            skip_start,
            skip_end,
            points_param,
            is_fixed_window,
        } => run_processing(
            kind.into(),
            ProcessRequest {
                meter_path,
                auto_path,
                skip_start,
                skip_end,
                points_param,
                is_fixed_window: is_fixed_window != 0,
            },
        ),
        Commands::ProposedOutput { kind, meter_path } => {
            get_proposed_output_path(kind.into(), &meter_path)
        }
    };

    match result {
        Ok(path) => {
            println!("{}", path.display());
            ExitCode::SUCCESS
        }
        Err(err) => {
            eprintln!("{err}");
            ExitCode::FAILURE
        }
    }
}
