//! `qwell` — command line of the Rust edition (see rust/cli.rs).
use std::process::ExitCode;

fn main() -> ExitCode {
    let argv: Vec<String> = std::env::args().skip(1).collect();
    ExitCode::from(qwell::cli::main_with(&argv) as u8)
}
