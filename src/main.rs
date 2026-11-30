// Hide console window when launched via `ribbon --daemon` or double-clicked without args;
// keep console attached for CLI subcommands.
fn main() {
    std::process::exit(formula_editor::cli::run_cli());
}
