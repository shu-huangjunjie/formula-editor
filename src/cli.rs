//! Complete CLI interface for Formula Editor (Rust native, zero Python).
use crate::chemistry::chem_to_latex;
use crate::diagnose::{diagnose_file, repair_file};
use crate::docx_ops::{
    edit_word_equation, insert_chapter_break, insert_reference, insert_word_equation,
    list_word_equations, refresh_word_numbers, WordInsertOptions,
};
use crate::latex_to_omml::latex_to_omml;
use crate::ocr::{open_windows_math_input, recognize_image};
use crate::pptx_ops::{insert_pptx_equation, list_pptx_equations};
use crate::ribbon::{run_daemon, run_one_shot};
use crate::server::serve_standalone;
use crate::styles::default_style;
use crate::updater::{apply_update, check_update, get_update_repo, save_update_repo, APP_VERSION};
use clap::{Parser, Subcommand};
use std::path::PathBuf;

#[derive(Parser)]
#[command(name = "formula-editor", version = APP_VERSION, about = "Native Office Math equation editor, Ribbon host & CLI")]
pub struct Cli {
    #[command(subcommand)]
    pub command: Commands,
}

#[derive(Subcommand)]
pub enum Commands {
    /// Insert a native Office Math equation into a Word (.docx) or PowerPoint (.pptx) file.
    Insert {
        #[arg(long)]
        latex: Option<String>,
        #[arg(long)]
        chem: Option<String>,
        #[arg(long)]
        file: Option<PathBuf>,
        #[arg(long)]
        output: PathBuf,
        #[arg(long, default_value = "display")]
        layout: String,
        #[arg(long)]
        numbered: bool,
        #[arg(long)]
        chapter: Option<String>,
        #[arg(long, default_value = ".")]
        chapter_sep: String,
        #[arg(long)]
        label: Option<String>,
        #[arg(long)]
        paragraph: Option<usize>,
        #[arg(long, default_value_t = 1)]
        slide: usize,
        #[arg(long, default_value_t = 0.5)]
        x: f64,
        #[arg(long, default_value_t = 0.5)]
        y: f64,
        #[arg(long)]
        font: Option<String>,
        #[arg(long)]
        font_size: Option<f64>,
    },
    /// List all native equations in a Word or PowerPoint document.
    List {
        #[arg(long)]
        file: PathBuf,
    },
    /// Edit a specific equation in-place by its listed ID.
    Edit {
        #[arg(long)]
        file: PathBuf,
        #[arg(long)]
        output: Option<PathBuf>,
        #[arg(long)]
        id: String,
        #[arg(long)]
        latex: Option<String>,
        #[arg(long)]
        chem: Option<String>,
    },
    /// Insert a hidden chapter break and reset equation numbering.
    ChapterBreak {
        #[arg(long)]
        file: PathBuf,
        #[arg(long)]
        output: Option<PathBuf>,
        #[arg(long)]
        chapter: Option<usize>,
        #[arg(long)]
        paragraph: Option<usize>,
    },
    /// Insert a clickable cross-reference (REF field) to an equation bookmark.
    Ref {
        #[arg(long)]
        file: PathBuf,
        #[arg(long)]
        output: Option<PathBuf>,
        #[arg(long)]
        target: String,
        #[arg(long)]
        paragraph: Option<usize>,
        #[arg(long, default_value = "")]
        prefix: String,
        #[arg(long, default_value = "")]
        suffix: String,
    },
    /// Mark all Word equation number & cross-reference fields dirty for refresh.
    RefreshNumbers {
        #[arg(long)]
        file: PathBuf,
        #[arg(long)]
        output: Option<PathBuf>,
    },
    /// Batch-format all native equations in a document.
    FormatAll {
        #[arg(long)]
        file: PathBuf,
        #[arg(long)]
        output: Option<PathBuf>,
        #[arg(long)]
        font: Option<String>,
        #[arg(long)]
        font_size: Option<f64>,
        #[arg(long)]
        refresh_numbers: bool,
    },
    /// Diagnose formula fonts, sizes, legacy MathType objects, and broken cross-references.
    #[command(alias = "check")]
    Diagnose {
        #[arg(long)]
        file: PathBuf,
        #[arg(long)]
        font: Option<String>,
        #[arg(long)]
        font_size: Option<f64>,
        #[arg(long)]
        fix: bool,
        #[arg(long)]
        output: Option<PathBuf>,
    },
    /// Recognize a formula from an image file or Windows Ink panel.
    Ocr {
        #[arg(long)]
        image: Option<PathBuf>,
        #[arg(long)]
        ink: bool,
        #[arg(long)]
        handwriting: bool,
        #[arg(long)]
        api_url: Option<String>,
        #[arg(long)]
        api_key: Option<String>,
        #[arg(long)]
        model: Option<String>,
    },
    /// Launch the standalone local web editor UI.
    Ui {
        #[arg(long, default_value_t = 0)]
        port: u16,
        #[arg(long)]
        no_browser: bool,
    },
    /// Internal Office Ribbon native WebView2 host (daemon or one-shot).
    Ribbon {
        #[arg(long)]
        daemon: bool,
        folder: Option<PathBuf>,
        host: Option<String>,
        mode: Option<String>,
        #[arg(default_value_t = 0)]
        owner: isize,
        #[arg(long, default_value = "")]
        layout: String,
    },
    /// Show version and update repository info.
    Version,
    /// Check for or apply updates from GitHub Releases.
    Update {
        #[arg(long)]
        check: bool,
        #[arg(long)]
        repo: Option<String>,
        #[arg(long)]
        set_repo: Option<String>,
        #[arg(long)]
        force: bool,
        #[arg(long)]
        no_ribbon: bool,
    },
}

fn resolve_latex(latex: Option<String>, chem: Option<String>) -> Result<String, String> {
    if let Some(c) = chem {
        return chem_to_latex(&c);
    }
    latex.ok_or_else(|| "请提供 --latex 或 --chem 公式内容。".into())
}

pub fn run_cli() -> i32 {
    let cli = Cli::parse();
    let res: Result<Option<serde_json::Value>, String> = match cli.command {
        Commands::Insert {
            latex, chem, file, output, layout, numbered, chapter, chapter_sep,
            label, paragraph, slide, x, y, font, font_size,
        } => (|| {
            let expr = resolve_latex(latex, chem)?;
            let omml = latex_to_omml(&expr)?;
            let def = default_style();
            let eff_font = font.or(def.font);
            let eff_size = font_size.or(def.font_size);
            let is_pptx = output.extension().and_then(|s| s.to_str()).map(|s| s.eq_ignore_ascii_case("pptx")).unwrap_or(false);
            if is_pptx {
                insert_pptx_equation(file.as_deref(), &output, &omml, slide, x, y, eff_font.as_deref(), eff_size)?;
                Ok(Some(serde_json::json!({ "ok": true, "host": "powerpoint", "output": output })))
            } else {
                let opts = WordInsertOptions {
                    paragraph, layout, numbered, font: eff_font, font_size: eff_size,
                    chapter, chapter_sep, label,
                };
                let bm = insert_word_equation(file.as_deref(), &output, &omml, &opts)?;
                Ok(Some(serde_json::json!({ "ok": true, "host": "word", "output": output, "bookmark": bm })))
            }
        })(),
        Commands::List { file } => (|| {
            let is_pptx = file.extension().and_then(|s| s.to_str()).map(|s| s.eq_ignore_ascii_case("pptx")).unwrap_or(false);
            let eqs = if is_pptx { list_pptx_equations(&file)? } else { list_word_equations(&file)? };
            Ok(Some(serde_json::json!({
                "ok": true,
                "host": if is_pptx { "powerpoint" } else { "word" },
                "count": eqs.len(),
                "equations": eqs,
            })))
        })(),
        Commands::Edit { file, output, id, latex, chem } => (|| {
            let expr = resolve_latex(latex, chem)?;
            let omml = latex_to_omml(&expr)?;
            let out = output.unwrap_or_else(|| file.clone());
            edit_word_equation(&file, &out, &id, &omml)?;
            Ok(Some(serde_json::json!({ "ok": true, "id": id, "output": out })))
        })(),
        Commands::ChapterBreak { file, output, chapter, paragraph } => (|| {
            let out = output.unwrap_or_else(|| file.clone());
            insert_chapter_break(&file, &out, chapter, paragraph)?;
            Ok(Some(serde_json::json!({ "ok": true, "output": out, "chapter": chapter })))
        })(),
        Commands::Ref { file, output, target, paragraph, prefix, suffix } => (|| {
            let out = output.unwrap_or_else(|| file.clone());
            let bm = insert_reference(&file, &out, &target, paragraph, &prefix, &suffix)?;
            Ok(Some(serde_json::json!({ "ok": true, "output": out, "bookmark": bm })))
        })(),
        Commands::RefreshNumbers { file, output } => (|| {
            let out = output.unwrap_or_else(|| file.clone());
            refresh_word_numbers(&file, &out)?;
            Ok(Some(serde_json::json!({ "ok": true, "output": out })))
        })(),
        Commands::FormatAll { file, output, font, font_size, refresh_numbers } => (|| {
            let def = default_style();
            let eff_font = font.or(def.font);
            let eff_size = font_size.or(def.font_size);
            let out = output.unwrap_or_else(|| file.clone());
            let count = repair_file(&file, &out, eff_font.as_deref(), eff_size, refresh_numbers)?;
            Ok(Some(serde_json::json!({ "ok": true, "count": count, "output": out })))
        })(),
        Commands::Diagnose { file, font, font_size, fix, output } => (|| {
            let def = default_style();
            let eff_font = font.or(def.font);
            let eff_size = font_size.or(def.font_size);
            if fix {
                let out = output.unwrap_or_else(|| file.clone());
                let count = repair_file(&file, &out, eff_font.as_deref(), eff_size, true)?;
                let rep = diagnose_file(&out, eff_font.as_deref(), eff_size)?;
                Ok(Some(serde_json::json!({ "ok": true, "repaired": count, "report": rep })))
            } else {
                let rep = diagnose_file(&file, eff_font.as_deref(), eff_size)?;
                Ok(Some(serde_json::to_value(rep).unwrap()))
            }
        })(),
        Commands::Ocr { image, ink, handwriting, api_url, api_key, model } => (|| {
            let res = if ink {
                open_windows_math_input()?
            } else if let Some(img) = image {
                let bytes = std::fs::read(&img).map_err(|e| format!("无法读取图片：{e}"))?;
                recognize_image(&bytes, handwriting, api_url.as_deref(), api_key.as_deref(), model.as_deref())?
            } else {
                return Err("请指定 --image <path> 或 --ink。".into());
            };
            Ok(Some(serde_json::json!({ "ok": true, "latex": res.latex, "engine": res.engine })))
        })(),
        Commands::Ui { port, no_browser } => serve_standalone(port, !no_browser).map(|_| None),
        Commands::Ribbon { daemon, folder, host, mode, owner, layout } => {
            if daemon {
                run_daemon().map(|_| None)
            } else {
                match (folder, host, mode) {
                    (Some(f), Some(h), Some(m)) => {
                        let r = run_one_shot(&f, &h, &m, owner, &layout);
                        if let Err(ref e) = r {
                            let _ = std::fs::write(f.join("error.txt"), e);
                        }
                        r.map(|_| None)
                    }
                    _ => Err("ribbon 模式需要 --daemon 或 <folder> <host> <mode> 参数。".into()),
                }
            }
        }
        Commands::Version => (|| {
            let repo = get_update_repo(None).unwrap_or_else(|_| crate::updater::DEFAULT_GITHUB_REPO.into());
            Ok(Some(serde_json::json!({
                "ok": true,
                "version": APP_VERSION,
                "arch": crate::updater::current_platform_key(),
                "repo": repo,
            })))
        })(),
        Commands::Update { check, repo, set_repo, force, no_ribbon } => (|| {
            if let Some(r) = set_repo {
                let saved = save_update_repo(&r)?;
                return Ok(Some(serde_json::json!({ "ok": true, "repo": saved })));
            }
            if check {
                let info = check_update(repo.as_deref())?;
                let mut val = serde_json::to_value(info).unwrap();
                val["ok"] = serde_json::Value::Bool(true);
                return Ok(Some(val));
            }
            let applied = apply_update(repo.as_deref(), !no_ribbon, force, None)?;
            let mut val = serde_json::to_value(applied).unwrap();
            val["ok"] = serde_json::Value::Bool(true);
            Ok(Some(val))
        })(),
    };

    match res {
        Ok(Some(val)) => {
            println!("{}", serde_json::to_string(&val).unwrap());
            0
        }
        Ok(None) => 0,
        Err(msg) => {
            eprintln!("{}", serde_json::json!({ "ok": false, "error": msg }));
            1
        }
    }
}
