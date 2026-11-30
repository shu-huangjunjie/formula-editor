use std::sync::Arc;
use tempfile::tempdir;

use formula_editor::diagnose::{diagnose_file, repair_file};
use formula_editor::docx_ops::{
    edit_word_equation, format_all_word, insert_chapter_break, insert_reference,
    insert_word_equation, list_word_equations, refresh_word_numbers, WordInsertOptions,
};
use formula_editor::latex_to_omml::latex_to_omml;
use formula_editor::omml_format::format_math_word;
use formula_editor::pptx_ops::{format_all_pptx, insert_pptx_equation, list_pptx_equations};
use formula_editor::server::{start_http_server, ServerState};

#[test]
fn test_docx_end_to_end_chapter_numbering_and_diagnose() {
    let dir = tempdir().unwrap();
    let docx = dir.path().join("ns_test.docx");

    // 1. Insert Navier-Stokes momentum equation with chapter numbering & label
    let ns_latex = r"\rho \left( \frac{\partial \mathbf{u}}{\partial t} + \mathbf{u} \cdot \nabla \mathbf{u} \right) = -\nabla p + \mu \nabla^2 \mathbf{u} + \rho \mathbf{g}";
    let ns_omml = latex_to_omml(ns_latex).unwrap();
    let opts = WordInsertOptions {
        paragraph: None,
        layout: "display".into(),
        numbered: true,
        font: Some("Times New Roman".into()),
        font_size: Some(12.0),
        chapter: Some("2".into()),
        chapter_sep: ".".into(),
        label: Some("eq_ns".into()),
    };
    insert_word_equation(None, &docx, &ns_omml, &opts).unwrap();

    // 2. Insert chapter break (Chapter 3)
    insert_chapter_break(&docx, &docx, Some(3), None).unwrap();

    // 3. Insert a chemical equation inline
    let chem_omml = latex_to_omml(r"\ce{2H2 + O2 -> 2H2O}").unwrap();
    let chem_opts = WordInsertOptions {
        layout: "inline".into(),
        font: Some("Times New Roman".into()),
        font_size: Some(12.0),
        ..WordInsertOptions::default()
    };
    insert_word_equation(Some(&docx), &docx, &chem_omml, &chem_opts).unwrap();

    // 4. Insert cross-reference to eq_ns
    insert_reference(&docx, &docx, "eq_ns", None, "见公式 ", "").unwrap();

    // 5. Refresh numbers & list equations
    refresh_word_numbers(&docx, &docx).unwrap();
    let list = list_word_equations(&docx).unwrap();
    assert_eq!(list.len(), 2, "expected 2 equations in docx");
    assert!(list[0].latex.contains("frac"), "NS latex should round-trip: {}", list[0].latex);

    // 6. Edit second equation by ID
    let e_mc2 = format_math_word(&latex_to_omml(r"E = mc^2").unwrap(), Some("Times New Roman"), Some(12.0)).unwrap();
    edit_word_equation(&docx, &docx, &list[1].id, &e_mc2).unwrap();
    let list2 = list_word_equations(&docx).unwrap();
    assert_eq!(list2.len(), 2);

    // 7. Diagnose & format-all
    let report = diagnose_file(&docx, Some("Times New Roman"), Some(12.0)).unwrap();
    assert_eq!(report.summary.native_equations, 2);
    assert_eq!(report.summary.numbered_equations, 1);
    assert_eq!(report.summary.cross_references, 1);
    assert_eq!(report.summary.errors, 0);

    let formatted = format_all_word(&docx, &docx, Some("Times New Roman"), Some(12.0)).unwrap();
    assert_eq!(formatted, 2);

    let repaired = repair_file(&docx, &docx, Some("Times New Roman"), Some(12.0), true).unwrap();
    assert_eq!(repaired, 2);
}

#[test]
fn test_pptx_end_to_end_insert_list_format() {
    let dir = tempdir().unwrap();
    let pptx = dir.path().join("slides.pptx");
    let omml = latex_to_omml(r"a^2 + b^2 = c^2").unwrap();

    insert_pptx_equation(None, &pptx, &omml, 1, 1.0, 2.0, Some("Times New Roman"), Some(24.0)).unwrap();
    let list = list_pptx_equations(&pptx).unwrap();
    assert_eq!(list.len(), 1);

    let count = format_all_pptx(&pptx, &pptx, Some("Times New Roman"), Some(24.0)).unwrap();
    assert_eq!(count, 1);

    let report = diagnose_file(&pptx, Some("Times New Roman"), Some(24.0)).unwrap();
    assert_eq!(report.summary.native_equations, 1);
    assert_eq!(report.summary.errors, 0);
}

#[test]
fn test_http_server_endpoints() {
    let state = Arc::new(ServerState::standalone());
    let (port, _server) = start_http_server(0, state).unwrap();

    let agent = ureq::AgentBuilder::new().build();

    // GET /
    let resp = agent.get(&format!("http://127.0.0.1:{port}/")).call().unwrap();
    assert_eq!(resp.status(), 200);
    let html = resp.into_string().unwrap();
    assert!(html.contains("Formula Editor"));

    // GET /api/styles
    let styles: serde_json::Value = agent
        .get(&format!("http://127.0.0.1:{port}/api/styles"))
        .call()
        .unwrap()
        .into_json()
        .unwrap();
    assert!(styles.get("fonts").is_some());
    assert!(styles.get("templates").is_some());

    // POST /api/chem/preview
    let chem: serde_json::Value = agent
        .post(&format!("http://127.0.0.1:{port}/api/chem/preview"))
        .set("X-Formula-Editor", "1")
        .send_json(serde_json::json!({ "chem": r"\ce{H2O}" }))
        .unwrap()
        .into_json()
        .unwrap();
    assert!(chem["latex"].as_str().unwrap().contains("H"));

    // POST /api/mathml
    let mml: serde_json::Value = agent
        .post(&format!("http://127.0.0.1:{port}/api/mathml"))
        .set("X-Formula-Editor", "1")
        .send_json(serde_json::json!({ "latex": r"\frac{a}{b}" }))
        .unwrap()
        .into_json()
        .unwrap();
    assert!(mml["mathml"].as_str().unwrap().contains("<mfrac>"));
}
