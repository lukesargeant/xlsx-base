//! Opt-in: run every `.xlsx`/`.xlsm` in a folder through the engine and report
//! what happened to each, without stopping at the first problem.
//!
//!     XLSX_BASE_FILES=<folder> cargo test --release --test external -- --ignored --nocapture
//!
//! Each file must either be refused with an error or: open, export unedited
//! byte-identical, and keep an edit through export and reopening. A panic or
//! a file taking longer than `LIMIT` fails the run, as does any other problem;
//! a refusal doesn't (real-world collections include deliberately broken files).
//! Run it on a large collection before changing import or export. With
//! `XLSX_BASE_EXPORT_DIR` set, files that change on save are written there
//! (named by input size) for comparing with the original. With
//! `XLSX_BASE_CALC=1`, each file also lists formulas whose result here differs
//! from the one the file saved (a calculation bug, or a function xlsx-base
//! treats differently), up to 8 per file or the number given; these don't
//! fail the run. Formulas using TODAY or NOW are left out: tests have no clock.

use std::sync::mpsc;
use std::time::{Duration, Instant};
use xlsx_base_engine::xlsx::import;
use xlsx_base_engine::xlsx_write::export;

const LIMIT: Duration = Duration::from_secs(60);
const MARK: &str = "xlsx-base check";

/// What happened to one file: `Ok(note)` or `Err((outcome, detail))`.
type Checked = Result<String, (&'static str, String)>;

fn check(src: &[u8]) -> Checked {
    let imp = import(src).map_err(|e| ("refused", e))?;
    // One row below the last used row of the first sheet, so the edit lands on an empty cell.
    let row = imp.sheets.first().map_or(0, |s| s.cells.iter().map(|c| c.0 + 1).max().unwrap_or(0));
    let calc = std::env::var("XLSX_BASE_CALC").is_ok().then(|| differences(&imp));
    let lines = std::env::var("XLSX_BASE_CALC").ok().and_then(|v| v.parse().ok()).unwrap_or(8);
    let mut wb = imp.load();
    let out = export(Some(src), &wb).map_err(|e| ("export-error", e))?;
    if out != src {
        if let Ok(dir) = std::env::var("XLSX_BASE_EXPORT_DIR") {
            let _ = std::fs::write(std::path::Path::new(&dir).join(format!("{}.xlsx", src.len())), &out);
        }
        return Err(("changed-on-save", format!("{} bytes in, {} out", src.len(), out.len())));
    }
    if wb.sheets().is_empty() {
        return Ok("no sheets".into());
    }
    let note = calc.map(|c| differs(&wb, &c, lines)).unwrap_or_default();
    wb.set(0, &[(row, 0, MARK.to_string())]);
    let edited = export(Some(src), &wb).map_err(|e| ("edit-lost", format!("export: {e}")))?;
    let back = import(&edited).map_err(|e| ("edit-lost", format!("reopen: {e}")))?;
    if !back.sheets[0].cells.iter().any(|c| c.0 == row && c.1 == 0 && c.2 == MARK) {
        return Err(("edit-lost", format!("A{} missing after reopening", row + 1)));
    }
    Ok(note)
}

type Saved = Vec<(u32, u32, u32, String, xlsx_base_engine::value::Value)>;

/// Formula cells with a saved result: (sheet, row, col, formula, saved result).
fn differences(imp: &xlsx_base_engine::xlsx::Imported) -> Saved {
    let mut out = Saved::new();
    for (i, sheet) in imp.sheets.iter().enumerate() {
        let inputs: std::collections::HashMap<(u32, u32), &String> = sheet.cells.iter().map(|c| ((c.0, c.1), &c.2)).collect();
        for (r, c, v) in &sheet.cached {
            if let Some(f) = inputs.get(&(*r, *c)).filter(|f| f.starts_with('=')) {
                out.push((i as u32, *r, *c, f.to_string(), v.clone()));
            }
        }
    }
    out
}

fn differs(wb: &xlsx_base_engine::workbook::Workbook, saved: &Saved, lines_max: usize) -> String {
    use xlsx_base_engine::eval::Sheet;
    use xlsx_base_engine::value::{ErrorKind, Value};
    let mut lines = Vec::new();
    let mut count = 0;
    for (s, r, c, f, was) in saved {
        let ours = wb.value(*s, *r, *c);
        let same = match (was, &ours) {
            (Value::Number(x), Value::Number(y)) => (x - y).abs() <= 1e-9 * x.abs().max(y.abs()).max(1.0),
            _ => *was == ours,
        };
        // TODAY and NOW have no clock here; the grid sets one.
        let up = f.to_ascii_uppercase();
        let clock = ["TODAY(", "NOW("].iter().any(|n| up.contains(n));
        if same || clock || matches!(ours, Value::Error(ErrorKind::Name)) {
            continue;
        }
        count += 1;
        if lines.len() < lines_max {
            lines.push(format!("\n      sheet {s} r{} c{}  {f}  file {was:?}  ours {ours:?}", r + 1, c + 1));
        }
    }
    if count == 0 {
        return String::new();
    }
    format!("{count} results differ{}", lines.concat())
}

#[test]
#[ignore]
fn files_in_a_folder() {
    let dir = std::env::var("XLSX_BASE_FILES").expect("set XLSX_BASE_FILES to a folder of .xlsx files");
    let mut paths: Vec<_> = std::fs::read_dir(dir)
        .unwrap()
        .flatten()
        .map(|e| e.path())
        .filter(|p| p.extension().and_then(|x| x.to_str()).is_some_and(|x| x.eq_ignore_ascii_case("xlsx") || x.eq_ignore_ascii_case("xlsm")))
        .collect();
    paths.sort();
    // Panics are reported per file below; the default hook would print each one twice.
    std::panic::set_hook(Box::new(|_| {}));
    let mut outcomes: std::collections::BTreeMap<&str, usize> = Default::default();
    let mut bad = 0;
    for path in &paths {
        let name = path.file_name().unwrap().to_string_lossy().to_string();
        let src = std::fs::read(path).unwrap();
        let (tx, rx) = mpsc::channel();
        let started = Instant::now();
        let worker = std::thread::spawn(move || {
            let r = std::panic::catch_unwind(|| check(&src)).unwrap_or_else(|p| {
                let msg = p.downcast_ref::<String>().cloned().or_else(|| p.downcast_ref::<&str>().map(|s| s.to_string()));
                Err(("panic", msg.unwrap_or_default()))
            });
            let _ = tx.send(r);
        });
        let r = rx.recv_timeout(LIMIT).unwrap_or(Err(("hang", format!("over {}s", LIMIT.as_secs()))));
        if !matches!(r, Err(("hang", _))) {
            let _ = worker.join();
        }
        let ms = started.elapsed().as_millis();
        let (outcome, detail) = match r {
            Ok(note) => ("ok", note),
            Err(e) => e,
        };
        *outcomes.entry(outcome).or_default() += 1;
        if outcome != "ok" && outcome != "refused" {
            bad += 1;
        }
        let detail: String = if detail.contains('\n') { detail } else { detail.chars().take(160).collect() };
        println!("{outcome:16} {ms:>6}ms  {name}  {detail}");
    }
    let _ = std::panic::take_hook();
    println!("\n{} files: {outcomes:?}", paths.len());
    assert_eq!(bad, 0, "{bad} files had problems other than being refused");
}
