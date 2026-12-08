//! The WebAssembly interface. No bindings generator: the browser copies bytes
//! into memory from `xlsx_base_alloc`, calls a function, then reads the result from
//! `out_ptr` / `out_len`.
//!
//! `set_cells` and `set_formats` act on one sheet (by id) and take repeated
//! records of `[row u32 LE][col u32 LE][len u32 LE][len bytes of UTF-8]`.
//! Calls that change cells return JSON `[[sheet, row, col, "display", "kind", "color"], ...]`
//! for every cell whose display may have changed, on any sheet. Kind is "n"
//! number, "t" text, "b" boolean, "e" error, or "" empty; color is a format's
//! color name (`[Red]`) or "".
//!
//! Calls that can fail return 1 with their result in the output buffer, or 0
//! with an error message there.

use std::cell::RefCell;

use crate::parse::shift_formula;
use crate::workbook::{Key, Workbook};

thread_local! {
    static BOOK: RefCell<Workbook> = RefCell::new(Workbook::new());
    /// The .xlsx the workbook was opened from, so export can keep everything unedited as it was.
    static SOURCE: RefCell<Option<Vec<u8>>> = const { RefCell::new(None) };
    static OUT: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
}

pub(crate) fn set_out(bytes: Vec<u8>) -> u32 {
    let n = bytes.len() as u32;
    OUT.with(|o| *o.borrow_mut() = bytes);
    n
}

/// The workbook, for calls defined beside their feature (see `validation`).
pub(crate) fn with_book<R>(f: impl FnOnce(&mut Workbook) -> R) -> R {
    BOOK.with(|b| f(&mut b.borrow_mut()))
}

#[no_mangle]
pub extern "C" fn xlsx_base_alloc(len: usize) -> *mut u8 {
    let mut v = Vec::<u8>::with_capacity(len.max(1));
    let p = v.as_mut_ptr();
    std::mem::forget(v);
    p
}

/// # Safety
/// `ptr` and `len` must come from one earlier `xlsx_base_alloc` call.
#[no_mangle]
pub unsafe extern "C" fn xlsx_base_dealloc(ptr: *mut u8, len: usize) {
    drop(Vec::from_raw_parts(ptr, 0, len.max(1)));
}

#[no_mangle]
pub extern "C" fn out_ptr() -> *const u8 {
    OUT.with(|o| o.borrow().as_ptr())
}

#[no_mangle]
pub extern "C" fn out_len() -> u32 {
    OUT.with(|o| o.borrow().len() as u32)
}

#[no_mangle]
pub extern "C" fn reset() {
    BOOK.with(|b| *b.borrow_mut() = Workbook::new());
    crate::numfmt::set_date1904(false);
}

/// Set cells' inputs. `infer` is nonzero for what a person typed, so `12%`
/// or a date also sets the cell's format if it's General.
///
/// # Safety
/// `ptr` must point to `len` readable bytes.
#[no_mangle]
pub unsafe extern "C" fn set_cells(sheet: u32, ptr: *const u8, len: usize, infer: u32) -> u32 {
    let entries = decode(std::slice::from_raw_parts(ptr, len));
    BOOK.with(|b| {
        let mut b = b.borrow_mut();
        let keys: Vec<Key> = b.set_typed(sheet, &entries, infer != 0).into_iter().map(|(k, _)| k).collect();
        changes_json(&b, &keys)
    })
}

/// Set number format codes ("" or "General" clears).
///
/// # Safety
/// `ptr` must point to `len` readable bytes.
#[no_mangle]
pub unsafe extern "C" fn set_formats(sheet: u32, ptr: *const u8, len: usize) -> u32 {
    let entries = decode(std::slice::from_raw_parts(ptr, len));
    BOOK.with(|b| {
        let mut b = b.borrow_mut();
        b.set_formats(sheet, &entries);
        let keys: Vec<Key> = entries.iter().map(|(r, c, _)| (sheet, *r, *c)).collect();
        changes_json(&b, &keys)
    })
}

#[no_mangle]
pub extern "C" fn get_format(sheet: u32, row: u32, col: u32) -> u32 {
    let s = BOOK.with(|b| b.borrow().format_code(sheet, row, col).to_string());
    set_out(s.into_bytes())
}

/// Tell the engine the viewer's short date code (`dd/mm/yyyy`, say), once
/// at startup: built-in formats 14 and 22 show through it and typed dates are
/// read in its order. Returns 1 if it was taken, 0 if it isn't a date code.
///
/// # Safety
/// `ptr` must point to `len` bytes of UTF-8.
#[no_mangle]
pub unsafe extern "C" fn set_short_date(ptr: *const u8, len: usize) -> u32 {
    let code = String::from_utf8_lossy(std::slice::from_raw_parts(ptr, len));
    crate::numfmt::set_short_date(&code) as u32
}

/// Display cells to the output buffer as JSON; returns how many.
fn changes_json(b: &Workbook, keys: &[Key]) -> u32 {
    set_out(cells_json(b, keys).into_bytes());
    keys.len() as u32
}

/// `[[sheet, row, col, "display", "kind", "color"], ...]` for these cells.
fn cells_json(b: &Workbook, keys: &[Key]) -> String {
    use crate::eval::Sheet;
    let mut json = String::from("[");
    for (i, (sheet, row, col)) in keys.iter().enumerate() {
        if i > 0 {
            json.push(',');
        }
        let shown = b.display(*sheet, *row, *col);
        json.push_str(&format!("[{sheet},{row},{col},"));
        push_json_string(&mut json, &shown.text);
        json.push_str(&format!(",\"{}\",\"{}\"]", b.value(*sheet, *row, *col).kind(), shown.color.unwrap_or("")));
    }
    json.push(']');
    json
}

#[no_mangle]
pub extern "C" fn get_input(sheet: u32, row: u32, col: u32) -> u32 {
    let s = BOOK.with(|b| b.borrow().input(sheet, row, col));
    set_out(s.into_bytes())
}

/// The sheets in tab order, as JSON `[[id, "name"], ...]`.
#[no_mangle]
pub extern "C" fn sheets() -> u32 {
    let json = BOOK.with(|b| sheets_json(&b.borrow()));
    set_out(json.into_bytes())
}

fn sheets_json(b: &Workbook) -> String {
    let mut json = String::from("[");
    for (i, s) in b.sheets().iter().enumerate() {
        if i > 0 {
            json.push(',');
        }
        json.push_str(&format!("[{},", s.id));
        push_json_string(&mut json, &s.name);
        json.push(']');
    }
    json.push(']');
    json
}

/// Report a sheet operation's outcome: 1 and `ok` JSON, or 0 and the error.
fn outcome(r: Result<String, String>) -> u32 {
    match r {
        Ok(json) => {
            set_out(json.into_bytes());
            1
        }
        Err(e) => {
            set_out(e.into_bytes());
            0
        }
    }
}

/// Add a sheet at the end; an empty name picks the next free "SheetN".
/// On success the output is the new sheet's id.
///
/// # Safety
/// `ptr` must point to `len` bytes of UTF-8.
#[no_mangle]
pub unsafe extern "C" fn add_sheet(ptr: *const u8, len: usize) -> u32 {
    let name = String::from_utf8_lossy(std::slice::from_raw_parts(ptr, len)).into_owned();
    outcome(BOOK.with(|b| {
        let mut b = b.borrow_mut();
        let name = if name.trim().is_empty() { b.unused_sheet_name() } else { name };
        b.add_sheet(&name).map(|id| id.to_string())
    }))
}

/// Rename a sheet. On success the output is the changes JSON (formulas that
/// named it are rewritten).
///
/// # Safety
/// `ptr` must point to `len` bytes of UTF-8.
#[no_mangle]
pub unsafe extern "C" fn rename_sheet(id: u32, ptr: *const u8, len: usize) -> u32 {
    let name = String::from_utf8_lossy(std::slice::from_raw_parts(ptr, len)).into_owned();
    outcome(BOOK.with(|b| {
        let mut b = b.borrow_mut();
        let keys: Vec<Key> = b.rename_sheet(id, &name)?.into_iter().map(|(k, _)| k).collect();
        changes_json(&b, &keys);
        Ok(OUT.with(|o| String::from_utf8_lossy(&o.borrow()).into_owned()))
    }))
}

/// Delete a sheet. On success the output is the changes JSON for other sheets.
#[no_mangle]
pub extern "C" fn delete_sheet(id: u32) -> u32 {
    outcome(BOOK.with(|b| {
        let mut b = b.borrow_mut();
        let keys: Vec<Key> = b.delete_sheet(id)?.into_iter().map(|(k, _)| k).collect();
        changes_json(&b, &keys);
        Ok(OUT.with(|o| String::from_utf8_lossy(&o.borrow()).into_owned()))
    }))
}

/// Move a sheet to a position in the tab order.
#[no_mangle]
pub extern "C" fn move_sheet(id: u32, to: u32) -> u32 {
    outcome(BOOK.with(|b| b.borrow_mut().move_sheet(id, to as usize).map(|_| String::new())))
}

/// # Safety
/// `ptr` must point to `len` bytes of UTF-8.
#[no_mangle]
pub unsafe extern "C" fn shift(ptr: *const u8, len: usize, drow: i32, dcol: i32) -> u32 {
    let input = String::from_utf8_lossy(std::slice::from_raw_parts(ptr, len));
    set_out(shift_formula(&input, drow as i64, dcol as i64).into_bytes())
}

fn decode(bytes: &[u8]) -> Vec<(u32, u32, String)> {
    let mut out = Vec::new();
    let mut i = 0;
    let u32_at = |i: usize| u32::from_le_bytes([bytes[i], bytes[i + 1], bytes[i + 2], bytes[i + 3]]);
    while i + 12 <= bytes.len() {
        let (row, col, n) = (u32_at(i), u32_at(i + 4), u32_at(i + 8) as usize);
        i += 12;
        if i + n > bytes.len() {
            break;
        }
        out.push((row, col, String::from_utf8_lossy(&bytes[i..i + n]).into_owned()));
        i += n;
    }
    out
}

fn push_json_string(out: &mut String, s: &str) {
    out.push('"');
    for ch in s.chars() {
        match ch {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if (c as u32) < 0x20 => out.push_str(&format!("\\u{:04x}", c as u32)),
            c => out.push(c),
        }
    }
    out.push('"');
}

/// Open an .xlsx file: replaces the workbook with the file's sheets and cells,
/// and remembers the file for export. Returns 1 with JSON
/// `{"sheets":[[id,"name"],…],"cells":[[sheet,row,col,"input"],…],"formats":[[sheet,row,col,"code"],…],"changes":[…]}`
/// (changes as for `set_cells`), or 0 with an error message.
///
/// # Safety
/// `ptr` must point to `len` readable bytes.
#[no_mangle]
pub unsafe extern "C" fn import_xlsx(ptr: *const u8, len: usize) -> u32 {
    let bytes = std::slice::from_raw_parts(ptr, len);
    let imp = match crate::xlsx::import(bytes) {
        Ok(imp) => imp,
        Err(e) => {
            set_out(e.into_bytes());
            return 0;
        }
    };
    let wb = imp.load();
    SOURCE.with(|s| *s.borrow_mut() = Some(bytes.to_vec()));
    BOOK.with(|b| *b.borrow_mut() = wb);
    BOOK.with(|b| {
        let b = b.borrow();
        let mut keys: Vec<Key> = b.inputs().map(|(k, _)| k).chain(b.formatted_cells().map(|(k, _)| k)).collect();
        keys.sort_unstable();
        keys.dedup();
        changes_json(&b, &keys);
        let changes = OUT.with(|o| String::from_utf8_lossy(&o.borrow()).into_owned());
        let mut json = String::from("{\"sheets\":");
        json.push_str(&sheets_json(&b));
        json.push_str(",\"cells\":[");
        for (i, ((s, r, c), input)) in b.inputs().enumerate() {
            if i > 0 {
                json.push(',');
            }
            json.push_str(&format!("[{s},{r},{c},"));
            push_json_string(&mut json, input);
            json.push(']');
        }
        json.push_str("],\"formats\":[");
        for (i, ((s, r, c), code)) in b.formatted_cells().enumerate() {
            if i > 0 {
                json.push(',');
            }
            json.push_str(&format!("[{s},{r},{c},"));
            push_json_string(&mut json, code);
            json.push(']');
        }
        json.push_str("],\"styles\":[");
        for (i, ((s, r, c), st)) in b.styled_cells().enumerate() {
            if i > 0 {
                json.push(',');
            }
            json.push_str(&format!("[{s},{r},{c},"));
            push_json_string(&mut json, &st.to_json());
            json.push(']');
        }
        json.push_str("],\"changes\":");
        json.push_str(&changes);
        json.push('}');
        set_out(json.into_bytes());
    });
    1
}

/// Start an empty workbook with exactly these sheets (ids kept), to restore a
/// saved state. Records are `[id u32][unused u32][len u32][name]`.
///
/// # Safety
/// `ptr` must point to `len` readable bytes.
#[no_mangle]
pub unsafe extern "C" fn restore_sheets(ptr: *const u8, len: usize) {
    let sheets: Vec<crate::workbook::SheetInfo> = decode(std::slice::from_raw_parts(ptr, len))
        .into_iter()
        .map(|(id, _, name)| crate::workbook::SheetInfo { id, name })
        .collect();
    BOOK.with(|b| *b.borrow_mut() = Workbook::with_sheet_infos(sheets));
}

/// After `restore_sheets`: the id the next added sheet gets, as saved, so a
/// deleted sheet's id is never reused.
#[no_mangle]
pub extern "C" fn reserve_sheet_ids(next: u32) {
    BOOK.with(|b| b.borrow_mut().reserve_sheet_ids(next));
}

/// Remember the file the workbook came from (after a reload, say), and show
/// the results it saved for formulas xlsx-base can't calculate where nothing they
/// read has been edited since. Output: the changes JSON, as for `set_cells`.
///
/// # Safety
/// `ptr` must point to `len` readable bytes.
#[no_mangle]
pub unsafe extern "C" fn set_source(ptr: *const u8, len: usize) -> u32 {
    let bytes = std::slice::from_raw_parts(ptr, len).to_vec();
    let keys: Vec<Key> = BOOK.with(|b| {
        // A file that no longer reads just shows no saved results; export reports the problem.
        // The date system first: saved results are compared with recalculated ones.
        let mut keys: Vec<Key> = b.borrow_mut().set_date1904(crate::xlsx::date1904_of(&bytes)).into_iter().map(|(k, _)| k).collect();
        keys.extend(crate::xlsx_write::restore_saved(&bytes, &mut b.borrow_mut()).unwrap_or_default().into_iter().map(|(k, _)| k));
        // The file's tables, for formulas that name them (moved through any inserts since).
        keys.extend(b.borrow_mut().set_tables(crate::xlsx::tables_of(&bytes)).into_iter().map(|(k, _)| k));
        keys
    });
    SOURCE.with(|s| *s.borrow_mut() = Some(bytes));
    BOOK.with(|b| changes_json(&b.borrow(), &keys))
}

/// Why a cell shows what it does when xlsx-base can't calculate its formula
/// (a function it lacks, and whether the file's saved result is shown), or "".
#[no_mangle]
pub extern "C" fn get_note(sheet: u32, row: u32, col: u32) -> u32 {
    let s = BOOK.with(|b| b.borrow().note(sheet, row, col)).unwrap_or_default();
    set_out(s.into_bytes())
}

/// Forget the source file: export then writes a new workbook.
#[no_mangle]
pub extern "C" fn clear_source() {
    SOURCE.with(|s| *s.borrow_mut() = None);
}

/// Export as .xlsx. Returns 1 with the file in the output buffer, or 0 with an error message.
#[no_mangle]
pub extern "C" fn export_xlsx() -> u32 {
    let result = SOURCE.with(|s| BOOK.with(|b| crate::xlsx_write::export(s.borrow().as_deref(), &b.borrow())));
    match result {
        Ok(bytes) => {
            set_out(bytes);
            1
        }
        Err(e) => {
            set_out(e.into_bytes());
            0
        }
    }
}

/// Insert (`insert` nonzero) or delete `count` rows (`axis` 0) or columns
/// (`axis` 1) at zero-based `at` on a sheet. On success the output is JSON
/// `{"cells":[[row,col,"input","format"],…],"changes":[…]}`: every cell of
/// that sheet as it now is (most have moved), and display changes on every
/// sheet including that one's cells, as for `set_cells`.
#[no_mangle]
pub extern "C" fn restructure(sheet: u32, axis: u32, at: u32, count: u32, insert: u32) -> u32 {
    use crate::parse::{Axis, StructEdit};
    let axis = if axis == 0 { Axis::Rows } else { Axis::Cols };
    outcome(BOOK.with(|b| {
        let mut b = b.borrow_mut();
        let changed = b.restructure(StructEdit { sheet, axis, at, count, insert: insert != 0 })?;
        let mut keys: Vec<Key> = changed.into_iter().map(|(k, _)| k).collect();
        let own = own_cells(&b, sheet);
        keys.extend(own.iter().copied());
        keys.sort_unstable();
        keys.dedup();
        changes_json(&b, &keys);
        let changes = OUT.with(|o| String::from_utf8_lossy(&o.borrow()).into_owned());
        let mut json = String::from("{\"cells\":");
        json.push_str(&cell_records(&b, &own));
        json.push_str(",\"changes\":");
        json.push_str(&changes);
        json.push('}');
        Ok(json)
    }))
}

/// The row and column inserts and deletes since loading, as JSON
/// `[[sheet, axis, at, count, insert], …]` (axis 0 rows, 1 columns; insert 0 or 1).
/// Saved with the cells so export still matches them to the file after a reload.
#[no_mangle]
pub extern "C" fn structure_log() -> u32 {
    use crate::parse::Axis;
    let json = BOOK.with(|b| {
        let items: Vec<String> = b
            .borrow()
            .structure_log()
            .iter()
            .map(|e| format!("[{},{},{},{},{}]", e.sheet, if e.axis == Axis::Rows { 0 } else { 1 }, e.at, e.count, e.insert as u8))
            .collect();
        format!("[{}]", items.join(","))
    });
    set_out(json.into_bytes())
}

/// Restore a saved log: records of five u32 LE, `[sheet][axis][at][count][insert]`.
///
/// # Safety
/// `ptr` must point to `len` readable bytes.
#[no_mangle]
pub unsafe extern "C" fn restore_structure_log(ptr: *const u8, len: usize) {
    use crate::parse::{Axis, StructEdit};
    let bytes = std::slice::from_raw_parts(ptr, len);
    let log: Vec<StructEdit> = bytes
        .as_chunks::<20>()
        .0
        .iter()
        .map(|c| {
            let u = |i: usize| u32::from_le_bytes([c[i], c[i + 1], c[i + 2], c[i + 3]]);
            StructEdit { sheet: u(0), axis: if u(4) == 0 { Axis::Rows } else { Axis::Cols }, at: u(8), count: u(12), insert: u(16) != 0 }
        })
        .collect();
    BOOK.with(|b| b.borrow_mut().set_structure_log(log));
}

fn axis_of(axis: u32) -> crate::parse::Axis {
    if axis == 0 {
        crate::parse::Axis::Rows
    } else {
        crate::parse::Axis::Cols
    }
}

/// A sheet's row heights (points) and column widths (Excel's units), as JSON
/// `{"rows": {"default": h, "runs": [[first, last, size], …], "hidden": [i, …]}, "cols": {…}}`, zero-based.
#[no_mangle]
pub extern "C" fn lines(sheet: u32) -> u32 {
    use crate::parse::Axis;
    let json = BOOK.with(|b| {
        let b = b.borrow();
        let part = |axis: Axis| {
            let runs: Vec<String> = b.size_runs(sheet, axis).iter().map(|(a, z, v)| format!("[{a},{z},{v}]")).collect();
            let hidden: Vec<String> = b.hidden_lines(sheet, axis).iter().map(u32::to_string).collect();
            format!("{{\"default\":{},\"runs\":[{}],\"hidden\":[{}]}}", b.default_size(sheet, axis), runs.join(","), hidden.join(","))
        };
        format!("{{\"rows\":{},\"cols\":{}}}", part(Axis::Rows), part(Axis::Cols))
    });
    set_out(json.into_bytes())
}

/// Set or clear sizes on rows (`axis` 0, points) or columns (1, Excel's
/// units). Records as for `set_cells`, with the index in the row slot and the
/// size as text; empty text clears.
///
/// # Safety
/// `ptr` must point to `len` readable bytes.
#[no_mangle]
pub unsafe extern "C" fn set_sizes(sheet: u32, axis: u32, ptr: *const u8, len: usize) {
    let entries: Vec<(u32, Option<f64>)> =
        decode(std::slice::from_raw_parts(ptr, len)).into_iter().map(|(i, _, v)| (i, v.parse::<f64>().ok())).collect();
    BOOK.with(|b| b.borrow_mut().set_sizes(sheet, axis_of(axis), &entries));
}

/// Hide ("1") or show ("0") rows or columns. Records as for `set_sizes`.
///
/// # Safety
/// `ptr` must point to `len` readable bytes.
#[no_mangle]
pub unsafe extern "C" fn set_hidden(sheet: u32, axis: u32, ptr: *const u8, len: usize) {
    let entries: Vec<(u32, bool)> = decode(std::slice::from_raw_parts(ptr, len)).into_iter().map(|(i, _, v)| (i, v == "1")).collect();
    BOOK.with(|b| b.borrow_mut().set_hidden(sheet, axis_of(axis), &entries));
}

/// Restore a sheet's default row height or column width, saved from its file.
#[no_mangle]
pub extern "C" fn set_default_size(sheet: u32, axis: u32, size: f64) {
    BOOK.with(|b| b.borrow_mut().set_default_size(sheet, axis_of(axis), size));
}

/// A sheet's merged areas and frozen pane, as JSON
/// `{"merges": [[r0, c0, r1, c1], …], "frozen": [rows, cols]}`, zero-based.
#[no_mangle]
pub extern "C" fn sheet_view(sheet: u32) -> u32 {
    let json = BOOK.with(|b| {
        let b = b.borrow();
        let merges: Vec<String> = b.merges(sheet).iter().map(|(r0, c0, r1, c1)| format!("[{r0},{c0},{r1},{c1}]")).collect();
        let (rows, cols) = b.frozen(sheet);
        format!("{{\"merges\":[{}],\"frozen\":[{rows},{cols}]}}", merges.join(","))
    });
    set_out(json.into_bytes())
}

/// Replace a sheet's merged areas (restoring a saved state): records of four
/// u32 LE, `[r0][c0][r1][c1]`.
///
/// # Safety
/// `ptr` must point to `len` readable bytes.
#[no_mangle]
pub unsafe extern "C" fn set_merges(sheet: u32, ptr: *const u8, len: usize) {
    let bytes = std::slice::from_raw_parts(ptr, len);
    let list: Vec<crate::workbook::Area> = bytes
        .as_chunks::<16>()
        .0
        .iter()
        .map(|c| {
            let u = |i: usize| u32::from_le_bytes([c[i], c[i + 1], c[i + 2], c[i + 3]]);
            (u(0), u(4), u(8), u(12))
        })
        .collect();
    BOOK.with(|b| b.borrow_mut().set_merges(sheet, &list));
}

/// Merge an area into one cell (replacing merges it overlaps). Returns 1, or
/// 0 with an error message.
#[no_mangle]
pub extern "C" fn merge_cells(sheet: u32, r0: u32, c0: u32, r1: u32, c1: u32) -> u32 {
    outcome(BOOK.with(|b| b.borrow_mut().merge(sheet, (r0, c0, r1, c1)).map(|_| String::new())))
}

/// Unmerge every merged area touching an area; returns how many went.
#[no_mangle]
pub extern "C" fn unmerge_cells(sheet: u32, r0: u32, c0: u32, r1: u32, c1: u32) -> u32 {
    BOOK.with(|b| b.borrow_mut().unmerge(sheet, (r0, c0, r1, c1)) as u32)
}

/// Freeze the top `rows` rows and left `cols` columns of a sheet; 0, 0 unfreezes.
#[no_mangle]
pub extern "C" fn set_frozen(sheet: u32, rows: u32, cols: u32) {
    BOOK.with(|b| b.borrow_mut().set_frozen(sheet, rows, cols));
}

/// Set cells' styles (font, fill, borders, alignment). Records as for
/// `set_cells`, each holding a style's JSON (see `style.rs`); `{}` or empty
/// text is the default style. Styles don't change values, so nothing is returned.
///
/// # Safety
/// `ptr` must point to `len` readable bytes.
#[no_mangle]
pub unsafe extern "C" fn set_styles(sheet: u32, ptr: *const u8, len: usize) -> u32 {
    let mut entries = Vec::new();
    for (r, c, json) in decode(std::slice::from_raw_parts(ptr, len)) {
        let st = if json.is_empty() { Ok(crate::style::Style::default()) } else { crate::style::Style::from_json(&json) };
        match st {
            Ok(st) => entries.push((r, c, st)),
            Err(e) => {
                set_out(e.into_bytes());
                return 0;
            }
        }
    }
    BOOK.with(|b| b.borrow_mut().set_styles(sheet, &entries));
    1
}

/// A cell's style as JSON (`{}` for the default).
#[no_mangle]
pub extern "C" fn get_style(sheet: u32, row: u32, col: u32) -> u32 {
    let s = BOOK.with(|b| b.borrow().style(sheet, row, col).to_json());
    set_out(s.into_bytes())
}

// ---- Operations (multiplayer; see docs/collaboration.md) ----------------------

/// Apply a JSON array of operations in order. With `settle` 2 (the
/// co-editing session, applying a batch in its final order), operations apply
/// as given and `"followup"` lists, as `set_cells`, every formula an insert or
/// delete in the batch rewrote that the batch didn't set itself. Those are
/// formulas the sender couldn't settle (someone else typed them meanwhile), and
/// moving references isn't the same in every order at the edges of ranges, so
/// the server sends its text to everyone after the batch. Otherwise, with
/// `settle` 1 (a local
/// edit about to be sent), each is applied settled and the output is what to
/// send: `{"ops":[…settled…],"cells":[…changed cells…]}`. Otherwise (someone
/// else's, already settled) `"ops"` echoes the input. Returns 1, or 0 with
/// the error; operations before the failing one stay applied, so on 0 the
/// caller resyncs from a snapshot, as the protocol says.
///
/// # Safety
/// `ptr` must point to `len` bytes of UTF-8.
#[no_mangle]
pub unsafe extern "C" fn apply_ops(ptr: *const u8, len: usize, settle: u32) -> u32 {
    let text = String::from_utf8_lossy(std::slice::from_raw_parts(ptr, len));
    let ops = match crate::ops::Op::list_from_json(&text) {
        Ok(o) => o,
        Err(e) => return fail(e),
    };
    BOOK.with(|b| {
        let mut b = b.borrow_mut();
        let mut sent = Vec::new();
        let mut keys: Vec<Key> = Vec::new();
        let mut seen = std::collections::HashSet::new();
        // The server's mode: formulas an insert or delete rewrote that the batch
        // didn't set itself, as a follow-up batch for everyone (see below).
        let mut follow: std::collections::BTreeSet<Key> = std::collections::BTreeSet::new();
        for op in &ops {
            if settle == 2 {
                let changed = match op {
                    crate::ops::Op::Restructure(e) => {
                        let before: Vec<(Key, String)> = b.inputs().filter(|(_, i)| i.starts_with('=')).map(|(k, i)| (k, i.to_string())).collect();
                        let changed = match b.apply(op) {
                            Ok(c) => c,
                            Err(e) => return fail(e),
                        };
                        let moved = |k: Key| if k.0 == e.sheet { e.map_cell(k.1, k.2).map(|(r, c)| (k.0, r, c)) } else { Some(k) };
                        follow = follow.into_iter().filter_map(moved).collect();
                        for (k, was) in before {
                            if let Some(to) = moved(k) {
                                if b.input(to.0, to.1, to.2) != was {
                                    follow.insert(to);
                                }
                            }
                        }
                        changed
                    }
                    _ => {
                        if let crate::ops::Op::SetCells { sheet, cells, .. } = op {
                            for (r, c, _) in cells {
                                follow.remove(&(*sheet, *r, *c));
                            }
                        }
                        match b.apply(op) {
                            Ok(c) => c,
                            Err(e) => return fail(e),
                        }
                    }
                };
                sent.push(op.clone());
                keys.extend(changed.into_iter().map(|(k, _)| k).filter(|k| seen.insert(*k)));
                continue;
            }
            let changed = if settle != 0 {
                match b.apply_settled(op) {
                    Ok((settled, changed)) => {
                        sent.extend(settled);
                        changed
                    }
                    Err(e) => return fail(e),
                }
            } else {
                match b.apply(op) {
                    Ok(changed) => {
                        sent.push(op.clone());
                        changed
                    }
                    Err(e) => return fail(e),
                }
            };
            keys.extend(changed.into_iter().map(|(k, _)| k).filter(|k| seen.insert(*k)));
        }
        let mut followup: Vec<crate::ops::Op> = Vec::new();
        for s in b.sheets().iter().map(|s| s.id).collect::<Vec<_>>() {
            let cells: Vec<(u32, u32, String)> = follow.iter().filter(|k| k.0 == s).map(|k| (k.1, k.2, b.input(k.0, k.1, k.2))).collect();
            if !cells.is_empty() {
                followup.push(crate::ops::Op::SetCells { sheet: s, cells, infer: false });
            }
        }
        let json = format!(
            r#"{{"ops":{},"cells":{},"followup":{}}}"#,
            crate::ops::list_to_json(&sent),
            cells_json(&b, &keys),
            crate::ops::list_to_json(&followup)
        );
        set_out(json.into_bytes());
        1
    })
}

/// Rebase: input `{"mine":[…],"theirs":[…]}`, output the same shape, where
/// `mine` now applies after `theirs` and `theirs` after `mine` (see
/// `ops::rebase`). Sheet names resolve against the current workbook.
///
/// # Safety
/// `ptr` must point to `len` bytes of UTF-8.
#[no_mangle]
pub unsafe extern "C" fn rebase_ops(ptr: *const u8, len: usize) -> u32 {
    use crate::ops::{list_to_json, rebase, Json, Op};
    let text = String::from_utf8_lossy(std::slice::from_raw_parts(ptr, len));
    let list = |j: &Json, key: &str| -> Result<Vec<Op>, String> {
        match j.get(key) {
            Some(Json::Arr(items)) => items.iter().map(Op::from_value).collect(),
            _ => Err(format!("Expected \"{key}\": an array of operations")),
        }
    };
    let parsed = Json::parse(&text).and_then(|j| Ok((list(&j, "mine")?, list(&j, "theirs")?)));
    let (mine, theirs) = match parsed {
        Ok(p) => p,
        Err(e) => return fail(e),
    };
    BOOK.with(|b| {
        let b = b.borrow();
        let resolve = |name: &str| b.sheet_id(name);
        match rebase(&mine, &theirs, &resolve) {
            Ok((m, t)) => {
                set_out(format!(r#"{{"mine":{},"theirs":{}}}"#, list_to_json(&m), list_to_json(&t)).into_bytes());
                1
            }
            Err(e) => fail(e),
        }
    })
}

/// The workbook as operations that rebuild it from nothing (JSON array).
#[no_mangle]
pub extern "C" fn snapshot_ops() -> u32 {
    let json = BOOK.with(|b| crate::ops::list_to_json(&crate::ops::snapshot(&b.borrow())));
    set_out(json.into_bytes())
}

fn fail(e: String) -> u32 {
    set_out(e.into_bytes());
    0
}

/// Every cell on a sheet with an input, a format or a style.
fn own_cells(b: &Workbook, sheet: u32) -> Vec<Key> {
    let mut own: Vec<Key> =
        b.inputs().map(|(k, _)| k).chain(b.formatted_cells().map(|(k, _)| k)).chain(b.styled_cells().map(|(k, _)| k)).filter(|k| k.0 == sheet).collect();
    own.sort_unstable();
    own.dedup();
    own
}

/// `[[row, col, "input", "format", "style JSON", "display", "kind", "color"], ...]` for these cells.
fn cell_records(b: &Workbook, keys: &[Key]) -> String {
    let mut json = String::from("[");
    for (i, k) in keys.iter().enumerate() {
        if i > 0 {
            json.push(',');
        }
        json.push_str(&format!("[{},{},", k.1, k.2));
        push_json_string(&mut json, &b.input(k.0, k.1, k.2));
        json.push(',');
        push_json_string(&mut json, b.format_code(k.0, k.1, k.2));
        json.push(',');
        push_json_string(&mut json, &b.style(k.0, k.1, k.2).to_json());
        let shown = b.display(k.0, k.1, k.2);
        json.push(',');
        push_json_string(&mut json, &shown.text);
        json.push_str(&format!(",\"{}\",\"{}\"]", crate::eval::Sheet::value(b, k.0, k.1, k.2).kind(), shown.color.unwrap_or("")));
    }
    json.push(']');
    json
}

/// A sheet's cells as `cell_records` (after an insert or delete, or someone
/// else's edit, the grid rereads the whole sheet).
#[no_mangle]
pub extern "C" fn sheet_cells(sheet: u32) -> u32 {
    let json = BOOK.with(|b| {
        let b = b.borrow();
        cell_records(&b, &own_cells(&b, sheet))
    });
    set_out(json.into_bytes())
}

/// `{"id":…,"name":"…"}`: what the next added sheet gets, for an `add_sheet` operation.
#[no_mangle]
pub extern "C" fn next_sheet() -> u32 {
    let json = BOOK.with(|b| {
        let b = b.borrow();
        let mut j = format!("{{\"id\":{},\"name\":", b.next_sheet_id());
        push_json_string(&mut j, &b.unused_sheet_name());
        j.push('}');
        j
    });
    set_out(json.into_bytes())
}

// ---- Conditional formats (see cf.rs for the rule JSON) ---------------------------

/// A sheet's conditional formats as a JSON array of rules, highest priority first.
#[no_mangle]
pub extern "C" fn get_cond_formats(sheet: u32) -> u32 {
    let json = BOOK.with(|b| crate::cf::rules_to_json(b.borrow().cond_formats(sheet)));
    set_out(json.into_bytes())
}

/// Replace a sheet's conditional formats with a JSON array of rules. Returns
/// 1, or 0 with the error (and nothing changed).
///
/// # Safety
/// `ptr` must point to `len` bytes of UTF-8.
#[no_mangle]
pub unsafe extern "C" fn set_cond_formats(sheet: u32, ptr: *const u8, len: usize) -> u32 {
    let text = String::from_utf8_lossy(std::slice::from_raw_parts(ptr, len));
    match crate::ops::Json::parse(&text).and_then(|j| crate::cf::rules_from_json(&j)) {
        Ok(rules) => {
            BOOK.with(|b| b.borrow_mut().set_cond_formats(sheet, rules));
            1
        }
        Err(e) => fail(e),
    }
}

/// How conditional formats change the cells from (r0, c0) to (r1, c1):
/// `[[row, col, look], …]` for cells some rule changes, where a look is
/// `{"fmt":{…format…},"d":"text","bar":{…},"icon":["3Arrows",2],"hide":true}`
/// (see `cf::Look`). `today` is today's date serial for date rules (NaN for none).
#[no_mangle]
pub extern "C" fn cond_looks(sheet: u32, r0: u32, c0: u32, r1: u32, c1: u32, today: f64) -> u32 {
    let json = BOOK.with(|b| {
        let looks = b.borrow().cond_looks(sheet, (r0, c0, r1, c1), today.is_finite().then_some(today));
        let items: Vec<String> = looks.iter().map(|((r, c), l)| format!("[{r},{c},{}]", l.to_json())).collect();
        format!("[{}]", items.join(","))
    });
    set_out(json.into_bytes())
}

/// The charts and other drawing objects on a sheet, as JSON for the grid to
/// draw: each as `add_chart` carries it, plus `"view"` with the title as
/// shown and every series' name, labels and values read live from the cells
/// (`chart::view_json`). Chart edits go through `apply_ops`.
#[no_mangle]
pub extern "C" fn charts(sheet: u32) -> u32 {
    let json = BOOK.with(|b| crate::chart::view_json(&b.borrow(), sheet));
    set_out(json.into_bytes())
}

// ---- Pivot tables (engine/src/pivot.rs) ----------------------------------------

/// Every pivot as a JSON array of models (saved with the sheet). Edits go
/// through `apply_ops` (`create_pivot`, `set_pivot`, `refresh_pivot`, `delete_pivot`).
#[no_mangle]
pub extern "C" fn pivots() -> u32 {
    let json = BOOK.with(|b| crate::pivot::list_to_json(b.borrow().pivots()));
    set_out(json.into_bytes())
}

/// Replace every pivot with the JSON array saved by `pivots` (after the
/// cells have been restored). Returns 1, or 0 with the error.
///
/// # Safety
/// `ptr` must point to `len` bytes of UTF-8.
#[no_mangle]
pub unsafe extern "C" fn restore_pivots(ptr: *const u8, len: usize) -> u32 {
    let text = String::from_utf8_lossy(std::slice::from_raw_parts(ptr, len));
    match crate::pivot::list_from_json(&text) {
        Ok(list) => {
            BOOK.with(|b| b.borrow_mut().restore_pivots(list));
            1
        }
        Err(e) => fail(e),
    }
}

/// A new, empty pivot model (not yet added) of the source area on
/// `src_sheet`, with its table at (`row`, `col`) of `sheet`. Output: the model
/// JSON, or 0 with Excel's message for an unusable source.
#[no_mangle]
pub extern "C" fn new_pivot(sheet: u32, row: u32, col: u32, src_sheet: u32, r0: u32, c0: u32, r1: u32, c1: u32) -> u32 {
    let source = crate::pivot::Source { sheet: src_sheet, area: Some((r0, c0, r1, c1)), name: None };
    outcome(BOOK.with(|b| b.borrow().new_pivot(sheet, (row, col), source).map(|p| p.to_json())))
}

/// The labels of a pivot's items, per field in item order, as the pivot
/// shows them (dates in their source format): JSON `[["East","West"],…]`.
///
/// # Safety
/// `ptr` must point to `len` bytes of UTF-8 (the pivot's name).
#[no_mangle]
pub unsafe extern "C" fn pivot_labels(sheet: u32, ptr: *const u8, len: usize) -> u32 {
    let name = String::from_utf8_lossy(std::slice::from_raw_parts(ptr, len)).into_owned();
    outcome(BOOK.with(|b| {
        let labels = b.borrow().pivot_labels(sheet, &name)?;
        let mut json = String::from("[");
        for (i, field) in labels.iter().enumerate() {
            json.push_str(if i > 0 { ",[" } else { "[" });
            for (j, l) in field.iter().enumerate() {
                if j > 0 {
                    json.push(',');
                }
                push_json_string(&mut json, l);
            }
            json.push(']');
        }
        json.push(']');
        Ok(json)
    }))
}

/// The data region around a cell, as Excel's "current region" (what Insert
/// PivotTable proposes for a single selected cell): `[r0,c0,r1,c1]`.
#[no_mangle]
pub extern "C" fn current_region(sheet: u32, row: u32, col: u32) -> u32 {
    let (r0, c0, r1, c1) = BOOK.with(|b| b.borrow().current_region(sheet, row, col));
    set_out(format!("[{r0},{c0},{r1},{c1}]").into_bytes())
}

/// What Excel's status bar shows for a selection (count, sum, average…):
/// JSON, see `Workbook::selection_stats`.
#[no_mangle]
pub extern "C" fn selection_stats(sheet: u32, r0: u32, c0: u32, r1: u32, c1: u32) -> u32 {
    let s = BOOK.with(|b| b.borrow().selection_stats(sheet, r0, c0, r1, c1));
    set_out(s.into_bytes())
}

/// The order Excel's Sort puts rows `r0..=r1` in by column `col`: JSON, the
/// source row for each new position (see `Workbook::sort_order`).
#[no_mangle]
pub extern "C" fn sort_order(sheet: u32, r0: u32, r1: u32, col: u32, descending: u32) -> u32 {
    let rows = BOOK.with(|b| b.borrow().sort_order(sheet, r0, r1, col, descending != 0));
    set_out(format!("[{}]", rows.iter().map(|r| r.to_string()).collect::<Vec<_>>().join(",")).into_bytes())
}

/// The opened file's default font as JSON `["Calibri",11]`, or "" with no file
/// (the grid then uses Excel's own default, Aptos Narrow 11).
#[no_mangle]
pub extern "C" fn default_font() -> u32 {
    let f = SOURCE.with(|s| s.borrow().as_deref().and_then(crate::xlsx::default_font));
    set_out(f.map(|(n, sz)| format!("[{},{sz}]", crate::chart::js(&n))).unwrap_or_default().into_bytes())
}

/// Set the clock TODAY and NOW read: a date serial with the time as its
/// fraction, in the viewer's time zone. Output: the changes JSON, as for `set_cells`.
#[no_mangle]
pub extern "C" fn set_clock(serial: f64) -> u32 {
    BOOK.with(|b| {
        let keys: Vec<Key> = b.borrow_mut().set_clock(serial).into_iter().map(|(k, _)| k).collect();
        changes_json(&b.borrow(), &keys)
    })
}

/// A cell's value shown in number format `code` (UTF-8 at ptr): the Format
/// Cells dialog's Sample, as Excel shows it.
///
/// # Safety
/// `ptr` must point to `len` readable bytes.
#[no_mangle]
pub unsafe extern "C" fn format_sample(sheet: u32, row: u32, col: u32, ptr: *const u8, len: usize) -> u32 {
    let code = String::from_utf8_lossy(std::slice::from_raw_parts(ptr, len)).into_owned();
    let text = BOOK.with(|b| {
        let v = crate::eval::Sheet::value(&*b.borrow(), sheet, row, col);
        crate::numfmt::NumFmt::parse(&code).format(&v).text
    });
    set_out(text.into_bytes())
}
