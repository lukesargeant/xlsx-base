//! xlsx-base's calculation engine.
//!
//! - `value`: cell values and Excel-style coercion rules
//! - `format`: Excel "General" number display
//! - `numfmt`: Excel number format codes and date serials
//! - `ops`: every change as a versioned, serializable operation (for multiplayer)
//! - `pivot`: pivot tables: model, compute, file parts, operations
//! - `parse`: formula tokenizer, parser and reference shifting
//! - `cf`: conditional formatting: rules, evaluation, reading and writing them
//! - `eval`: operators and built-in functions
//! - `validation`: data validation rules, dropdown lists and entry checks
//! - `workbook`: cells, dependency graph and incremental recalculation
//! - `xlsx`: reading Office Open XML spreadsheets
//! - `xlsx_write`: writing them back, changing only what was edited
//! - `package`: adding, replacing and dropping package parts with their relationships and content types
//! - `zip`: reading and writing zip archives
//! - `chart`, `chart_xml`: charts and drawing objects, and their parts in files
//! - `ffi`: the WebAssembly interface the browser calls

pub mod cf;
pub mod chart;
pub mod chart_xml;
pub mod eval;
pub mod ffi;
pub mod filter;
pub mod format;
pub mod numfmt;
pub mod ops;
pub mod package;
pub mod parse;
pub mod pivot;
pub(crate) mod sheet_parts;
pub mod structured;
pub mod style;
pub mod validation;
pub mod value;
pub mod workbook;
pub mod xlsx;
pub mod xlsx_write;
pub mod zip;

#[cfg(test)]
mod tests;
