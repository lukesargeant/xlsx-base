//! Cell styles: fonts, fills, borders and alignment, read from files and
//! written back changing only what was changed.

use std::collections::BTreeMap;

use xlsx_base_engine::style::{Edge, Style};
use xlsx_base_engine::workbook::Workbook;
use xlsx_base_engine::xlsx::import;
use xlsx_base_engine::xlsx_write::export;
use xlsx_base_engine::zip::Zip;

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(format!("{}/tests/fixtures/{name}", env!("CARGO_MANIFEST_DIR"))).expect("fixture")
}

fn open(bytes: &[u8]) -> Workbook {
    import(bytes).unwrap().load()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let z = Zip::open(bytes).unwrap();
    z.order.iter().map(|n| (n.clone(), z.read(n).unwrap())).collect()
}

fn part(bytes: &[u8], name: &str) -> String {
    String::from_utf8(parts(bytes).remove(name).unwrap_or_default()).unwrap()
}

fn changed_parts(before: &[u8], after: &[u8]) -> Vec<String> {
    let (a, b) = (parts(before), parts(after));
    a.keys().chain(b.keys()).filter(|n| a.get(*n) != b.get(*n)).cloned().collect::<std::collections::BTreeSet<_>>().into_iter().collect()
}

fn save(name: &str, bytes: &[u8]) {
    if let Ok(dir) = std::env::var("XLSX_BASE_EXPORT_DIR") {
        std::fs::write(format!("{dir}/{name}.xlsx"), bytes).unwrap();
    }
}

fn edge(style: &str, color: Option<&str>) -> Option<Edge> {
    Some(Edge { style: style.into(), color: color.map(str::to_string) })
}

#[test]
fn styles_import_with_theme_colors_and_tints_resolved() {
    let wb = open(&fixture("styled.xlsx"));
    let a1 = wb.style(0, 0, 0);
    assert!(a1.bold && a1.color.is_none(), "{a1:?}");
    assert_eq!(a1.borders[3], edge("thin", None), "indexed 64 is the automatic color");
    let b1 = wb.style(0, 0, 1);
    assert_eq!((b1.italic, b1.size, b1.font.as_deref(), b1.color.as_deref(), b1.fill.as_deref()), (true, Some(14.0), Some("Arial"), Some("#C00000"), Some("#FFFF00")));
    let a2 = wb.style(0, 1, 0);
    assert!(a2.underline);
    assert_eq!(a2.color.as_deref(), Some("#305496"), "accent 1, darker 25%, as Excel shows it");
    assert_eq!(a2.fill.as_deref(), Some("#D9E1F2"), "accent 1, lighter 80%, as Excel shows it");
    let b2 = wb.style(0, 1, 1);
    assert_eq!((b2.h_align.as_deref(), b2.v_align.as_deref()), (Some("center"), Some("center")));
    let a3 = wb.style(0, 2, 0);
    assert!(a3.wrap && a3.h_align.as_deref() == Some("left"));
    assert_eq!(a3.borders[0], edge("medium", Some("#0000FF")));
    assert!(wb.style(0, 2, 1).bold, "a style with a number format too");
    assert_eq!(wb.format_code(0, 2, 1), "#,##0.00");
    assert!(wb.style(0, 2, 2).is_default());
}

#[test]
fn an_unedited_styled_file_round_trips_unchanged() {
    let orig = fixture("styled.xlsx");
    assert_eq!(export(Some(&orig), &open(&orig)).unwrap(), orig);
}

#[test]
fn bolding_a_cell_copies_its_font_with_only_bold_added() {
    let orig = fixture("styled.xlsx");
    let mut wb = open(&orig);
    let mut st = wb.style(0, 2, 2).clone();
    st.bold = true;
    wb.set_styles(0, &[(2, 2, st.clone())]);
    let out = export(Some(&orig), &wb).unwrap();
    save("bold_a_plain_cell", &out);
    assert_eq!(changed_parts(&orig, &out), vec!["xl/styles.xml", "xl/worksheets/sheet1.xml"]);
    let styles = part(&out, "xl/styles.xml");
    // The theme color and scheme stay; Font 1 already looks like this, so it's reused.
    assert!(styles.contains(r#"<fonts count="4">"#), "{styles}");
    assert!(styles.contains(r#"<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>"#), "{styles}");
    assert!(part(&out, "xl/worksheets/sheet1.xml").contains(r#"<c r="C3" s="7"><v>7</v></c>"#));
    assert_eq!(open(&out).style(0, 2, 2), &st);
    // Untouched cells keep their XML.
    assert!(part(&out, "xl/worksheets/sheet1.xml").contains(r#"<c r="A2" s="3"><v>12</v></c>"#));
}

#[test]
fn changing_parts_of_a_style_keeps_the_rest_as_written() {
    let orig = fixture("styled.xlsx");
    let mut wb = open(&orig);
    // A2: underlined, theme color with tint, theme fill. Make it bold, other font, no fill.
    let mut a2 = wb.style(0, 1, 0).clone();
    a2.bold = true;
    a2.font = Some("Georgia".into());
    a2.fill = None;
    // A3: keep the diagonal and indent; add a red top border and center it vertically.
    let mut a3 = wb.style(0, 2, 0).clone();
    a3.borders[2] = edge("thick", Some("#FF0000"));
    a3.v_align = Some("top".into());
    wb.set_styles(0, &[(1, 0, a2.clone()), (2, 0, a3.clone())]);
    let out = export(Some(&orig), &wb).unwrap();
    save("restyle_parts", &out);
    let styles = part(&out, "xl/styles.xml");
    for want in [
        // The tinted theme color stays; the theme scheme and family go with the old font name.
        r#"<font><b/><u/><sz val="11"/><color theme="4" tint="-0.249977111117893"/><name val="Georgia"/></font>"#,
        r#"<border diagonalUp="1"><left style="medium"><color rgb="FF0000FF"/></left><right/><top style="thick"><color rgb="FFFF0000"/></top><bottom/><diagonal style="thin"><color indexed="64"/></diagonal></border>"#,
        r#"<alignment horizontal="left" indent="2" wrapText="1" vertical="top"/>"#,
        r#"<fonts count="5">"#,
        r#"<borders count="4">"#,
    ] {
        assert!(styles.contains(want), "missing {want} in {styles}");
    }
    let back = open(&out);
    assert_eq!(back.style(0, 1, 0), &a2);
    assert_eq!(back.style(0, 2, 0), &a3);
}

#[test]
fn styling_new_and_empty_cells_and_clearing_styles() {
    let orig = fixture("styled.xlsx");
    let mut wb = open(&orig);
    let fill = Style { fill: Some("#00B050".into()), borders: [None, None, None, edge("double", None)], ..Default::default() };
    wb.set_styles(0, &[(5, 3, fill.clone()), (0, 1, Style::default())]);
    let out = export(Some(&orig), &wb).unwrap();
    save("style_empty_and_clear", &out);
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<row r="6"><c r="D6" s="7"/></row>"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="B1" t="inlineStr">"#), "a cleared style drops s: {sheet}");
    let back = open(&out);
    assert_eq!(back.style(0, 5, 3), &fill);
    assert!(back.style(0, 0, 1).is_default());
}

#[test]
fn a_new_workbook_gets_styles_too() {
    let mut wb = Workbook::new();
    wb.set(0, &[(0, 0, "Title".into())]);
    let st = Style { bold: true, size: Some(18.0), h_align: Some("center".into()), color: Some("#1F4E78".into()), ..Default::default() };
    wb.set_styles(0, &[(0, 0, st.clone())]);
    let out = export(None, &wb).unwrap();
    save("new_workbook_styles", &out);
    assert_eq!(open(&out).style(0, 0, 0), &st);
}

#[test]
fn styles_move_with_inserted_rows() {
    let orig = fixture("styled.xlsx");
    let mut wb = open(&orig);
    wb.insert_rows(0, 0, 1).unwrap();
    assert!(wb.style(0, 1, 0).bold);
    let out = export(Some(&orig), &wb).unwrap();
    // Moved cells keep their style index.
    assert!(part(&out, "xl/worksheets/sheet1.xml").contains(r#"<c r="A2" s="1" t="inlineStr">"#));
    assert!(open(&out).style(0, 1, 0).bold);
}

#[test]
fn style_strings_outside_the_schema_are_dropped() {
    // These reach the grid's CSS, from files and from other people's edits.
    use xlsx_base_engine::style::Style;
    let s = Style::from_json(r#"{"h":"left\" onmouseover=\"x","v":"top;x","bb":"thin red\" x","bt":"thin #00FF00","font":"Aptos"}"#).unwrap();
    assert_eq!((s.h_align.as_deref(), s.v_align.as_deref()), (None, None));
    assert!(s.borders[3].as_ref().is_some_and(|e| e.style == "thin" && e.color.is_none()));
    assert_eq!(s.to_json(), r#"{"bb":"thin","bt":"thin #00FF00","font":"Aptos"}"#);
}
