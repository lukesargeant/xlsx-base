//! `PackageEdit`: the helper features use to add parts (charts, pivot tables)
//! with their relationships and content types.

use xlsx_base_engine::package::{target_path, PackageEdit};
use xlsx_base_engine::zip::Zip;

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(format!("{}/tests/fixtures/{name}", env!("CARGO_MANIFEST_DIR"))).unwrap()
}

fn text(bytes: &[u8], part: &str) -> String {
    String::from_utf8(Zip::open(bytes).unwrap().read(part).unwrap()).unwrap()
}

#[test]
fn an_edit_that_changes_nothing_keeps_the_file() {
    let orig = fixture("excel_style.xlsx");
    let zip = Zip::open(&orig).unwrap();
    let mut pe = PackageEdit::new(&zip);
    // Looking at a part's relationships and removing none of them changes nothing.
    pe.unrelate("xl/workbook.xml", "Type", |_| false).unwrap();
    assert_eq!(pe.read("xl/workbook.xml").unwrap(), zip.read("xl/workbook.xml").unwrap());
    let out = pe.finish().unwrap();
    let again = Zip::open(&out).unwrap();
    for name in &zip.order {
        assert_eq!(again.read(name).unwrap(), zip.read(name).unwrap(), "{name}");
    }
    assert_eq!(again.order, zip.order);
}

#[test]
fn a_chain_of_new_parts_is_linked_and_typed() {
    let orig = fixture("excel_style.xlsx");
    let zip = Zip::open(&orig).unwrap();
    let sheet = "xl/worksheets/sheet1.xml";
    assert!(!zip.has("xl/worksheets/_rels/sheet1.xml.rels"), "fixture's sheet has no relationships yet");
    let mut pe = PackageEdit::new(&zip);
    let drawing = pe.free_name("xl/drawings/drawing{}.xml");
    assert_eq!(drawing, "xl/drawings/drawing1.xml");
    pe.add(&drawing, "application/vnd.openxmlformats-officedocument.drawing+xml", b"<xdr:wsDr/>".to_vec()).unwrap();
    let chart = pe.free_name("xl/charts/chart{}.xml");
    pe.add(&chart, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", b"<c:chartSpace/>".to_vec()).unwrap();
    assert_eq!(pe.free_name("xl/charts/chart{}.xml"), "xl/charts/chart2.xml");
    assert!(pe.add(&chart, "x", vec![]).is_err(), "a name is never used twice");
    let to_drawing = pe.relate(sheet, "/drawing", &drawing).unwrap();
    let to_chart = pe.relate(&drawing, "/chart", &chart).unwrap();
    let second = pe.relate(&drawing, "/chart", &chart).unwrap();
    assert_ne!(to_chart, second, "ids are unique within a part's relationships");
    let out = pe.finish().unwrap();

    let sheet_rels = text(&out, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(sheet_rels.contains(&format!(r#"Id="{to_drawing}""#)));
    assert!(sheet_rels.contains(r#"Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing""#));
    assert!(sheet_rels.contains(r#"Target="../drawings/drawing1.xml""#));
    assert_eq!(target_path(sheet, "../drawings/drawing1.xml"), drawing);
    assert!(text(&out, "xl/drawings/_rels/drawing1.xml.rels").contains(r#"Target="../charts/chart1.xml""#));
    let types = text(&out, "[Content_Types].xml");
    assert!(types.contains(r#"<Override PartName="/xl/drawings/drawing1.xml""#));
    assert!(types.contains(r#"<Override PartName="/xl/charts/chart1.xml""#));
    assert_eq!(text(&out, &chart), "<c:chartSpace/>");
    // Untouched parts are still the file's own bytes.
    assert_eq!(text(&out, sheet).into_bytes(), zip.read(sheet).unwrap());
}

#[test]
fn dropping_a_part_removes_its_type_and_relationships_part() {
    let orig = fixture("excel_style.xlsx");
    let zip = Zip::open(&orig).unwrap();
    let mut pe = PackageEdit::new(&zip);
    pe.drop("xl/calcChain.xml").unwrap();
    pe.unrelate("xl/workbook.xml", "Type", |t| t.ends_with("/calcChain")).unwrap();
    assert!(!pe.exists("xl/calcChain.xml"));
    let out = pe.finish().unwrap();
    let again = Zip::open(&out).unwrap();
    assert!(!again.has("xl/calcChain.xml"));
    assert!(!text(&out, "[Content_Types].xml").contains("calcChain"));
    assert!(!text(&out, "xl/_rels/workbook.xml.rels").contains("calcChain"));
}
