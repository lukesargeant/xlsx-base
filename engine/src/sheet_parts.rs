//! Parts beside a sheet that name its cells, kept in step with rows and
//! columns inserted or deleted since the file was opened: tables
//! (`xl/tables/tableN.xml`), notes (`xl/commentsN.xml` and the VML drawing
//! that places their boxes) and threaded comments. Without this, a file with
//! a table or a note would need Excel's repair after an insert, because the
//! table's range or the note's cell no longer matches the sheet.
//!
//! Each part is edited as text, changing only the attributes and elements
//! involved, so everything xlsx-base doesn't model in them is kept.

use quick_xml::events::Event;
use quick_xml::Reader;

use crate::package::PackageEdit;
use crate::parse::{col_name, Axis, StructEdit};
use crate::xlsx::{parse_area, rels, rels_path, resolve};
use crate::xlsx_write::{extract_attr, set_attr, splice};
use crate::zip::Zip;

type Area = (u32, u32, u32, u32);

fn area_text(&(r0, c0, r1, c1): &Area) -> String {
    if (r0, c0) == (r1, c1) {
        format!("{}{}", col_name(c0), r0 + 1)
    } else {
        format!("{}{}:{}{}", col_name(c0), r0 + 1, col_name(c1), r1 + 1)
    }
}

/// An area after the edits, or None once it's wholly deleted.
fn moved_area(mut a: Area, edits: &[StructEdit]) -> Option<Area> {
    for e in edits {
        a = e.map_area(a.0, a.1, a.2, a.3)?;
    }
    Some(a)
}

/// Follow `edits` (one sheet's inserts and deletes, in order) in the parts
/// the sheet at `sheet_path` relates to. `sheet_xml` is the sheet as export
/// is writing it; it comes back without the `<tablePart>` of any table that
/// was deleted whole. `header` gives a new table column's heading: the text
/// in the workbook's cell at (row, col), if any.
pub(crate) fn follow_edits(
    pe: &mut PackageEdit,
    zip: &Zip,
    sheet_path: &str,
    mut sheet_xml: String,
    edits: &[StructEdit],
    header: &dyn Fn(u32, u32) -> Option<String>,
) -> Result<String, String> {
    if edits.is_empty() || !zip.has(&rels_path(sheet_path)) {
        return Ok(sheet_xml);
    }
    let dir = sheet_path.rsplit_once('/').map_or("", |(d, _)| d);
    for rel in rels(&zip.read(&rels_path(sheet_path))?)? {
        let path = resolve(dir, &rel.target);
        if !zip.has(&path) {
            continue;
        }
        let text = String::from_utf8(zip.read(&path)?).map_err(|_| format!("{path} isn't UTF-8"))?;
        let kind = rel.kind.rsplit('/').next().unwrap_or("");
        let edited = match kind {
            "table" => match table(&text, edits, header)? {
                Some((t, headings)) => {
                    for (r, c, name) in headings {
                        sheet_xml = put_heading(&sheet_xml, r, c, &name);
                    }
                    t
                }
                None => {
                    // The whole table was deleted: so is its part, as Excel does.
                    pe.drop(&path)?;
                    pe.unrelate(sheet_path, "Id", |id| id == rel.id)?;
                    sheet_xml = drop_table_part(&sheet_xml, &rel.id);
                    continue;
                }
            },
            "comments" => by_ref(&text, "comment", edits)?,
            "threadedComment" => by_ref(&text, "threadedComment", edits)?,
            "vmlDrawing" => vml(&text, edits),
            _ => continue,
        };
        if edited != text {
            pe.replace(&path, edited.into_bytes());
        }
    }
    Ok(sheet_xml)
}

/// Write text into an empty cell of the sheet's XML, keeping its row's cells
/// in column order (and adding the row if it has none). Used only for a new
/// table column's heading.
fn put_heading(xml: &str, row: u32, col: u32, text: &str) -> String {
    let cell = format!(r#"<c r="{}{}" t="inlineStr"><is><t>{}</t></is></c>"#, col_name(col), row + 1, escape(text));
    let Some(data) = xml.find("<sheetData") else { return xml.to_string() };
    let data_open_end = data + xml[data..].find('>').map_or(0, |i| i + 1);
    if xml[..data_open_end].ends_with("/>") {
        return format!("{}<sheetData><row r=\"{}\">{cell}</row></sheetData>{}", &xml[..data], row + 1, &xml[data_open_end..]);
    }
    let data_end = xml[data..].find("</sheetData>").map_or(xml.len(), |i| data + i);
    // Find the row, or where it belongs.
    let mut at = data_open_end;
    while let Some(i) = xml[at..data_end].find("<row ").map(|i| at + i) {
        let tag_end = i + xml[i..].find('>').map_or(0, |k| k + 1);
        let r: u32 = extract_attr(&xml[i..tag_end], "r").and_then(|v| v.parse().ok()).unwrap_or(0);
        let self_closing = xml[..tag_end].ends_with("/>");
        let row_end = if self_closing { tag_end } else { tag_end + xml[tag_end..].find("</row>").map_or(0, |k| k + "</row>".len()) };
        if r == row + 1 {
            if self_closing {
                let open = format!("{}>", xml[i..tag_end].trim_end_matches("/>"));
                return format!("{}{open}{cell}</row>{}", &xml[..i], &xml[tag_end..]);
            }
            // Before the first cell to its right.
            let body_end = row_end - "</row>".len();
            let mut pos = body_end;
            let mut k = tag_end;
            while let Some(c) = xml[k..body_end].find("<c ").map(|c| k + c) {
                let c_end = c + xml[c..].find('>').map_or(0, |e| e + 1);
                let addr = extract_attr(&xml[c..c_end], "r").unwrap_or_default();
                let letters: String = addr.chars().take_while(|ch| ch.is_ascii_alphabetic()).collect();
                let here = parse_area(&format!("{letters}1")).map_or(0, |a| a.1);
                if here == col {
                    // An empty cell already there (a style copied to the new column): fill it, keeping its style.
                    let whole_end = if xml[..c_end].ends_with("/>") { c_end } else { c_end + xml[c_end..].find("</c>").map_or(0, |e| e + "</c>".len()) };
                    let style = extract_attr(&xml[c..c_end], "s").map(|v| format!(r#" s="{v}""#)).unwrap_or_default();
                    let filled = format!(r#"<c r="{addr}"{style} t="inlineStr"><is><t>{}</t></is></c>"#, escape(text));
                    return format!("{}{filled}{}", &xml[..c], &xml[whole_end..]);
                }
                if here > col {
                    pos = c;
                    break;
                }
                k = c_end;
            }
            return format!("{}{cell}{}", &xml[..pos], &xml[pos..]);
        }
        if r > row + 1 {
            return format!("{}<row r=\"{}\">{cell}</row>{}", &xml[..i], row + 1, &xml[i..]);
        }
        at = row_end;
    }
    format!("{}<row r=\"{}\">{cell}</row>{}", &xml[..data_end], row + 1, &xml[data_end..])
}

/// Remove `<tablePart r:id="…"/>` from a sheet, and `<tableParts>` with it if it was the last.
fn drop_table_part(xml: &str, id: &str) -> String {
    let Some(start) = xml.find("<tableParts") else { return xml.to_string() };
    let Some(end) = xml[start..].find("</tableParts>").map(|i| start + i + "</tableParts>".len()) else {
        return xml.to_string();
    };
    let block = &xml[start..end];
    let mut parts: Vec<&str> = Vec::new();
    let mut rest = block;
    while let Some(i) = rest.find("<tablePart ") {
        let j = i + rest[i..].find("/>").map_or(rest.len() - i, |k| k + 2);
        parts.push(&rest[i..j]);
        rest = &rest[j..];
    }
    let kept: Vec<&str> = parts.into_iter().filter(|p| !p.contains(&format!("\"{id}\""))).collect();
    let replacement = if kept.is_empty() {
        String::new()
    } else {
        let open_end = block.find('>').map_or(0, |i| i + 1);
        format!("{}{}</tableParts>", set_attr(&block[..open_end], "count", &kept.len().to_string()), kept.concat())
    };
    format!("{}{}{}", &xml[..start], replacement, &xml[end..])
}

/// A table part after the edits, or None if the table is gone. Its range,
/// filter and sort ranges move; columns deleted from inside it go from its
/// column list, and columns inserted inside it join the list, named after
/// their heading (or Column1, Column2… as Excel names them).
/// Also returns the heading cells to write: a new column whose heading is
/// blank is named Column1, Column2…, and Excel requires the heading cell to
/// say so (it refuses the file otherwise), as it writes it itself.
type Headings = Vec<(u32, u32, String)>;
fn table(xml: &str, edits: &[StructEdit], header: &dyn Fn(u32, u32) -> Option<String>) -> Result<Option<(String, Headings)>, String> {
    let unchanged = || Ok(Some((xml.to_string(), Vec::new())));
    let Some(open) = xml.find("<table ") else { return unchanged() };
    let Some(range) = extract_attr(&xml[open..], "ref").and_then(|r| parse_area(&r)) else { return unchanged() };
    let Some(moved) = moved_area(range, edits) else { return Ok(None) };

    // The column list, by position: each column's element, or a new one's name.
    let (list_start, list_end, mut columns) = table_columns(xml)?;
    let mut used: Vec<String> = columns.iter().filter_map(|c| c.name.clone()).map(|n| n.to_lowercase()).collect();
    let mut next_id = columns.iter().filter_map(|c| c.id).max().unwrap_or(0) + 1;
    let mut area = range;
    // Filter columns are numbered from the table's left edge: track where each goes.
    let mut col_map: Vec<Option<usize>> = (0..columns.len()).map(Some).collect();
    for e in edits {
        let Some(next) = e.map_area(area.0, area.1, area.2, area.3) else { return Ok(None) };
        if e.axis == Axis::Cols {
            let mut kept = Vec::new();
            let mut positions = Vec::new();
            for (i, c) in columns.drain(..).enumerate() {
                if e.map_index(area.1 + i as u32).is_some() {
                    positions.push(kept.len());
                    kept.push(c);
                } else {
                    positions.push(usize::MAX);
                }
            }
            for m in col_map.iter_mut() {
                *m = m.and_then(|i| positions.get(i).copied().filter(|p| *p != usize::MAX));
            }
            columns = kept;
            // Columns inserted strictly inside the table widen it.
            if e.insert && e.at > area.1 && e.at <= area.3 {
                let at = (e.at - area.1) as usize;
                for k in 0..e.count as usize {
                    let heading = header(next.0, e.at + k as u32).filter(|h| !h.is_empty() && !used.contains(&h.to_lowercase()));
                    let blank = heading.is_none();
                    let name = heading.unwrap_or_else(|| {
                        (1..).map(|n| format!("Column{n}")).find(|n| !used.contains(&n.to_lowercase())).expect("a free name")
                    });
                    used.push(name.to_lowercase());
                    columns.insert(at + k, Column { xml: None, name: Some(name), id: Some(next_id), blank });
                    next_id += 1;
                }
                for m in col_map.iter_mut().flatten() {
                    if *m >= at {
                        *m += e.count as usize;
                    }
                }
            }
        }
        area = next;
    }
    let width = (moved.3 - moved.1 + 1) as usize;
    if columns.len() != width {
        // Not a shape xlsx-base can follow (say, the column list didn't match the
        // range to begin with): leave the table alone rather than guess.
        return unchanged();
    }

    let mut edits_out: Vec<(usize, usize, String)> = Vec::new();
    // The <table> start tag's range.
    let tag_end = open + xml[open..].find('>').map_or(0, |i| i + 1);
    edits_out.push((open, tag_end, set_attr(&xml[open..tag_end], "ref", &area_text(&moved))));
    // The column list, rebuilt only if it changed.
    if columns.iter().any(|c| c.xml.is_none()) || columns.len() != count_columns(&xml[list_start..list_end]) {
        let mut inner = String::new();
        for c in &columns {
            match &c.xml {
                Some(x) => inner.push_str(x),
                None => inner.push_str(&format!(r#"<tableColumn id="{}" name="{}"/>"#, c.id.unwrap_or(0), escape(c.name.as_deref().unwrap_or("")))),
            }
        }
        let head_end = list_start + xml[list_start..].find('>').map_or(0, |i| i + 1);
        let head = set_attr(&xml[list_start..head_end], "count", &columns.len().to_string());
        edits_out.push((list_start, list_end, format!("{head}{inner}</tableColumns>")));
    }
    // autoFilter, sortState and sortCondition ranges, and filter columns' numbers.
    let mut r = Reader::from_reader(xml.as_bytes());
    // An element being removed, with children: (its start, its depth).
    let mut skip: Option<(usize, usize)> = None;
    let mut depth = 0usize;
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(el) | Event::Empty(el) => {
                let empty = matches!(ev, Event::Empty(_));
                if !empty {
                    depth += 1;
                }
                if skip.is_some() {
                    continue;
                }
                let tag = &xml[before..after];
                let new_tag = match el.local_name().as_ref() {
                    "autoFilter" | "sortState" | "sortCondition" => match extract_attr(tag, "ref").and_then(|v| parse_area(&v)) {
                        Some(a) => moved_area(a, edits).map(|m| set_attr(tag, "ref", &area_text(&m))),
                        None => continue,
                    },
                    "filterColumn" => {
                        let id = extract_attr(tag, "colId").and_then(|v| v.parse::<usize>().ok());
                        id.and_then(|i| col_map.get(i).copied().flatten()).map(|n| set_attr(tag, "colId", &n.to_string()))
                    }
                    _ => continue,
                };
                match new_tag {
                    Some(t) => edits_out.push((before, after, t)),
                    None if empty => edits_out.push((before, after, String::new())),
                    None => skip = Some((before, depth)),
                }
            }
            Event::End(_) => {
                if let Some((start, d)) = skip {
                    if d == depth {
                        edits_out.push((start, after, String::new()));
                        skip = None;
                    }
                }
                depth = depth.saturating_sub(1);
            }
            Event::Eof => break,
            _ => {}
        }
    }
    // Headings for new columns left blank, unless the table has no heading row.
    let has_headings = extract_attr(&xml[open..], "headerRowCount").is_none_or(|v| v != "0");
    let headings = columns
        .iter()
        .enumerate()
        .filter(|(_, c)| c.blank && has_headings)
        .map(|(i, c)| (moved.0, moved.1 + i as u32, c.name.clone().unwrap_or_default()))
        .collect();
    Ok(Some((splice(xml, edits_out), headings)))
}

struct Column {
    /// The element as the file has it (children and all), or None for a new column.
    xml: Option<String>,
    name: Option<String>,
    id: Option<u32>,
    /// A new column whose heading cell is blank: export writes its name there.
    blank: bool,
}

/// The `<tableColumns>` element's span and its columns.
fn table_columns(xml: &str) -> Result<(usize, usize, Vec<Column>), String> {
    let Some(start) = xml.find("<tableColumns") else { return Ok((0, 0, Vec::new())) };
    let end = xml[start..].find("</tableColumns>").map(|i| start + i + "</tableColumns>".len()).ok_or("A table's column list isn't closed")?;
    let mut out = Vec::new();
    let mut r = Reader::from_reader(&xml.as_bytes()[start..end]);
    let mut open: Option<(usize, String, Option<u32>)> = None;
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(el) | Event::Empty(el) if el.local_name().as_ref() == "tableColumn" && open.is_none() => {
                let tag = &xml[start + before..start + after];
                let name = extract_attr(tag, "name");
                let id = extract_attr(tag, "id").and_then(|v| v.parse().ok());
                if matches!(ev, Event::Empty(_)) {
                    out.push(Column { xml: Some(tag.to_string()), name: name.map(|n| unescape(&n)), id, blank: false });
                } else {
                    open = Some((before, name.unwrap_or_default(), id));
                }
            }
            Event::End(el) if el.local_name().as_ref() == "tableColumn" => {
                if let Some((b, name, id)) = open.take() {
                    out.push(Column { xml: Some(xml[start + b..start + after].to_string()), name: Some(unescape(&name)), id, blank: false });
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok((start, end, out))
}

fn count_columns(list: &str) -> usize {
    list.matches("<tableColumn ").count()
}

fn escape(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

fn unescape(s: &str) -> String {
    s.replace("&quot;", "\"").replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&")
}

/// Elements named `el` with a `ref` cell (notes, threaded comments): moved
/// with their cell, or removed with it.
fn by_ref(xml: &str, el: &str, edits: &[StructEdit]) -> Result<String, String> {
    let open = format!("<{el} ");
    let close = format!("</{el}>");
    let mut out: Vec<(usize, usize, String)> = Vec::new();
    let mut from = 0;
    while let Some(i) = xml[from..].find(&open).map(|i| from + i) {
        let tag_end = i + xml[i..].find('>').map_or(0, |k| k + 1);
        let self_closing = xml[..tag_end].ends_with("/>");
        let end = if self_closing { tag_end } else { xml[tag_end..].find(&close).map_or(tag_end, |k| tag_end + k + close.len()) };
        if let Some(a) = extract_attr(&xml[i..tag_end], "ref").and_then(|r| parse_area(&r)) {
            match moved_area(a, edits) {
                Some(m) if m != a => out.push((i, tag_end, set_attr(&xml[i..tag_end], "ref", &area_text(&m)))),
                Some(_) => {}
                None => out.push((i, end, String::new())),
            }
        }
        from = end.max(i + 1);
    }
    Ok(splice(xml, out))
}

/// The VML drawing that places notes' boxes: each note's `<x:Row>` and
/// `<x:Column>` (its cell, from 0) and `<x:Anchor>` (the box's corners) move
/// with the cell; a deleted cell's shape goes. VML is old and not always
/// well-formed XML, so it's edited as text.
fn vml(xml: &str, edits: &[StructEdit]) -> String {
    let mut out: Vec<(usize, usize, String)> = Vec::new();
    let mut from = 0;
    while let Some(i) = xml[from..].find("<v:shape ").map(|i| from + i) {
        let end = xml[i..].find("</v:shape>").map_or(xml.len(), |k| i + k + "</v:shape>".len());
        let shape = &xml[i..end];
        from = end;
        let num = |tag: &str| -> Option<(usize, usize, u32)> {
            let open = format!("<x:{tag}>");
            let s = shape.find(&open)? + open.len();
            let e = s + shape[s..].find('<')?;
            Some((s, e, shape[s..e].trim().parse().ok()?))
        };
        let (Some(row), Some(col)) = (num("Row"), num("Column")) else { continue };
        let mut cell = Some((row.2, col.2));
        for e in edits {
            cell = cell.and_then(|(r, c)| e.map_cell(r, c));
        }
        let Some((r, c)) = cell else {
            out.push((i, end, String::new()));
            continue;
        };
        let mut local: Vec<(usize, usize, String)> = vec![(row.0, row.1, r.to_string()), (col.0, col.1, c.to_string())];
        // Anchor: left column, offset, top row, offset, right column, offset, bottom row, offset.
        if let Some(s) = shape.find("<x:Anchor>").map(|k| k + "<x:Anchor>".len()) {
            if let Some(e) = shape[s..].find('<').map(|k| s + k) {
                let mut v: Vec<i64> = shape[s..e].split(',').filter_map(|x| x.trim().parse().ok()).collect();
                if v.len() == 8 {
                    for ed in edits {
                        let idx = |i: i64| -> i64 {
                            // A box's corner in a deleted line moves to where the line was.
                            ed.map_index(i.max(0) as u32).map_or(ed.at as i64, |n| n as i64)
                        };
                        let (a, b) = if ed.axis == Axis::Rows { (2, 6) } else { (0, 4) };
                        v[a] = idx(v[a]);
                        v[b] = idx(v[b]);
                    }
                    local.push((s, e, v.iter().map(|n| n.to_string()).collect::<Vec<_>>().join(", ")));
                }
            }
        }
        let edited = splice(shape, local);
        if edited != shape {
            out.push((i, end, edited));
        }
    }
    splice(xml, out)
}
