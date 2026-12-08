//! Charts in files: reading drawing and chart parts into the model in
//! `chart`, writing new ones in Excel's own XML shapes, and on export
//! changing only what was edited.
//!
//! A sheet names its drawing part with `<drawing r:id>`; the drawing
//! (`xdr:wsDr`) holds one anchor per object; a chart's anchor holds a
//! `graphicFrame` whose `c:chart r:id` names the chart part (`c:chartSpace`).
//!
//! On export, an object whose anchor changed gets only its `<from>`/`<to>`
//! (or `<ext>`/`<pos>`) rewritten; an edited chart gets only the edited
//! elements of its chart part replaced (a series' `<c:val>`, the `<c:title>`,
//! the `<c:legend>`), so its colours and formatting stay. Changing the chart
//! kind or the number of series rewrites the plot area. Untouched objects,
//! drawings and chart parts are copied byte for byte.
//!
//! Excel is strict about the order of elements in chart XML (it reports the
//! file as damaged otherwise), so every insertion goes by the schema's order
//! (the `*_ORDER` lists, from ECMA-376 part 1, `dml-chart.xsd`).

use std::collections::{HashMap, HashSet};

use quick_xml::events::Event;
use quick_xml::Reader;

use crate::chart::{
    cells_of, numeric_cells, texts, values, Anchor, Body, Chart, ChartData, Data, EditAs, Grouping, Kind, LegendPos, Marker, Pt, Series, Source,
};
use crate::package::{target_path, PackageEdit};
use crate::workbook::Workbook;
use crate::xlsx::{attr, push_text, rels_path};
use crate::xlsx_write::{put_tail_element, tail_elements};
use crate::zip::Zip;

const C_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const A_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const XDR_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const R_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub const DRAWING_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
pub const CHART_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

// ---- A light element tree over XML text ----------------------------------------

/// An element's byte spans: `start..inner` is its start tag, `inner..close`
/// its content, `close..end` its end tag (all equal for `<x/>`).
struct Node {
    name: String,
    qname: String,
    start: usize,
    inner: usize,
    close: usize,
    end: usize,
    kids: Vec<usize>,
}

/// Elements of an XML document by span, for reading values and splicing
/// edits into the original text. Node 0 stands for the document.
struct Doc<'a> {
    xml: &'a str,
    nodes: Vec<Node>,
}

impl<'a> Doc<'a> {
    fn parse(xml: &'a str) -> Result<Doc<'a>, String> {
        let mut nodes = vec![Node { name: String::new(), qname: String::new(), start: 0, inner: 0, close: xml.len(), end: xml.len(), kids: Vec::new() }];
        let mut stack = vec![0usize];
        let mut r = Reader::from_str(xml);
        loop {
            let before = r.buffer_position() as usize;
            let ev = r.read_event().map_err(|e| format!("chart XML: {e}"))?;
            let after = r.buffer_position() as usize;
            match &ev {
                Event::Start(e) | Event::Empty(e) => {
                    let i = nodes.len();
                    let parent = *stack.last().expect("root");
                    nodes.push(Node {
                        name: e.local_name().as_ref().to_string(),
                        qname: e.name().as_ref().to_string(),
                        start: before,
                        inner: after,
                        close: after,
                        end: after,
                        kids: Vec::new(),
                    });
                    nodes[parent].kids.push(i);
                    if matches!(ev, Event::Start(_)) {
                        stack.push(i);
                    }
                }
                Event::End(_) => {
                    let i = stack.pop().ok_or("chart XML: unbalanced")?;
                    nodes[i].close = before;
                    nodes[i].end = after;
                }
                Event::Eof => break,
                _ => {}
            }
        }
        Ok(Doc { xml, nodes })
    }

    fn kids(&self, i: usize) -> impl Iterator<Item = usize> + '_ {
        self.nodes[i].kids.iter().copied()
    }

    fn child(&self, i: usize, name: &str) -> Option<usize> {
        self.kids(i).find(|&k| self.nodes[k].name == name)
    }

    /// Descendants named `name`, in document order.
    fn all(&self, i: usize, name: &str) -> Vec<usize> {
        let mut out = Vec::new();
        let mut todo: Vec<usize> = self.nodes[i].kids.iter().rev().copied().collect();
        while let Some(k) = todo.pop() {
            if self.nodes[k].name == name {
                out.push(k);
            }
            todo.extend(self.nodes[k].kids.iter().rev());
        }
        out
    }

    fn text(&self, i: usize) -> String {
        let n = &self.nodes[i];
        let mut out = String::new();
        let mut r = Reader::from_str(&self.xml[n.inner..n.close]);
        while let Ok(ev) = r.read_event() {
            if matches!(ev, Event::Eof) {
                break;
            }
            push_text(&mut out, &ev);
        }
        out
    }

    fn attr(&self, i: usize, name: &str) -> Option<String> {
        let n = &self.nodes[i];
        let mut r = Reader::from_str(&self.xml[n.start..n.inner]);
        match r.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => attr(&e, name),
            _ => None,
        }
    }

    /// `val` of a child such as `<c:grouping val="stacked"/>`.
    fn val(&self, i: usize, child: &str) -> Option<String> {
        self.child(i, child).and_then(|k| self.attr(k, "val"))
    }

    fn prefix(&self, i: usize) -> &str {
        let q = &self.nodes[i].qname;
        q.find(':').map(|p| &q[..=p]).unwrap_or("")
    }

    /// The edit that makes `<local>` under `parent` read `xml` ("" removes it):
    /// replaced where it is, or inserted where `order` (the schema's sequence)
    /// puts it. None for a self-closing parent, which can't take children.
    fn put_child(&self, parent: usize, local: &str, xml: &str, order: &[&str]) -> Option<Edit> {
        let p = &self.nodes[parent];
        if let Some(k) = self.child(parent, local) {
            return Some((self.nodes[k].start, self.nodes[k].end, xml.to_string()));
        }
        if xml.is_empty() {
            return Some((p.start, p.start, String::new()));
        }
        if p.inner == p.end {
            return None;
        }
        let rank = |n: &str| order.iter().position(|&x| x == n);
        let mine = rank(local)?;
        let at = self.kids(parent).find(|&k| rank(&self.nodes[k].name).is_some_and(|r| r > mine)).map(|k| self.nodes[k].start).unwrap_or(p.close);
        Some((at, at, xml.to_string()))
    }
}

type Edit = (usize, usize, String);

fn splice(s: &str, mut edits: Vec<Edit>) -> String {
    edits.retain(|e| e.0 != e.1 || !e.2.is_empty());
    edits.sort_by_key(|e| (e.0, e.1));
    let mut out = String::with_capacity(s.len() + 512);
    let mut at = 0;
    for (a, b, rep) in edits {
        out.push_str(&s[at..a]);
        out.push_str(&rep);
        at = b;
    }
    out.push_str(&s[at..]);
    out
}

/// Rewrite the text of every `<c:f>` (series names, categories and values,
/// title references) in a chart part, leaving everything else as it was.
fn fix_formulas(xml: &str, fix: &dyn Fn(&str) -> String) -> String {
    let mut edits: Vec<Edit> = Vec::new();
    let mut at = 0;
    while let Some(open) = xml[at..].find("<c:f>").map(|i| at + i + "<c:f>".len()) {
        let Some(close) = xml[open..].find("</c:f>").map(|i| open + i) else { break };
        let was = unx(&xml[open..close]);
        let now = fix(&was);
        if now != was {
            edits.push((open, close, x(&now)));
        }
        at = close;
    }
    splice(xml, edits)
}

/// XML text back to plain text (the five predefined entities and numeric references).
fn unx(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut rest = s;
    while let Some(i) = rest.find('&') {
        out.push_str(&rest[..i]);
        let tail = &rest[i..];
        let Some(end) = tail.find(';') else { break };
        let ent = &tail[1..end];
        let ch = match ent {
            "amp" => Some('&'),
            "lt" => Some('<'),
            "gt" => Some('>'),
            "quot" => Some('"'),
            "apos" => Some('\''),
            _ if ent.starts_with("#x") => u32::from_str_radix(&ent[2..], 16).ok().and_then(char::from_u32),
            _ if ent.starts_with('#') => ent[1..].parse().ok().and_then(char::from_u32),
            _ => None,
        };
        match ch {
            Some(c) => out.push(c),
            None => out.push_str(&tail[..=end]),
        }
        rest = &tail[end + 1..];
    }
    out.push_str(rest);
    out
}

/// Text for XML content and attribute values.
fn x(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            // Characters XML 1.0 can't carry are dropped rather than corrupt the part.
            c if (c as u32) < 0x20 && !matches!(c, '\t' | '\n' | '\r') => {}
            c => out.push(c),
        }
    }
    out
}

/// A number as Excel writes it in caches: shortest round-trip text.
fn num(n: f64) -> String {
    if n == n.trunc() && n.abs() < 1e15 {
        format!("{}", n as i64)
    } else {
        format!("{n}")
    }
}

// ---- Relationships -----------------------------------------------------------------

struct Rel {
    id: String,
    kind: String,
    target: String,
}

/// `part`'s relationships to other parts in the package (external targets left out).
fn rels_of(read: &dyn Fn(&str) -> Option<Vec<u8>>, part: &str) -> Vec<Rel> {
    let Some(bytes) = read(&rels_path(part)) else { return Vec::new() };
    let Ok(text) = String::from_utf8(bytes) else { return Vec::new() };
    let Ok(doc) = Doc::parse(&text) else { return Vec::new() };
    doc.all(0, "Relationship")
        .into_iter()
        .filter(|&k| doc.attr(k, "TargetMode").as_deref() != Some("External"))
        .filter_map(|k| Some(Rel { id: doc.attr(k, "Id")?, kind: doc.attr(k, "Type")?, target: target_path(part, &doc.attr(k, "Target")?) }))
        .collect()
}

// ---- Reading ---------------------------------------------------------------------------

/// An object in a file's drawing part.
struct FileObject {
    chart: Chart,
    /// The chart part and the drawing's relationship id for it, for charts.
    part: Option<String>,
    rid: Option<String>,
    /// The anchor element (or `mc:AlternateContent` wrapping it) in the drawing XML.
    node: usize,
}

/// A sheet's drawing part as the file has it.
struct FileDrawing {
    sheet_path: String,
    path: String,
    /// The sheet's relationship id for it.
    rid: String,
    xml: String,
    objects: Vec<FileObject>,
    /// The highest `cNvPr id` in use, so new objects get fresh ones.
    max_id: u32,
}

impl FileDrawing {
    fn doc(&self) -> Doc<'_> {
        Doc::parse(&self.xml).expect("parsed when read")
    }
}

/// The drawing of a sheet part, if it has one.
fn file_drawing(read: &dyn Fn(&str) -> Option<Vec<u8>>, sheet: u32, sheet_path: &str, sheet_xml: &str) -> Result<Option<FileDrawing>, String> {
    let (els, _) = tail_elements(sheet_xml)?;
    let Some(el) = els.iter().find(|e| e.name == "drawing") else { return Ok(None) };
    let tag = &sheet_xml[el.start..el.end];
    let mut r = Reader::from_str(tag);
    let rid = match r.read_event() {
        Ok(Event::Start(e)) | Ok(Event::Empty(e)) => attr(&e, "id"),
        _ => None,
    };
    let Some(rid) = rid else { return Ok(None) };
    let rels = rels_of(read, sheet_path);
    let Some(rel) = rels.iter().find(|r| r.id == rid && r.kind.ends_with("/drawing")) else { return Ok(None) };
    let Some(bytes) = read(&rel.target) else { return Ok(None) };
    let xml = String::from_utf8(bytes).map_err(|_| "a drawing part isn't UTF-8")?;
    let doc = Doc::parse(&xml)?;
    let drels = rels_of(read, &rel.target);
    let root = doc.kids(0).find(|&k| doc.nodes[k].name == "wsDr").ok_or("a drawing part without wsDr")?;
    let mut objects = Vec::new();
    for (index, node) in doc.kids(root).enumerate() {
        let name = doc.nodes[node].name.as_str();
        let anchor_node = if name.ends_with("Anchor") {
            node
        } else if name == "AlternateContent" {
            // Excel wraps newer objects (chartex charts, 3-D models) in a choice
            // with a fallback; the first anchor inside says where it sits.
            match doc.all(node, "twoCellAnchor").into_iter().chain(doc.all(node, "oneCellAnchor")).chain(doc.all(node, "absoluteAnchor")).next() {
                Some(a) => a,
                None => continue,
            }
        } else {
            continue;
        };
        let Some(anchor) = read_anchor(&doc, anchor_node) else { continue };
        let obj_name = doc.all(anchor_node, "cNvPr").first().and_then(|&k| doc.attr(k, "name")).unwrap_or_default();
        let mut part = None;
        let mut rid = None;
        let mut body = Body::Opaque { label: object_label(&doc, anchor_node, name == "AlternateContent") };
        if name != "AlternateContent" {
            if let Some(c) = doc.all(anchor_node, "chart").into_iter().next() {
                if let Some(id) = doc.attr(c, "id") {
                    if let Some(rel) = drels.iter().find(|r| r.id == id && r.kind.ends_with("/chart")) {
                        if let Some(data) = read(&rel.target).and_then(|b| String::from_utf8(b).ok()).and_then(|t| parse_chart(&t)) {
                            body = Body::Chart(data);
                        }
                        part = Some(rel.target.clone());
                        rid = Some(id);
                    }
                }
            }
        }
        let chart = Chart {
            id: format!("f{sheet}_{index}"),
            name: obj_name,
            anchor,
            body,
            source: Some(Source { drawing: rel.target.clone(), index: index as u32 }),
        };
        objects.push(FileObject { chart, part, rid, node });
    }
    let max_id = doc.all(root, "cNvPr").into_iter().filter_map(|k| doc.attr(k, "id")?.parse::<u32>().ok()).max().unwrap_or(1);
    Ok(Some(FileDrawing { sheet_path: sheet_path.to_string(), path: rel.target.clone(), rid, xml: xml.clone(), objects, max_id }))
}

fn object_label(doc: &Doc, anchor: usize, wrapped: bool) -> String {
    if wrapped {
        return "Object".into();
    }
    let kinds = [("graphicFrame", "Chart"), ("pic", "Picture"), ("sp", "Shape"), ("grpSp", "Group"), ("cxnSp", "Line"), ("contentPart", "Ink")];
    for k in doc.kids(anchor) {
        if let Some((_, label)) = kinds.iter().find(|(n, _)| *n == doc.nodes[k].name) {
            if *label == "Shape" && doc.child(k, "txBody").is_some() {
                return "Text box".into();
            }
            return label.to_string();
        }
    }
    "Object".into()
}

fn read_marker(doc: &Doc, i: usize) -> Option<Marker> {
    let n = |name: &str| -> Option<i64> { doc.child(i, name).and_then(|k| doc.text(k).trim().parse().ok()) };
    Some(Marker { col: n("col")?.max(0) as u32, col_off: n("colOff").unwrap_or(0), row: n("row")?.max(0) as u32, row_off: n("rowOff").unwrap_or(0) })
}

fn read_anchor(doc: &Doc, i: usize) -> Option<Anchor> {
    let ext = || -> Option<(i64, i64)> {
        let k = doc.child(i, "ext")?;
        Some((doc.attr(k, "cx")?.parse().ok()?, doc.attr(k, "cy")?.parse().ok()?))
    };
    match doc.nodes[i].name.as_str() {
        "twoCellAnchor" => Some(Anchor::Two {
            from: read_marker(doc, doc.child(i, "from")?)?,
            to: read_marker(doc, doc.child(i, "to")?)?,
            edit_as: doc.attr(i, "editAs").map(|v| match v.as_str() {
                "oneCell" => EditAs::OneCell,
                "absolute" => EditAs::Absolute,
                _ => EditAs::TwoCell,
            }),
        }),
        "oneCellAnchor" => {
            let (cx, cy) = ext()?;
            Some(Anchor::One { from: read_marker(doc, doc.child(i, "from")?)?, cx, cy })
        }
        "absoluteAnchor" => {
            let p = doc.child(i, "pos")?;
            let (cx, cy) = ext()?;
            Some(Anchor::Abs { x: doc.attr(p, "x")?.parse().ok()?, y: doc.attr(p, "y")?.parse().ok()?, cx, cy })
        }
        _ => None,
    }
}

/// The chart groups xlsx-base draws, by element name.
const GROUPS: [&str; 6] = ["barChart", "lineChart", "pieChart", "doughnutChart", "scatterChart", "areaChart"];

/// A chart part's contents, or None if xlsx-base doesn't draw this kind of chart
/// (3-D, radar, stock, bubble, surface, bar-of-pie, or several chart groups combined).
pub fn parse_chart(xml: &str) -> Option<ChartData> {
    let doc = Doc::parse(xml).ok()?;
    let space = doc.kids(0).find(|&k| doc.nodes[k].name == "chartSpace")?;
    let chart = doc.child(space, "chart")?;
    let plot = doc.child(chart, "plotArea")?;
    let groups: Vec<usize> = doc.kids(plot).filter(|&k| doc.nodes[k].name.ends_with("Chart")).collect();
    let [group] = groups[..] else { return None };
    let gname = doc.nodes[group].name.as_str();
    if !GROUPS.contains(&gname) {
        return None;
    }
    let grouping = match doc.val(group, "grouping").as_deref() {
        Some("stacked") => Grouping::Stacked,
        Some("percentStacked") => Grouping::Percent,
        _ => Grouping::Clustered,
    };
    let kind = match gname {
        "barChart" if doc.val(group, "barDir").as_deref() == Some("bar") => Kind::Bar,
        "barChart" => Kind::Column,
        "lineChart" => Kind::Line,
        "pieChart" => Kind::Pie,
        "doughnutChart" => Kind::Doughnut,
        "scatterChart" => Kind::Scatter,
        _ => Kind::Area,
    };
    let sers: Vec<usize> = doc.kids(group).filter(|&k| doc.nodes[k].name == "ser").collect();
    let (cat_tag, val_tag) = if kind == Kind::Scatter { ("xVal", "yVal") } else { ("cat", "val") };
    let series = sers
        .iter()
        .map(|&s| Series {
            name: doc.child(s, "tx").and_then(|k| read_data(&doc, k)),
            cat: doc.child(s, cat_tag).and_then(|k| read_data(&doc, k)),
            val: doc.child(s, val_tag).and_then(|k| read_data(&doc, k)),
        })
        .collect();
    // Lines have markers unless every series turns them off.
    let markers = kind == Kind::Line
        && if sers.is_empty() {
            doc.val(group, "marker").as_deref() != Some("0")
        } else {
            sers.iter().any(|&s| doc.child(s, "marker").and_then(|m| doc.val(m, "symbol")).as_deref() != Some("none"))
        };
    let (cat_ax, val_ax) = axes(&doc, plot, kind);
    Some(ChartData {
        kind,
        grouping,
        markers,
        title: doc.child(chart, "title").and_then(|t| title_text(&doc, t)),
        auto_title: doc.val(chart, "autoTitleDeleted").as_deref() != Some("1"),
        legend: doc.child(chart, "legend").map(|l| doc.val(l, "legendPos").and_then(|p| LegendPos::parse(&p)).unwrap_or(LegendPos::Right)),
        cat_title: cat_ax.and_then(|a| doc.child(a, "title")).and_then(|t| title_text(&doc, t)),
        val_title: val_ax.and_then(|a| doc.child(a, "title")).and_then(|t| title_text(&doc, t)),
        series,
    })
}

/// The category (or x) axis and the value (or y) axis.
fn axes(doc: &Doc, plot: usize, kind: Kind) -> (Option<usize>, Option<usize>) {
    let named = |n: &'static str| doc.kids(plot).filter(move |&k| doc.nodes[k].name == n);
    if kind == Kind::Scatter {
        let vals: Vec<usize> = named("valAx").collect();
        let horizontal = |&k: &usize| matches!(doc.val(k, "axPos").as_deref(), Some("b" | "t"));
        let xa = vals.iter().copied().find(horizontal).or(vals.first().copied());
        let ya = vals.iter().copied().find(|k| Some(*k) != xa);
        return (xa, ya);
    }
    (named("catAx").chain(named("dateAx")).next(), named("valAx").next())
}

/// A title's text: rich text runs (paragraphs on their own lines), or a cell's cached text.
fn title_text(doc: &Doc, title: usize) -> Option<String> {
    let tx = doc.child(title, "tx")?;
    if let Some(rich) = doc.child(tx, "rich") {
        let paras: Vec<String> = doc.all(rich, "p").into_iter().map(|p| doc.all(p, "t").into_iter().map(|t| doc.text(t)).collect()).collect();
        return Some(paras.join("\n"));
    }
    let d = read_data(doc, tx)?;
    Some(d.cache.iter().filter_map(|p| if let Pt::Str(s) = p { Some(s.clone()) } else { None }).collect::<Vec<_>>().join(" "))
}

/// A series' `tx`, `cat`, `val`, `xVal` or `yVal`.
fn read_data(doc: &Doc, i: usize) -> Option<Data> {
    if let Some(v) = doc.child(i, "v") {
        return Some(Data { cache: vec![Pt::Str(doc.text(v))], ..Data::default() });
    }
    let (k, src) = doc.kids(i).find_map(|k| {
        let n = doc.nodes[k].name.as_str();
        ["strRef", "numRef", "multiLvlStrRef", "strLit", "numLit"].contains(&n).then_some((k, n.to_string()))
    })?;
    let f = doc.child(k, "f").map(|f| doc.text(f));
    let num = src.starts_with("num");
    let multi = src == "multiLvlStrRef";
    let cache_node = match src.as_str() {
        "strRef" => doc.child(k, "strCache"),
        "numRef" => doc.child(k, "numCache"),
        // Multi-level categories: the innermost level is what labels each point.
        "multiLvlStrRef" => doc.child(k, "multiLvlStrCache").and_then(|c| doc.child(c, "lvl")),
        _ => Some(k),
    };
    let mut cache = Vec::new();
    let mut fmt = None;
    if let Some(c) = cache_node {
        let count: usize = doc.val(c, "ptCount").and_then(|n| n.parse().ok()).unwrap_or(0).min(100_000);
        cache = vec![Pt::None; count];
        fmt = doc.child(c, "formatCode").map(|n| doc.text(n));
        for p in doc.kids(c).filter(|&p| doc.nodes[p].name == "pt") {
            let Some(idx) = doc.attr(p, "idx").and_then(|n| n.parse::<usize>().ok()) else { continue };
            let text = doc.child(p, "v").map(|v| doc.text(v)).unwrap_or_default();
            let pt = match text.trim().parse::<f64>() {
                Ok(n) if num => Pt::Num(n),
                _ => Pt::Str(text),
            };
            if idx >= cache.len() && idx < 100_000 {
                cache.resize(idx + 1, Pt::None);
            }
            if let Some(slot) = cache.get_mut(idx) {
                *slot = pt;
            }
        }
    }
    Some(Data { f, cache, num, fmt, multi })
}

/// The objects on a sheet part, for import. A drawing xlsx-base can't read is
/// skipped rather than failing the whole file (export keeps it as it was).
pub fn sheet_objects(zip: &Zip, sheet: u32, sheet_path: &str, sheet_xml: &[u8]) -> Vec<Chart> {
    let read = |p: &str| if zip.has(p) { zip.read(p).ok() } else { None };
    let Ok(text) = std::str::from_utf8(sheet_xml) else { return Vec::new() };
    match file_drawing(&read, sheet, sheet_path, text) {
        Ok(Some(d)) => d.objects.into_iter().map(|o| o.chart).collect(),
        _ => Vec::new(),
    }
}

// ---- Writing new XML ------------------------------------------------------------------

/// A series part's values as Excel caches them: numbers (with a format code)
/// or text, one per cell, gaps left out.
enum Cache {
    Num(String, Vec<Option<f64>>),
    Str(Vec<Option<String>>),
}

fn cache_of(d: &Data, wb: &Workbook, as_values: bool) -> Cache {
    let resolves = d.f.as_deref().is_some_and(|f| cells_of(f, wb).is_some());
    let numeric = if as_values {
        true
    } else if resolves {
        !d.multi && numeric_cells(d, wb).is_some_and(|(n, _)| n)
    } else {
        d.num && !d.multi
    };
    if numeric {
        let fmt = if resolves {
            let cells = cells_of(d.f.as_deref().unwrap_or_default(), wb).unwrap_or_default();
            cells.first().map(|&(s, r, c)| wb.format_code(s, r, c).to_string()).unwrap_or_else(|| "General".into())
        } else {
            d.fmt.clone().unwrap_or_else(|| "General".into())
        };
        let vals = values(d, wb).into_iter().map(|p| if let Pt::Num(n) = p { Some(n) } else { None }).collect();
        Cache::Num(fmt, vals)
    } else {
        let t = texts(d, wb).into_iter().map(|t| (!t.is_empty()).then_some(t)).collect();
        Cache::Str(t)
    }
}

fn cache_xml(c: &Cache, tag: &str) -> String {
    match c {
        Cache::Num(fmt, vals) => {
            let pts: String = vals.iter().enumerate().filter_map(|(i, v)| v.map(|v| format!("<c:pt idx=\"{i}\"><c:v>{}</c:v></c:pt>", num(v)))).collect();
            format!("<c:{tag}><c:formatCode>{}</c:formatCode><c:ptCount val=\"{}\"/>{pts}</c:{tag}>", x(fmt), vals.len())
        }
        Cache::Str(vals) => {
            let pts: String = vals.iter().enumerate().filter_map(|(i, v)| v.as_ref().map(|v| format!("<c:pt idx=\"{i}\"><c:v>{}</c:v></c:pt>", x(v)))).collect();
            format!("<c:{tag}><c:ptCount val=\"{}\"/>{pts}</c:{tag}>", vals.len())
        }
    }
}

/// `<c:tx>`, `<c:cat>`, `<c:val>`, `<c:xVal>` or `<c:yVal>` for a series part,
/// with its cache filled from the cells (so other apps show it without recalculating).
fn data_xml(tag: &str, d: &Data, wb: &Workbook) -> String {
    if tag == "tx" {
        let name = texts(d, wb).join(" ");
        return match &d.f {
            Some(f) => format!("<c:tx><c:strRef><c:f>{}</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>{}</c:v></c:pt></c:strCache></c:strRef></c:tx>", x(f), x(&name)),
            None => format!("<c:tx><c:v>{}</c:v></c:tx>", x(&name)),
        };
    }
    let cache = cache_of(d, wb, matches!(tag, "val" | "yVal"));
    let inner = match (&d.f, &cache) {
        (Some(f), Cache::Num(..)) => format!("<c:numRef><c:f>{}</c:f>{}</c:numRef>", x(f), cache_xml(&cache, "numCache")),
        (Some(f), Cache::Str(_)) => format!("<c:strRef><c:f>{}</c:f>{}</c:strRef>", x(f), cache_xml(&cache, "strCache")),
        (None, Cache::Num(..)) => cache_xml(&cache, "numLit"),
        (None, Cache::Str(_)) => cache_xml(&cache, "strLit"),
    };
    format!("<c:{tag}>{inner}</c:{tag}>")
}

fn rich(text: &str, vertical: bool) -> String {
    let body = if vertical { "<a:bodyPr rot=\"-5400000\" vert=\"horz\"/>" } else { "<a:bodyPr/>" };
    let paras: String = text.split('\n').map(|line| format!("<a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:rPr lang=\"en-US\"/><a:t>{}</a:t></a:r></a:p>", x(line))).collect();
    format!("<c:tx><c:rich>{body}<a:lstStyle/>{paras}</c:rich></c:tx>")
}

fn title_xml(text: &str, vertical: bool) -> String {
    format!("<c:title>{}<c:overlay val=\"0\"/></c:title>", rich(text, vertical))
}

fn legend_xml(pos: LegendPos) -> String {
    format!("<c:legend><c:legendPos val=\"{}\"/><c:overlay val=\"0\"/></c:legend>", pos.code())
}

const DLBLS: &str = "<c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"0\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>";
const AX_CAT: &str = "500000001";
const AX_VAL: &str = "500000002";

fn ser_xml(d: &ChartData, i: usize, s: &Series, wb: &Workbook) -> String {
    let mut o = format!("<c:ser><c:idx val=\"{i}\"/><c:order val=\"{i}\"/>");
    if let Some(n) = &s.name {
        o.push_str(&data_xml("tx", n, wb));
    }
    match d.kind {
        // Markers only, as Excel's default scatter chart: the connecting line is turned off.
        Kind::Scatter => o.push_str("<c:spPr><a:ln w=\"19050\" cap=\"rnd\"><a:noFill/><a:round/></a:ln></c:spPr><c:marker><c:symbol val=\"circle\"/><c:size val=\"5\"/></c:marker>"),
        Kind::Line if !d.markers => o.push_str("<c:marker><c:symbol val=\"none\"/></c:marker>"),
        Kind::Column | Kind::Bar => o.push_str("<c:invertIfNegative val=\"0\"/>"),
        _ => {}
    }
    let (cat, val) = if d.kind == Kind::Scatter { ("xVal", "yVal") } else { ("cat", "val") };
    if let Some(c) = &s.cat {
        o.push_str(&data_xml(cat, c, wb));
    }
    if let Some(v) = &s.val {
        o.push_str(&data_xml(val, v, wb));
    }
    if matches!(d.kind, Kind::Line | Kind::Scatter) {
        o.push_str("<c:smooth val=\"0\"/>");
    }
    o.push_str("</c:ser>");
    o
}

fn grouping_attr(g: Grouping, bars: bool) -> &'static str {
    match (g, bars) {
        (Grouping::Stacked, _) => "stacked",
        (Grouping::Percent, _) => "percentStacked",
        (Grouping::Clustered, true) => "clustered",
        (Grouping::Clustered, false) => "standard",
    }
}

fn axis_xml(tag: &str, id: &str, cross: &str, pos: &str, title: Option<&str>, gridlines: bool, tail: &str) -> String {
    let vertical = matches!(pos, "l" | "r");
    format!(
        "<c:{tag}><c:axId val=\"{id}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"{pos}\"/>{}{}<c:numFmt formatCode=\"General\" sourceLinked=\"1\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"{cross}\"/><c:crosses val=\"autoZero\"/>{tail}</c:{tag}>",
        if gridlines { "<c:majorGridlines/>" } else { "" },
        title.map(|t| title_xml(t, vertical)).unwrap_or_default(),
    )
}

/// `<c:plotArea>` for a chart: its one chart group and, except for pies, two axes.
fn plot_area_xml(d: &ChartData, wb: &Workbook) -> String {
    let sers: String = d.series.iter().enumerate().map(|(i, s)| ser_xml(d, i, s, wb)).collect();
    let axids = format!("<c:axId val=\"{AX_CAT}\"/><c:axId val=\"{AX_VAL}\"/>");
    let group = match d.kind {
        Kind::Column | Kind::Bar => {
            let dir = if d.kind == Kind::Bar { "bar" } else { "col" };
            // Excel's defaults: clustered bars a little apart, stacked ones overlapping fully.
            let (gap, overlap) = if d.grouping == Grouping::Clustered { (219, -27) } else { (150, 100) };
            format!(
                "<c:barChart><c:barDir val=\"{dir}\"/><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>{sers}{DLBLS}<c:gapWidth val=\"{gap}\"/><c:overlap val=\"{overlap}\"/>{axids}</c:barChart>",
                grouping_attr(d.grouping, true)
            )
        }
        Kind::Line => format!(
            "<c:lineChart><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>{sers}{DLBLS}<c:marker val=\"1\"/>{axids}</c:lineChart>",
            grouping_attr(d.grouping, false)
        ),
        Kind::Area => format!("<c:areaChart><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>{sers}{DLBLS}{axids}</c:areaChart>", grouping_attr(d.grouping, false)),
        Kind::Pie => format!("<c:pieChart><c:varyColors val=\"1\"/>{sers}{DLBLS}<c:firstSliceAng val=\"0\"/></c:pieChart>"),
        Kind::Doughnut => format!("<c:doughnutChart><c:varyColors val=\"1\"/>{sers}{DLBLS}<c:firstSliceAng val=\"0\"/><c:holeSize val=\"75\"/></c:doughnutChart>"),
        Kind::Scatter => format!("<c:scatterChart><c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"0\"/>{sers}{DLBLS}{axids}</c:scatterChart>"),
    };
    let between = if matches!(d.kind, Kind::Area | Kind::Scatter) { "midCat" } else { "between" };
    let (cat_pos, val_pos) = if d.kind == Kind::Bar { ("l", "b") } else { ("b", "l") };
    let axes = match d.kind {
        Kind::Pie | Kind::Doughnut => String::new(),
        Kind::Scatter => axis_xml("valAx", AX_CAT, AX_VAL, "b", d.cat_title.as_deref(), false, &format!("<c:crossBetween val=\"{between}\"/>"))
            + &axis_xml("valAx", AX_VAL, AX_CAT, "l", d.val_title.as_deref(), true, &format!("<c:crossBetween val=\"{between}\"/>")),
        _ => {
            axis_xml("catAx", AX_CAT, AX_VAL, cat_pos, d.cat_title.as_deref(), false, "<c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"0\"/>")
                + &axis_xml("valAx", AX_VAL, AX_CAT, val_pos, d.val_title.as_deref(), true, &format!("<c:crossBetween val=\"{between}\"/>"))
        }
    };
    format!("<c:plotArea><c:layout/>{group}{axes}</c:plotArea>")
}

/// A whole chart part, as Excel writes a new chart (less its theme styling,
/// which Excel fills in from the workbook's theme).
pub fn chart_part(d: &ChartData, wb: &Workbook) -> String {
    let title = d.title.as_deref().map(|t| title_xml(t, false)).unwrap_or_default();
    let deleted = if d.title.is_none() && !d.auto_title { "1" } else { "0" };
    let legend = d.legend.map(legend_xml).unwrap_or_default();
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<c:chartSpace xmlns:c=\"{C_NS}\" xmlns:a=\"{A_NS}\" xmlns:r=\"{R_NS}\"><c:date1904 val=\"0\"/><c:lang val=\"en-US\"/><c:roundedCorners val=\"0\"/><c:chart>{title}<c:autoTitleDeleted val=\"{deleted}\"/>{}{legend}<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart><c:printSettings><c:headerFooter/><c:pageMargins b=\"0.75\" l=\"0.7\" r=\"0.7\" t=\"0.75\" header=\"0.3\" footer=\"0.3\"/><c:pageSetup/></c:printSettings></c:chartSpace>",
        plot_area_xml(d, wb)
    )
}

fn marker_xml(p: &str, tag: &str, m: &Marker) -> String {
    format!(
        "<{p}{tag}><{p}col>{}</{p}col><{p}colOff>{}</{p}colOff><{p}row>{}</{p}row><{p}rowOff>{}</{p}rowOff></{p}{tag}>",
        m.col, m.col_off, m.row, m.row_off
    )
}

/// A new chart's anchor in a drawing. `ns` declares the namespaces on the
/// anchor itself when the drawing uses other prefixes.
fn new_anchor_xml(a: &Anchor, id: u32, name: &str, rid: &str, ns: bool) -> String {
    let frame = format!(
        "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{id}\" name=\"{}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"{C_NS}\"><c:chart xmlns:c=\"{C_NS}\" xmlns:r=\"{R_NS}\" r:id=\"{rid}\"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/>",
        x(name)
    );
    let decl = if ns { format!(" xmlns:xdr=\"{XDR_NS}\" xmlns:a=\"{A_NS}\"") } else { String::new() };
    match a {
        Anchor::Two { from, to, edit_as } => {
            let edit = match edit_as {
                Some(EditAs::OneCell) => " editAs=\"oneCell\"",
                Some(EditAs::Absolute) => " editAs=\"absolute\"",
                _ => "",
            };
            format!("<xdr:twoCellAnchor{decl}{edit}>{}{}{frame}</xdr:twoCellAnchor>", marker_xml("xdr:", "from", from), marker_xml("xdr:", "to", to))
        }
        Anchor::One { from, cx, cy } => format!("<xdr:oneCellAnchor{decl}>{}<xdr:ext cx=\"{cx}\" cy=\"{cy}\"/>{frame}</xdr:oneCellAnchor>", marker_xml("xdr:", "from", from)),
        Anchor::Abs { x: px, y, cx, cy } => format!("<xdr:absoluteAnchor{decl}><xdr:pos x=\"{px}\" y=\"{y}\"/><xdr:ext cx=\"{cx}\" cy=\"{cy}\"/>{frame}</xdr:absoluteAnchor>"),
    }
}

/// Set an attribute in a start tag.
fn set_attr(tag: &str, name: &str, value: &str) -> String {
    let close = tag.find('>').unwrap_or(tag.len());
    let head = &tag[..close];
    let needle = format!(" {name}=\"");
    if let Some(i) = head.find(&needle) {
        let vs = i + needle.len();
        let ve = vs + head[vs..].find('"').unwrap_or(0);
        return format!("{}{}{}", &tag[..vs], value, &tag[ve..]);
    }
    let at = if head.ends_with('/') { close - 1 } else { close };
    format!("{} {name}=\"{value}\"{}", &tag[..at], &tag[at..])
}

/// Edits that move an object's anchor in the file's drawing XML to `a`,
/// leaving the rest of the object's XML alone. None if the anchor kinds differ.
fn anchor_edits(doc: &Doc, node: usize, a: &Anchor) -> Option<Vec<Edit>> {
    let anchors: Vec<usize> = if doc.nodes[node].name.ends_with("Anchor") {
        vec![node]
    } else {
        ["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"].iter().flat_map(|n| doc.all(node, n)).collect()
    };
    let mut edits = Vec::new();
    for k in anchors {
        let p = doc.prefix(k).to_string();
        let marker = |tag: &str, m: &Marker| -> Option<Edit> {
            let c = doc.child(k, tag)?;
            Some((doc.nodes[c].start, doc.nodes[c].end, marker_xml(&p, tag, m)))
        };
        let ext = |cx: i64, cy: i64| -> Option<Edit> {
            let c = doc.child(k, "ext")?;
            let n = &doc.nodes[c];
            let tag = set_attr(&set_attr(&doc.xml[n.start..n.inner], "cx", &cx.to_string()), "cy", &cy.to_string());
            Some((n.start, n.inner, tag))
        };
        match (doc.nodes[k].name.as_str(), a) {
            ("twoCellAnchor", Anchor::Two { from, to, .. }) => {
                edits.push(marker("from", from)?);
                edits.push(marker("to", to)?);
            }
            ("oneCellAnchor", Anchor::One { from, cx, cy }) => {
                edits.push(marker("from", from)?);
                edits.push(ext(*cx, *cy)?);
            }
            ("absoluteAnchor", Anchor::Abs { x: px, y, cx, cy }) => {
                let c = doc.child(k, "pos")?;
                let n = &doc.nodes[c];
                let tag = set_attr(&set_attr(&doc.xml[n.start..n.inner], "x", &px.to_string()), "y", &y.to_string());
                edits.push((n.start, n.inner, tag));
                edits.push(ext(*cx, *cy)?);
            }
            _ => return None,
        }
    }
    Some(edits)
}

// ---- Patching a file's chart part ----------------------------------------------------------

const CHART_ORDER: [&str; 13] =
    ["title", "autoTitleDeleted", "pivotFmts", "view3D", "floor", "sideWall", "backWall", "plotArea", "legend", "plotVisOnly", "dispBlanksAs", "showDLblsOverMax", "extLst"];
const TITLE_ORDER: [&str; 6] = ["tx", "layout", "overlay", "spPr", "txPr", "extLst"];
const LEGEND_ORDER: [&str; 7] = ["legendPos", "legendEntry", "layout", "overlay", "spPr", "txPr", "extLst"];
/// Every series type's children in one consistent order (bar, line, pie, scatter and area series).
const SER_ORDER: [&str; 21] = [
    "idx", "order", "tx", "spPr", "explosion", "invertIfNegative", "pictureOptions", "marker", "dPt", "dLbls", "trendline", "errBars", "cat", "val",
    "xVal", "yVal", "shape", "smooth", "bubbleSize", "bubble3D", "extLst",
];
/// Category, date and value axes' children in one consistent order.
const AX_ORDER: [&str; 30] = [
    "axId", "scaling", "delete", "axPos", "majorGridlines", "minorGridlines", "title", "numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr",
    "txPr", "crossAx", "crosses", "crossesAt", "crossBetween", "auto", "lblAlgn", "lblOffset", "baseTimeUnit", "majorUnit", "majorTimeUnit",
    "minorUnit", "minorTimeUnit", "tickLblSkip", "tickMarkSkip", "noMultiLvlLbl", "dispUnits", "extLst",
];

/// Whether two series parts name the same data (literal data compared by value).
fn same_data(a: &Option<Data>, b: &Option<Data>) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => a.f == b.f && a.multi == b.multi && (a.f.is_some() || a.cache == b.cache),
        _ => false,
    }
}

/// What a series part shows now, for telling whether its data changed.
fn shown(d: &Option<Data>, wb: &Workbook) -> Option<(Vec<String>, Vec<Pt>)> {
    d.as_ref().map(|d| (texts(d, wb), values(d, wb)))
}

/// The chart part with `now`'s edits made to the file's XML (whose contents
/// are `file`). `file_wb` is the file's own workbook, to tell whether a
/// series' cells changed: only then is its cache rewritten. None means
/// patching isn't possible; the caller writes the whole part anew.
fn patch_chart(xml: &str, file: &ChartData, now: &ChartData, wb: &Workbook, file_wb: &Workbook) -> Option<String> {
    let doc = Doc::parse(xml).ok()?;
    let space = doc.kids(0).find(|&k| doc.nodes[k].name == "chartSpace")?;
    // Generated fragments use the c: and a: prefixes; a part written otherwise is rewritten whole.
    let head = &xml[doc.nodes[space].start..doc.nodes[space].inner];
    if doc.nodes[space].qname != "c:chartSpace" || !head.contains(&format!("xmlns:a=\"{A_NS}\"")) {
        return None;
    }
    let chart = doc.child(space, "chart")?;
    let plot = doc.child(chart, "plotArea")?;
    let mut edits: Vec<Edit> = Vec::new();

    if file.title != now.title || file.auto_title != now.auto_title {
        match (&now.title, doc.child(chart, "title")) {
            // Keep the title's formatting: replace only its text.
            (Some(t), Some(node)) => edits.push(doc.put_child(node, "tx", &rich(t, false), &TITLE_ORDER)?),
            (Some(t), None) => edits.push(doc.put_child(chart, "title", &title_xml(t, false), &CHART_ORDER)?),
            (None, _) => edits.push(doc.put_child(chart, "title", "", &CHART_ORDER)?),
        }
        let deleted = if now.title.is_none() && !now.auto_title { "1" } else { "0" };
        edits.push(doc.put_child(chart, "autoTitleDeleted", &format!("<c:autoTitleDeleted val=\"{deleted}\"/>"), &CHART_ORDER)?);
    }
    if file.legend != now.legend {
        match (now.legend, doc.child(chart, "legend")) {
            (Some(p), Some(node)) => edits.push(doc.put_child(node, "legendPos", &format!("<c:legendPos val=\"{}\"/>", p.code()), &LEGEND_ORDER)?),
            (Some(p), None) => edits.push(doc.put_child(chart, "legend", &legend_xml(p), &CHART_ORDER)?),
            (None, _) => edits.push(doc.put_child(chart, "legend", "", &CHART_ORDER)?),
        }
    }

    let reshaped = file.kind != now.kind || file.grouping != now.grouping || file.markers != now.markers || file.series.len() != now.series.len();
    if reshaped {
        edits.push((doc.nodes[plot].start, doc.nodes[plot].end, plot_area_xml(now, wb)));
        return Some(splice(xml, edits));
    }
    let group = doc.kids(plot).find(|&k| GROUPS.contains(&doc.nodes[k].name.as_str()))?;
    let sers: Vec<usize> = doc.kids(group).filter(|&k| doc.nodes[k].name == "ser").collect();
    let (cat_tag, val_tag) = if now.kind == Kind::Scatter { ("xVal", "yVal") } else { ("cat", "val") };
    for (i, (a, b)) in file.series.iter().zip(&now.series).enumerate() {
        let ser = *sers.get(i)?;
        for (tag, fa, fb) in [("tx", &a.name, &b.name), (cat_tag, &a.cat, &b.cat), (val_tag, &a.val, &b.val)] {
            let changed = !same_data(fa, fb) || shown(fa, file_wb) != shown(fb, wb);
            if changed {
                let xml = fb.as_ref().map(|d| data_xml(tag, d, wb)).unwrap_or_default();
                edits.push(doc.put_child(ser, tag, &xml, &SER_ORDER)?);
            }
        }
    }
    let (cat_ax, val_ax) = axes(&doc, plot, now.kind);
    let vertical_cat = now.kind == Kind::Bar;
    for (axis, ta, tb, vertical) in [(cat_ax, &file.cat_title, &now.cat_title, vertical_cat), (val_ax, &file.val_title, &now.val_title, !vertical_cat)] {
        if ta != tb {
            let xml = tb.as_deref().map(|t| title_xml(t, vertical)).unwrap_or_default();
            edits.push(doc.put_child(axis?, "title", &xml, &AX_ORDER)?);
        }
    }
    Some(splice(xml, edits))
}

/// Whether a chart's definition (not its cached values) differs.
fn same_definition(a: &ChartData, b: &ChartData) -> bool {
    a.kind == b.kind
        && a.grouping == b.grouping
        && a.markers == b.markers
        && a.title == b.title
        && a.auto_title == b.auto_title
        && a.legend == b.legend
        && a.cat_title == b.cat_title
        && a.val_title == b.val_title
        && a.series.len() == b.series.len()
        && a.series.iter().zip(&b.series).all(|(x, y)| same_data(&x.name, &y.name) && same_data(&x.cat, &y.cat) && same_data(&x.val, &y.val))
}

// ---- Export -------------------------------------------------------------------------------

/// The drawings of a file's worksheets, read once per export.
pub(crate) struct FileCharts {
    by_sheet: HashMap<u32, FileDrawing>,
}

impl FileCharts {
    /// `sheets`: the file's worksheets as (sheet id, part path).
    pub(crate) fn read(zip: &Zip, sheets: &[(u32, String)]) -> Result<FileCharts, String> {
        let read = |p: &str| if zip.has(p) { zip.read(p).ok() } else { None };
        let mut by_sheet = HashMap::new();
        for (id, path) in sheets {
            let xml = String::from_utf8(zip.read(path)?).map_err(|_| "a sheet isn't UTF-8")?;
            if let Some(d) = file_drawing(&read, *id, path, &xml)? {
                by_sheet.insert(*id, d);
            }
        }
        Ok(FileCharts { by_sheet })
    }

    /// Whether any drawing holds a chart (export then needs the file's values to compare).
    pub(crate) fn has_charts(&self) -> bool {
        self.by_sheet.values().any(|d| d.objects.iter().any(|o| matches!(o.chart.body, Body::Chart(_))))
    }
}

/// The folder a sheet's part lives under (`xl` for `xl/worksheets/sheet1.xml`).
fn package_dir(sheet_path: &str) -> String {
    let dir = sheet_path.rsplit_once('/').map(|(d, _)| d).unwrap_or("");
    dir.rsplit_once('/').map(|(d, _)| d.to_string()).unwrap_or_default()
}

fn in_dir(dir: &str, rest: &str) -> String {
    if dir.is_empty() {
        rest.to_string()
    } else {
        format!("{dir}/{rest}")
    }
}

/// Drop a chart part and the style and colour parts only it uses.
fn drop_chart(pe: &mut PackageEdit, part: &str) -> Result<(), String> {
    let read = |p: &str| if pe.exists(p) { pe.read(p).ok() } else { None };
    let owned: Vec<String> =
        rels_of(&read, part).into_iter().filter(|r| r.kind.ends_with("/chartStyle") || r.kind.ends_with("/chartColorStyle")).map(|r| r.target).collect();
    for p in owned {
        if pe.exists(&p) {
            pe.drop(&p)?;
        }
    }
    if pe.exists(part) {
        pe.drop(part)?;
    }
    Ok(())
}

/// Bring the package's drawings and charts in line with the workbook.
/// `sheets` are the workbook's sheets with their parts (already in `pe`,
/// possibly rewritten); `file_wb` is the file's own workbook (for telling
/// whether a chart's data changed), when the file has charts.
///
/// `fix` rewrites a series formula of a chart on a given sheet for the inserts,
/// deletes and sheet renames since the file was opened: charts xlsx-base keeps
/// without modelling (radar, combination, 3-D…) still name cells, and a
/// formula left naming a renamed sheet makes Excel refuse the whole file.
pub(crate) fn sync(
    pe: &mut PackageEdit,
    file: &FileCharts,
    sheets: &[(u32, String)],
    wb: &Workbook,
    file_wb: Option<&Workbook>,
    fix: &dyn Fn(u32, &str) -> String,
) -> Result<(), String> {
    let kept: HashSet<u32> = sheets.iter().map(|s| s.0).collect();
    // Drawings of deleted sheets go with them (the sheet part and its relationships are dropped already).
    let mut gone: Vec<&u32> = file.by_sheet.keys().filter(|id| !kept.contains(id)).collect();
    gone.sort();
    for id in gone {
        let d = &file.by_sheet[id];
        for o in &d.objects {
            if let Some(p) = &o.part {
                drop_chart(pe, p)?;
            }
        }
        if pe.exists(&d.path) {
            pe.drop(&d.path)?;
        }
    }
    for (id, sheet_path) in sheets {
        let mine: Vec<&Chart> = wb.charts().on(*id).collect();
        match file.by_sheet.get(id) {
            Some(d) => sync_drawing(pe, d, *id, &mine, wb, file_wb, fix)?,
            None => {
                let new: Vec<&Chart> = mine.into_iter().filter(|c| matches!(c.body, Body::Chart(_))).collect();
                if new.is_empty() {
                    continue;
                }
                let path = pe.free_name(&in_dir(&package_dir(sheet_path), "drawings/drawing{}.xml"));
                let mut anchors = String::new();
                for (n, c) in new.iter().enumerate() {
                    anchors.push_str(&add_chart_part(pe, &path, c, n as u32 + 2, wb, false)?);
                }
                let xml = format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<xdr:wsDr xmlns:xdr=\"{XDR_NS}\" xmlns:a=\"{A_NS}\">{anchors}</xdr:wsDr>");
                pe.add(&path, DRAWING_TYPE, xml.into_bytes())?;
                let rid = pe.relate(sheet_path, "/drawing", &path)?;
                let sheet_xml = String::from_utf8(pe.read(sheet_path)?).map_err(|_| "a sheet isn't UTF-8")?;
                let (_, prefix) = tail_elements(&sheet_xml)?;
                let decl = if sheet_xml.contains(&format!("xmlns:r=\"{R_NS}\"")) { String::new() } else { format!(" xmlns:r=\"{R_NS}\"") };
                let el = format!("<{prefix}drawing{decl} r:id=\"{rid}\"/>");
                pe.replace(sheet_path, put_tail_element(&sheet_xml, "drawing", &el)?.into_bytes());
            }
        }
    }
    Ok(())
}

/// Write a new chart's part, related from `drawing`; returns its anchor XML.
fn add_chart_part(pe: &mut PackageEdit, drawing: &str, c: &Chart, nv_id: u32, wb: &Workbook, ns: bool) -> Result<String, String> {
    let Body::Chart(data) = &c.body else { return Ok(String::new()) };
    let part = pe.free_name(&in_dir(&package_dir(drawing), "charts/chart{}.xml"));
    pe.add(&part, CHART_TYPE, chart_part(data, wb).into_bytes())?;
    let rid = pe.relate(drawing, "/chart", &part)?;
    let name = if c.name.is_empty() { format!("Chart {}", nv_id - 1) } else { c.name.clone() };
    Ok(new_anchor_xml(&c.anchor, nv_id, &name, &rid, ns))
}

fn sync_drawing(
    pe: &mut PackageEdit,
    d: &FileDrawing,
    sheet: u32,
    mine: &[&Chart],
    wb: &Workbook,
    file_wb: Option<&Workbook>,
    fix: &dyn Fn(u32, &str) -> String,
) -> Result<(), String> {
    // Charts kept as they were still have series formulas to move.
    for o in &d.objects {
        if let (Body::Opaque { .. }, Some(part)) = (&o.chart.body, &o.part) {
            if pe.exists(part) {
                let xml = String::from_utf8(pe.read(part)?).map_err(|_| "a chart part isn't UTF-8")?;
                let out = fix_formulas(&xml, &|f| fix(sheet, f));
                if out != xml {
                    pe.replace(part, out.into_bytes());
                }
            }
        }
    }
    let doc = d.doc();
    let mut edits: Vec<Edit> = Vec::new();
    let mut used: HashSet<usize> = HashSet::new();
    let mut new: Vec<&Chart> = Vec::new();
    for c in mine {
        let found = c.source.as_ref().filter(|s| s.drawing == d.path).and_then(|s| d.objects.iter().position(|o| o.chart.source.as_ref().map(|x| x.index) == Some(s.index)));
        let Some(i) = found.filter(|i| !used.contains(i)) else {
            new.push(c);
            continue;
        };
        used.insert(i);
        let o = &d.objects[i];
        if o.chart.anchor != c.anchor {
            // An anchor that can't be patched in place (another kind) is left as the file has it.
            edits.extend(anchor_edits(&doc, o.node, &c.anchor).unwrap_or_default());
        }
        if let (Body::Chart(was), Body::Chart(now), Some(part)) = (&o.chart.body, &c.body, &o.part) {
            let fwb = file_wb.unwrap_or(wb);
            let data_changed = now.series.iter().zip(&was.series).any(|(a, b)| {
                [(&a.name, &b.name), (&a.cat, &b.cat), (&a.val, &b.val)].iter().any(|(x, y)| shown(x, wb) != shown(y, fwb))
            });
            if !same_definition(was, now) || data_changed {
                let xml = String::from_utf8(pe.read(part)?).map_err(|_| "a chart part isn't UTF-8")?;
                let out = patch_chart(&xml, was, now, wb, fwb).unwrap_or_else(|| chart_part(now, wb));
                pe.replace(part, out.into_bytes());
            }
        }
    }
    let root = doc.kids(0).find(|&k| doc.nodes[k].name == "wsDr").ok_or("a drawing part without wsDr")?;
    let removed: Vec<usize> = (0..d.objects.len()).filter(|i| !used.contains(i)).collect();
    let new: Vec<&Chart> = new.into_iter().filter(|c| matches!(c.body, Body::Chart(_))).collect();
    if removed.is_empty() && new.is_empty() && edits.is_empty() {
        return Ok(());
    }
    for &i in &removed {
        let o = &d.objects[i];
        edits.push((doc.nodes[o.node].start, doc.nodes[o.node].end, String::new()));
        if let (Some(part), Some(rid)) = (&o.part, &o.rid) {
            drop_chart(pe, part)?;
            pe.unrelate(&d.path, "Id", |v| v == rid)?;
        }
    }
    // Everything gone: the drawing goes too, with the sheet's link to it.
    let anchors_left = doc.kids(root).filter(|&k| {
        let n = doc.nodes[k].name.as_str();
        n.ends_with("Anchor") || n == "AlternateContent"
    });
    let removed_nodes: HashSet<usize> = removed.iter().map(|&i| d.objects[i].node).collect();
    if new.is_empty() && anchors_left.into_iter().all(|k| removed_nodes.contains(&k)) {
        pe.drop(&d.path)?;
        pe.unrelate(&d.sheet_path, "Id", |v| v == d.rid)?;
        let sheet_xml = String::from_utf8(pe.read(&d.sheet_path)?).map_err(|_| "a sheet isn't UTF-8")?;
        pe.replace(&d.sheet_path, put_tail_element(&sheet_xml, "drawing", "")?.into_bytes());
        return Ok(());
    }
    let ns = doc.nodes[root].qname != "xdr:wsDr" || !d.xml.contains(&format!("xmlns:a=\"{A_NS}\""));
    let mut appended = String::new();
    for (n, c) in new.iter().enumerate() {
        appended.push_str(&add_chart_part(pe, &d.path, c, d.max_id + 1 + n as u32, wb, ns)?);
    }
    if !appended.is_empty() {
        let close = doc.nodes[root].close;
        edits.push((close, close, appended));
    }
    pe.replace(&d.path, splice(&d.xml, edits).into_bytes());
    Ok(())
}
