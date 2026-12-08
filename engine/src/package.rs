//! Changing an Office package's parts on export: replacing, adding and dropping
//! parts, with their relationships and content types kept in step.
//!
//! A part in a package is only found through a relationship from another part
//! (`xl/_rels/workbook.xml.rels` names the sheets, a sheet's `.rels` names its
//! drawing, the drawing's names its charts…) and only read correctly with a
//! content type in `[Content_Types].xml`. Forgetting either makes Excel report
//! the file as damaged. So features that add parts (new sheets, charts, pivot
//! tables) go through `PackageEdit`, which keeps the three in step, reads each
//! bookkeeping part once, and writes back only the parts that changed. Every
//! other part is copied byte for byte.

use std::collections::{HashMap, HashSet};

use crate::xlsx::{resolve, rels_path};
use crate::xlsx_write::{insert_before_close, remove_elements};
use crate::zip::{Zip, ZipWriter};

/// Relationship types are this followed by `/worksheet`, `/drawing`, `/chart`…
pub const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT_TYPES: &str = "[Content_Types].xml";

/// Pending changes to a package. Paths are part names without a leading `/`,
/// as stored in the zip (case-insensitive lookups, as Office treats them).
pub struct PackageEdit<'z> {
    zip: &'z Zip<'z>,
    /// New contents for parts in the file, keyed by stored name.
    replaced: HashMap<String, Vec<u8>>,
    /// New parts, in the order they were added.
    added: Vec<(String, Vec<u8>)>,
    dropped: HashSet<String>,
    /// Edited `.rels` parts and the content types, as text until `finish`.
    rels: HashMap<String, String>,
    types: Option<String>,
    /// Relationship ids handed out so far, per `.rels` part.
    next_rel: HashMap<String, u32>,
}

impl<'z> PackageEdit<'z> {
    pub fn new(zip: &'z Zip<'z>) -> Self {
        Self { zip, replaced: HashMap::new(), added: Vec::new(), dropped: HashSet::new(), rels: HashMap::new(), types: None, next_rel: HashMap::new() }
    }

    fn stored(&self, path: &str) -> String {
        self.zip.name_of(path).unwrap_or(path).to_string()
    }

    fn added_index(&self, path: &str) -> Option<usize> {
        self.added.iter().position(|(p, _)| p.eq_ignore_ascii_case(path))
    }

    /// Whether the part exists, counting pending additions and drops.
    pub fn exists(&self, path: &str) -> bool {
        if self.added_index(path).is_some() || self.rels.contains_key(&path.to_ascii_lowercase()) {
            return true;
        }
        self.zip.has(path) && !self.dropped.contains(&self.stored(path))
    }

    /// The part's current contents, with pending changes.
    pub fn read(&self, path: &str) -> Result<Vec<u8>, String> {
        if let Some(text) = self.rels.get(&path.to_ascii_lowercase()) {
            return Ok(text.clone().into_bytes());
        }
        if let Some(i) = self.added_index(path) {
            return Ok(self.added[i].1.clone());
        }
        if let Some(b) = self.replaced.get(&self.stored(path)) {
            return Ok(b.clone());
        }
        if self.dropped.contains(&self.stored(path)) {
            return Err(format!("missing part {path}"));
        }
        self.zip.read(path)
    }

    /// The first name from `pattern` (with `{}` standing for 1, 2, 3…) that no
    /// part uses: `"xl/charts/chart{}.xml"` gives `xl/charts/chart3.xml` when
    /// charts 1 and 2 exist. Dropped parts' names aren't reused in the same export.
    pub fn free_name(&self, pattern: &str) -> String {
        (1..)
            .map(|n| pattern.replace("{}", &n.to_string()))
            .find(|p| !self.exists(p) && !self.zip.has(p))
            .expect("unbounded")
    }

    /// Replace a part's contents (one that exists in the file or was added).
    pub fn replace(&mut self, path: &str, data: Vec<u8>) {
        if let Some(i) = self.added_index(path) {
            self.added[i].1 = data;
        } else {
            let name = self.stored(path);
            self.replaced.insert(name, data);
        }
    }

    /// Add a new part with its content type.
    pub fn add(&mut self, path: &str, content_type: &str, data: Vec<u8>) -> Result<(), String> {
        if self.exists(path) {
            return Err(format!("part {path} already exists"));
        }
        let over = format!(r#"<Override PartName="/{path}" ContentType="{content_type}"/>"#);
        let types = insert_before_close(&self.types()?, "Types", &over)?;
        self.types = Some(types);
        self.added.push((path.to_string(), data));
        Ok(())
    }

    /// Drop a part, its relationships part and its content type. Relationships
    /// pointing at it must be removed separately (`unrelate`), since only the
    /// caller knows which parts name it.
    pub fn drop(&mut self, path: &str) -> Result<(), String> {
        if let Some(i) = self.added_index(path) {
            self.added.remove(i);
        } else {
            let name = self.stored(path);
            self.replaced.remove(&name);
            self.dropped.insert(name);
        }
        let rels = rels_path(path);
        self.rels.remove(&rels.to_ascii_lowercase());
        if self.zip.has(&rels) {
            let name = self.stored(&rels);
            self.dropped.insert(name);
        }
        let part = format!("/{path}");
        let types = remove_elements(&self.types()?, "Override", |name, _| name.eq_ignore_ascii_case(&part), "PartName")?;
        self.types = Some(types);
        Ok(())
    }

    fn types(&mut self) -> Result<String, String> {
        if let Some(t) = &self.types {
            return Ok(t.clone());
        }
        let t = String::from_utf8(self.zip.read(CONTENT_TYPES)?).map_err(|_| "content types aren't UTF-8")?;
        self.types = Some(t.clone());
        Ok(t)
    }

    fn rels_text(&mut self, from: &str) -> Result<String, String> {
        let path = rels_path(from);
        let key = path.to_ascii_lowercase();
        if let Some(t) = self.rels.get(&key) {
            return Ok(t.clone());
        }
        let t = if self.zip.has(&path) && !self.dropped.contains(&self.stored(&path)) {
            String::from_utf8(self.zip.read(&path)?).map_err(|_| "relationships aren't UTF-8")?
        } else {
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>{}<Relationships xmlns="{PKG_REL}"></Relationships>"#, "\n")
        };
        self.rels.insert(key, t.clone());
        Ok(t)
    }

    /// Add a relationship from part `from` to part `to` (both package paths),
    /// of type `kind` (a suffix such as `"/drawing"`, or a full URI). Returns
    /// the new relationship id, for the `r:id` attribute in `from`'s XML.
    pub fn relate(&mut self, from: &str, kind: &str, to: &str) -> Result<String, String> {
        let text = self.rels_text(from)?;
        let key = rels_path(from).to_ascii_lowercase();
        let n = self.next_rel.entry(key.clone()).or_insert(1);
        while text.contains(&format!("Id=\"rIdXlsxBase{n}\"")) {
            *n += 1;
        }
        let id = format!("rIdXlsxBase{n}");
        *n += 1;
        let kind = if kind.starts_with("http") { kind.to_string() } else { format!("{REL}{kind}") };
        let target = relative_target(from, to);
        let rel = format!(r#"<Relationship Id="{id}" Type="{kind}" Target="{target}"/>"#);
        let text = insert_before_close(&text, "Relationships", &rel)?;
        self.rels.insert(key, text);
        Ok(id)
    }

    /// Remove `from`'s relationships whose attribute `attr_name` (`Id`,
    /// `Type` or `Target`) satisfies `pred`. Does nothing if `from` has no
    /// relationships part.
    pub fn unrelate(&mut self, from: &str, attr_name: &str, pred: impl Fn(&str) -> bool) -> Result<(), String> {
        let path = rels_path(from);
        if !self.exists(&path) {
            return Ok(());
        }
        let text = self.rels_text(from)?;
        let edited = remove_elements(&text, "Relationship", |v, _| pred(v), attr_name)?;
        if edited != text {
            self.rels.insert(path.to_ascii_lowercase(), edited);
        }
        Ok(())
    }

    /// Whether anything at all changed.
    pub fn is_empty(&self) -> bool {
        self.replaced.is_empty() && self.added.is_empty() && self.dropped.is_empty() && self.rels.is_empty() && self.types.is_none()
    }

    /// Write the package: the file's parts in their original order (copied
    /// byte for byte unless replaced), then new parts.
    pub fn finish(mut self) -> Result<Vec<u8>, String> {
        let original = |zip: &Zip, p: &str| -> Result<Option<Vec<u8>>, String> { if zip.has(p) { zip.read(p).map(Some) } else { Ok(None) } };
        // Bookkeeping text only counts as replaced if it really differs, so an
        // edit that changes nothing (or reads a part to look) keeps the bytes.
        if let Some(t) = self.types.take() {
            if original(self.zip, CONTENT_TYPES)?.as_deref() != Some(t.as_bytes()) {
                let name = self.stored(CONTENT_TYPES);
                self.replaced.insert(name, t.into_bytes());
            }
        }
        let mut rels: Vec<(String, String)> = self.rels.drain().collect();
        rels.sort();
        for (key, text) in rels {
            if self.zip.has(&key) {
                if original(self.zip, &key)?.as_deref() != Some(text.as_bytes()) {
                    let name = self.stored(&key);
                    self.replaced.insert(name, text.into_bytes());
                }
            } else {
                // A new relationships part; keep the case of the part it belongs to.
                let path = self.added.iter().map(|(p, _)| rels_path(p)).chain(self.zip.order.iter().map(|p| rels_path(p))).find(|p| p.eq_ignore_ascii_case(&key)).unwrap_or(key);
                self.added.push((path, text.into_bytes()));
            }
        }
        let mut w = ZipWriter::new();
        for name in &self.zip.order {
            if self.dropped.contains(name) {
                continue;
            }
            match self.replaced.get(name) {
                Some(data) => w.add(name, data),
                None => w.copy(self.zip, name)?,
            }
        }
        for (name, data) in &self.added {
            w.add(name, data);
        }
        Ok(w.finish())
    }
}

/// The target to write in `from`'s relationships to reach `to`: relative to
/// `from`'s folder, as Excel writes them (`../charts/chart1.xml`).
pub fn relative_target(from: &str, to: &str) -> String {
    let dir: Vec<&str> = from.rsplit_once('/').map(|(d, _)| d.split('/').collect()).unwrap_or_default();
    let to_parts: Vec<&str> = to.split('/').collect();
    let common = dir.iter().zip(&to_parts).take_while(|(a, b)| a.eq_ignore_ascii_case(b)).count();
    let mut out: Vec<&str> = vec![".."; dir.len() - common];
    out.extend(&to_parts[common..]);
    out.join("/")
}

/// The package path a relationship target in `from`'s relationships points at.
pub fn target_path(from: &str, target: &str) -> String {
    let dir = from.rsplit_once('/').map(|(d, _)| d).unwrap_or("");
    resolve(dir, target)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn relative_targets_match_excel() {
        assert_eq!(relative_target("xl/workbook.xml", "xl/worksheets/sheet2.xml"), "worksheets/sheet2.xml");
        assert_eq!(relative_target("xl/worksheets/sheet1.xml", "xl/drawings/drawing1.xml"), "../drawings/drawing1.xml");
        assert_eq!(relative_target("xl/drawings/drawing1.xml", "xl/charts/chart1.xml"), "../charts/chart1.xml");
        assert_eq!(relative_target("xl/pivotTables/pivotTable1.xml", "xl/pivotCache/pivotCacheDefinition1.xml"), "../pivotCache/pivotCacheDefinition1.xml");
        assert_eq!(relative_target("[Content_Types].xml", "xl/workbook.xml"), "xl/workbook.xml");
        for (from, to) in [("xl/worksheets/sheet1.xml", "xl/drawings/drawing1.xml"), ("xl/workbook.xml", "xl/styles.xml")] {
            assert_eq!(target_path(from, &relative_target(from, to)), to);
        }
    }
}
