//! Just enough zip for Office packages: reading entries, and writing a new
//! archive that copies unchanged entries' compressed bytes exactly as they
//! were (so untouched parts stay byte-identical) while adding new ones.
//!
//! No zip64: Office files over 4 GB aren't in scope.

use std::collections::HashMap;

/// Largest single part we will decompress.
pub const MAX_PART_BYTES: usize = 256 * 1024 * 1024;

pub struct Entry {
    flags: u16,
    method: u16,
    time: u16,
    date: u16,
    crc: u32,
    compressed: usize,
    size: usize,
    offset: usize,
}

pub struct Zip<'a> {
    bytes: &'a [u8],
    entries: HashMap<String, Entry>,
    /// Entry names in the archive's directory order.
    pub order: Vec<String>,
}

/// Why bytes without a zip directory can't be opened. Office saves a
/// password-protected file as an OLE compound file holding an
/// `EncryptedPackage` stream, and the pre-2007 binary formats (.xls, .doc,
/// .ppt) use the same container, so both deserve a better answer than
/// "not a zip file".
fn not_a_zip(bytes: &[u8]) -> String {
    const COMPOUND_FILE: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    if !bytes.starts_with(&COMPOUND_FILE) {
        return "not a zip file".into();
    }
    // Directory entry names are UTF-16LE.
    let name: Vec<u8> = "EncryptedPackage".encode_utf16().flat_map(u16::to_le_bytes).collect();
    if bytes.windows(name.len()).any(|w| w == name.as_slice()) {
        "this file is password-protected; remove the password in Office and open it again".into()
    } else {
        "this file is in an older binary Office format (.xls, .doc or .ppt); save it in the current format and open it again".into()
    }
}

fn u16_at(b: &[u8], i: usize) -> Result<u16, String> {
    b.get(i..i + 2).map(|s| u16::from_le_bytes([s[0], s[1]])).ok_or_else(|| "truncated zip".to_string())
}

fn u32_at(b: &[u8], i: usize) -> Result<u32, String> {
    b.get(i..i + 4).map(|s| u32::from_le_bytes([s[0], s[1], s[2], s[3]])).ok_or_else(|| "truncated zip".to_string())
}

impl<'a> Zip<'a> {
    pub fn open(bytes: &'a [u8]) -> Result<Self, String> {
        // The end-of-central-directory record sits in the last 22 bytes plus up to 64 KB of comment.
        let lowest = bytes.len().saturating_sub(22 + 65_535);
        let eocd = (lowest..bytes.len().saturating_sub(21))
            .rev()
            .find(|&i| bytes[i..i + 4] == [0x50, 0x4b, 0x05, 0x06])
            .ok_or_else(|| not_a_zip(bytes))?;
        let count = u16_at(bytes, eocd + 10)? as usize;
        let mut pos = u32_at(bytes, eocd + 16)? as usize;
        if count == 0xFFFF || pos == 0xFFFF_FFFF {
            return Err("zip64 files aren't supported yet".into());
        }
        let mut entries = HashMap::with_capacity(count);
        let mut order = Vec::with_capacity(count);
        for _ in 0..count {
            if u32_at(bytes, pos)? != 0x0201_4b50 {
                return Err("corrupt zip directory".into());
            }
            let name_len = u16_at(bytes, pos + 28)? as usize;
            let extra_len = u16_at(bytes, pos + 30)? as usize;
            let comment_len = u16_at(bytes, pos + 32)? as usize;
            let name = bytes.get(pos + 46..pos + 46 + name_len).ok_or("truncated zip")?;
            let name = String::from_utf8_lossy(name).into_owned();
            let entry = Entry {
                flags: u16_at(bytes, pos + 8)?,
                method: u16_at(bytes, pos + 10)?,
                time: u16_at(bytes, pos + 12)?,
                date: u16_at(bytes, pos + 14)?,
                crc: u32_at(bytes, pos + 16)?,
                compressed: u32_at(bytes, pos + 20)? as usize,
                size: u32_at(bytes, pos + 24)? as usize,
                offset: u32_at(bytes, pos + 42)? as usize,
            };
            order.push(name.clone());
            entries.insert(name, entry);
            pos += 46 + name_len + extra_len + comment_len;
        }
        Ok(Zip { bytes, entries, order })
    }

    /// The stored name for a part, matched case-insensitively as Office requires.
    pub fn name_of(&self, name: &str) -> Option<&str> {
        if let Some((k, _)) = self.entries.get_key_value(name) {
            return Some(k.as_str());
        }
        self.entries.keys().find(|k| k.eq_ignore_ascii_case(name)).map(String::as_str)
    }

    pub fn has(&self, name: &str) -> bool {
        self.name_of(name).is_some()
    }

    fn entry(&self, name: &str) -> Result<&Entry, String> {
        let key = self.name_of(name).ok_or_else(|| format!("missing part {name}"))?;
        Ok(&self.entries[key])
    }

    fn data_start(&self, e: &Entry) -> Result<usize, String> {
        let h = e.offset;
        if u32_at(self.bytes, h)? != 0x0403_4b50 {
            return Err("corrupt zip entry".into());
        }
        Ok(h + 30 + u16_at(self.bytes, h + 26)? as usize + u16_at(self.bytes, h + 28)? as usize)
    }

    /// A part's content, decompressed. XML parts lose a leading UTF-8 byte
    /// order mark: the XML reader leaves it out of the positions it reports,
    /// so edits spliced in by position would land three bytes early. (Parts
    /// copied unchanged keep theirs: copying doesn't read.)
    pub fn read(&self, name: &str) -> Result<Vec<u8>, String> {
        let mut data = self.read_raw(name)?;
        let lower = name.to_ascii_lowercase();
        if (lower.ends_with(".xml") || lower.ends_with(".rels") || lower.ends_with(".vml")) && data.starts_with(&[0xEF, 0xBB, 0xBF]) {
            data.drain(..3);
        }
        Ok(data)
    }

    fn read_raw(&self, name: &str) -> Result<Vec<u8>, String> {
        let e = self.entry(name)?;
        if e.size > MAX_PART_BYTES {
            return Err(format!("{name} is too large to open"));
        }
        let start = self.data_start(e)?;
        let data = self.bytes.get(start..start + e.compressed).ok_or("truncated zip")?;
        match e.method {
            0 => Ok(data.to_vec()),
            8 => miniz_oxide::inflate::decompress_to_vec_with_limit(data, MAX_PART_BYTES)
                .map_err(|_| format!("couldn't decompress {name}")),
            m => Err(format!("unsupported compression method {m}")),
        }
    }
}

// ---- Writing -----------------------------------------------------------

const CRC_TABLE: [u32; 256] = {
    let mut table = [0u32; 256];
    let mut i = 0;
    while i < 256 {
        let mut c = i as u32;
        let mut k = 0;
        while k < 8 {
            c = if c & 1 != 0 { 0xEDB8_8320 ^ (c >> 1) } else { c >> 1 };
            k += 1;
        }
        table[i] = c;
        i += 1;
    }
    table
};

pub fn crc32(data: &[u8]) -> u32 {
    let mut c = 0xFFFF_FFFFu32;
    for b in data {
        c = CRC_TABLE[((c ^ *b as u32) & 0xFF) as usize] ^ (c >> 8);
    }
    c ^ 0xFFFF_FFFF
}

#[derive(Default)]
pub struct ZipWriter {
    out: Vec<u8>,
    central: Vec<u8>,
    count: usize,
}

/// 1980-01-01 00:00, the zip epoch; Excel writes the same for its parts.
const DOS_DATE: u16 = (1 << 5) | 1;

impl ZipWriter {
    pub fn new() -> Self {
        Self::default()
    }

    // One argument per field of the zip format's central directory record.
    #[allow(clippy::too_many_arguments)]
    fn central_record(&mut self, name: &str, flags: u16, method: u16, time: u16, date: u16, crc: u32, compressed: usize, size: usize, offset: usize) {
        let c = &mut self.central;
        c.extend_from_slice(&0x0201_4b50u32.to_le_bytes());
        c.extend_from_slice(&20u16.to_le_bytes()); // made by
        c.extend_from_slice(&20u16.to_le_bytes()); // needed
        c.extend_from_slice(&flags.to_le_bytes());
        c.extend_from_slice(&method.to_le_bytes());
        c.extend_from_slice(&time.to_le_bytes());
        c.extend_from_slice(&date.to_le_bytes());
        c.extend_from_slice(&crc.to_le_bytes());
        c.extend_from_slice(&(compressed as u32).to_le_bytes());
        c.extend_from_slice(&(size as u32).to_le_bytes());
        c.extend_from_slice(&(name.len() as u16).to_le_bytes());
        // Extra length, comment length, disk, internal attributes (2 bytes each), external attributes (4).
        c.extend_from_slice(&[0; 12]);
        c.extend_from_slice(&(offset as u32).to_le_bytes());
        c.extend_from_slice(name.as_bytes());
        self.count += 1;
    }

    /// Copy an entry from another archive without decompressing it.
    pub fn copy(&mut self, from: &Zip, name: &str) -> Result<(), String> {
        let e = from.entry(name)?;
        let start = e.offset;
        let mut end = from.data_start(e)? + e.compressed;
        if e.flags & 0x08 != 0 {
            // A data descriptor follows the data, with or without its signature.
            end += if u32_at(from.bytes, end)? == 0x0807_4b50 { 16 } else { 12 };
        }
        let raw = from.bytes.get(start..end).ok_or("truncated zip")?;
        let offset = self.out.len();
        self.out.extend_from_slice(raw);
        let stored_name = from.name_of(name).unwrap_or(name).to_string();
        self.central_record(&stored_name, e.flags, e.method, e.time, e.date, e.crc, e.compressed, e.size, offset);
        Ok(())
    }

    /// Add a new entry, deflated.
    pub fn add(&mut self, name: &str, data: &[u8]) {
        let crc = crc32(data);
        let packed = miniz_oxide::deflate::compress_to_vec(data, 6);
        let offset = self.out.len();
        let o = &mut self.out;
        o.extend_from_slice(&0x0403_4b50u32.to_le_bytes());
        o.extend_from_slice(&20u16.to_le_bytes());
        o.extend_from_slice(&0u16.to_le_bytes()); // flags
        o.extend_from_slice(&8u16.to_le_bytes()); // deflate
        o.extend_from_slice(&0u16.to_le_bytes()); // time
        o.extend_from_slice(&DOS_DATE.to_le_bytes());
        o.extend_from_slice(&crc.to_le_bytes());
        o.extend_from_slice(&(packed.len() as u32).to_le_bytes());
        o.extend_from_slice(&(data.len() as u32).to_le_bytes());
        o.extend_from_slice(&(name.len() as u16).to_le_bytes());
        o.extend_from_slice(&0u16.to_le_bytes()); // extra
        o.extend_from_slice(name.as_bytes());
        o.extend_from_slice(&packed);
        self.central_record(name, 0, 8, 0, DOS_DATE, crc, packed.len(), data.len(), offset);
    }

    pub fn finish(mut self) -> Vec<u8> {
        let cd_offset = self.out.len();
        let cd_len = self.central.len();
        self.out.append(&mut self.central);
        let o = &mut self.out;
        o.extend_from_slice(&0x0605_4b50u32.to_le_bytes());
        o.extend_from_slice(&[0; 4]); // disk numbers
        o.extend_from_slice(&(self.count as u16).to_le_bytes());
        o.extend_from_slice(&(self.count as u16).to_le_bytes());
        o.extend_from_slice(&(cd_len as u32).to_le_bytes());
        o.extend_from_slice(&(cd_offset as u32).to_le_bytes());
        o.extend_from_slice(&0u16.to_le_bytes()); // comment
        self.out
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn says_why_a_compound_file_wont_open() {
        let mut cfb = vec![0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
        cfb.resize(512, 0);
        let legacy = Zip::open(&cfb).err().unwrap();
        assert!(legacy.contains("older binary Office format"), "{legacy}");
        cfb.extend("EncryptedPackage".encode_utf16().flat_map(u16::to_le_bytes));
        let locked = Zip::open(&cfb).err().unwrap();
        assert!(locked.contains("password-protected"), "{locked}");
        assert_eq!(Zip::open(b"plain text").err().unwrap(), "not a zip file");
    }

    #[test]
    fn crc_matches_the_standard_check_value() {
        assert_eq!(crc32(b"123456789"), 0xCBF4_3926);
    }

    #[test]
    fn writes_what_it_reads_and_copies_entries_untouched() {
        let mut w = ZipWriter::new();
        w.add("a.xml", b"<a>hello</a>");
        w.add("dir/b.xml", &b"x".repeat(10_000));
        let first = w.finish();
        let z = Zip::open(&first).unwrap();
        assert_eq!(z.order, vec!["a.xml", "dir/b.xml"]);
        assert_eq!(z.read("a.xml").unwrap(), b"<a>hello</a>");
        assert_eq!(z.read("DIR/B.XML").unwrap().len(), 10_000);

        let mut w = ZipWriter::new();
        w.copy(&z, "dir/b.xml").unwrap();
        w.add("a.xml", b"<a>changed</a>");
        let second = w.finish();
        let z2 = Zip::open(&second).unwrap();
        assert_eq!(z2.read("a.xml").unwrap(), b"<a>changed</a>");
        assert_eq!(z2.read("dir/b.xml").unwrap(), z.read("dir/b.xml").unwrap());
        // The copied entry's compressed bytes are identical.
        let raw = |zip: &Zip, n: &str| {
            let e = zip.entry(n).unwrap();
            let s = zip.data_start(e).unwrap();
            zip.bytes[s..s + e.compressed].to_vec()
        };
        assert_eq!(raw(&z, "dir/b.xml"), raw(&z2, "dir/b.xml"));
    }
}
