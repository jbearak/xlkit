//! Editing an existing workbook in place (ADR 0006).
//!
//! The package is never loaded into a model. Each zip entry is copied
//! through with its compressed bytes untouched (`raw_copy_file`), except
//! the parts a write must change:
//!
//! - the worksheet written (`splice.rs`): its cells, `<dimension>` and
//!   `<mergeCells>`, or for `write_sheet()` without `at` its `<sheetData>`;
//! - `xl/styles.xml`, with formats appended (`styles.rs`);
//! - `xl/workbook.xml`, to add a sheet and set `fullCalcOnLoad`;
//! - for a new sheet, the workbook's relationships and the content types;
//! - an Excel table written at its top-left cell or grown down: its
//!   `ref`, its autofilter's `ref` and its column names, and the chart
//!   series that plot its columns;
//! - `xl/calcChain.xml`, removed (with its relationship and content
//!   type) when a formula was overwritten, since Excel would otherwise
//!   repair the file. `fullCalcOnLoad` rebuilds it.
//!
//! R decides every value and style (src/init.c hands over a plan of plain
//! arrays, as for `write_xlsx()`); nothing here calls R (ADR 0002).

use crate::format::NumberKind;
use crate::splice::{
    self, cell_ref, contains, element_children, encode_attr, encode_text, get_attr, live_elements,
    overlaps, parse_range, range_ref, set_attr, splice_bytes, tag_text, Edit, SpliceError, Styler,
    Value,
};
use crate::styles::{Overlay, Styles};
use std::collections::{BTreeMap, HashMap, HashSet};
use std::fs::File;
use std::io::{BufReader, Read, Write};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CT_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const CALC_CHAIN_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml";
const STRICT_REL_NS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const WORKSHEET_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const WORKSHEET_CT: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

/// Why an edit failed. The codes are what R sees (R/edit.R).
#[derive(Debug)]
pub enum Failure {
    Io(String),
    NotZip(String),
    NotWorkbook(String),
    Corrupt(String),
    NotWorksheet(String),
    Write(String),
    Plan(String),
    /// A refusal code from the splice.
    Refused(&'static str),
    Merged(String),
    Grouped(String),
    TableHeader(String),
    TableShape(String),
    MergeOverlap(String),
    TableCleared(String),
    NoStyles,
    NoSheetData,
    TableOverlap(String),
    TableNames(String),
    MergeHides(String),
    /// A date before 1904-01-01 for a workbook in the 1904 date system.
    Before1904(String),
    /// A new sheet for a workbook in Strict Open XML, whose namespaces
    /// xlkit's new parts do not use.
    Strict,
    /// A new sheet whose name an existing one has in another case.
    NameClash(String),
}

impl crate::Fail for Failure {
    fn code(&self) -> i32 {
        match self {
            Failure::Io(_) => 1,
            Failure::NotZip(_) => 2,
            Failure::NotWorkbook(_) => 3,
            Failure::Corrupt(_) => 5,
            Failure::NotWorksheet(_) => 7,
            Failure::Write(_) => 11,
            Failure::Plan(_) => 13,
            Failure::Refused(_) => 21,
            Failure::Merged(_) => 22,
            Failure::Grouped(_) => 23,
            Failure::TableHeader(_) => 24,
            Failure::TableShape(_) => 25,
            Failure::MergeOverlap(_) => 26,
            Failure::TableCleared(_) => 27,
            Failure::NoStyles => 28,
            Failure::NoSheetData => 29,
            Failure::TableOverlap(_) => 30,
            Failure::TableNames(_) => 31,
            Failure::MergeHides(_) => 32,
            Failure::Before1904(_) => 33,
            Failure::Strict => 34,
            Failure::NameClash(_) => 35,
        }
    }

    fn message(&self) -> String {
        match self {
            Failure::Io(m)
            | Failure::NotZip(m)
            | Failure::NotWorkbook(m)
            | Failure::Corrupt(m)
            | Failure::NotWorksheet(m)
            | Failure::Write(m)
            | Failure::Plan(m)
            | Failure::Merged(m)
            | Failure::Grouped(m)
            | Failure::TableHeader(m)
            | Failure::TableShape(m)
            | Failure::MergeOverlap(m)
            | Failure::TableCleared(m)
            | Failure::TableOverlap(m)
            | Failure::TableNames(m)
            | Failure::MergeHides(m)
            | Failure::Before1904(m)
            | Failure::NameClash(m) => m.clone(),
            Failure::Refused(c) => c.to_string(),
            Failure::NoStyles | Failure::NoSheetData | Failure::Strict => String::new(),
        }
    }
}

fn splice_failure(e: SpliceError) -> Failure {
    match e {
        SpliceError::Refused(r) => Failure::Refused(r.code()),
        SpliceError::NoSheetData => Failure::NoSheetData,
        SpliceError::Merged(r, c, m) => {
            Failure::Merged(format!("{}\t{}", cell_ref(r, c), range_ref(m)))
        }
        SpliceError::Grouped(r, c, k, g) => {
            Failure::Grouped(format!("{}\t{k}\t{}", cell_ref(r, c), range_ref(g)))
        }
        SpliceError::MergeOverlap(a, b) => {
            Failure::MergeOverlap(format!("{}\t{}", range_ref(a), range_ref(b)))
        }
    }
}

/// Integers per format in `fmt_ints` (as for `write_xlsx()`).
const FMT_INTS: usize = 13;

/// What R asks for. Rows and columns count from 0.
pub struct EditPlan<'a> {
    pub fmt_ints: &'a [i32],
    pub fmt_size: &'a [f64],
    pub fmt_font: Vec<Option<&'a str>>,
    pub fmt_numfmt: Vec<Option<&'a str>>,
    pub sheet: &'a str,
    /// For a new sheet: the sheet it goes after (None: the last).
    pub after: Option<&'a str>,
    /// `[mode, freeze row, freeze column, new]`: mode 0 writes cells, 1
    /// replaces the sheet's cells; the frozen pane (-1 for none) is for a
    /// new sheet; new is 1 when R found no such sheet, 0 when it did, -1
    /// when it did not look.
    pub ints: &'a [i32],
    /// Column widths of a new sheet: columns and widths in characters.
    pub width_cols: &'a [i32],
    pub width_vals: &'a [f64],
    /// Merged ranges to add: (r1, c1, r2, c2).
    pub merges: &'a [i32],
    /// Blocks of cells down a column: (row, column, count).
    pub blocks: &'a [i32],
    /// Per cell: kind (0 blank, 1 number, 2 text, 3 logical, 4 formula,
    /// 5 style only), format (-1 none), and date class (0 none, 2 date,
    /// 3 date-time, 4 time, 5 duration).
    pub kinds: &'a [i32],
    pub fmts: &'a [i32],
    pub dclass: &'a [i32],
    pub nums: &'a [f64],
    pub strs: Vec<Option<&'a str>>,
    /// Tables and blocks of values placed at a cell: (row, column, rows
    /// including the header, columns, header rows).
    pub pieces: &'a [i32],
}

/// What R reports: each chart range that no longer matches the data
/// written, as (the range as the chart has it, cells written, body rows).
pub struct Edited {
    pub charts: Vec<[String; 3]>,
}

// ---------------------------------------------------------------------
// The package

struct Package {
    zip: ZipArchive<BufReader<File>>,
    names: Vec<String>,
    // The names in lower case: Excel, and calamine, find a part whatever
    // the case of its name.
    lower: HashSet<String>,
}

impl Package {
    fn open(path: &str) -> Result<Package, Failure> {
        let f = File::open(path).map_err(|e| Failure::Io(e.to_string()))?;
        let mut zip =
            ZipArchive::new(BufReader::new(f)).map_err(|e| Failure::NotZip(e.to_string()))?;
        crate::read::check_inflation(&mut zip).map_err(|e| Failure::Corrupt(e.message()))?;
        // The styles part is read whole and each font, fill and border
        // kept, so it is held to the reader's bounds.
        crate::read::check_styles(&mut zip).map_err(|e| Failure::Corrupt(e.message()))?;
        let names = (0..zip.len())
            .filter_map(|i| {
                zip.name_for_index(i)
                    .and_then(|r| r.ok())
                    .map(|s| s.into_owned())
            })
            .collect::<Vec<String>>();
        let lower = names.iter().map(|n| n.to_ascii_lowercase()).collect();
        Ok(Package { zip, names, lower })
    }

    /// Whether the package has a part of this name, in any case, so a new
    /// part never differs from an old one only in case.
    fn has(&self, name: &str) -> bool {
        self.lower.contains(&name.to_ascii_lowercase())
    }

    /// The bytes a part takes in the file, or 0 for none.
    fn compressed_size(&mut self, name: &str) -> u64 {
        self.zip
            .by_name(name)
            .map(|f| f.compressed_size())
            .unwrap_or(0)
    }

    fn read(&mut self, name: &str) -> Result<Option<Vec<u8>>, Failure> {
        let Ok(mut f) = self.zip.by_name(name) else {
            return Ok(None);
        };
        // The size is the file's word, so room is set aside for no more
        // than a mebibyte up front, and no more than that size is read: a
        // part claiming petabytes would otherwise end the R session.
        let size = f.size();
        let mut out = Vec::with_capacity(size.min(1 << 20) as usize);
        (&mut f)
            .take(size.saturating_add(1))
            .read_to_end(&mut out)
            .map_err(|e| Failure::Corrupt(format!("{name}: {e}")))?;
        if out.len() as u64 > size {
            return Err(Failure::Corrupt(format!(
                "{name}: it holds more than the {size} bytes its zip entry says"
            )));
        }
        if let Some(enc) = foreign_encoding(&out) {
            return Err(Failure::Corrupt(format!(
                "its part {name} is encoded as {enc}, and xlkit edits only parts in UTF-8"
            )));
        }
        // A declaration in an encoding that is not ASCII-compatible (EBCDIC,
        // say) is not seen above; its bytes are not UTF-8 text starting
        // with `<`, which the byte scanner needs.
        if !utf8_xml(&out) {
            return Err(Failure::Corrupt(format!(
                "its part {name} is not XML in UTF-8, and xlkit edits only parts in UTF-8"
            )));
        }
        Ok(Some(out))
    }
}

/// The encoding of an XML part that is not UTF-8, which the editor reads
/// as UTF-8 and writes UTF-8 into: a UTF-16 or UTF-32 byte order or an
/// `encoding` declaration naming anything else. Such a part is refused
/// rather than misread or garbled. Every part the editor reads is XML.
fn foreign_encoding(xml: &[u8]) -> Option<String> {
    match xml {
        [0xFE, 0xFF, ..] | [0xFF, 0xFE, ..] | [0, 0x3C, ..] | [0x3C, 0, ..] => {
            return Some("UTF-16".to_string())
        }
        [0, 0, ..] => return Some("UTF-32".to_string()),
        _ => {}
    }
    let xml = xml.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(xml);
    let rest = xml.strip_prefix(b"<?xml")?;
    if !rest.first().is_some_and(|c| c.is_ascii_whitespace()) {
        return None;
    }
    let end = rest.windows(2).position(|w| w == b"?>")?;
    let decl = &rest[..end];
    let at = decl.windows(8).position(|w| w == b"encoding")?;
    let mut i = at + 8;
    let skip = |i: &mut usize| {
        while decl.get(*i).is_some_and(|c| c.is_ascii_whitespace()) {
            *i += 1;
        }
    };
    skip(&mut i);
    if decl.get(i) != Some(&b'=') {
        return Some("an unreadable encoding".to_string());
    }
    i += 1;
    skip(&mut i);
    let q = decl.get(i).copied().filter(|&q| q == b'"' || q == b'\'');
    let Some(q) = q else {
        return Some("an unreadable encoding".to_string());
    };
    let value = &decl[i + 1..];
    let Some(len) = value.iter().position(|&c| c == q) else {
        return Some("an unreadable encoding".to_string());
    };
    let enc = String::from_utf8_lossy(&value[..len]).into_owned();
    let utf8 = enc.eq_ignore_ascii_case("utf-8") || enc.eq_ignore_ascii_case("utf8");
    (!utf8).then_some(enc)
}

/// Whether `xml` is UTF-8 whose first character, after an optional byte
/// order mark and white space, is `<` (or that is empty).
fn utf8_xml(xml: &[u8]) -> bool {
    if std::str::from_utf8(xml).is_err() {
        return false;
    }
    let xml = xml.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(xml);
    match xml
        .iter()
        .find(|c| !matches!(c, b' ' | b'\t' | b'\r' | b'\n'))
    {
        None => true,
        Some(&c) => c == b'<',
    }
}

/// The most tags a styles part may hold for an edit. The editor copies
/// each font, fill, border and cell format it finds, tens of bytes apiece
/// beyond the part itself, so a part of millions of tiny elements would
/// take gigabytes. Excel caps a workbook at 64,000 cell formats, a small
/// part of this.
const STYLE_TAGS: usize = 1 << 22;

/// The `_rels` part of a part.
fn rels_name(part: &str) -> String {
    match part.rfind('/') {
        Some(i) => format!("{}/_rels/{}.rels", &part[..i], &part[i + 1..]),
        None => format!("_rels/{part}.rels"),
    }
}

fn dir_of(part: &str) -> &str {
    part.rfind('/').map(|i| &part[..i]).unwrap_or("")
}

fn resolve(base_dir: &str, target: &str) -> String {
    if let Some(abs) = target.strip_prefix('/') {
        return abs.to_string();
    }
    let mut parts: Vec<&str> = base_dir.split('/').filter(|p| !p.is_empty()).collect();
    for seg in target.split('/') {
        match seg {
            ".." => {
                parts.pop();
            }
            "." | "" => {}
            s => parts.push(s),
        }
    }
    parts.join("/")
}

struct Rel {
    id: String,
    typ: String,
    target: String,
    external: bool,
    span: splice::Span,
}

fn rels(xml: &[u8], base_dir: &str) -> Vec<Rel> {
    live_elements(xml, b"Relationship")
        .into_iter()
        .filter_map(|(_, s)| {
            let te = s.inner_start;
            let id = get_attr(xml, s.start, te, "Id")?;
            let target = get_attr(xml, s.start, te, "Target")?;
            let external = get_attr(xml, s.start, te, "TargetMode").as_deref() == Some("External");
            Some(Rel {
                id,
                typ: get_attr(xml, s.start, te, "Type").unwrap_or_default(),
                target: if external {
                    target
                } else {
                    resolve(base_dir, &target)
                },
                external,
                span: s,
            })
        })
        .collect()
}

fn attr(tag: &str, name: &str) -> Option<String> {
    let b = tag.as_bytes();
    get_attr(b, 0, b.len(), name)
}

/// The relationship id on a `<sheet>` tag: an `id` whose prefix the tag,
/// or a tag around it in `outer`, declares as the relationships
/// namespace, however the attribute is spaced.
fn rel_id(tag: &str, outer: &[String]) -> Option<String> {
    const RELS: [&str; 2] = [
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "http://purl.oclc.org/ooxml/officeDocument/relationships",
    ];
    let mut reader = quick_xml::Reader::from_str(tag);
    let keys: Vec<String> = match reader.read_event() {
        Ok(quick_xml::events::Event::Start(e)) | Ok(quick_xml::events::Event::Empty(e)) => e
            .attributes()
            .flatten()
            .filter(|a| a.key.prefix().is_some() && a.key.local_name().as_ref() == "id")
            .map(|a| a.key.as_ref().to_string())
            .collect(),
        _ => Vec::new(),
    };
    keys.into_iter().find_map(|key| {
        let prefix = &key[..key.find(':')?];
        let decl = format!("xmlns:{prefix}");
        let ns = std::iter::once(tag)
            .chain(outer.iter().map(|t| t.as_str()))
            .find_map(|t| attr(t, &decl))?;
        RELS.contains(&ns.as_str())
            .then(|| attr(tag, &key))
            .flatten()
    })
}

struct SheetEntry {
    name: String,
    rid: String,
    span: splice::Span,
    qname: Vec<u8>,
}

/// The workbook's sheets. A sheet whose part cannot be found from its tag
/// is an error rather than left out: an edit to it would otherwise add a
/// second sheet of the same name.
fn sheets(wb: &[u8]) -> Result<Vec<SheetEntry>, Failure> {
    // The tags whose namespace declarations a sheet's tag inherits.
    let outer: Vec<String> = [&b"sheets"[..], b"workbook"]
        .iter()
        .filter_map(|local| live_elements(wb, local).into_iter().next())
        .map(|(_, s)| tag_text(wb, &s))
        .collect();
    let mut out = Vec::new();
    for (q, s) in live_elements(wb, b"sheet") {
        let tag = tag_text(wb, &s);
        let Some(name) = attr(&tag, "name") else {
            continue;
        };
        let rid = rel_id(&tag, &outer).ok_or_else(|| {
            Failure::Corrupt(format!("sheet \"{name}\" does not say which part holds it"))
        })?;
        out.push(SheetEntry {
            name,
            rid,
            span: s,
            qname: q,
        });
    }
    Ok(out)
}

/// The namespace prefix (with its colon) of a qualified name.
fn prefix(qname: &[u8]) -> String {
    let q = String::from_utf8_lossy(qname);
    q.find(':').map(|i| q[..=i].to_string()).unwrap_or_default()
}

/// Where the document's root element starts: the first tag that is not
/// the XML declaration, a processing instruction, a comment or a DOCTYPE.
fn first_element(xml: &[u8]) -> Option<usize> {
    let mut i = 0;
    loop {
        i += xml[i..].iter().position(|&b| b == b'<')?;
        let rest = &xml[i..];
        let end = if rest.starts_with(b"<!--") {
            memchr::memmem::find(rest, b"-->")? + 3
        } else if rest.starts_with(b"<?") || rest.starts_with(b"<!") {
            rest.iter().position(|&b| b == b'>')? + 1
        } else {
            return Some(i);
        };
        i += end;
    }
}

/// The namespace declarations on a tag, as (attribute, value). An element
/// written beside it with the same prefix carries them too: a prefix the
/// tag declares for itself is not bound outside it.
fn ns_decls(tag: &str) -> Vec<(String, String)> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(tag);
    let (Ok(Event::Start(e)) | Ok(Event::Empty(e))) = reader.read_event() else {
        return Vec::new();
    };
    e.attributes()
        .flatten()
        .filter_map(|a| {
            let key = a.key.as_ref().to_string();
            (key == "xmlns" || key.starts_with("xmlns:")).then(|| {
                let v = a
                    .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                    .unwrap_or_default();
                (key, v.into_owned())
            })
        })
        .collect()
}

/// The declarations as attribute text, each after a space.
fn decls_text(decls: &[(String, String)]) -> String {
    decls
        .iter()
        .map(|(k, v)| format!(" {k}=\"{}\"", encode_attr(v)))
        .collect()
}

// ---------------------------------------------------------------------
// Styles for the written cells

struct PlanStyler<'a> {
    styles: Option<Styles>,
    overlays: Vec<Overlay>,
    fmts: &'a [i32],
    dclass: &'a [i32],
    values: &'a [f64],
    replace: bool,
    memo: HashMap<(u32, i32, i32), u32>,
    missing_styles: bool,
}

/// Whether a number format of this kind shows a value of this date class.
fn shows(kind: NumberKind, dclass: i32) -> bool {
    match dclass {
        2 | 3 => matches!(kind, NumberKind::Date | NumberKind::DateTime),
        4 => matches!(
            kind,
            NumberKind::Time | NumberKind::DateTime | NumberKind::Duration
        ),
        5 => kind == NumberKind::Duration,
        _ => true,
    }
}

fn fallback_format(dclass: i32) -> &'static str {
    match dclass {
        3 => "yyyy-mm-dd hh:mm:ss",
        4 => "hh:mm:ss",
        5 => "[h]:mm:ss",
        _ => "yyyy-mm-dd",
    }
}

impl Styler for PlanStyler<'_> {
    fn style(
        &mut self,
        i: usize,
        present: bool,
        existing: Option<u32>,
        inherited: Option<u32>,
    ) -> Option<u32> {
        // The format the cell shows, which a new format is built on; and
        // what it keeps when nothing changes (a cell with an element keeps
        // its own `s`, a new one takes its row's or column's).
        let shown = if self.replace {
            None
        } else {
            existing.or(inherited)
        };
        let own = if self.replace || present {
            existing.filter(|_| !self.replace)
        } else {
            inherited
        };
        let ov = self.fmts.get(i).copied().unwrap_or(-1);
        let dc = self.dclass.get(i).copied().unwrap_or(0);
        let explicit_format = ov >= 0
            && self
                .overlays
                .get(ov as usize)
                .is_some_and(|o| o.numfmt.is_some());
        let Some(styles) = self.styles.as_mut() else {
            if ov >= 0 || dc > 0 {
                self.missing_styles = true;
            }
            return own;
        };
        let base = shown
            .filter(|&b| (b as usize) < styles.n_xfs())
            .unwrap_or(0);
        let value = self.values.get(i).copied().unwrap_or(0.0);
        let need_date = dc > 0 && !explicit_format && !shows(styles.kind(base, value), dc);
        if ov < 0 && !need_date {
            return own;
        }
        let key = (base, ov, if need_date { dc } else { 0 });
        if let Some(&s) = self.memo.get(&key) {
            return Some(s);
        }
        let mut o = Overlay::default();
        if need_date {
            o.numfmt = Some(fallback_format(dc).to_string());
        }
        if let Some(x) = usize::try_from(ov).ok().and_then(|k| self.overlays.get(k)) {
            merge_overlay(&mut o, x);
        }
        let s = styles.derive(base, &o);
        self.memo.insert(key, s);
        Some(s)
    }
}

fn merge_overlay(a: &mut Overlay, b: &Overlay) {
    macro_rules! take {
        ($($f:ident),*) => { $( if b.$f.is_some() { a.$f = b.$f.clone(); } )* };
    }
    take!(bold, italic, underline, color, fill, align, valign, wrap, indent, size, font, numfmt);
    for k in 0..4 {
        if b.border[k].is_some() {
            a.border[k] = b.border[k];
        }
    }
}

fn overlays(plan: &EditPlan) -> Result<Vec<Overlay>, Failure> {
    let n = plan.fmt_size.len();
    if plan.fmt_ints.len() != n * FMT_INTS || plan.fmt_font.len() != n || plan.fmt_numfmt.len() != n
    {
        return Err(Failure::Plan("the format arrays differ in length".into()));
    }
    let mut out = Vec::with_capacity(n);
    for i in 0..n {
        let v = &plan.fmt_ints[i * FMT_INTS..(i + 1) * FMT_INTS];
        let flag = |x: i32| (x >= 0).then_some(x == 1);
        let side = |x: i32| (x > 0).then_some(x as u8);
        let size = plan.fmt_size[i];
        out.push(Overlay {
            bold: flag(v[0]),
            italic: flag(v[1]),
            underline: flag(v[2]),
            color: (v[3] >= 0).then_some(v[3] as u32),
            fill: (v[4] >= 0).then_some(v[4] as u32),
            border: [side(v[5]), side(v[6]), side(v[7]), side(v[8])],
            align: (v[9] > 0).then_some(v[9] as u8),
            valign: (v[10] > 0).then_some(v[10] as u8),
            wrap: flag(v[11]),
            indent: (v[12] >= 0).then_some(v[12] as u32),
            size: (size.is_finite() && size > 0.0).then_some(size),
            font: plan.fmt_font[i].map(|s| s.to_string()),
            numfmt: plan.fmt_numfmt[i].map(|s| s.to_string()),
        });
    }
    Ok(out)
}

/// The cells of the plan, with each one's format, date class and number.
type Cells = (Vec<Edit>, Vec<i32>, Vec<i32>, Vec<f64>);

fn plan_edits(plan: &EditPlan) -> Result<Cells, Failure> {
    let bad = |m: &str| Failure::Plan(m.to_string());
    if !plan.blocks.len().is_multiple_of(3)
        || plan.kinds.len() != plan.fmts.len()
        || plan.kinds.len() != plan.dclass.len()
    {
        return Err(bad("the cell arrays differ in length"));
    }
    let (mut edits, mut fmts, mut dcs, mut vals) = (Vec::new(), Vec::new(), Vec::new(), Vec::new());
    let (mut cell, mut num, mut text) = (0usize, 0usize, 0usize);
    for b in plan.blocks.chunks(3) {
        let (row, col, n) = (b[0], b[1], b[2].max(0) as usize);
        if row < 0 || col < 0 || cell + n > plan.kinds.len() {
            return Err(bad("a block of cells lies outside the arrays"));
        }
        for k in 0..n {
            let kind = plan.kinds[cell];
            let mut x = 0.0;
            let value = match kind {
                1 | 3 => {
                    x = *plan.nums.get(num).ok_or_else(|| bad("too few numbers"))?;
                    num += 1;
                    if kind == 3 {
                        Value::Bool(x != 0.0)
                    } else if x.is_finite() {
                        Value::Number(x)
                    } else {
                        Value::Blank
                    }
                }
                2 | 4 => {
                    let s = plan
                        .strs
                        .get(text)
                        .ok_or_else(|| bad("too few strings"))?
                        .unwrap_or("")
                        .to_string();
                    text += 1;
                    if kind == 4 {
                        Value::Formula(s)
                    } else {
                        Value::Text(s)
                    }
                }
                0 => Value::Blank,
                5 => Value::Restyle,
                k => return Err(Failure::Plan(format!("cell kind {k} is not known"))),
            };
            edits.push(Edit {
                row: row as u32 + k as u32,
                col: col as u32,
                value,
            });
            fmts.push(plan.fmts[cell]);
            dcs.push(plan.dclass[cell]);
            vals.push(x);
            cell += 1;
        }
    }
    if cell != plan.kinds.len() || num != plan.nums.len() || text != plan.strs.len() {
        return Err(bad("the blocks do not use every cell"));
    }
    Ok((edits, fmts, dcs, vals))
}

// ---------------------------------------------------------------------
// Excel tables

struct Table {
    part: String,
    xml: Vec<u8>,
    name: String,
    rect: [u32; 4],
    header_rows: u32,
    totals_rows: u32,
    new_rect: Option<[u32; 4]>,
    new_names: Option<Vec<String>>,
}

/// The Excel tables on the sheet `sheet_part`, whose XML is `sheet_xml`.
/// Only a table the sheet lists in its `tableParts` is the sheet's: a
/// relationship to a table it does not list is left alone, and a table
/// another sheet's relationships also name is refused, as an edit here
/// would clear cells for, and resize, a table that is shown elsewhere.
/// A table named twice is read once, as the reader reads it
/// (`package::table_defs()`): a file can name one large part many
/// thousands of times. A table whose `ref` cannot be read is refused,
/// not passed over, so its header is never written over unawares.
fn read_tables(
    pkg: &mut Package,
    sheet_part: &str,
    sheet_xml: &[u8],
    rel_list: &[Rel],
) -> Result<Vec<Table>, Failure> {
    let mut out = Vec::new();
    // The relationship ids of the worksheet's own tableParts: the direct
    // children of its direct child, not a tablePart in an extension.
    let listed: HashSet<String> = match element_children(sheet_xml, b"worksheet")
        .into_iter()
        .find(|(local, _)| local == "tableParts")
    {
        Some((_, tp)) => {
            let xml = &sheet_xml[tp.start..tp.end];
            // The tags whose namespace declarations a tablePart inherits,
            // the nearest first.
            let outer: Vec<String> = std::iter::once(tag_text(sheet_xml, &tp))
                .chain(
                    live_elements(sheet_xml, b"worksheet")
                        .into_iter()
                        .next()
                        .map(|(_, s)| tag_text(sheet_xml, &s)),
                )
                .collect();
            // A table whose relationship id cannot be read is refused, not
            // passed over, so its header is never written over unawares.
            element_children(xml, b"tableParts")
                .into_iter()
                .filter(|(local, _)| local == "tablePart")
                .map(|(_, s)| {
                    rel_id(&tag_text(xml, &s), &outer).ok_or_else(|| {
                        Failure::Corrupt(format!(
                            "{sheet_part} lists a table without saying where its part is"
                        ))
                    })
                })
                .collect::<Result<_, _>>()?
        }
        None => HashSet::new(),
    };
    if listed.is_empty() {
        return Ok(out);
    }
    // Each table the sheet lists must be found, or the edit could write
    // over a header it never saw.
    let lost = || {
        Failure::Corrupt(format!(
            "{sheet_part} lists a table whose part xlkit cannot find"
        ))
    };
    let r = pkg.read(&rels_name(sheet_part))?.ok_or_else(lost)?;
    // Part names are compared in lower case, as Excel and calamine find
    // parts whatever their case.
    let mut targets: Vec<String> = Vec::new();
    let mut mine: HashSet<String> = HashSet::new();
    let mut found: HashSet<String> = HashSet::new();
    for rel in rels(&r, dir_of(sheet_part)) {
        if rel.external || !rel.typ.ends_with("/table") || !listed.contains(&rel.id) {
            continue;
        }
        found.insert(rel.id.clone());
        if mine.insert(rel.target.to_ascii_lowercase()) {
            targets.push(rel.target);
        }
    }
    if found.len() < listed.len() {
        return Err(lost());
    }
    // Another sheet whose relationships name one of these tables, each
    // sheet's read once.
    let own = sheet_part.to_ascii_lowercase();
    let mut seen_parts: HashSet<String> = HashSet::new();
    for rel in rel_list {
        let part = rel.target.to_ascii_lowercase();
        if rel.external
            || !rel.typ.ends_with("/worksheet")
            || part == own
            || !seen_parts.insert(part)
        {
            continue;
        }
        let Some(r) = pkg.read(&rels_name(&rel.target))? else {
            continue;
        };
        if let Some(t) = rels(&r, dir_of(&rel.target)).into_iter().find(|t| {
            !t.external
                && t.typ.ends_with("/table")
                && mine.contains(&t.target.to_ascii_lowercase())
        }) {
            return Err(Failure::Corrupt(format!(
                "its table part {} belongs to more than one sheet",
                t.target
            )));
        }
    }
    for target in targets {
        let xml = pkg.read(&target)?.ok_or_else(lost)?;
        // The part's root, not a `table` inside some other element.
        let Some((_, root)) = live_elements(&xml, b"table")
            .into_iter()
            .next()
            .filter(|(_, s)| first_element(&xml) == Some(s.start))
        else {
            return Err(lost());
        };
        let tag = tag_text(&xml, &root);
        // Read as the reader reads it (package.rs's cells()).
        let rect = attr(&tag, "ref")
            .and_then(|r| parse_range(&r.to_ascii_uppercase()))
            .filter(|r| r[0] <= r[2] && r[1] <= r[3])
            .ok_or_else(|| {
                Failure::Corrupt(format!(
                    "its table part {target} does not say which cells it covers"
                ))
            })?;
        let count = |k: &str, d: u32| {
            attr(&tag, k)
                .and_then(|v| v.trim().parse().ok())
                .unwrap_or(d)
        };
        out.push(Table {
            part: target,
            name: attr(&tag, "displayName")
                .or_else(|| attr(&tag, "name"))
                .unwrap_or_default(),
            rect,
            // A table has at most one header row and one totals row.
            header_rows: count("headerRowCount", 1).min(1),
            totals_rows: count("totalsRowCount", 0).min(1),
            xml,
            new_rect: None,
            new_names: None,
        });
    }
    Ok(out)
}

/// An opening tag, made into the start of a pair if it closes itself.
fn opened(tag: &str) -> String {
    let t = tag.trim_end_matches('>').trim_end();
    match t.strip_suffix('/') {
        Some(t) => format!("{}>", t.trim_end()),
        None => format!("{t}>"),
    }
}

/// The table's definition with its new range and column names.
fn rewrite_table(t: &Table) -> Vec<u8> {
    let xml = &t.xml;
    let new = t.new_rect.unwrap_or(t.rect);
    let mut sp: Vec<(usize, usize, String)> = Vec::new();
    if let Some((_, root)) = live_elements(xml, b"table").into_iter().next() {
        let tag = tag_text(xml, &root);
        sp.push((
            root.start,
            root.inner_start,
            set_attr(&tag, "ref", &range_ref(new)),
        ));
    }
    for (local, span) in element_children(xml, b"table") {
        let tag = tag_text(xml, &span);
        match local.as_str() {
            "autoFilter" => {
                // The filter covers the header and the body, not a totals row.
                let last = new[2] - t.totals_rows.min(new[2] - new[0]);
                let f = [new[0], new[1], last, new[3]];
                sp.push((
                    span.start,
                    span.inner_start,
                    set_attr(&tag, "ref", &range_ref(f)),
                ));
            }
            "tableColumns" => {
                let Some(names) = &t.new_names else { continue };
                // The list's own columns, not a `tableColumn` an
                // extension inside one of them holds.
                let at = span.start;
                let cols: Vec<splice::Span> =
                    element_children(&xml[span.start..span.end], b"tableColumns")
                        .into_iter()
                        .filter(|(local, _)| local == "tableColumn")
                        .map(|(_, s)| splice::Span {
                            start: s.start + at,
                            end: s.end + at,
                            inner_start: s.inner_start + at,
                            inner_end: s.inner_end + at,
                        })
                        .collect();
                let qname_end = tag[1..]
                    .find([' ', '\t', '\n', '\r', '/', '>'])
                    .map(|i| i + 1)
                    .unwrap_or(tag.len());
                let qname = &tag[1..qname_end];
                let p = prefix(qname.as_bytes());
                let mut ids = FreeIds::new(
                    cols.iter()
                        .filter_map(|s| attr(&tag_text(xml, s), "id")?.trim().parse::<u32>().ok()),
                );
                let mut body = String::new();
                for (k, name) in names.iter().enumerate() {
                    match cols.get(k) {
                        Some(s) => {
                            body.push_str(&set_attr(&tag_text(xml, s), "name", &encode_attr(name)));
                            body.push_str(&String::from_utf8_lossy(&xml[s.inner_start..s.end]));
                        }
                        None => {
                            body.push_str(&format!(
                                "<{p}tableColumn id=\"{}\" name=\"{}\"/>",
                                ids.take(),
                                encode_attr(name)
                            ));
                        }
                    }
                }
                let open = opened(&set_attr(&tag, "count", &names.len().to_string()));
                sp.push((span.start, span.end, format!("{open}{body}</{qname}>")));
            }
            _ => {}
        }
    }
    splice_bytes(xml, sp)
}

/// Refuse a sheet whose end tags do not match its start tags. calamine
/// reads such a sheet without looking at end tags' names, so a stray
/// `</sheetData>` inside a cell is passed over when it reads, but ends the
/// sheet's data where the edit looks for it: cells written there would
/// land elsewhere than the reader sees, or leave a file it cannot read.
fn check_well_formed(xml: &[u8], part: &str) -> Result<(), Failure> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(xml);
    reader.config_mut().check_end_names = true;
    loop {
        match reader.read_event() {
            Ok(Event::Eof) => return Ok(()),
            Ok(_) => {}
            Err(e) => {
                return Err(Failure::Corrupt(format!(
                    "its part {part} is not well-formed XML ({e}), so xlkit does not edit it"
                )))
            }
        }
    }
}

/// Ids for new sheets or table columns: one past the largest in the
/// file, or, when that is the largest an unsigned int holds, the first
/// free one from 1. Adding one would wrap to 0, which no sheet or column
/// may have.
struct FreeIds {
    taken: HashSet<u32>,
    next: u32,
}

impl FreeIds {
    fn new(ids: impl Iterator<Item = u32>) -> FreeIds {
        let taken: HashSet<u32> = ids.collect();
        let next = taken
            .iter()
            .copied()
            .max()
            .unwrap_or(0)
            .checked_add(1)
            .unwrap_or(1);
        FreeIds { taken, next }
    }

    fn take(&mut self) -> u32 {
        // A file holds far fewer ids than an unsigned int has values, so
        // a free one is near.
        while self.taken.contains(&self.next) || self.next == 0 {
            self.next = self.next.checked_add(1).unwrap_or(1);
        }
        let id = self.next;
        self.taken.insert(id);
        self.next = id.checked_add(1).unwrap_or(1);
        id
    }
}

// ---------------------------------------------------------------------
// Charts

struct ChartRef {
    span: splice::Span,
    sheet_text: String,
    sheet: String,
    rect: [u32; 4],
}

/// The chart parts. Each is read by `chart()` when it is looked at, and
/// let go after: a workbook may have many, which together would take far
/// more memory than any one.
fn chart_parts(pkg: &Package) -> Vec<String> {
    pkg.names
        .iter()
        .filter(|n| n.starts_with("xl/charts/") && n.ends_with(".xml") && !n.contains("/_rels/"))
        .cloned()
        .collect()
}

/// The ranges a chart part's formulas refer to. `left` is how many more
/// formulas the edit reads from its charts, which together are allowed
/// `element_allowance()` of their compressed bytes: a small file could
/// otherwise repeat a short formula millions of times over many charts,
/// and each is kept until the edit is written.
fn chart(
    pkg: &mut Package,
    part: &str,
    left: &mut u64,
    most: u64,
) -> Result<Option<Vec<ChartRef>>, Failure> {
    let Some(xml) = pkg.read(part)? else {
        return Ok(None);
    };
    // A formula inside another would be read, and its text copied, once
    // for each formula around it.
    let fs = match splice::flat_elements(&xml, b"f", *left as usize) {
        Ok(fs) => fs,
        Err(splice::NotFlat::TooMany) => {
            return Err(Failure::Corrupt(format!(
                "its charts have more than the {most} formulas xlkit reads from parts their size"
            )))
        }
        Err(splice::NotFlat::Nested) => {
            return Err(Failure::Corrupt(format!(
                "its part {part} has a formula inside a formula"
            )))
        }
    };
    *left -= fs.len() as u64;
    let mut refs = Vec::new();
    for s in fs {
        let raw = String::from_utf8_lossy(&xml[s.inner_start..s.inner_end]);
        let text = splice::decode_xml(&raw);
        let Some(bang) = text.rfind('!') else {
            continue;
        };
        let sheet_text = text[..bang].to_string();
        let quoted =
            sheet_text.len() >= 2 && sheet_text.starts_with('\'') && sheet_text.ends_with('\'');
        let sheet = if quoted {
            sheet_text[1..sheet_text.len() - 1].replace("''", "'")
        } else {
            sheet_text.clone()
        };
        let Some(rect) = parse_range(&text[bang + 1..]) else {
            continue;
        };
        refs.push(ChartRef {
            span: s,
            sheet_text,
            sheet,
            rect,
        });
    }
    Ok(Some(refs))
}

/// "$B$2:$B$13"
fn abs_range(r: [u32; 4]) -> String {
    let abs = |row: u32, col: u32| {
        let a = cell_ref(row, col);
        let i = a.find(|c: char| c.is_ascii_digit()).unwrap_or(a.len());
        format!("${}${}", &a[..i], &a[i..])
    };
    if r[0] == r[2] && r[1] == r[3] {
        abs(r[0], r[1])
    } else {
        format!("{}:{}", abs(r[0], r[1]), abs(r[2], r[3]))
    }
}

// ---------------------------------------------------------------------
// New sheets

/// rust_xlsxwriter's conversion of a width in characters to the stored one.
fn excel_width(w: f64) -> f64 {
    let (digit, padding) = (7.0, 5.0);
    if w <= 0.0 {
        0.0
    } else if w < 1.0 {
        ((w * (digit + padding)).round() / digit * 256.0).trunc() / 256.0
    } else {
        ((w * digit + padding).round() / digit * 256.0).trunc() / 256.0
    }
}

fn new_sheet_xml(plan: &EditPlan) -> String {
    let fr = plan.ints.get(1).copied().unwrap_or(-1);
    let fc = plan.ints.get(2).copied().unwrap_or(-1);
    let pane = if fr >= 0 && fc >= 0 && (fr > 0 || fc > 0) {
        let tl = cell_ref(fr as u32, fc as u32);
        let (split, active) = match (fr > 0, fc > 0) {
            (true, true) => (format!(" xSplit=\"{fc}\" ySplit=\"{fr}\""), "bottomRight"),
            (true, false) => (format!(" ySplit=\"{fr}\""), "bottomLeft"),
            _ => (format!(" xSplit=\"{fc}\""), "topRight"),
        };
        format!(
            "<pane{split} topLeftCell=\"{tl}\" activePane=\"{active}\" state=\"frozen\"/><selection pane=\"{active}\" activeCell=\"{tl}\" sqref=\"{tl}\"/>"
        )
    } else {
        String::new()
    };
    let mut cols = String::new();
    for (c, w) in plan.width_cols.iter().zip(plan.width_vals) {
        if *c >= 0 && w.is_finite() {
            cols.push_str(&format!(
                "<col min=\"{0}\" max=\"{0}\" width=\"{1}\" customWidth=\"1\"/>",
                c + 1,
                splice::number_text(excel_width(*w))
            ));
        }
    }
    if !cols.is_empty() {
        cols = format!("<cols>{cols}</cols>");
    }
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"{REL_NS}\"><dimension ref=\"A1\"/><sheetViews><sheetView workbookViewId=\"0\">{pane}</sheetView></sheetViews><sheetFormatPr defaultRowHeight=\"15\"/>{cols}<sheetData/><pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/></worksheet>"
    )
}

/// Whether the workbook counts dates from 1904 (`<workbookPr date1904>`).
fn date_1904(wb: &[u8]) -> bool {
    live_elements(wb, b"workbookPr")
        .first()
        .is_some_and(|(_, s)| {
            matches!(
                attr(&tag_text(wb, s), "date1904").as_deref().map(str::trim),
                Some("1") | Some("true")
            )
        })
}

/// Where a new child of the root element `local` goes (just before its
/// end tag), and the root's prefix with its colon ("" when it has none),
/// so the child is in the root's namespace however the file spells it.
fn root_close(xml: &[u8], local: &[u8]) -> Option<(usize, String)> {
    let (name, s) = live_elements(xml, local).into_iter().next()?;
    if s.inner_end == s.end {
        return None; // closes itself
    }
    let name = String::from_utf8_lossy(&name);
    let prefix = name.rfind(':').map(|i| &name[..=i]).unwrap_or("");
    Some((s.inner_end, prefix.to_string()))
}

fn same_name(a: &str, b: &str) -> bool {
    a.to_lowercase() == b.to_lowercase()
}

/// Whether the workbook is in Strict Open XML: its root says so, or is in
/// Strict's namespace.
fn is_strict(wb: &[u8]) -> bool {
    let Some((name, root)) = live_elements(wb, b"workbook").into_iter().next() else {
        return false;
    };
    let tag = tag_text(wb, &root);
    let p = prefix(&name);
    let decl = match p.strip_suffix(':') {
        Some(p) => format!("xmlns:{p}"),
        None => "xmlns".to_string(),
    };
    if attr(&tag, "conformance").is_some_and(|c| c.trim() == "strict") {
        return true;
    }
    // The namespace as the XML parser reads it, whatever references spell
    // it; one it cannot read counts as Strict, so no sheet is added.
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(&tag);
    let (Ok(Event::Start(e)) | Ok(Event::Empty(e))) = reader.read_event() else {
        return true;
    };
    e.attributes().any(|a| match a {
        Ok(a) if a.key.as_ref() == decl.as_str() => a
            .normalized_value(quick_xml::XmlVersion::Implicit1_0)
            .map_or(true, |ns| {
                ns == "http://purl.oclc.org/ooxml/spreadsheetml/main"
            }),
        Ok(_) => false,
        Err(_) => true,
    })
}

/// The sheet named `name`: the one spelled the same, or else the first
/// that differs only in case. Rust and R lower some letters differently
/// ("İ" and "i"), so a name R chose must not land on another sheet.
fn sheet_named(list: &[SheetEntry], name: &str) -> Option<usize> {
    list.iter()
        .position(|s| s.name == name)
        .or_else(|| list.iter().position(|s| same_name(&s.name, name)))
}

/// The merged ranges in `asked` that the sheet does not already merge
/// exactly. Ranges are compared as read, so `$B$2:$F$2` or `b2:f2` in
/// the sheet is B2:F2. One that only overlaps a merged range is kept, for
/// `splice::add_merges()` to refuse.
fn not_merged(sheet_xml: &[u8], asked: Vec<[u32; 4]>) -> Result<Vec<[u32; 4]>, SpliceError> {
    if asked.is_empty() {
        return Ok(asked);
    }
    let have = splice::merges(sheet_xml)?;
    Ok(asked.into_iter().filter(|m| !have.contains(m)).collect())
}

// ---------------------------------------------------------------------
// The edit

/// Write the plan into the workbook `src`, giving the new package `dst`.
pub fn edit(src: &str, dst: &str, plan: &EditPlan) -> Result<Edited, Failure> {
    let replace = plan.ints.first().copied().unwrap_or(0) == 1;
    let mut pkg = Package::open(src)?;
    let mut changed: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut added: Vec<(String, Vec<u8>)> = Vec::new();
    let mut deleted: HashSet<String> = HashSet::new();
    let mut spliced: BTreeMap<String, Vec<(usize, usize, String)>> = BTreeMap::new();

    // The workbook part, from the package relationships.
    let root_rels = pkg
        .read("_rels/.rels")?
        .ok_or_else(|| Failure::NotWorkbook("it has no _rels/.rels".into()))?;
    let wb_part = rels(&root_rels, "")
        .into_iter()
        .find(|r| r.typ.ends_with("/officeDocument"))
        .map(|r| r.target)
        .unwrap_or_else(|| "xl/workbook.xml".into());
    if wb_part.ends_with(".bin") {
        return Err(Failure::NotWorkbook("it is an .xlsb workbook".into()));
    }
    let mut wb = pkg
        .read(&wb_part)?
        .ok_or_else(|| Failure::NotWorkbook(format!("it has no {wb_part}")))?;
    let wb_rels_part = rels_name(&wb_part);
    let wb_rels = pkg.read(&wb_rels_part)?.unwrap_or_default();
    let wb_dir = dir_of(&wb_part).to_string();
    let rel_list = rels(&wb_rels, &wb_dir);
    let sheet_list = sheets(&wb)?;
    // R has decided whether the sheet is new (1) or one it has (0), with
    // its own lower case; Rust lowers some letters otherwise ("ΟΣ" is
    // "οσ" in R, "ος" here), so a new sheet one of these finds is
    // refused rather than written over.
    let target = match plan.ints.get(3).copied() {
        Some(1) => match sheet_list.iter().find(|s| same_name(&s.name, plan.sheet)) {
            Some(s) => return Err(Failure::NameClash(s.name.clone())),
            None => None,
        },
        // R named a sheet the workbook has, as the workbook spells it.
        Some(0) => Some(
            sheet_list
                .iter()
                .position(|s| s.name.as_str() == plan.sheet)
                .ok_or_else(|| Failure::Corrupt(format!("it has no sheet \"{}\"", plan.sheet)))?,
        ),
        _ => sheet_named(&sheet_list, plan.sheet),
    };

    let (sheet_part, sheet_xml, is_new) = match target {
        Some(i) => {
            let rel = rel_list
                .iter()
                .find(|r| r.id == sheet_list[i].rid)
                .ok_or_else(|| Failure::Corrupt(format!("sheet \"{}\" has no part", plan.sheet)))?;
            if !rel.typ.ends_with("/worksheet") {
                return Err(Failure::NotWorksheet(sheet_list[i].name.clone()));
            }
            let xml = pkg
                .read(&rel.target)?
                .ok_or_else(|| Failure::Corrupt(format!("it has no {}", rel.target)))?;
            check_well_formed(&xml, &rel.target)?;
            (rel.target.clone(), xml, false)
        }
        None => {
            if is_strict(&wb) {
                return Err(Failure::Strict);
            }
            let mut n = 1;
            let part = loop {
                let p = format!("xl/worksheets/sheet{n}.xml");
                if !pkg.has(&p) {
                    break p;
                }
                n += 1;
            };
            (part, new_sheet_xml(plan).into_bytes(), true)
        }
    };

    let styles_part = rel_list
        .iter()
        .find(|r| r.typ.ends_with("/styles"))
        .map(|r| r.target.clone());
    let styles = match &styles_part {
        Some(p) => match pkg.read(p)? {
            Some(xml) => {
                // Counted on the part the relationship names, whatever it
                // is called.
                let tags = memchr::memchr_iter(b'<', &xml).count();
                if tags > STYLE_TAGS {
                    return Err(Failure::Corrupt(format!(
                        "its styles part {p} has {tags} tags, more than the {STYLE_TAGS} xlkit edits"
                    )));
                }
                Styles::parse(xml)
            }
            None => None,
        },
        None => None,
    };

    let (mut edits, mut fmts, mut dcs, mut vals) = plan_edits(plan)?;
    // R counts dates in the 1900 date system; a 1904 workbook counts from
    // 1904-01-01, 1,462 days later, and cannot hold an earlier date.
    if date_1904(&wb) {
        for (i, e) in edits.iter_mut().enumerate() {
            if let (2 | 3, Value::Number(x)) = (dcs[i], &e.value) {
                let x = x - 1462.0;
                if x < 0.0 {
                    return Err(Failure::Before1904(cell_ref(e.row, e.col)));
                }
                e.value = Value::Number(x);
                vals[i] = x;
            }
        }
    }
    let pieces: Vec<[u32; 5]> = plan
        .pieces
        .chunks(5)
        .filter(|p| p.len() == 5 && p.iter().all(|&x| x >= 0))
        .map(|p| {
            [
                p[0] as u32,
                p[1] as u32,
                p[2] as u32,
                p[3] as u32,
                p[4] as u32,
            ]
        })
        .collect();
    let mut written: HashSet<(u32, u32)> = edits.iter().map(|e| (e.row, e.col)).collect();
    let last_at: HashMap<(u32, u32), usize> = edits
        .iter()
        .enumerate()
        .map(|(i, e)| ((e.row, e.col), i))
        .collect();
    let value_at =
        |edits: &[Edit], r: u32, c: u32| last_at.get(&(r, c)).map(|&i| edits[i].value.clone());

    // Excel tables on the sheet: one written at its top-left cell takes
    // the new table's size and names.
    let mut tables = if is_new {
        Vec::new()
    } else {
        read_tables(&mut pkg, &sheet_part, &sheet_xml, &rel_list)?
    };
    let mut resized: Vec<usize> = Vec::new();
    let mut piece_is_table = vec![false; pieces.len()];
    for (k, t) in tables.iter_mut().enumerate() {
        match pieces
            .iter()
            .position(|p| p[0] == t.rect[0] && p[1] == t.rect[1] && p[4] >= 1)
        {
            Some(pi) => {
                let p = pieces[pi];
                if t.header_rows != 1 || t.totals_rows != 0 || p[4] != 1 || p[2] < 2 || p[3] < 1 {
                    let why = if t.totals_rows != 0 {
                        "totals"
                    } else {
                        "header"
                    };
                    return Err(Failure::TableShape(format!(
                        "{}\t{}\t{why}",
                        t.name,
                        range_ref(t.rect)
                    )));
                }
                let mut names: Vec<String> = Vec::new();
                for j in 0..p[3] {
                    let name = match value_at(&edits, p[0], p[1] + j) {
                        Some(Value::Text(s)) => s,
                        Some(Value::Number(x)) => splice::number_text(x),
                        _ => format!("Column{}", j + 1),
                    };
                    if names.iter().any(|n| same_name(n, &name)) {
                        return Err(Failure::TableNames(format!("{}\t{name}", t.name)));
                    }
                    names.push(name);
                }
                t.new_rect = Some([p[0], p[1], p[0] + p[2] - 1, p[1] + p[3] - 1]);
                t.new_names = Some(names);
                piece_is_table[pi] = true;
                resized.push(k);
            }
            None if replace => {
                return Err(Failure::TableCleared(format!(
                    "{}\t{}",
                    t.name,
                    range_ref(t.rect)
                )));
            }
            None => {}
        }
    }
    if !replace {
        // Writes into a header are refused; writes that run past a table's
        // last row grow it.
        for (k, t) in tables.iter_mut().enumerate() {
            if resized.contains(&k) {
                continue;
            }
            if t.header_rows > 0 {
                let header = [
                    t.rect[0],
                    t.rect[1],
                    t.rect[0] + t.header_rows - 1,
                    t.rect[3],
                ];
                let hit = edits
                    .iter()
                    .find(|e| contains(header, e.row, e.col) && e.value != Value::Restyle);
                if let Some(e) = hit {
                    return Err(Failure::TableHeader(format!(
                        "{}\t{}\t{}",
                        cell_ref(e.row, e.col),
                        t.name,
                        range_ref(t.rect)
                    )));
                }
            }
            let body_top = t.rect[0] + t.header_rows;
            for p in &pieces {
                let inside =
                    p[0] >= body_top && p[0] <= t.rect[2] && p[1] >= t.rect[1] && p[1] <= t.rect[3];
                let bottom = p[0] + p[2].max(1) - 1;
                if inside && bottom > t.rect[2] {
                    if t.totals_rows != 0 {
                        return Err(Failure::TableShape(format!(
                            "{}\t{}\ttotals",
                            t.name,
                            range_ref(t.rect)
                        )));
                    }
                    let cur = t.new_rect.unwrap_or(t.rect);
                    t.new_rect = Some([cur[0], cur[1], bottom.max(cur[2]), cur[3]]);
                }
            }
            if t.new_rect.is_some() {
                resized.push(k);
            }
        }
    }
    for &k in &resized {
        let a = tables[k].new_rect.unwrap_or(tables[k].rect);
        for (j, o) in tables.iter().enumerate() {
            if j != k && overlaps(a, o.new_rect.unwrap_or(o.rect)) {
                return Err(Failure::TableOverlap(format!(
                    "{}\t{}",
                    tables[k].name, o.name
                )));
            }
        }
    }
    // What a table written at its top-left covered, and the new one does
    // not, is cleared (keeping its formats).
    if !replace {
        for &k in &resized {
            let t = &tables[k];
            if t.new_names.is_none() {
                continue;
            }
            let new = t.new_rect.unwrap_or(t.rect);
            // Only cells that hold something need clearing; walking every
            // cell of the old table would take as long as its area, which
            // the file states.
            for (r, c) in splice::filled_cells(&sheet_xml, t.rect).map_err(splice_failure)? {
                if contains(new, r, c) {
                    continue;
                }
                if written.insert((r, c)) {
                    edits.push(Edit {
                        row: r,
                        col: c,
                        value: Value::Blank,
                    });
                    fmts.push(-1);
                    dcs.push(0);
                    vals.push(0.0);
                } else if let Some(&i) = last_at.get(&(r, c)) {
                    // A cell only restyled by this call is still cleared.
                    if edits[i].value == Value::Restyle {
                        edits[i].value = Value::Blank;
                    }
                }
            }
        }
    }

    // New merged ranges must not hide values.
    let mut merges: Vec<[u32; 4]> = plan
        .merges
        .chunks(4)
        .filter(|m| m.len() == 4 && m.iter().all(|&x| x >= 0))
        .map(|m| [m[0] as u32, m[1] as u32, m[2] as u32, m[3] as u32])
        .collect();
    // A cell edit keeps the sheet's merged ranges, so one asked for again
    // is left as it is and the same call can run twice. Replacing the
    // sheet clears them, so there every range asked for is added.
    if !replace && !is_new {
        merges = not_merged(&sheet_xml, merges).map_err(splice_failure)?;
    }
    // Array formulas and data tables, whose results fill cells the sheet
    // need not store.
    let arrays: Vec<[u32; 4]> = match (
        merges.is_empty() || replace || is_new,
        splice::structure(&sheet_xml).sheet_data,
    ) {
        (false, Some(sd)) => splice::grouped(&sheet_xml, sd.inner_start, sd.inner_end)
            .map_err(splice_failure)?
            .into_iter()
            .filter(|(k, _)| *k != "shared")
            .map(|(_, g)| g)
            .collect(),
        _ => Vec::new(),
    };
    for m in &merges {
        let mut hidden: Vec<(u32, u32)> = edits
            .iter()
            .filter(|e| contains(*m, e.row, e.col) && !(e.row == m[0] && e.col == m[1]))
            .filter(|e| !matches!(e.value, Value::Blank | Value::Restyle))
            .map(|e| (e.row, e.col))
            .collect();
        if !replace && !is_new {
            // A cell given only a style keeps its value, which the merge
            // would hide.
            let emptied: HashSet<(u32, u32)> = edits
                .iter()
                .filter(|e| e.value != Value::Restyle)
                .map(|e| (e.row, e.col))
                .collect();
            for cell in splice::filled_cells(&sheet_xml, *m).map_err(splice_failure)? {
                if cell != (m[0], m[1]) && !emptied.contains(&cell) {
                    hidden.push(cell);
                }
            }
            // The first cell of an array's results under the merge, other
            // than the merge's top-left, which stays shown.
            for g in arrays.iter().filter(|g| overlaps(**g, *m)) {
                let i = [
                    g[0].max(m[0]),
                    g[1].max(m[1]),
                    g[2].min(m[2]),
                    g[3].min(m[3]),
                ];
                if (i[0], i[1]) != (m[0], m[1]) {
                    hidden.push((i[0], i[1]));
                } else if i[3] > i[1] {
                    hidden.push((i[0], i[1] + 1));
                } else if i[2] > i[0] {
                    hidden.push((i[0] + 1, i[1]));
                }
            }
        }
        if let Some(&(r, c)) = hidden.iter().min() {
            return Err(Failure::MergeHides(format!(
                "{}\t{}",
                range_ref(*m),
                cell_ref(r, c)
            )));
        }
    }

    // The worksheet.
    let mut styler = PlanStyler {
        styles,
        overlays: overlays(plan)?,
        fmts: &fmts,
        dclass: &dcs,
        values: &vals,
        replace,
        memo: HashMap::new(),
        missing_styles: false,
    };
    let outcome = if replace {
        splice::replace_sheet_data(&sheet_xml, &edits, &mut styler)
    } else {
        splice::apply_edits(&sheet_xml, &edits, &mut styler)
    }
    .map_err(splice_failure)?;
    if styler.missing_styles {
        return Err(Failure::NoStyles);
    }
    let sheet_out = splice::add_merges(&outcome.xml, &merges).map_err(splice_failure)?;
    if is_new {
        added.push((sheet_part.clone(), sheet_out));
    } else if sheet_out != sheet_xml {
        changed.insert(sheet_part.clone(), sheet_out);
    }
    if let (Some(p), Some(s)) = (&styles_part, styler.styles.take()) {
        if let Some(xml) = s.finish() {
            changed.insert(p.clone(), xml);
        }
    }

    // Tables, the charts that plot them, and charts that no longer match.
    for &k in &resized {
        changed.insert(tables[k].part.clone(), rewrite_table(&tables[k]));
    }
    // Charts that plot the rows below a header written here, but not all
    // of them: one message for each chart, piece and range of rows.
    // (chart part, piece, first row, last row) -> (sheet as written, columns).
    type Key = (String, usize, u32, u32);
    let mut mismatched: BTreeMap<Key, (String, u32, u32)> = BTreeMap::new();
    let charts = chart_parts(&pkg);
    let most = crate::read::element_allowance(
        charts
            .iter()
            .map(|p| pkg.compressed_size(p))
            .fold(0u64, u64::saturating_add),
    );
    let mut left = most;
    for part in charts {
        let Some(refs) = chart(&mut pkg, &part, &mut left, most)? else {
            continue;
        };
        let mut sp = Vec::new();
        for r in refs.iter().filter(|r| same_name(&r.sheet, plan.sheet)) {
            let one_column = r.rect[1] == r.rect[3];
            // A series that plots a column of a resized table follows it.
            let mut moved = false;
            for &k in &resized {
                let t = &tables[k];
                let new = t.new_rect.unwrap_or(t.rect);
                let body = t.rect[0] + t.header_rows;
                let in_table = one_column && r.rect[1] >= new[1] && r.rect[1] <= new[3];
                let whole =
                    r.rect[0] == body && r.rect[2] == t.rect[2].saturating_sub(t.totals_rows);
                if in_table && whole && new[2] != t.rect[2] {
                    let nr = [
                        new[0] + t.header_rows,
                        r.rect[1],
                        new[2].saturating_sub(t.totals_rows),
                        r.rect[1],
                    ];
                    let text = format!("{}!{}", r.sheet_text, abs_range(nr));
                    sp.push((r.span.inner_start, r.span.inner_end, encode_text(&text)));
                    moved = true;
                }
            }
            if moved {
                continue;
            }
            for (pi, p) in pieces.iter().enumerate() {
                if piece_is_table[pi] || p[4] == 0 || p[2] <= p[4] {
                    continue;
                }
                let body_top = p[0] + p[4];
                let body_last = p[0] + p[2] - 1;
                let column = one_column && r.rect[1] >= p[1] && r.rect[1] < p[1] + p[3];
                if column && r.rect[0] == body_top && r.rect[2] != body_last {
                    let e = mismatched
                        .entry((part.clone(), pi, r.rect[0], r.rect[2]))
                        .or_insert((r.sheet_text.clone(), r.rect[1], r.rect[1]));
                    e.1 = e.1.min(r.rect[1]);
                    e.2 = e.2.max(r.rect[1]);
                }
            }
        }
        // Only the splices are kept; the part is read again as it is
        // written, so no more than one chart is in memory at a time.
        if !sp.is_empty() {
            spliced.insert(part, sp);
        }
    }
    let mut messages: Vec<[String; 3]> = Vec::new();
    for ((_, pi, r1, r2), (sheet_text, c1, c2)) in mismatched {
        let p = pieces[pi];
        let entry = [
            format!("{sheet_text}!{}", range_ref([r1, c1, r2, c2])),
            range_ref([p[0] + p[4], p[1], p[0] + p[2] - 1, p[1] + p[3] - 1]),
            (p[2] - p[4]).to_string(),
        ];
        if !messages.contains(&entry) {
            messages.push(entry);
        }
    }

    // The workbook: a new sheet, and recalculation when it opens.
    let mut wb_sp: Vec<(usize, usize, String)> = Vec::new();
    let mut new_rels = wb_rels.clone();
    let mut content_types: Option<Vec<u8>> = None;
    if is_new {
        let ids: HashSet<&str> = rel_list.iter().map(|r| r.id.as_str()).collect();
        let rid = (1..)
            .map(|k| format!("rId{k}"))
            .find(|id| !ids.contains(id.as_str()))
            .unwrap_or_default();
        let sheet_id = FreeIds::new(sheet_list.iter().filter_map(|s| {
            attr(&tag_text(&wb, &s.span), "sheetId")?
                .trim()
                .parse::<u32>()
                .ok()
        }))
        .take();
        let after = plan.after.and_then(|a| sheet_named(&sheet_list, a));
        let (pos, at) = match (after, sheet_list.last()) {
            (Some(i), _) => (i + 1, sheet_list[i].span.end),
            (None, Some(s)) => (sheet_list.len(), s.span.end),
            (None, None) => {
                let (_, el) = live_elements(&wb, b"sheets")
                    .into_iter()
                    .next()
                    .ok_or_else(|| Failure::Corrupt("its workbook part lists no sheets".into()))?;
                (0, el.inner_end)
            }
        };
        // The new sheet is written like the one it follows.
        let beside = after
            .or(sheet_list.len().checked_sub(1))
            .map(|i| &sheet_list[i]);
        let qname = beside
            .map(|s| String::from_utf8_lossy(&s.qname).into_owned())
            .unwrap_or_else(|| "sheet".into());
        let decls = beside
            .map(|s| ns_decls(&tag_text(&wb, &s.span)))
            .unwrap_or_default();
        let root_tag = live_elements(&wb, b"workbook")
            .into_iter()
            .next()
            .map(|(_, s)| tag_text(&wb, &s))
            .unwrap_or_default();
        // A prefix bound to the relationships namespace where the new
        // sheet goes, by the root, `sheets` or the sheet beside it, the
        // nearest first; or else one declared on the new sheet.
        let sheets_tag = live_elements(&wb, b"sheets")
            .into_iter()
            .next()
            .map(|(_, s)| tag_text(&wb, &s))
            .unwrap_or_default();
        let mut scope = ns_decls(&root_tag);
        scope.extend(ns_decls(&sheets_tag));
        scope.extend(decls.iter().cloned());
        let bound = |p: &str| {
            let key = format!("xmlns:{p}");
            scope
                .iter()
                .rev()
                .find(|(k, _)| *k == key)
                .map(|(_, v)| v.as_str())
        };
        let r_prefix = scope.iter().rev().find_map(|(k, _)| {
            let p = k.strip_prefix("xmlns:")?;
            matches!(bound(p), Some(REL_NS) | Some(STRICT_REL_NS)).then(|| p.to_string())
        });
        let rattr = match r_prefix {
            Some(p) => format!("{p}:id=\"{rid}\""),
            None => {
                // A prefix that appears nowhere in the workbook part, so it
                // cannot rebind one in use.
                let text = String::from_utf8_lossy(&wb);
                let p = (0..)
                    .map(|n| {
                        if n == 0 {
                            "r".to_string()
                        } else {
                            format!("xlkr{n}")
                        }
                    })
                    .find(|p| {
                        !text.contains(&format!("{p}:")) && !text.contains(&format!("xmlns:{p}"))
                    })
                    .unwrap_or_default();
                format!("xmlns:{p}=\"{REL_NS}\" {p}:id=\"{rid}\"")
            }
        };
        wb_sp.push((
            at,
            at,
            format!(
                "<{qname}{} name=\"{}\" sheetId=\"{sheet_id}\" {rattr}/>",
                decls_text(&decls),
                encode_attr(plan.sheet)
            ),
        ));
        // Sheet positions from the new one on move up by one.
        for (local, names) in [
            ("definedName", &["localSheetId"][..]),
            ("workbookView", &["activeTab", "firstSheet"][..]),
        ] {
            for (_, s) in live_elements(&wb, local.as_bytes()) {
                let orig = tag_text(&wb, &s);
                let mut tag = orig.clone();
                for a in names {
                    if let Some(v) = attr(&tag, a).and_then(|v| v.trim().parse::<usize>().ok()) {
                        if v >= pos {
                            tag = set_attr(&tag, a, &(v + 1).to_string());
                        }
                    }
                }
                if tag != orig {
                    wb_sp.push((s.start, s.inner_start, tag));
                }
            }
        }
        // Its relationship and content type.
        let target = match sheet_part.strip_prefix("xl/") {
            Some(t) if wb_dir == "xl" => t.to_string(),
            _ => format!("/{sheet_part}"),
        };
        let (close, p) = root_close(&new_rels, b"Relationships")
            .ok_or_else(|| Failure::Corrupt("its workbook relationships cannot be read".into()))?;
        let rel = format!(
            "<{p}Relationship Id=\"{rid}\" Type=\"{WORKSHEET_TYPE}\" Target=\"{target}\"/>"
        );
        new_rels = splice_bytes(&new_rels, vec![(close, close, rel)]);
        let ct = pkg
            .read("[Content_Types].xml")?
            .ok_or_else(|| Failure::NotWorkbook("it has no [Content_Types].xml".into()))?;
        let (close, p) = root_close(&ct, b"Types")
            .ok_or_else(|| Failure::Corrupt("its content types cannot be read".into()))?;
        let entry =
            format!("<{p}Override PartName=\"/{sheet_part}\" ContentType=\"{WORKSHEET_CT}\"/>");
        content_types = Some(splice_bytes(&ct, vec![(close, close, entry)]));
    }
    match live_elements(&wb, b"calcPr").into_iter().next() {
        Some((_, s)) => {
            let tag = tag_text(&wb, &s);
            let new = set_attr(&tag, "fullCalcOnLoad", "1");
            if new != tag {
                wb_sp.push((s.start, s.inner_start, new));
            }
        }
        None => {
            const BEFORE: [&str; 9] = [
                "fileVersion",
                "fileSharing",
                "workbookPr",
                "workbookProtection",
                "bookViews",
                "sheets",
                "functionGroups",
                "externalReferences",
                "definedNames",
            ];
            let at = element_children(&wb, b"workbook")
                .iter()
                .filter(|(n, _)| BEFORE.contains(&n.as_str()))
                .map(|(_, s)| s.end)
                .max()
                .ok_or_else(|| Failure::Corrupt("its workbook part lists no sheets".into()))?;
            // Written like `sheets`, which it follows.
            let (p, decls) = live_elements(&wb, b"sheets")
                .into_iter()
                .next()
                .map(|(q, s)| (prefix(&q), ns_decls(&tag_text(&wb, &s))))
                .unwrap_or_default();
            wb_sp.push((
                at,
                at,
                format!("<{p}calcPr{} fullCalcOnLoad=\"1\"/>", decls_text(&decls)),
            ));
        }
    }
    if !wb_sp.is_empty() {
        wb = splice_bytes(&wb, wb_sp);
        changed.insert(wb_part.clone(), wb);
    }

    // The calculation chain may list formulas that are gone. It is removed
    // only when laid out as Excel writes it: one relationship of that type,
    // to calcChain.xml beside the workbook part, that no other relationship
    // could also name; and one Override that could name it, a child of
    // Types in the content-types namespace, with the calcChain type.
    // Anything else is left as it is.
    if outcome.removed_formula {
        let expected = if wb_dir.is_empty() {
            "calcChain.xml".to_string()
        } else {
            format!("{wb_dir}/calcChain.xml")
        };
        let mentions = |t: &str| t.to_ascii_lowercase().contains("calcchain");
        // Every relationship tag as written: each must have an Id and a
        // Target, and the chain's must be the only one whose Target or
        // Type mentions a calculation chain.
        let tags: Vec<String> = live_elements(&wb_rels, b"Relationship")
            .into_iter()
            .map(|(_, s)| tag_text(&wb_rels, &s))
            .collect();
        let well_formed = tags
            .iter()
            .all(|t| attr(t, "Id").is_some() && attr(t, "Target").is_some());
        let mentioning = tags
            .iter()
            .filter(|t| {
                [attr(t, "Target"), attr(t, "Type")]
                    .iter()
                    .flatten()
                    .any(|v| mentions(v))
            })
            .count();
        let chains: Vec<&Rel> = rel_list
            .iter()
            .filter(|r| r.typ.ends_with("/calcChain"))
            .collect();
        // As a last check on the parsing above, the raw bytes: the chain's
        // relationship mentions it twice (Type and Target), and so does its
        // Override (PartName and ContentType). Any other mention, however
        // malformed, keeps the chain.
        let count = |xml: &[u8]| {
            xml.to_ascii_lowercase()
                .windows(b"calcchain".len())
                .filter(|w| w == b"calcchain")
                .count()
        };
        let chain = match chains.as_slice() {
            [c] if well_formed
                && mentioning == 1
                && count(&wb_rels) == 2
                && !c.external
                && c.target == expected =>
            {
                Some(*c)
            }
            _ => None,
        };
        if chain.is_some() && content_types.is_none() {
            content_types = pkg.read("[Content_Types].xml")?;
        }
        let entry = content_types
            .as_ref()
            .filter(|_| chain.is_some())
            .and_then(|ct| {
                let named: Vec<(Vec<u8>, splice::Span)> = live_elements(ct, b"Override")
                    .into_iter()
                    .filter(|(_, s)| {
                        attr(&tag_text(ct, s), "PartName").is_some_and(|n| mentions(&n))
                    })
                    .collect();
                let [(q, s)] = named.as_slice() else {
                    return None;
                };
                let tag = tag_text(ct, s);
                // Types is the document's root, and the Override its child.
                let types: Vec<_> = live_elements(ct, b"Types");
                let root_start = first_element(ct);
                let child = matches!(types.as_slice(), [(_, t)] if Some(t.start) == root_start)
                    && element_children(ct, b"Types").iter().any(|(_, c)| c == s);
                let key = match prefix(q).strip_suffix(':') {
                    Some(p) => format!("xmlns:{p}"),
                    None => "xmlns".into(),
                };
                let root = live_elements(ct, b"Types")
                    .into_iter()
                    .next()
                    .map(|(_, r)| ns_decls(&tag_text(ct, &r)))
                    .unwrap_or_default();
                let in_ns = ns_decls(&tag)
                    .iter()
                    .chain(root.iter())
                    .find(|(k, _)| *k == key)
                    .is_some_and(|(_, v)| v == CT_NS);
                let ok = child
                    && count(ct) == 2
                    && in_ns
                    && attr(&tag, "PartName").as_deref() == Some(format!("/{expected}").as_str())
                    && attr(&tag, "ContentType").as_deref() == Some(CALC_CHAIN_TYPE);
                ok.then_some(*s)
            });
        if let (Some(chain), Some(s)) = (chain, entry) {
            deleted.insert(chain.target.clone());
            // New relationships go after the old ones, so the chain's keeps
            // its place.
            if let Some(r) = rels(&new_rels, &wb_dir)
                .iter()
                .find(|r| r.span == chain.span)
            {
                new_rels = splice_bytes(&new_rels, vec![(r.span.start, r.span.end, String::new())]);
            }
            if let Some(ct) = content_types.take() {
                content_types = Some(splice_bytes(&ct, vec![(s.start, s.end, String::new())]));
            }
        }
    }
    if new_rels != wb_rels {
        changed.insert(wb_rels_part, new_rels);
    }
    if let Some(ct) = content_types {
        changed.insert("[Content_Types].xml".into(), ct);
    }

    write_package(&mut pkg, dst, &changed, &spliced, &added, &deleted)?;
    Ok(Edited { charts: messages })
}

fn write_package(
    pkg: &mut Package,
    dst: &str,
    changed: &BTreeMap<String, Vec<u8>>,
    spliced: &BTreeMap<String, Vec<(usize, usize, String)>>,
    added: &[(String, Vec<u8>)],
    deleted: &HashSet<String>,
) -> Result<(), Failure> {
    let io = |e: std::io::Error| Failure::Write(e.to_string());
    let z = |e: zip::result::ZipError| Failure::Write(e.to_string());
    let (file, staged) = crate::staging_file(dst).map_err(io)?;
    let mut w = ZipWriter::new(std::io::BufWriter::new(file));
    for i in 0..pkg.zip.len() {
        let f = pkg
            .zip
            .by_index_raw(i)
            .map_err(|e| Failure::Corrupt(e.to_string()))?;
        let name = f
            .name()
            .map(|n| n.into_owned())
            .map_err(|e| Failure::Corrupt(e.to_string()))?;
        if deleted.contains(&name) {
            continue;
        }
        let modified = f.last_modified();
        let read_again;
        let data: &[u8] = if let Some(data) = changed.get(&name) {
            drop(f);
            data
        } else if let Some(sp) = spliced.get(&name) {
            drop(f);
            let xml = pkg
                .read(&name)?
                .ok_or_else(|| Failure::Corrupt(format!("its part {name} cannot be read")))?;
            read_again = splice_bytes(&xml, sp.clone());
            &read_again
        } else {
            w.raw_copy_file(f).map_err(z)?;
            continue;
        };
        let mut opts = SimpleFileOptions::default()
            .compression_method(CompressionMethod::Deflated)
            .large_file(data.len() as u64 >= u32::MAX as u64);
        if let Some(t) = modified {
            opts = opts.last_modified_time(t);
        }
        w.start_file(name, opts).map_err(z)?;
        w.write_all(data).map_err(io)?;
    }
    for (name, data) in added {
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        w.start_file(name.as_str(), opts).map_err(z)?;
        w.write_all(data).map_err(io)?;
    }
    let out = w.finish().map_err(z)?;
    let file = out
        .into_inner()
        .map_err(|e| Failure::Write(e.to_string()))?;
    file.sync_all().map_err(io)?;
    staged.keep();
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn new_ids_never_wrap_to_zero() {
        let mut ids = FreeIds::new([1, u32::MAX].into_iter());
        assert_eq!((ids.take(), ids.take()), (2, 3));
        let mut ids = FreeIds::new([3, 1].into_iter());
        assert_eq!(ids.take(), 4);
        assert_eq!(FreeIds::new(std::iter::empty()).take(), 1);
    }

    #[test]
    fn parts_must_be_utf8_text_starting_with_a_tag() {
        assert!(utf8_xml(b""));
        assert!(utf8_xml(b"<a/>"));
        assert!(utf8_xml(b"\xEF\xBB\xBF\r\n <a>caf\xC3\xA9</a>"));
        // "<?xml" in EBCDIC (CP037).
        assert!(!utf8_xml(b"\x4C\x6F\xA7\x94\x93"));
        // Latin-1 text with no declaration.
        assert!(!utf8_xml(b"<a>caf\xE9</a>"));
    }

    #[test]
    fn only_utf8_parts_are_edited() {
        let ok: &[&[u8]] = &[
            b"<worksheet/>",
            b"<?xml version=\"1.0\"?><worksheet/>",
            b"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<a/>",
            b"\xEF\xBB\xBF<?xml version='1.0' encoding = 'utf8'?><a/>",
        ];
        for x in ok {
            assert_eq!(foreign_encoding(x), None, "{}", String::from_utf8_lossy(x));
        }
        let refused: &[(&[u8], &str)] = &[
            (
                b"<?xml version=\"1.0\" encoding=\"ISO-8859-1\"?><a/>",
                "ISO-8859-1",
            ),
            (
                b"<?xml version=\"1.0\" encoding='US-ASCII'?><a/>",
                "US-ASCII",
            ),
            (b"\xFF\xFE<\0a\0/\0>\0", "UTF-16"),
            (b"\xFE\xFF\0<\0a\0/\0>", "UTF-16"),
            (b"<\0?\0x\0m\0l\0", "UTF-16"),
            (
                b"<?xml version=\"1.0\" encoding=UTF-8?><a/>",
                "an unreadable encoding",
            ),
        ];
        for (x, enc) in refused {
            assert_eq!(foreign_encoding(x).as_deref(), Some(*enc));
        }
    }

    #[test]
    fn a_relationship_id_needs_the_relationships_namespace() {
        let rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let outer = vec![format!(
            r#"<workbook xmlns:rel="{rels}" xmlns:o="urn:other">"#
        )];
        assert_eq!(
            rel_id(r#"<sheet name="Births" rel:id = "rId1"/>"#, &outer).as_deref(),
            Some("rId1")
        );
        assert_eq!(
            rel_id(
                r#"<sheet name="Births" o:id="rId2" rel:id="rId1"/>"#,
                &outer
            )
            .as_deref(),
            Some("rId1")
        );
        assert_eq!(
            rel_id(r#"<sheet name="Births" o:id="rId2"/>"#, &outer),
            None
        );
        assert_eq!(
            rel_id(r#"<sheet name="Births" x:id="rId2"/>"#, &outer),
            None
        );
        let foreign = vec![r#"<workbook xmlns:r="urn:other">"#.to_string()];
        assert_eq!(
            rel_id(r#"<sheet name="Births" r:id="rId2"/>"#, &foreign),
            None
        );
    }

    const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    fn package(path: &str) {
        let parts: Vec<(&str, String)> = vec![
            ("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/></Types>".into()),
            ("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>".into()),
            ("xl/workbook.xml", format!("<workbook xmlns=\"{MAIN}\" xmlns:r=\"{REL_NS}\"><bookViews><workbookView activeTab=\"1\"/></bookViews><sheets><sheet name=\"A\" sheetId=\"1\" r:id=\"rId1\"/><sheet name=\"B\" sheetId=\"2\" r:id=\"rId2\"/></sheets><definedNames><definedName name=\"_xlnm.Print_Area\" localSheetId=\"1\">B!$A$1:$B$2</definedName></definedNames></workbook>")),
            ("xl/_rels/workbook.xml.rels", format!("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{WORKSHEET_TYPE}\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"{WORKSHEET_TYPE}\" Target=\"worksheets/sheet2.xml\"/><Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>")),
            ("xl/worksheets/sheet1.xml", format!("<worksheet xmlns=\"{MAIN}\"><sheetData/></worksheet>")),
            ("xl/worksheets/sheet2.xml", format!("<worksheet xmlns=\"{MAIN}\"><dimension ref=\"A1\"/><sheetData><row r=\"1\"><c r=\"A1\" s=\"1\"><v>1</v></c></row></sheetData></worksheet>")),
            ("xl/styles.xml", format!("<styleSheet xmlns=\"{MAIN}\"><fonts count=\"1\"><font/></fonts><fills count=\"1\"><fill/></fills><borders count=\"1\"><border/></borders><cellXfs count=\"2\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/><xf numFmtId=\"3\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellXfs></styleSheet>")),
        ];
        let mut w = ZipWriter::new(File::create(path).unwrap());
        for (name, data) in parts {
            w.start_file(name, SimpleFileOptions::default()).unwrap();
            w.write_all(data.as_bytes()).unwrap();
        }
        w.finish().unwrap();
    }

    fn read(path: &str, name: &str) -> String {
        let mut z = ZipArchive::new(File::open(path).unwrap()).unwrap();
        let mut s = String::new();
        z.by_name(name).unwrap().read_to_string(&mut s).unwrap();
        s
    }

    fn plan<'a>(
        sheet: &'a str,
        after: Option<&'a str>,
        blocks: &'a [i32],
        kinds: &'a [i32],
        dclass: &'a [i32],
        nums: &'a [f64],
    ) -> EditPlan<'a> {
        EditPlan {
            fmt_ints: &[],
            fmt_size: &[],
            fmt_font: vec![],
            fmt_numfmt: vec![],
            sheet,
            after,
            ints: &[0, -1, -1],
            width_cols: &[],
            width_vals: &[],
            merges: &[],
            blocks,
            kinds,
            fmts: &[-1, -1],
            dclass,
            nums,
            strs: vec![],
            pieces: &[],
        }
    }

    #[test]
    fn a_new_sheet_moves_later_sheet_positions_and_adds_calc_pr() {
        let dir = std::env::temp_dir().join(format!("xlkit-edit-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let src = dir.join("src.xlsx").to_string_lossy().into_owned();
        let dst = dir.join("dst.xlsx").to_string_lossy().into_owned();
        package(&src);
        let p = plan("New", Some("A"), &[0, 0, 1], &[1], &[0], &[5.0]);
        let p = EditPlan { fmts: &[-1], ..p };
        edit(&src, &dst, &p).unwrap();
        let wb = read(&dst, "xl/workbook.xml");
        assert!(wb.contains("<sheet name=\"A\" sheetId=\"1\" r:id=\"rId1\"/><sheet name=\"New\" sheetId=\"3\" r:id=\"rId4\"/><sheet name=\"B\""));
        assert!(wb.contains("localSheetId=\"2\""));
        assert!(wb.contains("<workbookView activeTab=\"2\"/>"));
        assert!(wb.contains("</definedNames><calcPr fullCalcOnLoad=\"1\"/></workbook>"));
        assert!(read(&dst, "xl/_rels/workbook.xml.rels").contains("Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet3.xml\""));
        assert!(
            read(&dst, "[Content_Types].xml").contains("PartName=\"/xl/worksheets/sheet3.xml\"")
        );
        assert!(read(&dst, "xl/worksheets/sheet3.xml").contains("<c r=\"A1\"><v>5</v></c>"));
        // Parts not written are the same bytes.
        assert_eq!(
            read(&dst, "xl/worksheets/sheet2.xml"),
            read(&src, "xl/worksheets/sheet2.xml")
        );
        assert_eq!(read(&dst, "xl/styles.xml"), read(&src, "xl/styles.xml"));
    }

    /// `package()` with a formula in B!A1 and a calculation chain, with
    /// `rels` and `types` added at the end of the workbook relationships
    /// and of the content types.
    fn chain_package(path: &str, rels: &str, types: &str) {
        let plain = format!("{path}.plain");
        package(&plain);
        let mut z = ZipArchive::new(File::open(&plain).unwrap()).unwrap();
        let mut w = ZipWriter::new(File::create(path).unwrap());
        for i in 0..z.len() {
            let mut f = z.by_index(i).unwrap();
            let name = f.name().unwrap().into_owned();
            let mut data = String::new();
            f.read_to_string(&mut data).unwrap();
            let data = match name.as_str() {
                "xl/_rels/workbook.xml.rels" => data.replace(
                    "</Relationships>",
                    &format!("<Relationship Id=\"rId9\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain\" Target=\"calcChain.xml\"/>{rels}</Relationships>"),
                ),
                "[Content_Types].xml" => data.replace(
                    "</Types>",
                    &format!("<Override PartName=\"/xl/calcChain.xml\" ContentType=\"{CALC_CHAIN_TYPE}\"/>{types}</Types>"),
                ),
                "xl/worksheets/sheet2.xml" => data.replace("<v>1</v>", "<f>1+1</f><v>2</v>"),
                _ => data,
            };
            w.start_file(name, SimpleFileOptions::default()).unwrap();
            w.write_all(data.as_bytes()).unwrap();
        }
        w.start_file("xl/calcChain.xml", SimpleFileOptions::default())
            .unwrap();
        w.write_all(
            format!("<calcChain xmlns=\"{MAIN}\"><c r=\"A1\" i=\"2\"/></calcChain>").as_bytes(),
        )
        .unwrap();
        w.finish().unwrap();
    }

    #[test]
    fn only_a_calculation_chain_laid_out_as_excel_writes_it_is_removed() {
        let dir = std::env::temp_dir().join(format!("xlkit-edit-chain-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let src = dir.join("src.xlsx").to_string_lossy().into_owned();
        let dst = dir.join("dst.xlsx").to_string_lossy().into_owned();
        let p = plan("B", None, &[0, 0, 1], &[1], &[0], &[5.0]);
        let p = EditPlan { fmts: &[-1], ..p };
        let has_chain = |path: &str| {
            ZipArchive::new(File::open(path).unwrap())
                .unwrap()
                .by_name("xl/calcChain.xml")
                .is_ok()
        };
        chain_package(&src, "", "");
        edit(&src, &dst, &p).unwrap();
        assert!(!has_chain(&dst));
        assert!(!read(&dst, "xl/_rels/workbook.xml.rels").contains("calcChain"));
        assert!(!read(&dst, "[Content_Types].xml").contains("calcChain"));
        // Any other mention of the chain, well-formed or not, keeps it.
        let odd = [
            ("<Relationship Id=\"rIdX\" Type=\"urn:x\" Target=\"/xl/./calcChain.xml\"/>", ""),
            ("<Relationship Type=\"urn:x\" Target=\"calcChain.xml\"/>", ""),
            ("<Relationship Id=\"rIdX\" Type=\"urn:x\" Target=\"calcChain/../styles.xml\"/>", ""),
            ("", "<Wrapper><Wrapper></Wrapper><Override PartName=\"/xl/calcChain.xml\" ContentType=\"application/xml\"/></Wrapper>"),
            ("", "<!-- calcChain -->"),
        ];
        for (rels, types) in odd {
            std::fs::remove_file(&dst).ok();
            chain_package(&src, rels, types);
            edit(&src, &dst, &p).unwrap();
            assert!(has_chain(&dst), "{rels}{types}");
        }
    }

    #[test]
    fn a_new_sheet_is_added_to_prefixed_relationships_and_content_types() {
        let dir = std::env::temp_dir().join(format!("xlkit-edit-pfx-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let plain = dir.join("plain.xlsx").to_string_lossy().into_owned();
        let src = dir.join("src.xlsx").to_string_lossy().into_owned();
        let dst = dir.join("dst.xlsx").to_string_lossy().into_owned();
        package(&plain);
        // The same package with the workbook's relationships and the
        // content types in prefixed form, as XML allows.
        let mut z = ZipArchive::new(File::open(&plain).unwrap()).unwrap();
        let mut w = ZipWriter::new(File::create(&src).unwrap());
        for i in 0..z.len() {
            let mut f = z.by_index(i).unwrap();
            let name = f.name().unwrap().into_owned();
            let mut data = String::new();
            f.read_to_string(&mut data).unwrap();
            let data = match name.as_str() {
                "xl/_rels/workbook.xml.rels" => data
                    .replace("<Relationships xmlns=", "<pkg:Relationships xmlns:pkg=")
                    .replace("<Relationship ", "<pkg:Relationship ")
                    .replace("</Relationships>", "</pkg:Relationships>"),
                "[Content_Types].xml" => data
                    .replace("<Types xmlns=", "<ct:Types xmlns:ct=")
                    .replace("<Default ", "<ct:Default ")
                    .replace("<Override ", "<ct:Override ")
                    .replace("</Types>", "</ct:Types>"),
                _ => data,
            };
            w.start_file(name, SimpleFileOptions::default()).unwrap();
            w.write_all(data.as_bytes()).unwrap();
        }
        w.finish().unwrap();
        let p = plan("New", Some("A"), &[0, 0, 1], &[1], &[0], &[5.0]);
        let p = EditPlan { fmts: &[-1], ..p };
        edit(&src, &dst, &p).unwrap();
        let rels = read(&dst, "xl/_rels/workbook.xml.rels");
        assert!(rels.contains("<pkg:Relationship Id=\"rId4\""), "{rels}");
        assert!(rels.ends_with("Target=\"worksheets/sheet3.xml\"/></pkg:Relationships>"));
        let ct = read(&dst, "[Content_Types].xml");
        assert!(ct.ends_with("<ct:Override PartName=\"/xl/worksheets/sheet3.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></ct:Types>"), "{ct}");
    }

    #[test]
    fn a_range_the_sheet_merges_exactly_is_not_asked_for_again() {
        let xml = format!("<worksheet xmlns=\"{MAIN}\"><sheetData/><mergeCells count=\"2\"><mergeCell ref=\"$B$2:$F$2\"/><mergeCell ref=\"h1:i3\"/></mergeCells></worksheet>");
        // B2:F2 and H1:I3 are there; B2:E2 only overlaps B2:F2; A5:B5 is new.
        let asked = vec![[1, 1, 1, 5], [0, 7, 2, 8], [1, 1, 1, 4], [4, 0, 4, 1]];
        assert_eq!(
            not_merged(xml.as_bytes(), asked).unwrap(),
            vec![[1, 1, 1, 4], [4, 0, 4, 1]]
        );
        let none = format!("<worksheet xmlns=\"{MAIN}\"><sheetData/></worksheet>");
        assert_eq!(
            not_merged(none.as_bytes(), vec![[1, 1, 1, 5]]).unwrap(),
            vec![[1, 1, 1, 5]]
        );
    }

    #[test]
    fn a_merge_asked_for_again_is_kept_once_and_added_to_a_replaced_sheet() {
        let dir = std::env::temp_dir().join(format!("xlkit-edit-merge-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let plain = dir.join("plain.xlsx").to_string_lossy().into_owned();
        let src = dir.join("src.xlsx").to_string_lossy().into_owned();
        let dst = dir.join("dst.xlsx").to_string_lossy().into_owned();
        package(&plain);
        // Sheet B with A1:B1 merged, written `$a$1:b1`, as Excel does not.
        let mut z = ZipArchive::new(File::open(&plain).unwrap()).unwrap();
        let mut w = ZipWriter::new(File::create(&src).unwrap());
        for i in 0..z.len() {
            let mut f = z.by_index(i).unwrap();
            let name = f.name().unwrap().into_owned();
            let mut data = String::new();
            f.read_to_string(&mut data).unwrap();
            if name == "xl/worksheets/sheet2.xml" {
                data = data.replace(
                    "</sheetData>",
                    "</sheetData><mergeCells count=\"1\"><mergeCell ref=\"$a$1:b1\"/></mergeCells>",
                );
            }
            w.start_file(name, SimpleFileOptions::default()).unwrap();
            w.write_all(data.as_bytes()).unwrap();
        }
        w.finish().unwrap();
        // A1 = 5, merging `merges`; `ints[0]` is 1 to replace the sheet.
        let p = |ints: &'static [i32], merges: &'static [i32]| EditPlan {
            fmts: &[-1],
            ints,
            merges,
            ..plan("B", None, &[0, 0, 1], &[1], &[0], &[5.0])
        };
        // Editing cells: A1:B1 is left as it is; A1:C1 overlaps it.
        edit(&src, &dst, &p(&[0, -1, -1], &[0, 0, 0, 1])).unwrap();
        let sheet = read(&dst, "xl/worksheets/sheet2.xml");
        assert!(
            sheet.contains("<mergeCells count=\"1\"><mergeCell ref=\"$a$1:b1\"/></mergeCells>"),
            "{sheet}"
        );
        std::fs::remove_file(&dst).ok();
        assert!(matches!(
            edit(&src, &dst, &p(&[0, -1, -1], &[0, 0, 0, 2])),
            Err(Failure::MergeOverlap(_))
        ));
        // Replacing the sheet clears its merged ranges, so A1:B1 is added.
        std::fs::remove_file(&dst).ok();
        edit(&src, &dst, &p(&[1, -1, -1], &[0, 0, 0, 1])).unwrap();
        let sheet = read(&dst, "xl/worksheets/sheet2.xml");
        assert_eq!(sheet.matches("<mergeCell ").count(), 1, "{sheet}");
        assert!(sheet.contains("<mergeCell ref=\"A1:B1\"/>"), "{sheet}");
    }

    #[test]
    fn a_date_takes_a_date_format_and_keeps_the_cell_format_otherwise() {
        let dir = std::env::temp_dir().join(format!("xlkit-edit2-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let src = dir.join("src.xlsx").to_string_lossy().into_owned();
        let dst = dir.join("dst.xlsx").to_string_lossy().into_owned();
        package(&src);
        let p = plan("B", None, &[0, 0, 2], &[1, 1], &[2, 0], &[45306.0, 7.0]);
        edit(&src, &dst, &p).unwrap();
        let sheet = read(&dst, "xl/worksheets/sheet2.xml");
        assert!(
            sheet.contains("<c r=\"A1\" s=\"2\"><v>45306</v></c>"),
            "{sheet}"
        );
        assert!(
            sheet.contains("<row r=\"2\"><c r=\"A2\"><v>7</v></c></row>"),
            "{sheet}"
        );
        assert!(sheet.contains("<dimension ref=\"A1:A2\"/>"));
        let styles = read(&dst, "xl/styles.xml");
        assert!(styles.contains(
            "<numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"yyyy-mm-dd\"/></numFmts>"
        ));
        assert!(styles.contains("<cellXfs count=\"3\">"));
    }
}
