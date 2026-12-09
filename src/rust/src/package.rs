//! Reading parts of the .xlsx package that calamine keeps private.
//!
//! calamine gives an Excel table's body but not the table's own `ref`
//! or how many header rows it has, so a table without a header row, or
//! with only its header, cannot be placed from what it returns. This
//! reads each table's definition from the package: the workbook's sheets
//! and their relationships, then each table part.

use crate::read::Failure;
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use quick_xml::{NsReader, Reader, XmlVersion};
use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::{BufReader, Read, Seek};
use zip::ZipArchive;

/// An Excel table as its definition gives it.
pub struct TableDef {
    pub name: String,
    pub sheet: String,
    /// The table's cells, header and totals rows included, as 1-based
    /// (first row, first column, last row, last column).
    pub cells: [i32; 4],
    pub header_rows: i32,
    pub totals_rows: i32,
}

fn part(zip: &mut ZipArchive<BufReader<File>>, name: &str) -> Option<String> {
    let mut f = zip.by_name(name).ok()?;
    let mut s = String::new();
    f.read_to_string(&mut s).ok()?;
    Some(s)
}

/// Call `f` with the `wanted` attributes of each element with this local
/// name in part `name`, in order, until it returns false. The part is
/// read as it unzips, and only the attributes asked for are kept: a part
/// of a small file can unzip to hundreds of megabytes, and keeping every
/// element of it, or reading on past what is needed, would take far more
/// memory and time than the file is worth. An attribute is found by its
/// name as written (`r:id`), or else by its local name (`id`), since
/// relationship ids can have any prefix.
fn each_element<R: Read + Seek>(
    zip: &mut ZipArchive<R>,
    name: &str,
    local: &str,
    wanted: &[&str],
    mut f: impl FnMut(Vec<Option<String>>) -> bool,
) {
    let Ok(entry) = zip.by_name(name) else {
        return;
    };
    let mut reader = Reader::from_reader(BufReader::new(entry));
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) if e.local_name().as_ref() == local => {
                let mut found: Vec<Option<String>> = vec![None; wanted.len()];
                let mut exact = vec![false; wanted.len()];
                for a in e.attributes().flatten() {
                    let full = a.key.as_ref();
                    let key = a.key.local_name();
                    for (i, w) in wanted.iter().enumerate() {
                        let is_full = full == *w;
                        if exact[i] || !(is_full || (key.as_ref() == *w && found[i].is_none())) {
                            continue;
                        }
                        let value = a
                            .normalized_value(XmlVersion::Implicit1_0)
                            .map(|v| v.into_owned())
                            .unwrap_or_default();
                        found[i] = Some(value);
                        exact[i] = is_full;
                    }
                }
                if !f(found) {
                    break;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
}

/// Resolve a relationship target against the folder of the part that has it.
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

/// The relationships part of a part.
fn rels_name(part_name: &str) -> String {
    match part_name.rfind('/') {
        Some(i) => format!("{}/_rels/{}.rels", &part_name[..i], &part_name[i + 1..]),
        None => format!("_rels/{part_name}.rels"),
    }
}

fn rels<R: Read + Seek>(
    zip: &mut ZipArchive<R>,
    part_name: &str,
) -> HashMap<String, (String, String)> {
    let dir = part_name.rfind('/').map_or("", |i| &part_name[..i]);
    let rels_name = rels_name(part_name);
    let mut out = HashMap::new();
    each_element(
        zip,
        &rels_name,
        "Relationship",
        &["Id", "Type", "Target"],
        |r| {
            if let [Some(id), typ, Some(target)] = r.as_slice() {
                let typ = typ.clone().unwrap_or_default();
                out.insert(id.clone(), (typ, resolve(dir, target)));
            }
            true
        },
    );
    out
}

/// A table's `ref`, such as "A2:B3", as 1-based `[r1, c1, r2, c2]`: None
/// unless both corners are on the sheet and in order.
fn cells(r: &str) -> Option<[i32; 4]> {
    let [r1, c1, r2, c2] = crate::splice::parse_range(&r.to_ascii_uppercase())?;
    if r1 > r2 || c1 > c2 {
        return None;
    }
    Some([r1 as i32 + 1, c1 as i32 + 1, r2 as i32 + 1, c2 as i32 + 1])
}

/// Each defined name with content, in document order (as calamine lists
/// them), with the sheet position it belongs to (`localSheetId`), or -1
/// for one of the whole workbook. calamine drops the position.
pub fn defined_name_scopes(path: &str) -> Result<Vec<(String, i32)>, Failure> {
    let file = File::open(path).map_err(|e| Failure::Io(e.to_string()))?;
    let mut zip =
        ZipArchive::new(BufReader::new(file)).map_err(|e| Failure::NotZip(e.to_string()))?;
    crate::read::check_inflation(&mut zip)?;
    let Some(xml) = part(&mut zip, "xl/workbook.xml") else {
        return Ok(Vec::new());
    };
    let mut reader = Reader::from_str(&xml);
    let mut out = Vec::new();
    loop {
        match reader.read_event() {
            // calamine reads a self-closing tag as an empty one, and lists
            // only names that have a `name`.
            Ok(Event::Start(e)) | Ok(Event::Empty(e))
                if e.local_name().as_ref() == "definedName" =>
            {
                let mut name = None;
                let mut scope = -1;
                for a in e.attributes().flatten() {
                    let value = a
                        .normalized_value(XmlVersion::Implicit1_0)
                        .unwrap_or_default();
                    match a.key.as_ref() {
                        "name" => name = Some(value.into_owned()),
                        "localSheetId" => scope = value.trim().parse().unwrap_or(-1),
                        _ => {}
                    }
                }
                if let Some(name) = name {
                    out.push((name, scope));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    Ok(out)
}

/// Refuse a workbook that lists two sheets with one name (in any case),
/// or two sheets with one part. Excel makes neither, and each would let a
/// small file be read as many large sheets: `read_sheets()` reads each
/// sheet it lists, so thousands of sheets that are all one part, or all
/// named as one large sheet is, would each read that sheet again.
///
/// calamine finds parts whatever the case of their names, and its
/// workbook through the package's relationships, so this refuses a file
/// with two parts whose names differ only in case, and one whose workbook
/// is not `xl/workbook.xml`: the sheets checked here are then the sheets
/// calamine reads.
pub fn check_sheets<R: Read + Seek>(zip: &mut ZipArchive<R>) -> Result<(), Failure> {
    let mut lower: HashMap<String, String> = HashMap::new();
    for i in 0..zip.len() {
        let Ok(f) = zip.by_index_raw(i) else { continue };
        let Ok(name) = f.name().map(|n| n.into_owned()) else {
            continue;
        };
        if name.contains('\\') {
            return Err(Failure::Corrupt(format!(
                "its part {name} has a backslash in its name"
            )));
        }
        if let Some(other) = lower.insert(name.to_ascii_lowercase(), name.clone()) {
            return Err(Failure::Corrupt(format!(
                "it has parts named {other} and {name}, which differ only in case"
            )));
        }
    }
    // calamine finds these by any case; xlkit's editor and table reader by
    // these exact names.
    for exact in [
        "_rels/.rels",
        "xl/workbook.xml",
        "xl/_rels/workbook.xml.rels",
    ] {
        if let Some(found) = lower.get(exact) {
            if found != exact {
                return Err(Failure::Corrupt(format!(
                    "its part {found} is not named {exact}, as xlkit reads it"
                )));
            }
        }
    }
    if lower.contains_key("_rels/.rels") {
        let mut target = None;
        strict_rels(zip, "_rels/.rels", |_, typ, t| {
            if typ.ends_with("/relationships/officeDocument") {
                target = Some(t);
            }
        })?;
        if let Some(t) = target {
            if !t
                .strip_prefix('/')
                .unwrap_or(&t)
                .eq_ignore_ascii_case("xl/workbook.xml")
            {
                return Err(Failure::Corrupt(format!(
                    "its workbook is the part {t}, and xlkit reads only xl/workbook.xml"
                )));
            }
        }
    }
    if !lower.contains_key("xl/workbook.xml") {
        return Ok(()); // calamine says what is wrong
    }
    let workbook = "xl/workbook.xml".to_string();
    let mut wb_rels = HashMap::new();
    if lower.contains_key("xl/_rels/workbook.xml.rels") {
        strict_rels(zip, "xl/_rels/workbook.xml.rels", |id, _, target| {
            wb_rels.insert(id, resolve("xl", &target).to_ascii_lowercase());
        })?;
    }
    // Each sheet must have a name and exactly one relationship id, in the
    // relationships namespace: calamine takes the last attribute named
    // `id` whatever its prefix, so a tag with two could mean one sheet
    // here and another there.
    const RELS: [&str; 2] = [
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "http://purl.oclc.org/ooxml/officeDocument/relationships",
    ];
    let mut names = HashSet::new();
    let mut parts: HashMap<String, String> = HashMap::new();
    let mut failure = None;
    let entry = zip
        .by_name(&workbook)
        .map_err(|e| Failure::Corrupt(e.to_string()))?;
    let compressed = entry.compressed_size();
    let mut defined = 0u64;
    let mut reader = NsReader::from_reader(BufReader::new(entry));
    calamine_config(reader.config_mut());
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) if e.local_name().as_ref() == "definedName" => {
                defined += 1;
            }
            Ok(Event::Start(e)) if e.local_name().as_ref() == "sheet" => {
                let mut name = None;
                let mut ids = Vec::new();
                let mut attrs = Vec::new();
                for a in e.attributes() {
                    match a {
                        Ok(a) => attrs.push(a),
                        Err(err) => {
                            failure = Some(format!("its workbook could not be read: {err}"));
                            break;
                        }
                    }
                }
                if failure.is_some() {
                    break;
                }
                // A name with an empty prefix or local part, or two colons,
                // could be read as an id by one reader and not another.
                let odd = attrs.iter().find(|a| {
                    let k: &str = a.key.as_ref();
                    k.matches(':').count() > 1 || k.starts_with(':') || k.ends_with(':')
                });
                if let Some(a) = odd {
                    let k: &str = a.key.as_ref();
                    failure = Some(format!("its workbook has a sheet attribute named \"{k}\""));
                    break;
                }
                for a in attrs {
                    let (ns, local) = reader.resolver().resolve_attribute(a.key);
                    let value = || {
                        a.normalized_value(XmlVersion::Implicit1_0)
                            .map(|v| v.into_owned())
                            .unwrap_or_default()
                    };
                    if local.as_ref() == "name" && a.key.prefix().is_none() {
                        name = Some(value());
                    } else if local.as_ref() == "id" {
                        let rels = matches!(ns, ResolveResult::Bound(n) if RELS.iter().any(|r| n.as_ref() == *r));
                        ids.push((rels, value()));
                    }
                }
                let Some(name) = name else {
                    failure = Some("one of its sheets has no name".to_string());
                    break;
                };
                let rid = match ids.as_slice() {
                    [(true, rid)] => rid.clone(),
                    _ => {
                        failure = Some(format!(
                            "its sheet \"{name}\" does not have exactly one relationship id"
                        ));
                        break;
                    }
                };
                if !names.insert(name.to_lowercase()) {
                    failure = Some(format!("it has two sheets named \"{name}\""));
                    break;
                }
                if let Some(part) = wb_rels.get(&rid) {
                    if let Some(other) = parts.insert(part.clone(), name.clone()) {
                        failure = Some(format!(
                            "its sheets \"{other}\" and \"{name}\" are both the part {part}"
                        ));
                        break;
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(err) => {
                failure = Some(format!("its workbook could not be read: {err}"));
                break;
            }
            _ => {}
        }
        buf.clear();
    }
    match failure {
        Some(m) => Err(Failure::Corrupt(m)),
        None => crate::read::check_elements(defined, compressed, "defined names", &workbook),
    }
}

/// Read as calamine reads XML.
fn calamine_config(config: &mut quick_xml::reader::Config) {
    config.check_end_names = false;
    config.trim_text(false);
    config.check_comments = false;
    config.expand_empty_elements = true;
}

/// The most relationships a workbook's relationships part may have: one
/// for each sheet, and a few more. Excel's own workbooks have far fewer.
const MOST_RELATIONSHIPS: usize = 100_000;

/// Call `f` with the Id, Type and Target of each relationship in a
/// relationships part, read as calamine reads them: within the first
/// `Relationships` element. Anything calamine or xlkit's editor could read
/// differently is an error: a relationship without an Id or Target, two
/// with one Id, one outside that element, a reader or attribute error, an
/// Id or Target written with entities or white space that normalizing
/// would change, or more than `MOST_RELATIONSHIPS`.
fn strict_rels<R: Read + Seek>(
    zip: &mut ZipArchive<R>,
    name: &str,
    mut f: impl FnMut(String, String, String),
) -> Result<(), Failure> {
    let bad = |e: String| Failure::Corrupt(format!("its part {name} could not be read: {e}"));
    let entry = zip.by_name(name).map_err(|e| bad(e.to_string()))?;
    let mut reader = Reader::from_reader(BufReader::new(entry));
    calamine_config(reader.config_mut());
    let mut buf = Vec::new();
    // 0 before the Relationships element, 1 inside it, 2 after it.
    let mut stage = 0;
    let mut ids = HashSet::new();
    loop {
        match reader
            .read_event_into(&mut buf)
            .map_err(|e| bad(e.to_string()))?
        {
            Event::Start(e) if e.local_name().as_ref() == "Relationships" => {
                if stage != 0 {
                    return Err(bad("it has a second list of relationships".to_string()));
                }
                stage = 1;
            }
            Event::End(e) if e.local_name().as_ref() == "Relationships" && stage == 1 => stage = 2,
            Event::Start(e) if e.local_name().as_ref() == "Relationship" => {
                if stage != 1 {
                    return Err(bad("it has a relationship outside its list".to_string()));
                }
                let (mut id, mut typ, mut target) = (None, String::new(), None);
                for a in e.attributes() {
                    let a = a.map_err(|e| bad(e.to_string()))?;
                    let value = a
                        .normalized_value(XmlVersion::Implicit1_0)
                        .map_err(|e| bad(e.to_string()))?
                        .into_owned();
                    let raw = a.value.as_ref() == value.as_str();
                    match a.key.as_ref() {
                        "Id" | "Target" if !raw => {
                            return Err(bad(format!(
                                "a relationship's {} is written oddly",
                                a.key.as_ref()
                            )))
                        }
                        "Id" => id = Some(value),
                        "Type" => typ = value,
                        "Target" => target = Some(value),
                        _ => {}
                    }
                }
                let (Some(id), Some(target)) = (id, target) else {
                    return Err(bad("a relationship has no Id or no Target".to_string()));
                };
                if ids.len() >= MOST_RELATIONSHIPS {
                    return Err(bad(format!(
                        "it has more than {MOST_RELATIONSHIPS} relationships"
                    )));
                }
                if !ids.insert(id.clone()) {
                    return Err(bad(format!("it has two relationships with id \"{id}\"")));
                }
                f(id, typ, target);
            }
            Event::Eof if stage == 2 => return Ok(()),
            Event::Eof => return Err(bad("it ends before its relationships do".to_string())),
            _ => {}
        }
        buf.clear();
    }
}

pub fn tables(path: &str) -> Result<Vec<TableDef>, Failure> {
    let file = File::open(path).map_err(|e| Failure::Io(e.to_string()))?;
    let mut zip =
        ZipArchive::new(BufReader::new(file)).map_err(|e| Failure::NotZip(e.to_string()))?;
    crate::read::check_inflation(&mut zip)?;
    let workbook = "xl/workbook.xml";
    if zip.index_for_name(workbook).is_none() {
        return Ok(Vec::new());
    }
    let wb_rels = rels(&mut zip, workbook);
    let mut sheets = Vec::new();
    each_element(&mut zip, workbook, "sheet", &["name", "r:id", "id"], |s| {
        if let [Some(name), rid, id] = s.as_slice() {
            if let Some(rid) = rid.as_ref().or(id.as_ref()) {
                sheets.push((name.clone(), rid.clone()));
            }
        }
        true
    });
    // Each sheet part's relationships, and each table part, are read
    // once, however many sheets or relationships name them: a file can
    // name one large part many thousands of times.
    let index: HashMap<String, usize> = (0..zip.len())
        .filter_map(|i| {
            let f = zip.by_index_raw(i).ok()?;
            let name = f.name().ok()?.into_owned();
            Some((name, i))
        })
        .collect();
    let mut seen_parts = HashSet::new();
    let mut seen_tables = HashSet::new();
    let mut out = Vec::new();
    for (name, rid) in sheets {
        let Some((_, sheet_part)) = wb_rels.get(&rid) else {
            continue;
        };
        let Some(&at) = index.get(sheet_part) else {
            continue;
        };
        if !seen_parts.insert(at) {
            continue;
        }
        if !index.contains_key(&rels_name(sheet_part)) {
            continue;
        }
        let targets = rels(&mut zip, sheet_part)
            .into_values()
            .filter(|(typ, _)| typ.ends_with("/table"))
            .map(|(_, target)| target);
        for target in targets {
            let Some(&at) = index.get(&target) else {
                continue;
            };
            if !seen_tables.insert(at) {
                continue;
            }
            const WANTED: [&str; 5] = [
                "ref",
                "displayName",
                "name",
                "headerRowCount",
                "totalsRowCount",
            ];
            let mut def = None;
            each_element(&mut zip, &target, "table", &WANTED, |d| {
                def = Some(d);
                false
            });
            let Some(def) = def else {
                continue;
            };
            let Some(c) = def[0].as_deref().and_then(cells) else {
                continue;
            };
            let count = |i: usize, default: i32| {
                def[i]
                    .as_deref()
                    .and_then(|v| v.parse().ok())
                    .unwrap_or(default)
            };
            out.push(TableDef {
                name: def[1]
                    .clone()
                    .or_else(|| def[2].clone())
                    .unwrap_or_default(),
                sheet: name.clone(),
                cells: c,
                header_rows: count(3, 1),
                totals_rows: count(4, 0),
            });
        }
    }
    out.sort_by(|a, b| a.name.cmp(&b.name));
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn targets_resolve_against_their_folder() {
        assert_eq!(
            resolve("xl/worksheets", "../tables/table1.xml"),
            "xl/tables/table1.xml"
        );
        assert_eq!(
            resolve("xl", "worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
        assert_eq!(
            resolve("xl", "/xl/worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
    }

    #[test]
    fn each_table_part_is_read_once() {
        use std::io::Write;
        let r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let path = std::env::temp_dir().join(format!("xlkit-tables-{}.xlsx", std::process::id()));
        let mut zip = zip::ZipWriter::new(File::create(&path).unwrap());
        let opts = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        let mut put = |name: &str, body: String| {
            zip.start_file(name, opts).unwrap();
            zip.write_all(body.as_bytes()).unwrap();
        };
        // Two sheets share one part, whose relationships name the same
        // table part a thousand times; the table part repeats its element.
        put(
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns:r="{r}"><sheets><sheet name="A" r:id="rId1"/><sheet name="B" r:id="rId2"/></sheets></workbook>"#
            ),
        );
        put(
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"<Relationships><Relationship Id="rId1" Type="{r}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{r}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#
            ),
        );
        put("xl/worksheets/sheet1.xml", "<worksheet/>".to_string());
        let rels: String = (0..1000)
            .map(|i| {
                format!(
                    r#"<Relationship Id="t{i}" Type="{r}/table" Target="../tables/table1.xml"/>"#
                )
            })
            .collect();
        put(
            "xl/worksheets/_rels/sheet1.xml.rels",
            format!("<Relationships>{rels}</Relationships>"),
        );
        put(
            "xl/tables/table1.xml",
            format!(
                r#"<table ref="A1:B3" displayName="Births">{}</table>"#,
                r#"<table ref="C1:D2" displayName="Other"/>"#.repeat(1000)
            ),
        );
        zip.finish().unwrap();
        let found = tables(path.to_str().unwrap());
        let _ = std::fs::remove_file(&path);
        let found = found.ok().unwrap();
        assert_eq!(found.len(), 1);
        assert_eq!(found[0].name, "Births");
        assert_eq!(found[0].sheet, "A");
        assert_eq!(found[0].cells, [1, 1, 3, 2]);
    }

    #[test]
    fn sheets_are_checked_where_calamine_finds_them() {
        use std::io::Write;
        let r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let check = |parts: &[(&str, String)]| {
            let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
            for (name, body) in parts {
                zip.start_file(*name, zip::write::SimpleFileOptions::default())
                    .unwrap();
                zip.write_all(body.as_bytes()).unwrap();
            }
            let mut zip = ZipArchive::new(zip.finish().unwrap()).unwrap();
            check_sheets(&mut zip).err().map(|e| e.message())
        };
        let root = |target: &str| {
            format!(
                r#"<Relationships><Relationship Id="rId1" Type="{r}/officeDocument" Target="{target}"/></Relationships>"#
            )
        };
        let wb = format!(
            r#"<workbook xmlns:r="{r}"><sheets><sheet name="A" r:id="rId1"/><sheet name="B" r:id="rId2"/></sheets></workbook>"#
        );
        let wb_rels = |a: &str, b: &str| {
            format!(
                r#"<Relationships><Relationship Id="rId1" Target="{a}"/><Relationship Id="rId2" Target="{b}"/></Relationships>"#
            )
        };
        let fine = check(&[
            ("_rels/.rels", root("xl/workbook.xml")),
            ("xl/workbook.xml", wb.clone()),
            (
                "xl/_rels/workbook.xml.rels",
                wb_rels("worksheets/sheet1.xml", "worksheets/sheet2.xml"),
            ),
        ]);
        assert_eq!(fine, None);
        // Two targets that differ only in case are one part to calamine.
        let shared = check(&[
            ("_rels/.rels", root("/xl/workbook.xml")),
            ("xl/workbook.xml", wb.clone()),
            (
                "xl/_rels/workbook.xml.rels",
                wb_rels("worksheets/sheet1.xml", "WORKSHEETS/Sheet1.xml"),
            ),
        ]);
        assert!(shared.unwrap().contains("are both the part"));
        // So are a workbook's relationships under another case.
        let upper = check(&[
            ("xl/workbook.xml", wb.clone()),
            (
                "XL/_RELS/workbook.xml.rels",
                wb_rels("worksheets/sheet1.xml", "worksheets/sheet1.xml"),
            ),
        ]);
        assert!(upper
            .unwrap()
            .contains("its part XL/_RELS/workbook.xml.rels is not named"));
        // Two relationships with one id, an attribute written twice, and a
        // relationship after the end of the list are refused.
        let dup_id = check(&[
            ("xl/workbook.xml", wb.clone()),
            (
                "xl/_rels/workbook.xml.rels",
                wb_rels("worksheets/sheet1.xml", "worksheets/sheet2.xml").replace("rId2", "rId1"),
            ),
        ]);
        assert!(dup_id
            .unwrap()
            .contains("two relationships with id \"rId1\""));
        let twice_attr = check(&[(
            "xl/workbook.xml",
            wb.replace(r#"r:id="rId2""#, r#"r:id="rId2" r:id="rId1""#),
        )]);
        assert!(twice_attr.unwrap().contains("could not be read"));
        let after = check(&[
            (
                "_rels/.rels",
                root("xl/workbook.xml").replace(
                    "</Relationships>",
                    &format!(r#"</Relationships><Relationship Type="{r}/officeDocument" Target="xl/real.xml"/>"#),
                ),
            ),
            ("xl/workbook.xml", wb.clone()),
        ]);
        assert!(after.unwrap().contains("a relationship outside its list"));
        // A relationship without an Id, and an Id or Target written with
        // an entity, which calamine and the editor could read differently.
        let rels_check = |rel: &str| {
            check(&[
                ("xl/workbook.xml", wb.clone()),
                (
                    "xl/_rels/workbook.xml.rels",
                    format!("<Relationships>{rel}</Relationships>"),
                ),
            ])
            .unwrap_or_default()
        };
        assert!(rels_check(r#"<Relationship Target="worksheets/sheet1.xml"/>"#).contains("no Id"));
        assert!(
            rels_check(r#"<Relationship Id="rId1" Target="worksheets/sheet&#49;.xml"/>"#)
                .contains("Target is written oddly")
        );
        assert!(
            rels_check(r#"<Relationship Id="rId&#49;" Target="worksheets/sheet1.xml"/>"#)
                .contains("Id is written oddly")
        );
        let many: String = (0..=MOST_RELATIONSHIPS)
            .map(|i| format!(r#"<Relationship Id="r{i}" Target="a"/>"#))
            .collect();
        assert!(rels_check(&many).contains("more than 100000 relationships"));
        let twice = check(&[
            ("xl/workbook.xml", wb.clone()),
            ("XL/workbook.xml", wb.clone()),
        ]);
        assert!(twice.unwrap().contains("differ only in case"));
        let elsewhere = check(&[
            ("_rels/.rels", root("xl/real.xml")),
            ("xl/workbook.xml", wb.clone()),
        ]);
        assert!(elsewhere
            .unwrap()
            .contains("its workbook is the part xl/real.xml"));
        let cased = check(&[("XL/Workbook.xml", wb)]);
        assert!(cased
            .unwrap()
            .contains("its part XL/Workbook.xml is not named xl/workbook.xml"));
        let slash = check(&[("xl\\workbook.xml", String::new())]);
        assert!(slash.unwrap().contains("has a backslash"));
        // Every sheet has a name and one id, in the relationships namespace.
        let tag = |sheet: &str| {
            check(&[(
                "xl/workbook.xml",
                format!(r#"<workbook xmlns:r="{r}" xmlns:o="urn:other"><sheets>{sheet}</sheets></workbook>"#),
            )])
            .unwrap_or_default()
        };
        assert_eq!(tag(r#"<sheet name="A" r:id="rId1"/>"#), "");
        assert_eq!(
            tag(&format!(
                r#"<sheet name="A" xmlns:rel="{r}" rel:id = "rId1"/>"#
            )),
            ""
        );
        assert!(tag(r#"<sheet r:id="rId1"/>"#).contains("has no name"));
        assert!(tag(r#"<sheet name="A" r:id="rId1" a:b:id="rId2"/>"#)
            .contains("attribute named \"a:b:id\""));
        assert!(
            tag(r#"<sheet name="A" r:id="rId1" :id="rId2"/>"#).contains("attribute named \":id\"")
        );
        for bad in [
            r#"<sheet name="A" o:id="rId1"/>"#,
            r#"<sheet name="A" id="rId1"/>"#,
            r#"<sheet name="A" r:id="rId1" o:id="rId2"/>"#,
            r#"<sheet name="A"/>"#,
        ] {
            assert!(tag(bad).contains("exactly one relationship id"), "{bad}");
        }
    }

    #[test]
    fn refs_parse() {
        assert_eq!(cells("A2:B3"), Some([2, 1, 3, 2]));
        assert_eq!(cells("$C$4"), Some([4, 3, 4, 3]));
        assert_eq!(cells("AA10:AB12"), Some([10, 27, 12, 28]));
        // Off the sheet, out of order, or too long to count.
        assert_eq!(cells("A1:XFE1"), None);
        assert_eq!(cells("A1048577"), None);
        assert_eq!(cells("B2:A1"), None);
        assert_eq!(cells("AAAAAAAAAAAAAAAAAAAAAAAAAAAA1"), None);
    }
}
