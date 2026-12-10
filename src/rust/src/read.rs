//! Reading a workbook with calamine into plain columns for R.
//!
//! Nothing here calls R (ADR 0002). A sheet comes back as its block of
//! used cells, in column-major order: a kind byte, a number and a text
//! for each cell, with the Excel row and column of the top-left cell.
//! R decides the column types from these.

use crate::format::{classify, Classified, Format, NumberKind};
use calamine::{Data, DataRef, Reader, SheetType, Xlsx, XlsxError};
use std::collections::HashMap;
use std::fs::File;
use std::io::BufReader;

/// Cell kinds, as R sees them.
/// Excel's rows and columns.
const MAX_ROWS: u32 = 1 << 20;
const MAX_COLS: u32 = 1 << 14;

pub const EMPTY: u8 = 0;
// 1 to 5 are the NumberKind values: number, date, date-time, time, duration.
pub const BOOL: u8 = 6;
pub const TEXT: u8 = 7;
pub const ERROR: u8 = 8;

/// Why a read failed. The codes are what R sees (see R/bridge.R).
#[derive(Debug)]
pub enum Failure {
    /// The file could not be opened.
    Io(String),
    /// The file is not a zip archive.
    NotZip(String),
    /// A zip archive without the parts of an .xlsx workbook.
    NotWorkbook(String),
    /// The workbook is encrypted with a password.
    Password,
    /// The workbook's XML could not be parsed.
    Corrupt(String),
    /// No sheet of that name.
    NoSheet(String),
    /// The sheet is a chart sheet or another kind that is not a worksheet.
    NotWorksheet(String),
}

impl Failure {
    pub fn code(&self) -> i32 {
        match self {
            Failure::Io(_) => 1,
            Failure::NotZip(_) => 2,
            Failure::NotWorkbook(_) => 3,
            Failure::Password => 4,
            Failure::Corrupt(_) => 5,
            Failure::NoSheet(_) => 6,
            Failure::NotWorksheet(_) => 7,
        }
    }

    pub fn message(&self) -> String {
        match self {
            Failure::Io(m) | Failure::NotZip(m) | Failure::NotWorkbook(m) | Failure::Corrupt(m) => {
                m.clone()
            }
            Failure::Password => "the workbook is password-protected".to_string(),
            Failure::NoSheet(s) | Failure::NotWorksheet(s) => s.clone(),
        }
    }
}

fn failure(e: XlsxError) -> Failure {
    match e {
        XlsxError::Io(e) => Failure::Io(e.to_string()),
        XlsxError::Zip(e) => Failure::NotZip(e.to_string()),
        XlsxError::FileNotFound(f) => Failure::NotWorkbook(format!("it has no {f}")),
        XlsxError::Password => Failure::Password,
        XlsxError::WorksheetNotFound(s) => Failure::NoSheet(s),
        XlsxError::NotAWorksheet(s) => Failure::NotWorksheet(s),
        e => Failure::Corrupt(e.to_string()),
    }
}

/// An open, checked workbook, with what reading its sheets costs.
pub struct Book {
    pub wb: Xlsx<BufReader<File>>,
    /// The most bytes one copy of the cell formats can take (see
    /// `check_styles`), which calamine copies for each sheet it reads.
    style_bytes: u64,
    /// The bytes of cell formats copied so far for this workbook.
    copied: u64,
    /// The file's size, which bounds the cells it may give (`cell_allowance`).
    bytes: u64,
}

/// The most cells holding something that xlkit reads from a file of
/// `bytes` bytes, over all the sheets one call reads, each counted as
/// often as the file gives it: four for each byte, and at least a
/// mebi-cell. Cells with references, as spreadsheet programs write them,
/// took 2.6 to 5 bytes each after compression when measured with xlkit's
/// writer and zlib; a cell written as bare `<c><v>1</v></c>`, over and
/// over, takes a few hundredths of a byte, so a file of a few hundred
/// kilobytes would otherwise give tens of millions of cells and take
/// gigabytes.
pub(crate) fn cell_allowance(bytes: u64) -> u64 {
    (1u64 << 20).max(bytes.saturating_mul(4))
}

/// The most bytes of cell formats, as `check_styles` counts them, that
/// the sheets read from one open workbook may copy together. The count
/// takes each format to be as long as the longest, so copying this much
/// takes about a second; a workbook Excel made counts a few hundred
/// kilobytes for each sheet, and at most about 25 MiB.
const STYLE_COPY_BUDGET: u64 = 16 << 30;

impl Book {
    /// Count one copy of the cell formats, for reading a sheet. A small
    /// file of many sheets, with cell formats near `STYLE_BUDGET`, would
    /// otherwise copy them again for each sheet in one `read_sheets()`.
    fn charge_styles(&mut self) -> Result<(), Failure> {
        self.copied = self.copied.saturating_add(self.style_bytes);
        if self.copied > STYLE_COPY_BUDGET.max(self.style_bytes) {
            return Err(Failure::Corrupt(format!(
                "its sheets would copy more than {STYLE_COPY_BUDGET} bytes of cell formats to read"
            )));
        }
        Ok(())
    }
}

pub fn open(path: &str) -> Result<Book, Failure> {
    use std::io::{Seek, SeekFrom};
    let file = File::open(path).map_err(|e| Failure::Io(e.to_string()))?;
    let mut reader = BufReader::new(file);
    let style_bytes = check_shared_strings(&mut reader)?;
    let bytes = reader
        .seek(SeekFrom::End(0))
        .map_err(|e| Failure::Io(e.to_string()))?;
    reader
        .seek(SeekFrom::Start(0))
        .map_err(|e| Failure::Io(e.to_string()))?;
    Ok(Book {
        wb: Xlsx::new(reader).map_err(failure)?,
        style_bytes,
        copied: 0,
        bytes,
    })
}

/// A file's size and time of last change, to tell whether the file
/// held open is still the one at its path.
type Stamp = (u64, Option<std::time::SystemTime>);

fn stamp(path: &str) -> Option<Stamp> {
    let m = std::fs::metadata(path).ok()?;
    Some((m.len(), m.modified().ok()))
}

struct Held {
    path: String,
    stamp: Stamp,
    wb: Book,
}

thread_local! {
    /// The workbook `read_sheets()` reads from, opened and checked once
    /// for the whole call (`hold()`). Opening checks every part and
    /// reads the shared strings and styles, so opening it again for
    /// each of thousands of sheets would take time that grows with the
    /// square of their number. R calls in from one thread only.
    static HELD: std::cell::RefCell<Option<Held>> = const { std::cell::RefCell::new(None) };
}

/// Open and check the workbook at `path` once and keep it until
/// `release()`, for the calls in between to share.
pub fn hold(path: &str) -> Result<(), Failure> {
    release();
    let stamp = stamp(path).ok_or_else(|| Failure::Io(format!("{path} cannot be read")))?;
    let wb = open(path)?;
    HELD.with(|h| {
        *h.borrow_mut() = Some(Held {
            path: path.to_string(),
            stamp,
            wb,
        })
    });
    Ok(())
}

pub fn release() {
    HELD.with(|h| h.borrow_mut().take());
}

/// Run `f` on the workbook at `path`: the one held open, if it is that
/// file unchanged, or else one opened (and checked) for this call.
fn with_workbook<T>(
    path: &str,
    f: impl FnOnce(&mut Book) -> Result<T, Failure>,
) -> Result<T, Failure> {
    let now = stamp(path);
    let held = HELD.with(|h| {
        let mut h = h.borrow_mut();
        match h.take() {
            Some(held) if held.path == path && Some(held.stamp) == now => Some(held),
            other => {
                *h = other;
                None
            }
        }
    });
    match held {
        Some(mut held) => {
            // Taken out while `f` runs, so a panic in `f` drops it.
            let out = f(&mut held.wb);
            HELD.with(|h| *h.borrow_mut() = Some(held));
            out
        }
        None => f(&mut open(path)?),
    }
}

/// Refuse a shared-strings part that claims more strings than it could
/// hold. calamine sets aside room for the count the part declares before
/// reading a string, so a small file declaring trillions would end the R
/// session. Each string takes at least five bytes (`<si/>`), and deflate
/// expands a byte at most 1032-fold, which bounds the count by the part's
/// compressed size, and that by the file's.
fn check_shared_strings(reader: &mut BufReader<File>) -> Result<u64, Failure> {
    use quick_xml::events::Event;
    let file_len = reader.get_ref().metadata().map(|m| m.len()).unwrap_or(0);
    let Ok(mut zip) = zip::ZipArchive::new(&mut *reader) else {
        return Ok(0); // calamine says why
    };
    // The parts scanned below are unzipped whole. Each is within its own
    // inflation limit, but many of them could still take long to scan, so
    // together they may unzip to room for one styles and one shared
    // strings part at the file's limit.
    let mut scanned = 0u64;
    for i in 0..zip.len() {
        // The sizes the central directory claims, read before anything
        // is unzipped.
        let Ok(f) = zip.by_index_data(i) else {
            continue;
        };
        let named = f.name().is_ok_and(|n| {
            let n = n.to_ascii_lowercase();
            n.ends_with("sharedstrings.xml") || n.ends_with("styles.xml")
        });
        if named {
            scanned = scanned.saturating_add(f.size());
        }
    }
    let budget = inflation_limit(file_len).saturating_mul(2);
    if scanned > budget {
        return Err(Failure::Corrupt(format!(
            "its styles and shared strings parts unzip to more than {budget} bytes"
        )));
    }
    check_inflation(&mut zip)?;
    for i in 0..zip.len() {
        let Ok(f) = zip.by_index(i) else { continue };
        let named = f
            .name()
            .is_ok_and(|n| n.to_ascii_lowercase().ends_with("sharedstrings.xml"));
        if !named {
            continue;
        }
        let compressed = f.compressed_size();
        let part = f.name().map(|n| n.into_owned()).unwrap_or_default();
        let most = compressed.min(file_len).saturating_mul(1032) / 5 + 1024;
        // Read up to the `sst` element, as calamine does, however far in
        // it is.
        // calamine's settings, so the scan fails only where calamine would.
        let mut xml = quick_xml::Reader::from_reader(BufReader::new(f));
        let config = xml.config_mut();
        config.check_end_names = false;
        config.trim_text(false);
        config.check_comments = false;
        config.expand_empty_elements = true;
        let mut buf = Vec::new();
        let mut claimed = 0;
        let mut seen_sst = false;
        // The strings calamine keeps, one for each `si`, counted to the end.
        let mut strings = 0u64;
        loop {
            match xml.read_event_into(&mut buf) {
                Ok(Event::Start(e)) | Ok(Event::Empty(e))
                    if !seen_sst && e.local_name().as_ref() == "sst" =>
                {
                    // The largest number after any `uniqueCount` key in the
                    // tag, so the check covers whichever one calamine reads.
                    claimed = largest_count(e.as_ref().as_bytes());
                    seen_sst = true;
                }
                Ok(Event::Start(e)) if seen_sst && e.local_name().as_ref() == "si" => {
                    strings += 1;
                }
                Ok(Event::Eof) => break,
                Err(_) if seen_sst => break, // calamine says what is wrong
                Err(e) => return Err(Failure::Corrupt(format!("its shared strings: {e}"))),
                _ => {}
            }
            buf.clear();
        }
        drop(xml);
        check_elements(strings, compressed, "shared strings", &part)?;
        // The bound above lets a part of a few kilobytes claim millions of
        // strings, room for which takes gigabytes. Past a million, the
        // part must really unzip to five bytes for each.
        let short = claimed > most
            || (claimed > 1 << 20 && unzipped_at_least(&mut zip, i, claimed * 5) != Some(true));
        if short {
            return Err(Failure::Corrupt(format!(
                "its shared strings claim {claimed} strings, more than the part can hold"
            )));
        }
    }
    let style_bytes = check_styles(&mut zip)?;
    crate::package::check_sheets(&mut zip)?;
    Ok(style_bytes)
}

/// Whether zip entry `i` unzips to at least `n` bytes, reading no more
/// than that; `None` if it cannot be read that far.
fn unzipped_at_least<R: std::io::Read + std::io::Seek>(
    zip: &mut zip::ZipArchive<R>,
    i: usize,
    n: u64,
) -> Option<bool> {
    use std::io::Read;
    let f = zip.by_index(i).ok()?;
    let got = std::io::copy(&mut f.take(n), &mut std::io::sink()).ok()?;
    Some(got >= n)
}

/// The most memory, in bytes, calamine may take for the cell formats of
/// a styles part.
const STYLE_BUDGET: u64 = 256 << 20;

/// Refuse a styles part whose cell formats could take calamine more than
/// `STYLE_BUDGET` bytes. calamine gives each cell format (`xf`) its own
/// copy of the number format and font it refers to, so a part of a few
/// megabytes, with one long number format that 100,000 cell formats
/// share, would take 100 GiB. Rather than follow which format and font
/// each refers to, each is counted as taking the longest of them (as the
/// longest `numFmt` and font `name` tags, whatever is in them): Excel
/// keeps at most 64,000 cell formats, number formats of at most 255
/// characters and font names of at most 31, so a workbook Excel made
/// needs a small part of the budget.
/// Returns the most bytes the cell formats of any of them can take.
pub(crate) fn check_styles<R: std::io::Read + std::io::Seek>(
    zip: &mut zip::ZipArchive<R>,
) -> Result<u64, Failure> {
    let mut most = 0u64;
    use quick_xml::events::Event;
    for i in 0..zip.len() {
        let Ok(f) = zip.by_index(i) else { continue };
        // Any part that could be the styles, whatever its folder.
        let named = f
            .name()
            .is_ok_and(|n| n.to_ascii_lowercase().ends_with("styles.xml"));
        if !named {
            continue;
        }
        let compressed = f.compressed_size();
        let part = f.name().map(|n| n.into_owned()).unwrap_or_default();
        let mut xml = quick_xml::Reader::from_reader(BufReader::new(f));
        let config = xml.config_mut();
        config.check_end_names = false;
        config.trim_text(false);
        config.check_comments = false;
        config.expand_empty_elements = true;
        let (mut xfs, mut longest_code, mut longest_name) = (0u64, 0u64, 0u64);
        let (mut fonts, mut fills, mut borders) = (0u64, 0u64, 0u64);
        let mut buf = Vec::new();
        loop {
            match xml.read_event_into(&mut buf) {
                // A whole tag is at least as long as any value in it,
                // however its attributes are written.
                Ok(Event::Start(e)) => match e.local_name().as_ref() {
                    "numFmt" => longest_code = longest_code.max(e.len() as u64),
                    "name" => longest_name = longest_name.max(e.len() as u64),
                    "xf" => xfs += 1,
                    "font" => fonts += 1,
                    "fill" => fills += 1,
                    "border" => borders += 1,
                    _ => {}
                },
                Ok(Event::Eof) | Err(_) => break, // calamine says what is wrong
                _ => {}
            }
            buf.clear();
        }
        check_elements(fonts, compressed, "fonts", &part)?;
        check_elements(fills, compressed, "fills", &part)?;
        check_elements(borders, compressed, "borders", &part)?;
        let each = std::mem::size_of::<calamine::Style>() as u64 + 64 + longest_code + longest_name;
        if xfs.saturating_mul(each) > STYLE_BUDGET {
            return Err(Failure::Corrupt(format!(
                "its cell formats would take more than {STYLE_BUDGET} bytes to read"
            )));
        }
        most = most.max(xfs * each);
    }
    Ok(most)
}

/// The most bytes a part of `compressed` bytes may unzip to: 256 MiB, or
/// beyond that 200 times its compressed size. XML a program writes
/// shrinks by far less than that, while deflate can expand a byte more
/// than a thousandfold.
pub(crate) fn inflation_limit(compressed: u64) -> u64 {
    (256u64 << 20).max(compressed.saturating_mul(200))
}

/// The most elements of one kind (shared strings, fonts, fills, borders,
/// merged ranges, defined names) a part of `compressed` bytes may hold:
/// about a million, or beyond that one for each compressed byte. Each
/// takes calamine, xlkit and R tens to hundreds of bytes, while `<si/>`
/// repeated millions of times shrinks to almost nothing, so a file of a
/// few hundred kilobytes could otherwise take gigabytes. A workbook
/// Excel made holds far fewer than a million fonts, fills, borders or
/// names, and its distinct strings or merged ranges take more than a
/// compressed byte each.
pub(crate) fn element_allowance(compressed: u64) -> u64 {
    (1u64 << 20).max(compressed)
}

/// Refuse `count` elements of a kind, `what`, in `part`, past
/// `element_allowance()`.
pub(crate) fn check_elements(
    count: u64,
    compressed: u64,
    what: &str,
    part: &str,
) -> Result<(), Failure> {
    let most = element_allowance(compressed);
    if count > most {
        return Err(Failure::Corrupt(format!(
            "its part {part} has {count} {what}, more than the {most} xlkit reads from a part its size"
        )));
    }
    Ok(())
}

/// Refuse a package with a part that unzips to more than
/// `inflation_limit()`: a small file could otherwise fill memory with a
/// single part (styles, the workbook, a sheet) that xlkit or calamine
/// reads whole. A part is unzipped here, and only as far as the limit,
/// only when its zip entry says it is that large; the zip reader never
/// gives more than an entry says.
pub(crate) fn check_inflation<R: std::io::Read + std::io::Seek>(
    zip: &mut zip::ZipArchive<R>,
) -> Result<(), Failure> {
    use std::io::Read;
    // Entries whose bytes overlap, headers included, are refused: an edit
    // copies each entry, and the checks below unzip each, so a small file
    // listing one large part many times over would be copied or unzipped
    // once per listing. With none overlapping, each compressed size is
    // bounded by the bytes up to the next entry.
    match zip.has_overlapping_entries() {
        Ok(false) => {}
        Ok(true) => {
            return Err(Failure::Corrupt(
                "its zip entries overlap, so the same bytes would be read as several parts".into(),
            ))
        }
        Err(e) => return Err(Failure::Corrupt(format!("its zip entries: {e}"))),
    }
    for i in 0..zip.len() {
        let Ok(f) = zip.by_index(i) else { continue };
        let limit = inflation_limit(f.compressed_size());
        if f.size() <= limit {
            continue;
        }
        let name = f.name().map(|n| n.into_owned()).unwrap_or_default();
        let Ok(n) = std::io::copy(&mut f.take(limit + 1), &mut std::io::sink()) else {
            continue; // the reader says what is wrong with it
        };
        if n > limit {
            return Err(Failure::Corrupt(format!(
                "its part {name} unzips to more than {limit} bytes, too many for its compressed size"
            )));
        }
    }
    Ok(())
}

/// The largest of the numbers that follow `uniqueCount=` in a tag, with
/// any spaces or control characters around the `=` and any quote; 0 if
/// there is none. A count is only digits (calamine refuses anything
/// else), so each is read up to its first other byte, and the scan is
/// linear.
fn largest_count(tag: &[u8]) -> u64 {
    let key = b"uniqueCount";
    let space = |b: u8| b <= b' ';
    let mut most = 0u64;
    let mut at = 0;
    while let Some(i) = tag[at..].windows(key.len()).position(|w| w == key) {
        let mut j = at + i + key.len();
        while j < tag.len() && space(tag[j]) {
            j += 1;
        }
        if tag.get(j) == Some(&b'=') {
            j += 1;
            while j < tag.len() && (space(tag[j]) || tag[j] == b'"' || tag[j] == b'\'') {
                j += 1;
            }
            let mut n = 0u64;
            while j < tag.len() && tag[j].is_ascii_digit() {
                n = n.saturating_mul(10).saturating_add((tag[j] - b'0') as u64);
                j += 1;
            }
            most = most.max(n);
        }
        at = j;
    }
    most
}

/// The sheets of a workbook in tab order, whether each is a worksheet,
/// and whether the workbook uses the 1904 date system.
pub struct Info {
    pub names: Vec<String>,
    /// 0: worksheet, 1: chart sheet, 2: another kind (dialog, macro sheet).
    pub types: Vec<i32>,
    pub is_1904: bool,
}

pub fn info(path: &str) -> Result<Info, Failure> {
    with_workbook(path, |b| Ok(info_of(&b.wb)))
}

fn info_of(wb: &Xlsx<BufReader<File>>) -> Info {
    let meta = wb.sheets_metadata();
    Info {
        names: meta.iter().map(|s| s.name.clone()).collect(),
        types: meta
            .iter()
            .map(|s| match s.typ {
                SheetType::WorkSheet => 0,
                SheetType::ChartSheet => 1,
                _ => 2,
            })
            .collect(),
        is_1904: wb.has_1904_epoch(),
    }
}

/// A named range: a defined name or an Excel table, with its sheet and
/// its cells as 1-based Excel rows and columns.
pub struct Named {
    pub name: String,
    pub sheet: String,
    /// For a defined name, its formula as the file has it (R parses it);
    /// empty for a table.
    pub formula: String,
    /// For a table: first row, first column, last row (above any totals
    /// row), last column, and the number of header rows (0 or 1). Zeros for
    /// a defined name. Then, for a defined name, the 0-based position of
    /// the sheet it belongs to, or -1 for the workbook's; -1 for a table.
    pub dims: [i32; 6],
}

pub fn names(path: &str) -> Result<Vec<Named>, Failure> {
    let defined = with_workbook(path, |b| Ok(b.wb.defined_names().to_vec()))?;
    // Each name's sheet, when the workbook's own list lines up with
    // calamine's; otherwise every name counts as the workbook's.
    let scopes = crate::package::defined_name_scopes(path)?;
    let aligned =
        scopes.len() == defined.len() && scopes.iter().zip(&defined).all(|((a, _), (b, _))| a == b);
    let mut out: Vec<Named> = defined
        .iter()
        .enumerate()
        .map(|(i, (name, formula))| Named {
            name: name.clone(),
            sheet: String::new(),
            formula: formula.clone(),
            dims: [0, 0, 0, 0, 0, if aligned { scopes[i].1 } else { -1 }],
        })
        .collect();
    for t in crate::package::tables(path)? {
        // The body drops a totals row; a table without a header row says so.
        // A table has at most one of each.
        let totals = t.totals_rows.clamp(0, 1);
        let header = t.header_rows.clamp(0, 1);
        if t.cells[2] - totals < t.cells[0] {
            continue;
        }
        out.push(Named {
            name: t.name,
            sheet: t.sheet,
            formula: String::new(),
            dims: [
                t.cells[0],
                t.cells[1],
                t.cells[2] - totals,
                t.cells[3],
                header,
                -1,
            ],
        });
    }
    Ok(out)
}

/// A sheet's used cells, column by column.
pub struct Grid {
    /// 1-based Excel row and column of the top-left cell; 0 when empty.
    pub first_row: i32,
    pub first_col: i32,
    pub nrow: usize,
    pub ncol: usize,
    pub is_1904: bool,
    pub kinds: Vec<u8>,
    /// Zero-padding width of each cell's number format (see format.rs).
    pub pads: Vec<u8>,
    /// The stored number (also for dates, times and logicals); NaN otherwise.
    pub numbers: Vec<f64>,
    /// Each distinct text once, starting with the empty one.
    pub texts: Vec<String>,
    /// For each cell, which of `texts` it holds: 0 (empty) unless it is a
    /// text or error cell. A file can show one long shared string in a
    /// million cells; keeping it once keeps memory to what the file holds.
    pub text_ids: Vec<i32>,
    /// Merged ranges as 1-based (first row, first column, last row, last column).
    pub merged: Vec<[i32; 4]>,
    /// How many cells of the grid the file gives, each counted once.
    pub filled: u64,
    /// How many cells holding something the file gives, each as often as
    /// it is given: what `cell_allowance()` counts.
    pub records: u64,
}

/// `before` is the cells spanned, filled and given (`Grid::records`) by
/// the sheets read before
/// this one in the same call (`read_sheets()`), which count against the
/// same allowance: a workbook of many sheets, each just sparse enough to
/// pass on its own, would otherwise take time and memory without bound.
pub fn read_sheet(path: &str, sheet: &str, before: (u64, u64, u64)) -> Result<Grid, Failure> {
    with_workbook(path, |b| read_sheet_of(b, sheet, before))
}

fn read_sheet_of(book: &mut Book, sheet: &str, before: (u64, u64, u64)) -> Result<Grid, Failure> {
    let meta = book
        .wb
        .sheets_metadata()
        .iter()
        .find(|s| s.name == sheet)
        .map(|s| s.typ)
        .ok_or_else(|| Failure::NoSheet(sheet.to_string()))?;
    if meta != SheetType::WorkSheet {
        return Err(Failure::NotWorksheet(sheet.to_string()));
    }
    book.charge_styles()?;
    let most_cells = cell_allowance(book.bytes);
    let wb = &mut book.wb;
    let is_1904 = wb.has_1904_epoch();
    let merged = wb.merge_cells_by_sheet_name(sheet).map_err(failure)?;
    // calamine keeps no more than 16 bytes for each; xlkit and R take
    // far more.
    let merge_count = merged.len() as u64;
    if merge_count > element_allowance(0) {
        return Err(Failure::Corrupt(format!(
            "sheet \"{sheet}\" has {merge_count} merged ranges, more than the {} xlkit reads",
            element_allowance(0)
        )));
    }

    let mut grid = Grid {
        first_row: 0,
        first_col: 0,
        nrow: 0,
        ncol: 0,
        is_1904,
        kinds: Vec::new(),
        pads: Vec::new(),
        numbers: Vec::new(),
        texts: Vec::new(),
        text_ids: Vec::new(),
        filled: 0,
        records: 0,
        merged: merged
            .iter()
            .map(|d| {
                [
                    d.start.0 as i32 + 1,
                    d.start.1 as i32 + 1,
                    d.end.0 as i32 + 1,
                    d.end.1 as i32 + 1,
                ]
            })
            .collect(),
    };

    // Classify each cell as it streams past, keeping only those that hold
    // something (calamine can give text that is only spaces). A dense
    // block is made only once the cells' extent is known to be sane:
    // two cells far apart in a small file would otherwise ask for
    // billions of empty ones.
    let mut cache: HashMap<(String, Option<u32>), Classified> = HashMap::new();
    let mut cells: Vec<((u32, u32), Stored)> = Vec::new();
    let mut ids: HashMap<String, i32> = HashMap::from([(String::new(), 0)]);
    let (mut r0, mut c0, mut r1, mut c1) = (u32::MAX, u32::MAX, 0u32, 0u32);
    let mut reader = wb.worksheet_cells_reader(sheet).map_err(failure)?;
    // Each cell's format is read with its value, in one pass: calamine's
    // worksheet_style() would first hold every styled cell of the sheet,
    // before the cells could be counted against `cell_allowance()`.
    let palette = reader.styles().to_vec();
    // A shared string's id, by where calamine keeps the string (-1 for
    // one that is only spaces): a string shown in a million cells is
    // copied, checked and hashed once, not once per cell.
    let mut shared: HashMap<(usize, usize), i32> = HashMap::new();
    while let Some((cell, style_id)) = reader.next_cell_with_style_id().map_err(failure)? {
        let pos = cell.get_position();
        // Past Excel's last row or column: a cell without a reference
        // goes after the one before it, so a few kilobytes could give a
        // row of millions of columns.
        if pos.0 >= MAX_ROWS || pos.1 >= MAX_COLS {
            return Err(Failure::Corrupt(format!(
                "sheet \"{sheet}\" has a cell past Excel's last row or column (row {}, column {})",
                pos.0 as u64 + 1,
                pos.1 as u64 + 1
            )));
        }
        let key = match cell.get_value() {
            DataRef::SharedString(s) => Some((s.as_ptr() as usize, s.len())),
            _ => None,
        };
        let known = key.and_then(|k| shared.get(&k).copied());
        let stored = match known {
            Some(-1) => continue,
            Some(id) => (TEXT, 0, f64::NAN, id),
            None => {
                let value: Data = cell.get_value().clone().into();
                let (kind, pad, number, text) = convert(
                    &value,
                    |v| {
                        let style = palette.get(style_id).and_then(|s| s.number_format.as_ref());
                        match style {
                            Some(nf) => cache
                                .entry((nf.format_code.clone(), nf.format_id))
                                .or_insert_with(|| classify(&nf.format_code, nf.format_id))
                                .for_value(v),
                            None => Format {
                                kind: NumberKind::Number,
                                pad: 0,
                            },
                        }
                    },
                    is_1904,
                );
                if kind == EMPTY {
                    if let Some(k) = key {
                        shared.insert(k, -1);
                    }
                    continue;
                }
                let next = ids.len() as i32;
                let id = match ids.get(text.as_str()) {
                    Some(&id) => id,
                    None => *ids.entry(text).or_insert(next),
                };
                if let Some(k) = key {
                    shared.insert(k, id);
                }
                (kind, pad, number, id)
            }
        };
        r0 = r0.min(pos.0);
        c0 = c0.min(pos.1);
        r1 = r1.max(pos.0);
        c1 = c1.max(pos.1);
        cells.push((pos, stored));
        if before.2.saturating_add(cells.len() as u64) > most_cells {
            return Err(Failure::Corrupt(format!(
                "its sheets up to \"{sheet}\" hold more than the {most_cells} cells xlkit reads from a file its size"
            )));
        }
    }
    drop(reader);
    if cells.is_empty() {
        return Ok(grid);
    }
    let nrow = (r1 - r0) as usize + 1;
    let ncol = (c1 - c0) as usize + 1;
    let n = nrow as u64 * ncol as u64;
    if too_sparse(n, distinct(&cells, n)) {
        return Err(Failure::Corrupt(format!(
            "sheet \"{sheet}\" spans {}, {n} cells, but only {} of them hold anything",
            crate::splice::range_ref([r0, c0, r1, c1]),
            distinct(&cells, u64::MAX)
        )));
    }
    let area = before.0.saturating_add(n);
    // Counted once each, as they carry over to the next sheet.
    let filled = distinct(&cells, u64::MAX);
    // Many sheets may together span more cells than one sheet can, so
    // only their density counts.
    if area > 10_000_000 && area > before.1.saturating_add(filled).saturating_mul(16) {
        return Err(Failure::Corrupt(format!(
            "its sheets up to \"{sheet}\" span {area} cells, but only {} of them hold anything",
            before.1.saturating_add(filled)
        )));
    }
    grid.filled = filled;
    grid.records = cells.len() as u64;
    let n = n as usize;
    grid.first_row = r0 as i32 + 1;
    grid.first_col = c0 as i32 + 1;
    grid.nrow = nrow;
    grid.ncol = ncol;
    grid.kinds = vec![EMPTY; n];
    grid.pads = vec![0; n];
    grid.numbers = vec![f64::NAN; n];
    grid.text_ids = vec![0; n];
    // Column-major; a cell the file repeats takes its last value.
    for ((r, c), (kind, pad, number, text)) in cells {
        let i = (c - c0) as usize * nrow + (r - r0) as usize;
        grid.kinds[i] = kind;
        grid.pads[i] = pad;
        grid.numbers[i] = number;
        grid.text_ids[i] = text;
    }
    grid.texts = vec![String::new(); ids.len()];
    for (text, id) in ids {
        grid.texts[id as usize] = text;
    }
    Ok(grid)
}

/// How many of the cells have positions of their own, counted only when
/// `area` is large enough for it to matter: a file can repeat a cell.
fn distinct(cells: &[((u32, u32), Stored)], area: u64) -> u64 {
    if area <= 10_000_000 {
        return cells.len() as u64;
    }
    let mut pos: Vec<(u32, u32)> = cells.iter().map(|c| c.0).collect();
    pos.sort_unstable();
    pos.dedup();
    pos.len() as u64
}

/// Whether a sheet's used cells, `area` of them from its first filled
/// cell to its last, are too many to lay out for the `filled` that hold
/// something. R counts them with 32-bit integers; and past ten million,
/// at least one cell in sixteen must hold something, so a small file
/// cannot ask for far more memory than its own cells take.
fn too_sparse(area: u64, filled: u64) -> bool {
    area > i32::MAX as u64 || (area > 10_000_000 && area > filled.saturating_mul(16))
}

/// A cell as R sees it: kind, pad, number and text.
type Converted = (u8, u8, f64, String);

/// A cell as kept until the grid is laid out: its text as an index into
/// the distinct texts.
type Stored = (u8, u8, f64, i32);

/// One cell as (kind, pad, number, text). `format` gives the cell's
/// number format; it is looked up only for numbers.
fn convert(value: &Data, format: impl FnOnce(f64) -> Format, is_1904: bool) -> Converted {
    let number = |x: f64, format: Format| (format.kind as u8, format.pad, x, String::new());
    match value {
        Data::Empty => (EMPTY, 0, f64::NAN, String::new()),
        Data::Float(x) => number(*x, format(*x)),
        Data::Int(x) => number(*x as f64, format(*x as f64)),
        Data::DateTime(d) => number(d.as_f64(), format(d.as_f64())),
        Data::Bool(b) => (BOOL, 0, if *b { 1.0 } else { 0.0 }, String::new()),
        Data::Error(e) => (ERROR, 0, f64::NAN, e.to_string()),
        Data::String(s) => {
            if s.trim().is_empty() {
                (EMPTY, 0, f64::NAN, String::new())
            } else {
                (TEXT, 0, f64::NAN, s.clone())
            }
        }
        Data::DateTimeIso(s) => match iso_serial(s, is_1904) {
            Some((serial, has_time)) => {
                let kind = if has_time {
                    NumberKind::DateTime
                } else {
                    NumberKind::Date
                };
                (kind as u8, 0, serial, String::new())
            }
            None => (TEXT, 0, f64::NAN, s.clone()),
        },
        Data::DurationIso(s) => (TEXT, 0, f64::NAN, s.clone()),
    }
}

/// Days from 1970-01-01 to a civil date (Howard Hinnant's algorithm).
fn days_from_civil(y: i64, m: i64, d: i64) -> i64 {
    let y = if m <= 2 { y - 1 } else { y };
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = y - era * 400;
    let mp = (m + 9) % 12;
    let doy = (153 * mp + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146097 + doe - 719468
}

/// The serial number of an ISO 8601 date or date-time (a cell stored with
/// `t="d"`), in the workbook's date system, and whether it has a time.
fn iso_serial(text: &str, is_1904: bool) -> Option<(f64, bool)> {
    let text = text.trim();
    let (date, time) = match text.find(['T', ' ']) {
        Some(i) => (&text[..i], Some(&text[i + 1..])),
        None => (text, None),
    };
    let parts: Vec<&str> = date.split('-').collect();
    if parts.len() != 3 {
        return None;
    }
    let y: i64 = parts[0].parse().ok()?;
    let m: i64 = parts[1].parse().ok()?;
    let d: i64 = parts[2].parse().ok()?;
    if !(1..=12).contains(&m) || !(1..=31).contains(&d) {
        return None;
    }
    let mut seconds = 0.0;
    if let Some(time) = time {
        let time = time.trim_end_matches('Z');
        let hms: Vec<&str> = time.split(':').collect();
        if hms.len() < 2 {
            return None;
        }
        let h: f64 = hms[0].parse().ok()?;
        let mi: f64 = hms[1].parse().ok()?;
        let s: f64 = if hms.len() > 2 {
            hms[2].parse().ok()?
        } else {
            0.0
        };
        seconds = h * 3600.0 + mi * 60.0 + s;
    }
    let unix = days_from_civil(y, m, d) as f64 + seconds / 86400.0;
    let serial = if is_1904 {
        unix + 24107.0
    } else if unix >= -25508.0 {
        // From 1900-03-01, Excel's count is one ahead for its 29 February 1900.
        unix + 25569.0
    } else {
        unix + 25568.0
    };
    Some((serial, time.is_some()))
}

#[cfg(test)]
mod tests {

    /// A zip holding one styles part: number formats, fonts, then 300
    /// cell formats, each as `xf`.
    fn styles_zip(
        numfmts: &str,
        fonts: &str,
        xf: &str,
    ) -> zip::ZipArchive<std::io::Cursor<Vec<u8>>> {
        use std::io::Write;
        let mut w = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        w.start_file("xl/styles.xml", zip::write::SimpleFileOptions::default())
            .unwrap();
        let xfs = xf.repeat(300);
        let xml = format!(
            "<styleSheet>{numfmts}<fonts>{fonts}</fonts><cellXfs>{xfs}</cellXfs></styleSheet>"
        );
        w.write_all(xml.as_bytes()).unwrap();
        zip::ZipArchive::new(w.finish().unwrap()).unwrap()
    }

    #[test]
    fn styles_are_budgeted_for_the_longest_format_and_font() {
        let long = " ".repeat(1 << 20);
        let numfmts =
            format!("<numFmts><numFmt numFmtId=\"164\" formatCode=\"0{long}\"/></numFmts>");
        let font = format!("<font><name val=\"{long}\"/></font>");
        let refused =
            |z: &mut zip::ZipArchive<_>| matches!(check_styles(z), Err(Failure::Corrupt(_)));
        // 300 copies of a mebibyte, whichever format or font each names.
        assert!(refused(&mut styles_zip(
            &numfmts,
            "",
            "<xf numFmtId=\"164\"/>"
        )));
        assert!(refused(&mut styles_zip(
            &numfmts,
            "",
            "<xf x:numFmtId=\"0\" numFmtId=\"164\"/>"
        )));
        assert!(refused(&mut styles_zip(
            "",
            &format!("<x>{font}</x>"),
            "<xf fontId=\"0\"/>"
        )));
        // An attribute written so that a scan of attributes would miss it.
        let hidden =
            format!("<numFmts><numFmt numFmtId=\"164\" formatCode\u{c}=\"0{long}\"/></numFmts>");
        assert!(refused(&mut styles_zip(
            &hidden,
            "",
            "<xf numFmtId=\"164\"/>"
        )));
        assert!(!refused(&mut styles_zip(
            "<numFmts><numFmt numFmtId=\"164\" formatCode=\"0.0\"/></numFmts>",
            "<font><name val=\"Calibri\"/></font>",
            "<xf numFmtId=\"164\" fontId=\"0\"/>"
        )));
    }

    #[test]
    fn largest_count_covers_every_unique_count_key() {
        assert_eq!(largest_count(b"sst count=\"9\""), 0);
        assert_eq!(largest_count(b"sst uniqueCount=\"2\""), 2);
        assert_eq!(
            largest_count(b"sst x:uniqueCount=\"5\" uniqueCount = '700'"),
            700
        );
        assert_eq!(
            largest_count(b"sst uniqueCount=\"99999999999999999999999\""),
            u64::MAX
        );
        assert_eq!(largest_count(b"sst uniqueCount\x0c=\x0c\"800\""), 800);
        // A value full of the key is read once, not once per key.
        let long = format!("sst a=\"{}\"", "uniqueCount=1".repeat(200_000));
        assert_eq!(largest_count(long.as_bytes()), 1);
    }

    use super::*;

    #[test]
    fn iso_dates_become_serials() {
        assert_eq!(iso_serial("2024-01-15", false), Some((45306.0, false)));
        assert_eq!(iso_serial("1900-03-01", false), Some((61.0, false)));
        assert_eq!(iso_serial("1900-02-28", false), Some((59.0, false)));
        assert_eq!(iso_serial("2024-01-15", true), Some((43844.0, false)));
        assert_eq!(
            iso_serial("2024-01-15T12:00:00", false),
            Some((45306.5, true))
        );
        assert_eq!(iso_serial("15/01/2024", false), None);
    }

    fn fixture(name: &str) -> String {
        format!(
            "{}/../../tests/testthat/fixtures/{name}",
            env!("CARGO_MANIFEST_DIR")
        )
    }

    #[test]
    fn reads_cells_with_excel_coordinates() {
        let grid = read_sheet(&fixture("edge.xlsx"), "Ranges", (0, 0, 0)).unwrap();
        // Data in B3:D8 and a stray value in F10.
        assert_eq!(
            (grid.first_row, grid.first_col, grid.nrow, grid.ncol),
            (3, 2, 8, 5)
        );
        assert_eq!(grid.kinds[0], TEXT);
        assert_eq!(grid.texts[grid.text_ids[0] as usize], "a");
        assert_eq!(grid.kinds[1], NumberKind::Number as u8);
        assert_eq!(grid.numbers[1], 4.0);
    }

    #[test]
    fn chart_sheets_and_missing_sheets_fail() {
        assert!(matches!(
            read_sheet(&fixture("edge.xlsx"), "Plot", (0, 0, 0)),
            Err(Failure::NotWorksheet(_))
        ));
        assert!(matches!(
            read_sheet(&fixture("edge.xlsx"), "Nope", (0, 0, 0)),
            Err(Failure::NoSheet(_))
        ));
        let info = info(&fixture("edge.xlsx")).unwrap();
        let plot = info.names.iter().position(|n| n == "Plot").unwrap();
        assert_eq!(info.types[plot], 1);
    }

    #[test]
    fn errors_and_formats() {
        let grid = read_sheet(&fixture("edge.xlsx"), "Errors", (0, 0, 0)).unwrap();
        let texts: Vec<&str> = grid.text_ids[1..8]
            .iter()
            .map(|&i| grid.texts[i as usize].as_str())
            .collect();
        assert_eq!(
            texts,
            ["#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!"]
        );
        assert!(grid.kinds[1..8].iter().all(|&k| k == ERROR));

        let grid = read_sheet(&fixture("edge.xlsx"), "Formats", (0, 0, 0)).unwrap();
        // Row 2 holds the values; columns in the order the fixture writes them.
        let kind = |col: usize| grid.kinds[col * 2 + 1];
        assert_eq!(kind(0), NumberKind::Number as u8); // 0.0%
        assert_eq!(kind(1), NumberKind::Duration as u8); // [h]:mm
        assert_eq!(kind(4), NumberKind::Date as u8); // [$-409]d-mmm-yy;@
        assert_eq!(kind(6), NumberKind::Number as u8); // 00000
        assert_eq!(grid.pads[6 * 2 + 1], 5);
        assert_eq!(kind(9), NumberKind::DateTime as u8);
    }

    #[test]
    fn not_a_workbook() {
        let csv = std::env::temp_dir().join("xlkit-not-a-workbook.xlsx");
        std::fs::write(&csv, "a,b\n1,2\n").unwrap();
        assert!(matches!(
            info(csv.to_str().unwrap()),
            Err(Failure::NotZip(_))
        ));
        std::fs::remove_file(csv).ok();
    }

    #[test]
    fn tables_and_defined_names() {
        let path = format!(
            "{}/../../inst/extdata/births.xlsx",
            env!("CARGO_MANIFEST_DIR")
        );
        let named = names(&path).unwrap();
        let table = named.iter().find(|n| n.name == "BirthsTable").unwrap();
        assert_eq!(table.sheet, "Births 2024");
        assert_eq!(table.dims, [5, 2, 40, 6, 1, -1]);
        let regions = named.iter().find(|n| n.name == "RegionList").unwrap();
        assert_eq!(regions.formula, "Regions!$A$1:$C$6");
    }
}
