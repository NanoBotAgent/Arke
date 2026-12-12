//! The text of the binary Office formats of Word, Excel and PowerPoint 97-2003 (`.doc`, `.xls`,
//! `.ppt`), for the preview. Text only: no styling, pictures or layout.

use std::fmt::Write as _;
use std::io::{self, Cursor, Read};

use calamine::{Reader as _, Xls};

/// Largest file read.
pub const MAX_FILE: u64 = 32 * 1024 * 1024;
/// Text past this is left out.
const MAX_TEXT: usize = 512 * 1024;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
/// Which program a legacy Office file is from.
pub enum LegacyKind {
    /// Word.
    Document,
    /// Excel.
    Workbook,
    /// PowerPoint.
    Presentation,
}

/// The legacy Office kind of a file name.
pub fn legacy_kind(name: &str) -> Option<LegacyKind> {
    let (_, ext) = name.rsplit_once('.')?;
    match ext.to_ascii_lowercase().as_str() {
        "doc" | "dot" => Some(LegacyKind::Document),
        "xls" | "xlt" => Some(LegacyKind::Workbook),
        "ppt" | "pps" | "pot" => Some(LegacyKind::Presentation),
        _ => None,
    }
}

/// The text of a file, or `None` when it is encrypted, damaged or not of the kind it claims.
pub fn extract_text(bytes: Vec<u8>, kind: LegacyKind) -> Option<String> {
    let mut text = match kind {
        LegacyKind::Document => document(bytes),
        LegacyKind::Workbook => workbook(bytes),
        LegacyKind::Presentation => presentation(bytes),
    }?;
    if text.len() > MAX_TEXT {
        let mut end = MAX_TEXT;
        while !text.is_char_boundary(end) {
            end -= 1;
        }
        text.truncate(end);
    }
    Some(text)
}

fn u16_at(bytes: &[u8], at: usize) -> Option<u16> {
    let b = bytes.get(at..at.checked_add(2)?)?;
    Some(u16::from_le_bytes([b[0], b[1]]))
}

fn u32_at(bytes: &[u8], at: usize) -> Option<u32> {
    let b = bytes.get(at..at.checked_add(4)?)?;
    Some(u32::from_le_bytes([b[0], b[1], b[2], b[3]]))
}

fn stream(file: &mut cfb::CompoundFile<Cursor<Vec<u8>>>, name: &str) -> io::Result<Vec<u8>> {
    let mut out = Vec::new();
    file.open_stream(name)?
        .take(MAX_FILE)
        .read_to_end(&mut out)?;
    Ok(out)
}

/// Little-endian UTF-16 code units; a trailing odd byte is left out.
fn utf16_units(bytes: &[u8]) -> impl Iterator<Item = u16> {
    let (pairs, _) = bytes.as_chunks::<2>();
    pairs.iter().map(|&pair| u16::from_le_bytes(pair))
}

// ───────────────────────── Word ─────────────────────────

/// Word keeps its text in pieces, listed by the piece table ([MS-DOC] 2.4.1).
fn document(bytes: Vec<u8>) -> Option<String> {
    let mut file = cfb::CompoundFile::open(Cursor::new(bytes)).ok()?;
    let main = stream(&mut file, "/WordDocument").ok()?;
    if u16_at(&main, 0)? != 0xA5EC {
        return None;
    }
    let flags = u16_at(&main, 0x0A)?;
    if flags & 0x0100 != 0 {
        return None; // encrypted
    }
    let table_name = if flags & 0x0200 != 0 {
        "/1Table"
    } else {
        "/0Table"
    };
    let table = stream(&mut file, table_name).ok()?;
    let body_chars = u32_at(&main, 0x4C)? as usize;
    let start = u32_at(&main, 0x1A2)? as usize;
    let len = u32_at(&main, 0x1A6)? as usize;
    let clx = table.get(start..start.checked_add(len)?)?;

    // Property runs (type 1) come before the piece table (type 2).
    let mut at = 0;
    while *clx.get(at)? == 1 {
        at += 3 + usize::from(u16_at(clx, at + 1)?);
    }
    if *clx.get(at)? != 2 {
        return None;
    }
    let size = u32_at(clx, at + 1)? as usize;
    let plc = clx.get(at + 5..(at + 5).checked_add(size)?)?;
    let pieces = plc.len().checked_sub(4)? / 12;

    let mut units: Vec<u16> = Vec::new();
    for i in 0..pieces {
        let from = u32_at(plc, i * 4)? as usize;
        let to = (u32_at(plc, (i + 1) * 4)? as usize).min(body_chars);
        if from >= to || units.len() >= MAX_TEXT {
            break;
        }
        let count = (to - from).min(MAX_TEXT);
        let fc = u32_at(plc, (pieces + 1) * 4 + i * 8 + 2)?;
        let offset = (fc & 0x3FFF_FFFF) as usize;
        if fc & 0x4000_0000 != 0 {
            let offset = offset / 2;
            let run = main.get(offset..offset.checked_add(count)?)?;
            units.extend(run.iter().map(|&b| cp1252(b)));
        } else {
            let run = main.get(offset..offset.checked_add(count * 2)?)?;
            units.extend(utf16_units(run));
        }
    }
    Some(clean(&units))
}

/// Windows-1252, the encoding of a compressed piece.
fn cp1252(byte: u8) -> u16 {
    const HIGH: [u16; 32] = [
        0x20AC, 0x81, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x0160,
        0x2039, 0x0152, 0x8D, 0x017D, 0x8F, 0x90, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013,
        0x2014, 0x02DC, 0x2122, 0x0161, 0x203A, 0x0153, 0x9D, 0x017E, 0x0178,
    ];
    match byte {
        0x80..=0x9F => HIGH[usize::from(byte - 0x80)],
        _ => u16::from(byte),
    }
}

/// Turns Word's and PowerPoint's control characters into plain ones, and leaves out the
/// instructions of fields (`HYPERLINK "..."`), keeping what they show.
fn clean(units: &[u16]) -> String {
    let mut out = String::new();
    // One entry per open field: whether its instructions are still being read.
    let mut fields: Vec<bool> = Vec::new();
    for c in char::decode_utf16(units.iter().copied()) {
        let c = c.unwrap_or(char::REPLACEMENT_CHARACTER);
        match c {
            '\u{13}' => fields.push(true),
            '\u{14}' => {
                if let Some(instructions) = fields.last_mut() {
                    *instructions = false;
                }
            }
            '\u{15}' => {
                fields.pop();
            }
            _ if fields.contains(&true) => {}
            '\r' | '\u{0B}' | '\u{0C}' => out.push('\n'),
            '\u{07}' | '\t' => out.push('\t'),
            c if c.is_control() && c != '\n' => {}
            c => out.push(c),
        }
    }
    out
}

// ───────────────────────── Excel ─────────────────────────

fn workbook(bytes: Vec<u8>) -> Option<String> {
    let mut book: Xls<_> = Xls::new(Cursor::new(bytes)).ok()?;
    let mut out = String::new();
    for name in book.sheet_names() {
        let Ok(range) = book.worksheet_range(&name) else {
            continue;
        };
        let _ = writeln!(out, "== {name} ==");
        for row in range.rows() {
            for (column, cell) in row.iter().enumerate() {
                if column > 0 {
                    out.push('\t');
                }
                let _ = write!(out, "{cell}");
            }
            out.push('\n');
            if out.len() >= MAX_TEXT {
                return Some(out);
            }
        }
        out.push('\n');
    }
    Some(out)
}

// ───────────────────────── PowerPoint ─────────────────────────

/// Record types ([MS-PPT] 2.13.24).
const MAIN_MASTER: u16 = 0x03F8;
const TEXT_CHARS: u16 = 0x0FA0;
const TEXT_BYTES: u16 = 0x0FA8;

fn presentation(bytes: Vec<u8>) -> Option<String> {
    let mut file = cfb::CompoundFile::open(Cursor::new(bytes)).ok()?;
    let records = stream(&mut file, "/PowerPoint Document").ok()?;
    let mut out = String::new();
    let mut at = 0;
    while let (Some(version), Some(kind), Some(len)) = (
        u16_at(&records, at),
        u16_at(&records, at + 2),
        u32_at(&records, at + 4),
    ) {
        at += 8;
        let len = len as usize;
        // A container's records follow its header: walk into it, except the slide master,
        // whose text is the "Click to edit" placeholders.
        if version & 0x000F == 0x000F && kind != MAIN_MASTER {
            continue;
        }
        let Some(body) = at.checked_add(len).and_then(|end| records.get(at..end)) else {
            break;
        };
        let units: Vec<u16> = match kind {
            TEXT_CHARS => utf16_units(body).collect(),
            TEXT_BYTES => body.iter().map(|&b| u16::from(b)).collect(),
            _ => Vec::new(),
        };
        // A lone `*` stands for a slide number or date field.
        if !units.is_empty() && units != [u16::from(b'*')] {
            out.push_str(&clean(&units));
            out.push_str("\n\n");
        }
        if out.len() >= MAX_TEXT {
            break;
        }
        at += len;
    }
    Some(out)
}

#[cfg(test)]
mod tests {
    use std::io::Write as _;

    use super::*;

    fn compound(streams: &[(&str, &[u8])]) -> Vec<u8> {
        let mut file = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
        for (name, data) in streams {
            file.create_stream(name).unwrap().write_all(data).unwrap();
        }
        file.flush().unwrap();
        file.into_inner().into_inner()
    }

    #[test]
    fn kinds_by_extension() {
        assert_eq!(legacy_kind("a.DOC"), Some(LegacyKind::Document));
        assert_eq!(legacy_kind("a.xls"), Some(LegacyKind::Workbook));
        assert_eq!(legacy_kind("a.ppt"), Some(LegacyKind::Presentation));
        assert_eq!(legacy_kind("a.docx"), None);
    }

    #[test]
    fn powerpoint_text_skips_the_master() {
        fn record(version: u16, kind: u16, body: &[u8]) -> Vec<u8> {
            let mut out = Vec::new();
            out.extend(version.to_le_bytes());
            out.extend(kind.to_le_bytes());
            out.extend(u32::try_from(body.len()).unwrap().to_le_bytes());
            out.extend(body);
            out
        }
        let mut data = record(0xF, MAIN_MASTER, &record(0, TEXT_BYTES, b"Click to edit"));
        data.extend(record(0xF, 0x03EE, &record(0, TEXT_BYTES, b"Hello")));
        data.extend(record(0, TEXT_CHARS, &[b'H', 0, b'i', 0]));
        let file = compound(&[("/PowerPoint Document", &data)]);
        assert_eq!(
            extract_text(file, LegacyKind::Presentation).unwrap(),
            "Hello\n\nHi\n\n"
        );
    }

    #[test]
    fn damaged_files_give_nothing() {
        for kind in [
            LegacyKind::Document,
            LegacyKind::Workbook,
            LegacyKind::Presentation,
        ] {
            assert_eq!(extract_text(b"not a compound file".to_vec(), kind), None);
        }
    }
}
