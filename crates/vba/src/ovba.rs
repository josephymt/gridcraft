//! [MS-OVBA] container reading, `VBA/dir` parsing, and §2.4.1 RLE/LZ77 compression/decompression.

use std::io::{Cursor, Read, Write};

use serde::{Deserialize, Serialize};

use crate::error::VbaError;

/// Cap on any single decompressed OVBA stream (`16 MiB`) to prevent hostile zip/CFB bombs.
pub const MAX_DECOMPRESSED_BYTES: usize = 16 * 1024 * 1024;
const CHUNK_MAX_UNCOMPRESSED: usize = 4096;

/// Whether a workbook's VBA macros and UDFs are trusted to execute.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum MacroTrust {
    /// Macros were loaded from a file (or not yet approved) and must not execute.
    #[default]
    Untrusted,
    /// User/session explicitly trusted macros for execution.
    Trusted,
}

/// Kind of VBA module recorded in `VBA/dir`.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ModuleKind {
    /// Standard procedural module (`MODULETYPE` `0x0021`). Public functions are eligible as UDFs.
    #[default]
    Standard,
    /// Document, class, or userform module (`MODULETYPE` `0x0022`).
    Document,
}

/// A single VBA module extracted from `xl/vbaProject.bin`.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub struct VbaModule {
    pub name: String,
    pub stream_name: String,
    pub kind: ModuleKind,
    pub source: String,
}

/// A workbook's VBA project: preserves the raw `xl/vbaProject.bin` bytes for lossless `.xlsm`
/// round-trip alongside any extracted plain-text VBA modules.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct VbaProject {
    pub raw_bin: Vec<u8>,
    pub modules: Vec<VbaModule>,
}

impl VbaProject {
    pub fn new(raw_bin: Vec<u8>, modules: Vec<VbaModule>) -> Self {
        Self { raw_bin, modules }
    }

    /// Wraps raw opaque `vbaProject.bin` bytes without extracted modules.
    pub fn from_raw_only(raw_bin: Vec<u8>) -> Self {
        Self { raw_bin, modules: Vec::new() }
    }

    /// Builds a `VbaProject` from in-memory source modules (primarily for testing).
    pub fn from_source_modules(modules: Vec<VbaModule>) -> Self {
        Self { raw_bin: Vec::new(), modules }
    }

    /// Parses an OLE2/CFB `xl/vbaProject.bin` blob and extracts all modules.
    pub fn from_ovba_bytes(raw_bin: Vec<u8>) -> Result<Self, VbaError> {
        let modules = extract_ovba_modules(&raw_bin)?;
        Ok(Self { raw_bin, modules })
    }

    /// Preserves `raw_bin` unconditionally and extracts modules when `raw_bin` is a valid OVBA CFB.
    /// Returns any extraction failure alongside the preserved `VbaProject` so callers can warn.
    pub fn from_ovba_lenient(raw_bin: Vec<u8>) -> (Self, Option<VbaError>) {
        match extract_ovba_modules(&raw_bin) {
            Ok(modules) => (Self { raw_bin, modules }, None),
            Err(err) => (Self { raw_bin, modules: Vec::new() }, Some(err)),
        }
    }

    /// Replaces an existing module (case-insensitively) or appends a new module and regenerates
    /// a valid MS-OVBA CFB `raw_bin` (`PROJECT`, `VBA/_VBA_PROJECT`, `VBA/dir`, and compressed
    /// module streams with `TextOffset = 0`, stripping any stale `PerformanceCache`).
    pub fn with_updated_module(&self, name: &str, kind: ModuleKind, source: String) -> Result<Self, VbaError> {
        let trimmed = name.trim();
        if trimmed.is_empty() || trimmed.contains('/') || trimmed.contains('\\') {
            return Err(VbaError::InvalidOvba(format!("invalid VBA module name `{name}`")));
        }
        let normalized_source = source.replace("\r\n", "\n");
        let mut modules = self.modules.clone();
        if let Some(existing) = modules.iter_mut().find(|m| m.name.eq_ignore_ascii_case(trimmed)) {
            existing.kind = kind;
            existing.source = normalized_source;
            if existing.stream_name.is_empty() {
                existing.stream_name = existing.name.clone();
            }
        } else {
            modules.push(VbaModule {
                name: trimmed.to_string(),
                stream_name: trimmed.to_string(),
                kind,
                source: normalized_source,
            });
        }
        let raw_bin = build_ovba_project_bin_from_modules(&modules)?;
        Ok(Self { raw_bin, modules })
    }
}

/// Decompresses a [MS-OVBA] §2.4.1 compressed container stream.
pub fn decompress_ovba(data: &[u8]) -> Result<Vec<u8>, VbaError> {
    if data.is_empty() {
        return Err(VbaError::Decompress("empty compressed container".into()));
    }
    if data[0] != 0x01 {
        return Err(VbaError::Decompress(format!("unexpected signature byte 0x{:02X} (expected 0x01)", data[0])));
    }
    let mut out = Vec::new();
    let mut pos = 1usize;
    while pos < data.len() {
        if pos + 2 > data.len() {
            return Err(VbaError::Decompress("truncated chunk header".into()));
        }
        let header = u16::from_le_bytes([data[pos], data[pos + 1]]);
        pos += 2;
        let signature = (header >> 12) & 0x07;
        if signature != 0b011 {
            return Err(VbaError::Decompress(format!("invalid chunk signature 0x{signature:X}")));
        }
        let is_compressed = (header & 0x8000) != 0;
        let chunk_data_len = usize::from(header & 0x0FFF) + 1;
        if pos + chunk_data_len > data.len() {
            return Err(VbaError::Decompress("truncated chunk payload".into()));
        }
        let chunk = &data[pos..pos + chunk_data_len];
        pos += chunk_data_len;
        if !is_compressed {
            if chunk_data_len != CHUNK_MAX_UNCOMPRESSED {
                return Err(VbaError::Decompress(format!("uncompressed chunk size {chunk_data_len} != 4096")));
            }
            if out.len().saturating_add(chunk.len()) > MAX_DECOMPRESSED_BYTES {
                return Err(VbaError::Decompress("decompressed stream exceeds maximum size".into()));
            }
            out.extend_from_slice(chunk);
        } else {
            decompress_chunk(chunk, &mut out)?;
        }
    }
    Ok(out)
}

fn copy_token_bit_count(difference: usize) -> usize {
    let mut bits = 4usize;
    while (1usize << bits) < difference && bits < 12 {
        bits += 1;
    }
    bits
}

fn decompress_chunk(chunk: &[u8], out: &mut Vec<u8>) -> Result<(), VbaError> {
    let chunk_start = out.len();
    let mut pos = 0usize;
    while pos < chunk.len() {
        let flags = chunk[pos];
        pos += 1;
        for bit in 0..8 {
            if pos >= chunk.len() {
                break;
            }
            if (flags & (1u8 << bit)) == 0 {
                if out.len() >= MAX_DECOMPRESSED_BYTES {
                    return Err(VbaError::Decompress("decompressed stream exceeds maximum size".into()));
                }
                out.push(chunk[pos]);
                pos += 1;
            } else {
                if pos + 2 > chunk.len() {
                    return Err(VbaError::Decompress("truncated CopyToken".into()));
                }
                let token = u16::from_le_bytes([chunk[pos], chunk[pos + 1]]);
                pos += 2;
                let difference = out.len() - chunk_start;
                if difference == 0 || difference > CHUNK_MAX_UNCOMPRESSED {
                    return Err(VbaError::Decompress("invalid CopyToken position inside chunk".into()));
                }
                let bit_count = copy_token_bit_count(difference);
                let length_mask = 0xFFFFu16 >> bit_count;
                let offset_mask = !length_mask;
                let length = usize::from(token & length_mask) + 3;
                let offset = usize::from((token & offset_mask) >> (16 - bit_count)) + 1;
                if offset > difference {
                    return Err(VbaError::Decompress(format!("CopyToken offset {offset} exceeds chunk span {difference}")));
                }
                if difference + length > CHUNK_MAX_UNCOMPRESSED || out.len().saturating_add(length) > MAX_DECOMPRESSED_BYTES {
                    return Err(VbaError::Decompress("CopyToken expands past chunk or stream limit".into()));
                }
                let copy_start = out.len() - offset;
                for i in 0..length {
                    let byte = out[copy_start + i];
                    out.push(byte);
                }
            }
        }
    }
    Ok(())
}

/// Compresses `data` into a [MS-OVBA] §2.4.1 container (used for synthetic test/builder streams).
pub fn compress_ovba(data: &[u8]) -> Vec<u8> {
    let mut out = vec![0x01u8];
    if data.is_empty() {
        return out;
    }
    for chunk in data.chunks(CHUNK_MAX_UNCOMPRESSED) {
        let compressed = compress_chunk(chunk);
        if chunk.len() == CHUNK_MAX_UNCOMPRESSED && compressed.len() >= CHUNK_MAX_UNCOMPRESSED {
            let header: u16 = 0x3000 | ((CHUNK_MAX_UNCOMPRESSED - 1) as u16);
            out.extend_from_slice(&header.to_le_bytes());
            out.extend_from_slice(chunk);
        } else {
            let header: u16 = 0xB000 | ((compressed.len() - 1) as u16);
            out.extend_from_slice(&header.to_le_bytes());
            out.extend_from_slice(&compressed);
        }
    }
    out
}

fn compress_chunk(chunk: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(chunk.len());
    let mut pos = 0usize;
    while pos < chunk.len() {
        let flag_idx = out.len();
        out.push(0);
        let mut flags = 0u8;
        for bit in 0..8 {
            if pos >= chunk.len() {
                break;
            }
            if let Some((offset, length)) = best_match(chunk, pos) {
                let bit_count = copy_token_bit_count(pos);
                let length_mask = 0xFFFFu16 >> bit_count;
                let max_len = usize::from(length_mask) + 3;
                let clamped_len = length.min(max_len);
                if clamped_len >= 3 {
                    let token = (((offset - 1) as u16) << (16 - bit_count)) | ((clamped_len - 3) as u16);
                    flags |= 1u8 << bit;
                    out.extend_from_slice(&token.to_le_bytes());
                    pos += clamped_len;
                    continue;
                }
            }
            out.push(chunk[pos]);
            pos += 1;
        }
        out[flag_idx] = flags;
    }
    out
}

fn best_match(chunk: &[u8], pos: usize) -> Option<(usize, usize)> {
    if pos == 0 || pos + 3 > chunk.len() {
        return None;
    }
    let bit_count = copy_token_bit_count(pos);
    let max_offset = (1usize << bit_count).min(pos);
    let max_len = (usize::from(0xFFFFu16 >> bit_count) + 3).min(chunk.len() - pos);
    let mut best: Option<(usize, usize)> = None;
    for offset in 1..=max_offset {
        let src = pos - offset;
        let mut len = 0usize;
        while len < max_len && chunk[src + (len % offset)] == chunk[pos + len] {
            len += 1;
        }
        if len >= 3 && best.is_none_or(|(_, bl)| len > bl) {
            best = Some((offset, len));
            if len == max_len {
                break;
            }
        }
    }
    best
}

/// Builds a valid OLE2/CFB `vbaProject.bin` container from `(module_name, source)` pairs.
/// Standard modules have `MODULETYPE` `0x0021` and a synthetic `TextOffset` prefix before
/// the OVBA-compressed source stream so extraction tests exercise both `VBA/dir` and `TextOffset`.
pub fn build_ovba_project_bin(modules: &[(&str, &str)]) -> Result<Vec<u8>, VbaError> {
    let dir_raw = encode_dir_stream(modules);
    let dir_compressed = compress_ovba(&dir_raw);

    let cursor = Cursor::new(Vec::new());
    let mut cf = cfb::CompoundFile::create(cursor).map_err(|e| VbaError::InvalidOvba(e.to_string()))?;
    cf.create_storage("/VBA").map_err(|e| VbaError::InvalidOvba(e.to_string()))?;
    {
        let mut dir_stream = cf.create_stream("/VBA/dir").map_err(|e| VbaError::InvalidOvba(e.to_string()))?;
        dir_stream.write_all(&dir_compressed).map_err(|e| VbaError::InvalidOvba(e.to_string()))?;
    }
    for (name, source) in modules {
        let path = format!("/VBA/{name}");
        let mut stream = cf.create_stream(&path).map_err(|e| VbaError::InvalidOvba(e.to_string()))?;
        // Include a 16-byte synthetic compiled-pcode prefix so TextOffset != 0 is exercised.
        let pcode_prefix = [0xAAu8; 16];
        let compressed_src = compress_ovba(source.as_bytes());
        stream.write_all(&pcode_prefix).map_err(|e| VbaError::InvalidOvba(e.to_string()))?;
        stream.write_all(&compressed_src).map_err(|e| VbaError::InvalidOvba(e.to_string()))?;
    }
    Ok(cf.into_inner().into_inner())
}

/// Builds a valid OLE2/CFB `vbaProject.bin` container from [`VbaModule`] definitions with
/// `PROJECT`, `PROJECTwm`, `VBA/_VBA_PROJECT` (no stale `PerformanceCache`), `VBA/dir`, and
/// compressed module streams at `TextOffset = 0`.
pub fn build_ovba_project_bin_from_modules(modules: &[VbaModule]) -> Result<Vec<u8>, VbaError> {
    let dir_raw = encode_dir_stream_from_modules(modules);
    let dir_compressed = compress_ovba(&dir_raw);
    let project_txt = encode_project_stream(modules);
    let project_wm = encode_projectwm_stream(modules);
    // [MS-OVBA] §2.3.4.1 _VBA_PROJECT header with Version=0xFFFF (version-independent, no PerformanceCache).
    let vba_project_header: [u8; 7] = [0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00];

    let cursor = Cursor::new(Vec::new());
    let mut cf = cfb::CompoundFile::create(cursor).map_err(|e| VbaError::InvalidOvba(e.to_string()))?;
    write_cfb_stream(&mut cf, "/PROJECT", project_txt.as_bytes())?;
    write_cfb_stream(&mut cf, "/PROJECTwm", &project_wm)?;
    cf.create_storage("/VBA").map_err(|e| VbaError::InvalidOvba(e.to_string()))?;
    write_cfb_stream(&mut cf, "/VBA/_VBA_PROJECT", &vba_project_header)?;
    write_cfb_stream(&mut cf, "/VBA/dir", &dir_compressed)?;
    for m in modules {
        let stream_name = if m.stream_name.is_empty() { m.name.as_str() } else { m.stream_name.as_str() };
        let path = format!("/VBA/{stream_name}");
        let crlf_src = m.source.replace("\r\n", "\n").replace('\n', "\r\n");
        let compressed_src = compress_ovba(crlf_src.as_bytes());
        write_cfb_stream(&mut cf, &path, &compressed_src)?;
    }
    Ok(cf.into_inner().into_inner())
}

fn write_cfb_stream<W: std::io::Read + std::io::Write + std::io::Seek>(
    cf: &mut cfb::CompoundFile<W>,
    path: &str,
    data: &[u8],
) -> Result<(), VbaError> {
    let mut stream = cf.create_stream(path).map_err(|e| VbaError::InvalidOvba(format!("create stream `{path}`: {e}")))?;
    stream.write_all(data).map_err(|e| VbaError::InvalidOvba(format!("write stream `{path}`: {e}")))
}

fn encode_project_stream(modules: &[VbaModule]) -> String {
    let mut out = String::from("ID=\"{00000000-0000-0000-0000-000000000000}\"\r\n");
    for m in modules {
        match m.kind {
            ModuleKind::Standard => {
                out.push_str("Module=");
                out.push_str(&m.name);
                out.push_str("\r\n");
            }
            ModuleKind::Document => {
                out.push_str("Document=");
                out.push_str(&m.name);
                out.push_str("/&H00000000\r\n");
            }
        }
    }
    out.push_str("Name=\"VBAProject\"\r\n");
    out.push_str("HelpContextID=\"0\"\r\n");
    out.push_str("VersionCompatible32=\"393222000\"\r\n");
    out.push_str("CMG=\"0000\"\r\n");
    out.push_str("DPB=\"0000\"\r\n");
    out.push_str("GC=\"0000\"\r\n\r\n");
    out.push_str("[Host Extender Info]\r\n");
    out.push_str("&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n");
    out
}

fn encode_projectwm_stream(modules: &[VbaModule]) -> Vec<u8> {
    let mut out = Vec::new();
    for m in modules {
        out.extend_from_slice(m.name.as_bytes());
        out.push(0);
        out.extend_from_slice(&encode_utf16le(&m.name));
        out.extend_from_slice(&[0, 0]);
    }
    out.push(0);
    out
}

fn encode_dir_header(module_count: usize) -> Vec<u8> {
    let mut d = Vec::new();
    push_rec(&mut d, 0x0001, &1u32.to_le_bytes()); // PROJECTSYSKIND (Win32)
    push_rec(&mut d, 0x0002, &0x0409u32.to_le_bytes()); // PROJECTLCID
    push_rec(&mut d, 0x0014, &0x0409u32.to_le_bytes()); // PROJECTLCIDINVOKE
    push_rec(&mut d, 0x0003, &65001u16.to_le_bytes()); // PROJECTCODEPAGE (UTF-8)
    push_rec(&mut d, 0x0004, b"VBAProject"); // PROJECTNAME
    push_rec(&mut d, 0x0005, b""); // PROJECTDOCSTRING
    push_rec(&mut d, 0x0006, b""); // PROJECTHELPFILEPATH
    push_rec(&mut d, 0x0007, &0u32.to_le_bytes()); // PROJECTHELPCONTEXT
    push_rec(&mut d, 0x0008, &0u32.to_le_bytes()); // PROJECTLIBFLAGS
    // PROJECTVERSION quirk: Reserved=4 (u32), VersionMajor (u32), VersionMinor (u16)
    d.extend_from_slice(&0x0009u16.to_le_bytes());
    d.extend_from_slice(&4u32.to_le_bytes());
    d.extend_from_slice(&1u32.to_le_bytes());
    d.extend_from_slice(&0u16.to_le_bytes());
    push_rec(&mut d, 0x000C, b""); // PROJECTCONSTANTS
    // PROJECTMODULES + PROJECTCOOKIE
    push_rec(&mut d, 0x000F, &(module_count as u16).to_le_bytes());
    push_rec(&mut d, 0x0013, &0xFFFFu16.to_le_bytes());
    d
}

fn push_dir_module(d: &mut Vec<u8>, name: &str, stream_name: &str, kind: ModuleKind, text_offset: u32) {
    push_rec(d, 0x0019, name.as_bytes()); // MODULENAME
    push_rec(d, 0x0047, &encode_utf16le(name)); // MODULENAMEUNICODE
    push_rec(d, 0x001A, stream_name.as_bytes()); // MODULESTREAMNAME
    push_rec(d, 0x0032, &encode_utf16le(stream_name)); // MODULESTREAMNAMEUNICODE
    push_rec(d, 0x001C, b""); // MODULEDOCSTRING
    push_rec(d, 0x0031, &text_offset.to_le_bytes()); // MODULEOFFSET
    push_rec(d, 0x001E, &0u32.to_le_bytes()); // MODULEHELPCONTEXT
    push_rec(d, 0x002C, &0xFFFFu16.to_le_bytes()); // MODULECOOKIE
    let type_rec = match kind {
        ModuleKind::Standard => 0x0021,
        ModuleKind::Document => 0x0022,
    };
    push_rec(d, type_rec, &[]);
    push_rec(d, 0x002B, &[]); // MODULETERMINATOR
}

fn push_rec(buf: &mut Vec<u8>, id: u16, payload: &[u8]) {
    buf.extend_from_slice(&id.to_le_bytes());
    buf.extend_from_slice(&(payload.len() as u32).to_le_bytes());
    buf.extend_from_slice(payload);
}

fn encode_utf16le(s: &str) -> Vec<u8> {
    let mut out = Vec::with_capacity(s.len() * 2);
    for u in s.encode_utf16() {
        out.extend_from_slice(&u.to_le_bytes());
    }
    out
}

fn encode_dir_stream(modules: &[(&str, &str)]) -> Vec<u8> {
    let mut d = encode_dir_header(modules.len());
    for (name, _) in modules {
        push_dir_module(&mut d, name, name, ModuleKind::Standard, 16);
    }
    push_rec(&mut d, 0x0010, &[]); // PROJECTTERMINATOR
    d
}

fn encode_dir_stream_from_modules(modules: &[VbaModule]) -> Vec<u8> {
    let mut d = encode_dir_header(modules.len());
    for m in modules {
        let stream_name = if m.stream_name.is_empty() { m.name.as_str() } else { m.stream_name.as_str() };
        push_dir_module(&mut d, &m.name, stream_name, m.kind, 0);
    }
    push_rec(&mut d, 0x0010, &[]); // PROJECTTERMINATOR
    d
}

#[derive(Debug)]
struct DirModuleEntry {
    name: String,
    stream_name: String,
    text_offset: u32,
    kind: ModuleKind,
}

struct DirParsed {
    codepage: u16,
    modules: Vec<DirModuleEntry>,
}

/// Extracts all VBA modules from an OLE2/CFB `xl/vbaProject.bin` byte slice.
pub fn extract_ovba_modules(raw_bin: &[u8]) -> Result<Vec<VbaModule>, VbaError> {
    let mut cf = cfb::CompoundFile::open(Cursor::new(raw_bin)).map_err(|e| VbaError::InvalidOvba(e.to_string()))?;
    let dir_path = find_vba_stream_path(&cf, "dir").ok_or_else(|| VbaError::InvalidOvba("missing VBA/dir stream".into()))?;
    let dir_compressed = read_cfb_stream(&mut cf, &dir_path)?;
    let dir_bytes = decompress_ovba(&dir_compressed)?;
    let dir = parse_dir_stream(&dir_bytes)?;

    let mut modules = Vec::with_capacity(dir.modules.len());
    for entry in dir.modules {
        let stream_key = if entry.stream_name.is_empty() { entry.name.clone() } else { entry.stream_name };
        let path = find_vba_stream_path(&cf, &stream_key)
            .ok_or_else(|| VbaError::InvalidOvba(format!("missing VBA module stream `{stream_key}`")))?;
        let raw_stream = read_cfb_stream(&mut cf, &path)?;
        let offset = usize::try_from(entry.text_offset).map_err(|_| VbaError::InvalidOvba("module TextOffset overflow".into()))?;
        if offset > raw_stream.len() {
            return Err(VbaError::InvalidOvba(format!(
                "module `{}` TextOffset {offset} exceeds stream length {}",
                entry.name,
                raw_stream.len()
            )));
        }
        let source_bytes = decompress_ovba(&raw_stream[offset..])?;
        let source = decode_vba_source(&source_bytes, dir.codepage);
        modules.push(VbaModule {
            name: entry.name,
            stream_name: stream_key,
            kind: entry.kind,
            source,
        });
    }
    Ok(modules)
}

fn find_vba_stream_path<R: std::io::Read + std::io::Seek>(cf: &cfb::CompoundFile<R>, target: &str) -> Option<String> {
    let want = format!("/vba/{}", target.to_ascii_lowercase());
    for entry in cf.walk() {
        if entry.is_stream() {
            let p = entry.path().to_string_lossy();
            if p.to_ascii_lowercase() == want {
                return Some(p.into_owned());
            }
        }
    }
    None
}

fn read_cfb_stream<R: std::io::Read + std::io::Seek>(cf: &mut cfb::CompoundFile<R>, path: &str) -> Result<Vec<u8>, VbaError> {
    let mut stream = cf.open_stream(path).map_err(|e| VbaError::InvalidOvba(format!("open stream `{path}`: {e}")))?;
    let mut buf = Vec::new();
    stream.read_to_end(&mut buf).map_err(|e| VbaError::InvalidOvba(format!("read stream `{path}`: {e}")))?;
    Ok(buf)
}

#[derive(Default)]
struct ModuleBuilder {
    active: bool,
    name_mbcs: Option<String>,
    name_utf16: Option<String>,
    stream_mbcs: Option<String>,
    stream_utf16: Option<String>,
    text_offset: Option<u32>,
    kind: ModuleKind,
}

impl ModuleBuilder {
    fn finish(self) -> Option<DirModuleEntry> {
        if !self.active {
            return None;
        }
        let name = self.name_utf16.or(self.name_mbcs)?;
        let stream_name = self.stream_utf16.or(self.stream_mbcs).unwrap_or_else(|| name.clone());
        Some(DirModuleEntry { name, stream_name, text_offset: self.text_offset.unwrap_or(0), kind: self.kind })
    }
}

fn parse_dir_stream(bytes: &[u8]) -> Result<DirParsed, VbaError> {
    let mut pos = 0usize;
    let mut codepage = 1252u16;
    let mut modules = Vec::new();
    let mut cur = ModuleBuilder::default();

    while pos + 2 <= bytes.len() {
        let id = u16::from_le_bytes([bytes[pos], bytes[pos + 1]]);
        pos += 2;
        if id == 0x0010 {
            if let Some(m) = std::mem::take(&mut cur).finish() {
                modules.push(m);
            }
            break;
        }
        if pos + 4 > bytes.len() {
            return Err(VbaError::InvalidOvba(format!("truncated size for dir record 0x{id:04X}")));
        }
        let size = u32::from_le_bytes([bytes[pos], bytes[pos + 1], bytes[pos + 2], bytes[pos + 3]]) as usize;
        pos += 4;
        // PROJECTVERSION (0x0009): Reserved=4 in header, followed by VersionMajor(u32)+VersionMinor(u16)=6 bytes.
        let payload_len = if id == 0x0009 { 6 } else { size };
        if pos.saturating_add(payload_len) > bytes.len() {
            return Err(VbaError::InvalidOvba(format!("truncated payload for dir record 0x{id:04X}")));
        }
        let payload = &bytes[pos..pos + payload_len];
        pos += payload_len;
        apply_dir_record(id, payload, &mut codepage, &mut cur, &mut modules);
    }
    if let Some(m) = cur.finish() {
        modules.push(m);
    }
    Ok(DirParsed { codepage, modules })
}

fn apply_dir_record(id: u16, payload: &[u8], codepage: &mut u16, cur: &mut ModuleBuilder, modules: &mut Vec<DirModuleEntry>) {
    match id {
        0x0003 if payload.len() >= 2 => {
            *codepage = u16::from_le_bytes([payload[0], payload[1]]);
        }
        0x0019 => {
            if let Some(prev) = std::mem::take(cur).finish() {
                modules.push(prev);
            }
            cur.active = true;
            cur.name_mbcs = Some(decode_mbcs(payload, *codepage).trim_end_matches('\0').to_string());
        }
        0x0047 => cur.name_utf16 = decode_utf16le(payload),
        0x001A => cur.stream_mbcs = Some(decode_mbcs(payload, *codepage).trim_end_matches('\0').to_string()),
        0x0032 => cur.stream_utf16 = decode_utf16le(payload),
        0x0031 if payload.len() >= 4 => {
            cur.text_offset = Some(u32::from_le_bytes([payload[0], payload[1], payload[2], payload[3]]));
        }
        0x0021 => cur.kind = ModuleKind::Standard,
        0x0022 => cur.kind = ModuleKind::Document,
        0x002B => {
            if let Some(m) = std::mem::take(cur).finish() {
                modules.push(m);
            }
        }
        _ => {}
    }
}

fn decode_utf16le(bytes: &[u8]) -> Option<String> {
    if !bytes.len().is_multiple_of(2) {
        return None;
    }
    let (chunks, _) = bytes.as_chunks::<2>();
    let units: Vec<u16> = chunks.iter().map(|c| u16::from_le_bytes(*c)).collect();
    let s = String::from_utf16_lossy(&units);
    Some(s.trim_end_matches('\0').to_string())
}

fn encoding_for_codepage(codepage: u16) -> Option<&'static encoding_rs::Encoding> {
    match codepage {
        932 => Some(encoding_rs::SHIFT_JIS),
        936 => Some(encoding_rs::GBK),
        949 => Some(encoding_rs::EUC_KR),
        950 => Some(encoding_rs::BIG5),
        1250 => Some(encoding_rs::WINDOWS_1250),
        1251 => Some(encoding_rs::WINDOWS_1251),
        1252 => Some(encoding_rs::WINDOWS_1252),
        1253 => Some(encoding_rs::WINDOWS_1253),
        1254 => Some(encoding_rs::WINDOWS_1254),
        1255 => Some(encoding_rs::WINDOWS_1255),
        1256 => Some(encoding_rs::WINDOWS_1256),
        1257 => Some(encoding_rs::WINDOWS_1257),
        1258 => Some(encoding_rs::WINDOWS_1258),
        65001 => Some(encoding_rs::UTF_8),
        _ => None,
    }
}

fn decode_mbcs(bytes: &[u8], codepage: u16) -> String {
    if codepage == 65001 {
        return String::from_utf8_lossy(bytes).into_owned();
    }
    if let Some(enc) = encoding_for_codepage(codepage) {
        return enc.decode_without_bom_handling(bytes).0.into_owned();
    }
    if let Ok(s) = std::str::from_utf8(bytes) {
        s.to_string()
    } else {
        encoding_rs::WINDOWS_1252.decode_without_bom_handling(bytes).0.into_owned()
    }
}

fn decode_vba_source(bytes: &[u8], codepage: u16) -> String {
    decode_mbcs(bytes, codepage).replace("\r\n", "\n")
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Write};

    use super::{ModuleKind, VbaProject, build_ovba_project_bin, compress_ovba, decompress_ovba, push_rec};

    #[test]
    fn decompress_ms_ovba_spec_no_compression_and_rle_examples() -> Result<(), Box<dyn std::error::Error>> {
        // [MS-OVBA] §3.2.1 example: "abcdefghijklmnopqrstuv." -> raw literal encoding
        let spec_no_comp = [
            0x01, 0x19, 0xB0, 0x00, b'a', b'b', b'c', b'd', b'e', b'f', b'g', b'h', 0x00, b'i', b'j', b'k', b'l', b'm', b'n', b'o', b'p', 0x00,
            b'q', b'r', b's', b't', b'u', b'v', b'.',
        ];
        assert_eq!(decompress_ovba(&spec_no_comp)?, b"abcdefghijklmnopqrstuv.");

        // Overlapping RLE CopyToken: "a" followed by CopyToken(offset=1, length=10) -> "aaaaaaaaaaa"
        let rle = [0x01, 0x03, 0xB0, 0x02, b'a', 0x07, 0x00];
        assert_eq!(decompress_ovba(&rle)?, b"aaaaaaaaaaa");
        Ok(())
    }

    #[test]
    fn compress_decompress_roundtrip_handles_long_and_repetitive_streams() -> Result<(), Box<dyn std::error::Error>> {
        let repetitive = "Sub Hello()\n    MsgBox \"Hello World!\"\nEnd Sub\n".repeat(250);
        let compressed = compress_ovba(repetitive.as_bytes());
        assert!(compressed.len() < repetitive.len());
        assert_eq!(decompress_ovba(&compressed)?, repetitive.as_bytes());

        // Incompressible 4096+ byte block exercises raw-chunk fallback
        let pseudo_random: Vec<u8> = (0..5000u32).map(|i| (i.wrapping_mul(1103515245).wrapping_add(12345) >> 16) as u8).collect();
        let compressed_rand = compress_ovba(&pseudo_random);
        assert_eq!(decompress_ovba(&compressed_rand)?, pseudo_random);
        Ok(())
    }

    #[test]
    fn hostile_decompression_inputs_return_errors_without_panicking() {
        for bad in [
            &[][..],
            &[0x00],
            &[0x01, 0x00],
            &[0x01, 0x00, 0x00],
            &[0x01, 0x02, 0xB0, 0x01, 0x00, 0x00],
            &[0x01, 0x03, 0xB0, 0x02, b'a', 0x00, 0x10],
            &[0x01, 0x05, 0x30, 0x00, 0x00],
        ] {
            assert!(decompress_ovba(bad).is_err(), "expected error for {bad:?}");
        }
    }

    #[test]
    fn extracts_modules_from_synthesized_vba_project_bin() -> Result<(), Box<dyn std::error::Error>> {
        let mod1 = "Public Function DoubleIt(x As Double) As Double\n    DoubleIt = x * 2\nEnd Function\n";
        let mod2 = "Sub Greet()\n    MsgBox \"Hi\"\nEnd Sub\n";
        let bin = build_ovba_project_bin(&[("Module1", mod1), ("Module2", mod2)])?;
        let proj = VbaProject::from_ovba_bytes(bin.clone())?;
        assert_eq!(proj.raw_bin, bin);
        assert_eq!(proj.modules.len(), 2);
        assert_eq!(proj.modules[0].name, "Module1");
        assert_eq!(proj.modules[0].kind, ModuleKind::Standard);
        assert_eq!(proj.modules[0].source, mod1);
        assert_eq!(proj.modules[1].name, "Module2");
        assert_eq!(proj.modules[1].source, mod2);
        Ok(())
    }

    #[test]
    fn parses_dir_stream_with_document_module_and_win1252() -> Result<(), Box<dyn std::error::Error>> {
        let src = "Option Explicit\r\n' Café\r\nPrivate Sub Worksheet_Activate()\r\nEnd Sub\r\n";
        let compressed_src = compress_ovba(
            &[
                b"Option Explicit\r\n' Caf".as_slice(),
                &[0xE9],
                b"\r\nPrivate Sub Worksheet_Activate()\r\nEnd Sub\r\n".as_slice(),
            ]
            .concat(),
        );

        let mut d = Vec::new();
        push_rec(&mut d, 0x0003, &1252u16.to_le_bytes());
        // PROJECTVERSION 6-byte payload quirk
        d.extend_from_slice(&0x0009u16.to_le_bytes());
        d.extend_from_slice(&4u32.to_le_bytes());
        d.extend_from_slice(&1u32.to_le_bytes());
        d.extend_from_slice(&2u16.to_le_bytes());
        // Sheet1 document module with TextOffset = 8
        push_rec(&mut d, 0x0019, b"Sheet1");
        push_rec(&mut d, 0x001A, b"Sheet1");
        push_rec(&mut d, 0x0031, &8u32.to_le_bytes());
        push_rec(&mut d, 0x0022, &[]);
        push_rec(&mut d, 0x002B, &[]);
        push_rec(&mut d, 0x0010, &[]);

        let mut cf = cfb::CompoundFile::create(Cursor::new(Vec::new()))?;
        cf.create_storage("/VBA")?;
        cf.create_stream("/VBA/dir")?.write_all(&compress_ovba(&d))?;
        let mut s = cf.create_stream("/VBA/Sheet1")?;
        s.write_all(&[0u8; 8])?;
        s.write_all(&compressed_src)?;
        drop(s);

        let proj = VbaProject::from_ovba_bytes(cf.into_inner().into_inner())?;
        assert_eq!(proj.modules.len(), 1);
        assert_eq!(proj.modules[0].kind, ModuleKind::Document);
        assert_eq!(proj.modules[0].source, src.replace("\r\n", "\n"));
        Ok(())
    }

    #[test]
    fn with_updated_module_replaces_appends_and_roundtrips_cfb() -> Result<(), Box<dyn std::error::Error>> {
        let mod1 = "Public Function A() As Long\n    A = 1\nEnd Function\n";
        let mod2 = "Public Sub B()\nEnd Sub\n";
        let initial_bin = build_ovba_project_bin(&[("Module1", mod1), ("Module2", mod2)])?;
        let proj = VbaProject::from_ovba_bytes(initial_bin)?;

        // Replace existing module case-insensitively
        let mod1_v2 = "Public Function A() As Long\n    A = 42\nEnd Function\n";
        let updated = proj.with_updated_module("module1", ModuleKind::Standard, mod1_v2.into())?;
        assert_eq!(updated.modules.len(), 2);

        // Append a Document module (ThisWorkbook)
        let wb_src = "Private Sub Workbook_Open()\n    Range(\"A1\") = 1\nEnd Sub\n";
        let updated = updated.with_updated_module("ThisWorkbook", ModuleKind::Document, wb_src.into())?;
        assert_eq!(updated.modules.len(), 3);

        // Verify CFB streams: PROJECT, VBA/_VBA_PROJECT (7-byte header, no PerformanceCache), VBA/dir, module streams
        let mut cf = cfb::CompoundFile::open(Cursor::new(&updated.raw_bin))?;
        assert!(cf.exists("/PROJECT"));
        assert!(cf.exists("/VBA/_VBA_PROJECT"));
        assert!(cf.exists("/VBA/dir"));
        let mut vba_proj_hdr = Vec::new();
        std::io::Read::read_to_end(&mut cf.open_stream("/VBA/_VBA_PROJECT")?, &mut vba_proj_hdr)?;
        assert_eq!(vba_proj_hdr.len(), 7);
        assert_eq!(&vba_proj_hdr[0..4], &[0xCC, 0x61, 0xFF, 0xFF]);

        // Re-extract via from_ovba_bytes and verify lossless round-trip
        let reparsed = VbaProject::from_ovba_bytes(updated.raw_bin.clone())?;
        assert_eq!(reparsed.modules.len(), 3);
        assert_eq!(reparsed.modules[0].name, "Module1");
        assert_eq!(reparsed.modules[0].kind, ModuleKind::Standard);
        assert_eq!(reparsed.modules[0].source, mod1_v2);
        assert_eq!(reparsed.modules[1].name, "Module2");
        assert_eq!(reparsed.modules[1].source, mod2);
        assert_eq!(reparsed.modules[2].name, "ThisWorkbook");
        assert_eq!(reparsed.modules[2].kind, ModuleKind::Document);
        assert_eq!(reparsed.modules[2].source, wb_src);

        // Creating from empty project works and invalid names return Err
        let empty = VbaProject::from_source_modules(Vec::new());
        let fresh = empty.with_updated_module("ModA", ModuleKind::Standard, "Sub Hi()\nEnd Sub\n".into())?;
        let fresh_back = VbaProject::from_ovba_bytes(fresh.raw_bin)?;
        assert_eq!(fresh_back.modules.len(), 1);
        assert_eq!(fresh_back.modules[0].name, "ModA");
        assert!(empty.with_updated_module("", ModuleKind::Standard, String::new()).is_err());
        assert!(empty.with_updated_module("bad/name", ModuleKind::Standard, String::new()).is_err());
        Ok(())
    }

    #[test]
    fn decodes_shift_jis_cp932_module_source_and_dir_names() -> Result<(), Box<dyn std::error::Error>> {
        let src_utf8 = "Option Explicit\r\n' 合計を計算\r\nSub Macro1()\r\n    MsgBox \"売上\"\r\nEnd Sub\r\n";
        let (sjis_src, _, had_err) = encoding_rs::SHIFT_JIS.encode(src_utf8);
        assert!(!had_err);
        let mod_name = "集計";
        let (sjis_name, _, name_err) = encoding_rs::SHIFT_JIS.encode(mod_name);
        assert!(!name_err);

        let mut d = Vec::new();
        push_rec(&mut d, 0x0003, &932u16.to_le_bytes());
        push_rec(&mut d, 0x0019, &sjis_name);
        push_rec(&mut d, 0x001A, b"Module1");
        push_rec(&mut d, 0x0031, &0u32.to_le_bytes());
        push_rec(&mut d, 0x0021, &[]);
        push_rec(&mut d, 0x002B, &[]);
        push_rec(&mut d, 0x0010, &[]);

        let mut cf = cfb::CompoundFile::create(Cursor::new(Vec::new()))?;
        cf.create_storage("/VBA")?;
        cf.create_stream("/VBA/dir")?.write_all(&compress_ovba(&d))?;
        cf.create_stream("/VBA/Module1")?.write_all(&compress_ovba(&sjis_src))?;

        let proj = VbaProject::from_ovba_bytes(cf.into_inner().into_inner())?;
        assert_eq!(proj.modules.len(), 1);
        assert_eq!(proj.modules[0].name, mod_name);
        assert_eq!(proj.modules[0].source, src_utf8.replace("\r\n", "\n"));

        // Verify additional codepages decode accurately.
        let (gbk, _, _) = encoding_rs::GBK.encode("合计");
        assert_eq!(super::decode_vba_source(&gbk, 936), "合计");
        let (euckr, _, _) = encoding_rs::EUC_KR.encode("합계");
        assert_eq!(super::decode_vba_source(&euckr, 949), "합계");
        let (big5, _, _) = encoding_rs::BIG5.encode("合計");
        assert_eq!(super::decode_vba_source(&big5, 950), "合計");
        let (w1251, _, _) = encoding_rs::WINDOWS_1251.encode("Привет");
        assert_eq!(super::decode_vba_source(&w1251, 1251), "Привет");
        Ok(())
    }
}
