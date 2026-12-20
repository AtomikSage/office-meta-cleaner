#![windows_subsystem = "windows"]

//! Очистка метаданных Office (Rust) — веб-интерфейс на http://localhost:5007
//! Порт Python-версии: вычищает авторство и служебные сведения из .docx/.xlsx/.pptx.
//! Без консольного окна, с автовыключением по heartbeat.

use regex::Regex;
use std::fs;
use std::io::{Read, Write};
use std::net::TcpListener;
use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::{exit, Command, Stdio};
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::Mutex;
use std::thread;
use std::time::{Duration, SystemTime, UNIX_EPOCH};

const PORT: u16 = 5007;
const CREATE_NO_WINDOW: u32 = 0x0800_0000;
const PAGE: &str = include_str!("index.html");
const BACKUP_DIR_NAME: &str = "_backup";

static LAST_HEARTBEAT: AtomicU64 = AtomicU64::new(0);

fn epoch_secs() -> u64 {
    SystemTime::now().duration_since(UNIX_EPOCH).unwrap_or_default().as_secs()
}

fn epoch_millis() -> u128 {
    SystemTime::now().duration_since(UNIX_EPOCH).unwrap_or_default().as_millis()
}

// ---------- константы формата ----------

const OOXML_EXTS: &[&str] = &[
    ".docx", ".docm", ".dotx", ".dotm", ".xlsx", ".xlsm", ".xltx", ".xltm",
    ".pptx", ".pptm", ".potx", ".ppsx",
];
const IMAGE_EXTS: &[&str] = &[".jpg", ".jpeg", ".jpe", ".png", ".tif", ".tiff", ".webp"];
const LEGACY_EXTS: &[&str] = &[".doc", ".xls", ".ppt", ".dot", ".xlt"];

/// core.xml -> (локальное имя, true = чистится флагом "автор", false = флагом "свойства")
const CORE_TAGS: &[(&str, bool)] = &[
    ("creator", true), ("lastModifiedBy", true), ("revision", true),
    ("title", false), ("subject", false), ("description", false),
    ("keywords", false), ("category", false), ("contentStatus", false),
    ("version", false), ("created", false), ("modified", false),
    ("language", false), ("lastPrinted", false),
];
/// app.xml -> то же правило флагов
const APP_TAGS: &[(&str, bool)] = &[
    ("Company", false), ("Manager", false), ("LastModifiedBy", true),
    ("Application", false), ("AppVersion", false), ("HyperlinkBase", false), ("Template", false),
];
const TIMESTAMP_TAGS: &[&str] = &["created", "modified", "lastPrinted"];

const PARTS_COMMENTS: &[&str] =
    &["comments.xml", "commentsExtended.xml", "commentsIds.xml", "commentsExtensible.xml", "people.xml"];
const PARTS_NOTES: &[&str] = &["footnotes.xml", "endnotes.xml"];
const PARTS_CONTENT: &[&str] = &[
    "document.xml", "document2.xml", "header1.xml", "header2.xml", "header3.xml",
    "header4.xml", "header5.xml", "header6.xml", "footer1.xml", "footer2.xml",
    "footer3.xml", "footer4.xml", "footer5.xml", "footer6.xml",
    "footnotes.xml", "endnotes.xml", "comments.xml",
];

// ---------- опции и результат ----------

#[derive(Clone, Copy)]
struct Options {
    author: bool,
    docprops: bool,
    revisions: bool,
    custom: bool,
    backup: bool,
    recursive: bool,
    dry_run: bool,
    keep_timestamps: bool,
}

impl Default for Options {
    fn default() -> Self {
        Options {
            author: true, docprops: true, revisions: true, custom: true,
            backup: true, recursive: true, dry_run: false, keep_timestamps: false,
        }
    }
}

impl Options {
    fn any_content(&self) -> bool {
        self.author || self.docprops || self.revisions || self.custom
    }
}

#[derive(Clone)]
struct FileResult {
    path: String,
    status: String,
    kind: String,
    parts: Vec<String>,
    removed: Vec<String>,
    messages: Vec<String>,
    backup: String,
    old_size: u64,
    new_size: u64,
    saved: i64,
    error: String,
}

impl FileResult {
    fn new(path: &str) -> Self {
        FileResult {
            path: path.into(), status: "unchanged".into(), kind: String::new(),
            parts: vec![], removed: vec![], messages: vec![], backup: String::new(),
            old_size: 0, new_size: 0, saved: 0, error: String::new(),
        }
    }

    fn to_json(&self) -> String {
        let arr = |v: &[String]| v.iter().map(|s| format!("\"{}\"", json_escape(s))).collect::<Vec<_>>().join(",");
        format!(
            "{{\"path\":\"{}\",\"status\":\"{}\",\"kind\":\"{}\",\"parts\":[{}],\"removed\":[{}],\"messages\":[{}],\"backup\":\"{}\",\"old_size\":{},\"new_size\":{},\"saved\":{},\"error\":\"{}\",\"fs_cleaned\":false}}",
            json_escape(&self.path), self.status, json_escape(&self.kind),
            arr(&self.parts), arr(&self.removed), arr(&self.messages),
            json_escape(&self.backup), self.old_size, self.new_size, self.saved, json_escape(&self.error)
        )
    }
}

// ---------- файловые помощники ----------

fn unique_path(path: &Path) -> PathBuf {
    if !path.exists() {
        return path.to_path_buf();
    }
    let stem = path.file_stem().unwrap_or_default().to_string_lossy().to_string();
    let ext = path.extension().map(|e| format!(".{}", e.to_string_lossy())).unwrap_or_default();
    let dir = path.parent().unwrap_or(Path::new(".")).to_path_buf();
    for i in 1..1000 {
        let c = dir.join(format!("{}_{}{}", stem, i, ext));
        if !c.exists() {
            return c;
        }
    }
    dir.join(format!("{}_{}{}", stem, epoch_millis(), ext))
}

fn safe_rel(rel: &str) -> Option<String> {
    let rel = rel.replace('\\', "/");
    let rel = rel.trim_start_matches('/');
    let parts: Vec<&str> = rel.split('/').filter(|p| !p.is_empty() && *p != "." && *p != "..").collect();
    if parts.is_empty() { None } else { Some(parts.join("/")) }
}

fn file_name(p: &str) -> String {
    p.replace('\\', "/").rsplit('/').next().unwrap_or(p).to_string()
}

fn ext_of(name: &str) -> String {
    match name.rfind('.') {
        Some(i) => name[i..].to_lowercase(),
        None => String::new(),
    }
}

fn basename(p: &str) -> String {
    file_name(p)
}

// ---------- определение типа ----------

fn looks_like_ooxml(path: &Path) -> bool {
    let f = match fs::File::open(path) { Ok(f) => f, Err(_) => return false };
    let mut zip = match zip::ZipArchive::new(f) { Ok(z) => z, Err(_) => return false };
    for probe in ["docProps/core.xml", "[Content_Types].xml", "word/document.xml", "xl/workbook.xml", "ppt/presentation.xml"] {
        if zip.by_name(probe).is_ok() {
            return true;
        }
    }
    false
}

fn sniff_kind(path: &Path) -> String {
    let ext = ext_of(&file_name(&path.to_string_lossy()));
    let head: [u8; 8] = {
        let mut h = [0u8; 8];
        if let Ok(mut f) = fs::File::open(path) {
            let _ = f.read(&mut h);
        }
        h
    };
    if head.starts_with(b"%PDF-") {
        return "pdf".into();
    }
    if head.starts_with(b"\xd0\xcf\x11\xe0") {
        return "legacy".into();
    }
    if head.starts_with(b"PK\x03\x04") || head.starts_with(b"PK\x05\x06") {
        if OOXML_EXTS.contains(&ext.as_str()) || looks_like_ooxml(path) {
            return "ooxml".into();
        }
        return "zip".into();
    }
    if IMAGE_EXTS.contains(&ext.as_str()) {
        return "image".into();
    }
    if LEGACY_EXTS.contains(&ext.as_str()) {
        return "legacy".into();
    }
    "unknown".into()
}

fn iter_targets(paths: &[String], recursive: bool) -> Vec<PathBuf> {
    let supported: Vec<&str> = OOXML_EXTS.iter().chain(IMAGE_EXTS.iter()).chain(&[".pdf"]).cloned().collect();
    let mut out: Vec<PathBuf> = Vec::new();
    let mut seen = std::collections::HashSet::new();
    let mut add = |candidate: PathBuf, explicit: bool, out: &mut Vec<PathBuf>, seen: &mut std::collections::HashSet<String>| {
        let name = file_name(&candidate.to_string_lossy());
        if name.to_lowercase().ends_with(".tmp") {
            return;
        }
        if candidate.parent().map(|p| file_name(&p.to_string_lossy())) == Some(BACKUP_DIR_NAME.into()) {
            return;
        }
        if !explicit && !supported.contains(&ext_of(&name).as_str()) {
            return;
        }
        let key = candidate.to_string_lossy().to_lowercase();
        if seen.insert(key) {
            out.push(candidate);
        }
    };
    for p in paths {
        let path = PathBuf::from(p);
        if path.is_dir() {
            if recursive {
                let mut stack = vec![path];
                while let Some(dir) = stack.pop() {
                    if let Ok(entries) = fs::read_dir(&dir) {
                        for e in entries.flatten() {
                            let p = e.path();
                            if p.is_dir() {
                                if file_name(&p.to_string_lossy()) != BACKUP_DIR_NAME {
                                    stack.push(p);
                                }
                            } else {
                                add(p, false, &mut out, &mut seen);
                            }
                        }
                    }
                }
            } else if let Ok(entries) = fs::read_dir(&path) {
                for e in entries.flatten() {
                    let p = e.path();
                    if p.is_file() {
                        add(p, false, &mut out, &mut seen);
                    }
                }
            }
        } else {
            add(path, true, &mut out, &mut seen);
        }
    }
    out
}

// ---------- очистка OOXML ----------

fn remove_xml_tags(xml: &str, tags: &[(&str, bool)], opts: &Options, removed: &mut Vec<String>, part_label: &str) -> (String, usize) {
    let mut out = xml.to_string();
    let mut hits = 0usize;
    for (tag, needs_author) in tags {
        if opts.keep_timestamps && TIMESTAMP_TAGS.contains(tag) {
            continue;
        }
        let enabled = if *needs_author { opts.author } else { opts.docprops };
        if !enabled {
            continue;
        }
        // парный тег с любым префиксом пространства имён или без него
        let re_pair = Regex::new(&format!(r"(?s)<(?:[A-Za-z_][\w.-]*:)?{}(\s[^>]*)?>.*?</(?:[A-Za-z_][\w.-]*:)?{}>", regex::escape(tag), regex::escape(tag))).unwrap();
        let re_self = Regex::new(&format!(r"<(?:[A-Za-z_][\w.-]*:)?{}(\s[^>]*)?/>", regex::escape(tag))).unwrap();
        let before = out.len();
        out = re_pair.replace_all(&out, "").to_string();
        out = re_self.replace_all(&out, "").to_string();
        if out.len() != before {
            hits += 1;
            removed.push(format!("{}: <{}>", part_label, tag));
        }
    }
    (out, hits)
}

fn strip_attrs(xml: &str, attr_re: &Regex, label: &str, removed: &mut Vec<String>) -> (String, bool) {
    let count = attr_re.find_iter(xml).count();
    if count == 0 {
        return (xml.to_string(), false);
    }
    removed.push(format!("{}: атрибутов удалено — {}", label, count));
    (attr_re.replace_all(xml, "").to_string(), true)
}

fn clean_ooxml(path: &Path, opts: &Options, result: &mut FileResult) -> Result<(), String> {
    let file = fs::File::open(path).map_err(|e| e.to_string())?;
    let mut zip = zip::ZipArchive::new(file).map_err(|e| format!("не zip-архив: {}", e))?;

    let rsid_re = Regex::new(r#"\s+w:rsid\w*="[^"]*""#).unwrap();
    let author_re = Regex::new(r#"\s+w:(author|initials)="[^"]*""#).unwrap();
    let protect_re = Regex::new(r"(?s)<w:documentProtection[^>]*/>").unwrap();

    let mut entries: Vec<(String, Vec<u8>, bool)> = Vec::new(); // (имя, данные, deflate?)
    for i in 0..zip.len() {
        let mut f = zip.by_index(i).map_err(|e| e.to_string())?;
        let name = f.name().to_string();
        let compressed = f.compression() == zip::CompressionMethod::Deflated;
        let mut data = Vec::new();
        f.read_to_end(&mut data).map_err(|e| e.to_string())?;
        entries.push((name, data, compressed));
    }

    let old_size = fs::metadata(path).map(|m| m.len()).unwrap_or(0);
    result.old_size = old_size;

    let mut changed_parts: Vec<String> = Vec::new();
    let mut removed: Vec<String> = Vec::new();
    let mut new_entries: Vec<(String, Vec<u8>, bool)> = Vec::new();

    for (name, data, compressed) in entries {
        let lname = name.replace('\\', "/");
        let base = basename(&lname);

        // --- docProps/custom.xml — удаляем целиком ---
        if lname == "docProps/custom.xml" && opts.custom {
            removed.push("custom.xml: файл удалён целиком".into());
            changed_parts.push(lname.clone());
            continue;
        }

        let mut new_data = data;

        // --- docProps/core.xml ---
        if base == "core.xml" && lname.contains("docProps") && (opts.author || opts.docprops) {
            if let Ok(text) = String::from_utf8(new_data.clone()) {
                let (out, hits) = remove_xml_tags(&text, CORE_TAGS, opts, &mut removed, "core.xml");
                if hits > 0 {
                    new_data = out.into_bytes();
                    changed_parts.push(lname.clone());
                }
            }
        }
        // --- docProps/app.xml ---
        else if base == "app.xml" && lname.contains("docProps") && (opts.author || opts.docprops) {
            if let Ok(text) = String::from_utf8(new_data.clone()) {
                let (out, hits) = remove_xml_tags(&text, APP_TAGS, opts, &mut removed, "app.xml");
                if hits > 0 {
                    new_data = out.into_bytes();
                    changed_parts.push(lname.clone());
                }
            }
        }
        // --- rsid / авторы в частях документа ---
        else if opts.revisions && PARTS_CONTENT.contains(&base.as_str()) {
            if let Ok(text) = String::from_utf8(new_data.clone()) {
                let mut touched = false;
                let (out, t1) = strip_attrs(&text, &rsid_re, "rsid", &mut removed);
                touched |= t1;
                let mut out2 = out;
                if PARTS_COMMENTS.contains(&base.as_str()) || PARTS_NOTES.contains(&base.as_str()) {
                    let (o, t2) = strip_attrs(&out2, &author_re, "авторы примечаний", &mut removed);
                    out2 = o;
                    touched |= t2;
                }
                if touched {
                    new_data = out2.into_bytes();
                    changed_parts.push(lname.clone());
                }
            }
        }
        // --- защита документа (word/settings.xml) ---
        else if opts.revisions && lname == "word/settings.xml" {
            if let Ok(text) = String::from_utf8(new_data.clone()) {
                if protect_re.is_match(&text) {
                    removed.push("settings.xml: защита документа снята".into());
                    new_data = protect_re.replace_all(&text, "").to_string().into_bytes();
                    changed_parts.push(lname.clone());
                }
            }
        }

        new_entries.push((name, new_data, compressed));
    }

    if changed_parts.is_empty() {
        result.status = "unchanged".into();
        result.new_size = old_size;
        result.messages.push("метаданных об авторе не найдено".into());
        return Ok(());
    }

    result.parts = changed_parts;
    result.removed = removed;

    // сериализация нового архива в память
    let mut buf = std::io::Cursor::new(Vec::new());
    {
        let mut zw = zip::ZipWriter::new(&mut buf);
        for (name, data, compressed) in &new_entries {
            let opts_z = zip::write::SimpleFileOptions::default().compression_method(
                if *compressed { zip::CompressionMethod::Deflated } else { zip::CompressionMethod::Stored },
            );
            zw.start_file(name, opts_z).map_err(|e| e.to_string())?;
            zw.write_all(data).map_err(|e| e.to_string())?;
        }
        zw.finish().map_err(|e| e.to_string())?;
    }
    let payload = buf.into_inner();
    result.new_size = payload.len() as u64;
    result.saved = result.old_size as i64 - result.new_size as i64;

    if opts.dry_run {
        result.status = "planned".into();
        return Ok(());
    }

    // бэкап
    if opts.backup {
        let backup_dir = path.parent().unwrap_or(Path::new(".")).join(BACKUP_DIR_NAME);
        let _ = fs::create_dir_all(&backup_dir);
        let dest = unique_path(&backup_dir.join(file_name(&path.to_string_lossy())));
        if fs::copy(path, &dest).is_ok() {
            result.backup = dest.to_string_lossy().to_string();
        }
    }

    fs::write(path, &payload).map_err(|e| format!("не удалось записать файл: {}", e))?;
    result.status = "cleaned".into();
    Ok(())
}

fn process_file(path: &Path, opts: &Options) -> FileResult {
    let mut result = FileResult::new(&path.to_string_lossy());
    if !path.is_file() {
        result.status = "skipped".into();
        result.messages.push("не файл или не найден".into());
        return result;
    }
    let kind = sniff_kind(path);
    result.kind = kind.clone();
    match kind.as_str() {
        "legacy" => {
            result.status = "skipped".into();
            result.messages.push("старый двоичный формат (.doc/.xls/.ppt) — сохраните как .docx/.xlsx/.pptx".into());
        }
        "unknown" | "zip" => {
            result.status = "skipped".into();
            result.messages.push("формат не поддерживается".into());
        }
        "pdf" | "image" => {
            result.status = "skipped".into();
            result.messages.push("PDF/изображения: чистка поддерживается в Python-версии (расширенный режим)".into());
        }
        "ooxml" => {
            if !opts.any_content() {
                result.status = "skipped".into();
                result.messages.push("все группы свойств отключены".into());
                return result;
            }
            match clean_ooxml(path, opts, &mut result) {
                Ok(()) => {}
                Err(e) => {
                    result.status = "error".into();
                    result.error = e;
                }
            }
        }
        _ => {}
    }
    result
}

fn process_paths(paths: &[String], opts: &Options) -> Vec<FileResult> {
    iter_targets(paths, opts.recursive).iter().map(|p| process_file(p, opts)).collect()
}

fn summarize(results: &[FileResult]) -> String {
    let count = |s: &str| results.iter().filter(|r| r.status == s).count();
    format!(
        "{{\"total\":{},\"cleaned\":{},\"planned\":{},\"unchanged\":{},\"skipped\":{},\"errors\":{},\"saved\":{},\"backups\":{}}}",
        results.len(), count("cleaned"), count("planned"), count("unchanged"), count("skipped"),
        count("error"),
        results.iter().map(|r| r.saved).sum::<i64>(),
        results.iter().filter(|r| !r.backup.is_empty()).count()
    )
}

fn results_json(results: &[FileResult]) -> String {
    format!(
        "{{\"summary\":{},\"files\":[{}]}}",
        summarize(results),
        results.iter().map(|r| r.to_json()).collect::<Vec<_>>().join(",")
    )
}

// ---------- мини-JSON ----------

fn json_str(body: &str, key: &str) -> Option<String> {
    let pat = format!("\"{}\":\"", key);
    let start = body.find(&pat)? + pat.len();
    let mut out = String::new();
    let mut esc = false;
    for c in body[start..].chars() {
        if esc {
            out.push(match c { 'n' => '\n', 't' => '\t', 'r' => '\r', other => other });
            esc = false;
        } else if c == '\\' {
            esc = true;
        } else if c == '"' {
            return Some(out);
        } else {
            out.push(c);
        }
    }
    None
}

fn json_bool(body: &str, key: &str, default: bool) -> bool {
    let pat = format!("\"{}\":", key);
    match body.find(&pat) {
        Some(i) => body[i + pat.len()..].trim_start().starts_with("true"),
        None => default,
    }
}

fn json_str_array(body: &str, key: &str) -> Vec<String> {
    let pat = format!("\"{}\":[", key);
    let start = match body.find(&pat) { Some(i) => i + pat.len(), None => return Vec::new() };
    let rest = &body[start..];
    let end = match rest.find(']') { Some(i) => i, None => return Vec::new() };
    let inner = &rest[..end];
    let mut out = Vec::new();
    let mut cur = String::new();
    let mut in_str = false;
    let mut esc = false;
    for c in inner.chars() {
        if esc {
            cur.push(match c { 'n' => '\n', 't' => '\t', 'r' => '\r', other => other });
            esc = false;
        } else if c == '\\' && in_str {
            esc = true;
        } else if c == '"' {
            if in_str { out.push(std::mem::take(&mut cur)); in_str = false; } else { in_str = true; }
        } else if in_str {
            cur.push(c);
        }
    }
    out
}

fn json_escape(s: &str) -> String {
    s.replace('\\', "\\\\").replace('"', "\\\"").replace('\n', "\\n").replace('\r', "")
}

fn options_from_json(body: &str) -> Options {
    let defaults = Options::default();
    // секция "options":{...}
    let section = match body.find("\"options\":") {
        Some(i) => &body[i..],
        None => body,
    };
    Options {
        author: json_bool(section, "author", defaults.author),
        docprops: json_bool(section, "docprops", defaults.docprops),
        revisions: json_bool(section, "revisions", defaults.revisions),
        custom: json_bool(section, "custom", defaults.custom),
        backup: json_bool(section, "backup", defaults.backup),
        recursive: json_bool(body, "recursive", defaults.recursive),
        dry_run: json_bool(body, "dry_run", false),
        keep_timestamps: json_bool(section, "keep_timestamps", false),
    }
}

// ---------- HTTP ----------

struct Ctx {
    upload_dir: PathBuf,
}

fn send(stream: &mut std::net::TcpStream, body: &[u8], ctype: &str, extra: &str) {
    let head = format!(
        "HTTP/1.1 200 OK\r\nContent-Type: {}\r\nContent-Length: {}\r\nCache-Control: no-store\r\nConnection: close\r\n{}\r\n",
        ctype, body.len(), extra
    );
    let _ = stream.write_all(head.as_bytes());
    let _ = stream.write_all(body);
}

fn send_json(stream: &mut std::net::TcpStream, body: &str) {
    send(stream, body.as_bytes(), "application/json; charset=utf-8", "");
}

fn clear_dir(dir: &Path) {
    if let Ok(entries) = fs::read_dir(dir) {
        for e in entries.flatten() {
            let p = e.path();
            if p.is_dir() { let _ = fs::remove_dir_all(&p); } else { let _ = fs::remove_file(&p); }
        }
    }
}

fn find_subslice(hay: &[u8], needle: &[u8]) -> Option<usize> {
    hay.windows(needle.len()).position(|w| w == needle)
}

fn read_request(stream: &mut std::net::TcpStream) -> Option<(String, String, Vec<(String, String)>, Vec<u8>)> {
    let _ = stream.set_read_timeout(Some(Duration::from_secs(300)));
    let mut buf = Vec::new();
    let mut chunk = [0u8; 65536];
    let header_end;
    loop {
        let n = stream.read(&mut chunk).ok()?;
        if n == 0 { return None; }
        buf.extend_from_slice(&chunk[..n]);
        if let Some(pos) = find_subslice(&buf, b"\r\n\r\n") {
            header_end = pos + 4;
            break;
        }
        if buf.len() > 4 << 20 { return None; }
    }
    let header_text = String::from_utf8_lossy(&buf[..header_end]).to_string();
    let mut lines = header_text.lines();
    let first = lines.next().unwrap_or("").to_string();
    let mut parts = first.split_whitespace();
    let method = parts.next().unwrap_or("").to_string();
    let path = parts.next().unwrap_or("").to_string();
    let mut headers = Vec::new();
    let mut content_len = 0usize;
    for line in lines {
        if let Some((k, v)) = line.split_once(':') {
            let k = k.trim().to_lowercase();
            let v = v.trim().to_string();
            if k == "content-length" { content_len = v.parse().unwrap_or(0); }
            headers.push((k, v));
        }
    }
    let mut body = buf.split_off(header_end);
    while body.len() < content_len {
        let n = match stream.read(&mut chunk) { Ok(0) | Err(_) => break, Ok(n) => n };
        body.extend_from_slice(&chunk[..n]);
    }
    body.truncate(content_len);
    Some((method, path, headers, body))
}

fn url_decode(s: &str) -> String {
    let bytes = s.as_bytes();
    let mut out = Vec::new();
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' && i + 2 < bytes.len() {
            if let Ok(v) = u8::from_str_radix(std::str::from_utf8(&bytes[i + 1..i + 3]).unwrap_or(""), 16) {
                out.push(v);
                i += 3;
                continue;
            }
        }
        out.push(bytes[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).to_string()
}

fn handle(mut stream: std::net::TcpStream, ctx: &Ctx) {
    let (method, path, headers, body) = match read_request(&mut stream) { Some(r) => r, None => return };
    let route = path.split('?').next().unwrap_or("/");
    let text = String::from_utf8_lossy(&body).to_string();

    match (method.as_str(), route) {
        ("GET", "/") | ("GET", "/index.html") => {
            LAST_HEARTBEAT.store(epoch_secs(), Ordering::Relaxed);
            send(&mut stream, PAGE.as_bytes(), "text/html; charset=utf-8", "");
        }
        ("GET", "/api/heartbeat") => {
            LAST_HEARTBEAT.store(epoch_secs(), Ordering::Relaxed);
            send_json(&mut stream, "{\"ok\":true}");
        }
        ("GET", "/favicon.ico") => {
            let _ = stream.write_all(b"HTTP/1.1 204 No Content\r\nContent-Length: 0\r\n\r\n");
        }
        ("POST", "/api/scan") => {
            let paths = json_str_array(&text, "paths");
            let recursive = json_bool(&text, "recursive", true);
            let files: Vec<String> = iter_targets(&paths, recursive).iter()
                .map(|p| format!("{{\"path\":\"{}\",\"kind\":\"{}\"}}",
                    json_escape(&p.to_string_lossy()), sniff_kind(p)))
                .collect();
            send_json(&mut stream, &format!("{{\"count\":{},\"files\":[{}]}}", files.len(), files.join(",")));
        }
        ("POST", "/api/preview") | ("POST", "/api/clean") => {
            let mut opts = options_from_json(&text);
            opts.dry_run = route == "/api/preview";
            let paths = json_str_array(&text, "paths");
            let results = process_paths(&paths, &opts);
            send_json(&mut stream, &results_json(&results));
        }
        ("POST", "/api/upload") => {
            let rel = headers.iter().find(|(k, _)| k == "x-rel-path").map(|(_, v)| v.clone()).unwrap_or_default();
            let rel = url_decode(&rel);
            let safe = match safe_rel(&rel) {
                Some(s) => s,
                None => { send_json(&mut stream, "{\"error\":\"недопустимый путь\"}"); return; }
            };
            let dest = unique_path(&ctx.upload_dir.join(file_name(&safe)));
            match fs::write(&dest, &body) {
                Ok(()) => send_json(&mut stream, &format!(
                    "{{\"ok\":true,\"path\":\"{}\",\"size\":{}}}",
                    json_escape(&file_name(&dest.to_string_lossy())), body.len())),
                Err(e) => send_json(&mut stream, &format!("{{\"error\":\"{}\"}}", json_escape(&e.to_string()))),
            }
        }
        ("POST", "/api/reset") => {
            clear_dir(&ctx.upload_dir);
            send_json(&mut stream, "{\"ok\":true}");
        }
        ("POST", "/api/process-uploaded") => {
            let mut opts = options_from_json(&text);
            let dry_run = json_bool(&text, "dry_run", false);
            opts.backup = false; // копии в загрузке, оригиналы не трогаем
            opts.dry_run = dry_run;
            let rels = json_str_array(&text, "files");
            let targets: Vec<PathBuf> = rels.iter()
                .filter_map(|r| safe_rel(r))
                .map(|s| ctx.upload_dir.join(&s))
                .filter(|p| p.is_file())
                .collect();
            let results: Vec<FileResult> = targets.iter().map(|p| process_file(p, &opts)).collect();
            if dry_run {
                send_json(&mut stream, &results_json(&results));
                return;
            }
            // отдаём zip с очищенными копиями
            let mut buf = std::io::Cursor::new(Vec::new());
            {
                let mut zw = zip::ZipWriter::new(&mut buf);
                let zopts = zip::write::SimpleFileOptions::default()
                    .compression_method(zip::CompressionMethod::Deflated);
                for p in &targets {
                    if let Ok(data) = fs::read(p) {
                        if zw.start_file(file_name(&p.to_string_lossy()), zopts).is_ok() {
                            let _ = zw.write_all(&data);
                        }
                    }
                }
                let _ = zw.finish();
            }
            send(&mut stream, &buf.into_inner(), "application/zip",
                 "Content-Disposition: attachment; filename=\"cleaned.zip\"\r\n");
        }
        ("POST", "/api/shutdown") => {
            send_json(&mut stream, "{\"ok\":true}");
            thread::spawn(|| {
                thread::sleep(Duration::from_millis(300));
                exit(0);
            });
        }
        _ => {
            let _ = stream.write_all(b"HTTP/1.1 404 Not Found\r\nContent-Length: 0\r\n\r\n");
        }
    }
}

fn main() {
    // подавляем возможные окна дочерних процессов
    let _ = Command::new("rundll32")
        .args(["url.dll,FileProtocolHandler", &format!("http://localhost:{}", PORT)])
        .creation_flags(CREATE_NO_WINDOW)
        .spawn();

    let upload_dir = std::env::temp_dir().join(format!("omc_up_{}", epoch_millis()));
    let _ = fs::create_dir_all(&upload_dir);
    let ctx = Ctx { upload_dir };

    let listener = match TcpListener::bind(("127.0.0.1", PORT)) {
        Ok(l) => l,
        Err(_) => exit(1),
    };
    let _ = Command::new("cmd")
            .args(["url.dll,FileProtocolHandler", &format!("http://localhost:{}", PORT)])
        .creation_flags(CREATE_NO_WINDOW)
        .spawn();
    LAST_HEARTBEAT.store(epoch_secs(), Ordering::Relaxed);
    thread::spawn(|| loop {
        thread::sleep(Duration::from_secs(3));
        if epoch_secs().saturating_sub(LAST_HEARTBEAT.load(Ordering::Relaxed)) > 15 {
            exit(0);
        }
    });
    let shared = Mutex::new(());
    for stream in listener.incoming() {
        if let Ok(s) = stream {
            let upload_dir = ctx.upload_dir.clone();
            thread::spawn(move || {
                let c = Ctx { upload_dir };
                handle(s, &c);
            });
        }
    }
    drop(shared);
}
