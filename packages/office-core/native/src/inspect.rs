//! A second reader for staged OOXML bytes. It never opens a filename, follows
//! an external link or returns XML, URIs, zip entry names or document text.
use crate::opc::{canonical_entry_name, decode_uri_path, resolve_relationship_target};
use roxmltree::{Document, ParsingOptions};
use serde::{Deserialize, Serialize};
use std::borrow::Cow;
use std::collections::{HashMap, HashSet};
use std::io::{Cursor, Read};
use zip::ZipArchive;

pub const MAX_INPUT: usize = 64 * 1024 * 1024;
const MAX_FILES: usize = 10_000;
const MAX_PART: u64 = 16 * 1024 * 1024;
const MAX_XML: u64 = 96 * 1024 * 1024;
const MAX_RELATIONS: usize = 100_000;
const MAX_NAME: usize = 2048;
const MAX_ISSUES: usize = 16;
const CONTENT_TYPES: &str = "[Content_Types].xml";
const TYPES_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const REL_MIME: &str = "application/vnd.openxmlformats-package.relationships+xml";
const REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_R: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";

#[derive(Debug, Clone, Copy, Deserialize, Serialize, PartialEq, Eq)]
#[serde(rename_all = "lowercase")]
pub enum Format {
    Docx,
    Pptx,
    Xlsx,
}

impl Format {
    fn matches_mime(self, content_type: &str) -> bool {
        let Some(t) = content_type.strip_prefix("application/vnd.openxmlformats-officedocument.")
        else {
            return false;
        };
        match self {
            Self::Docx => matches!(
                t,
                "wordprocessingml.document.main+xml" | "wordprocessingml.template.main+xml"
            ),
            Self::Pptx => matches!(
                t,
                "presentationml.presentation.main+xml" | "presentationml.template.main+xml"
            ),
            Self::Xlsx => matches!(
                t,
                "spreadsheetml.sheet.main+xml" | "spreadsheetml.template.main+xml"
            ),
        }
    }

    fn matches_root(self, doc: &Document<'_>) -> bool {
        let root = doc.root_element().tag_name();
        let (name, suffix) = match self {
            Self::Docx => ("document", "wordprocessingml"),
            Self::Pptx => ("presentation", "presentationml"),
            Self::Xlsx => ("workbook", "spreadsheetml"),
        };
        root.name() == name
            && root.namespace().is_some_and(|ns| {
                ns == format!("http://schemas.openxmlformats.org/{suffix}/2006/main")
                    || ns == format!("http://purl.oclc.org/ooxml/{suffix}/main")
            })
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize)]
#[serde(rename_all = "snake_case")]
pub enum Issue {
    InvalidZip,
    DuplicatePart,
    InvalidPart,
    MissingContentTypes,
    InvalidContentTypes,
    MissingRootRelationship,
    InvalidRelationships,
    DuplicateRelationship,
    MissingTarget,
    InvalidTarget,
    MissingReference,
    MissingMainPart,
    WrongMainType,
    WrongRoot,
    UnboundPrefix,
    InvalidXml,
}

/// Entry is a zero-based package-local ordinal. It is deliberately not a path.
#[derive(Debug, Serialize)]
pub struct Finding {
    pub code: Issue,
    pub entry: Option<usize>,
    pub line: Option<u32>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "snake_case")]
pub enum Unsupported {
    SizeLimit,
    Encoding,
    Dtd,
    Compression,
    Encrypted,
    UnsupportedVariant,
}

#[derive(Debug, Serialize)]
#[serde(tag = "status", rename_all = "snake_case")]
pub enum Inspection {
    Checked { parts: usize },
    Invalid { parts: usize, issues: Vec<Finding> },
    Inconclusive { reason: Unsupported },
}

#[derive(Default)]
struct Findings {
    parts: usize,
    issues: Vec<Finding>,
}
impl Findings {
    fn add(&mut self, code: Issue, entry: Option<usize>, line: Option<u32>) {
        if self.issues.len() < MAX_ISSUES {
            self.issues.push(Finding { code, entry, line });
        }
    }
    fn report(self) -> Inspection {
        if self.issues.is_empty() {
            Inspection::Checked { parts: self.parts }
        } else {
            Inspection::Invalid {
                parts: self.parts,
                issues: self.issues,
            }
        }
    }
}

type Archive<'a> = ZipArchive<Cursor<&'a [u8]>>;
type Index = HashMap<String, usize>;
fn path_key(name: &str) -> Option<String> {
    if name.len() > MAX_NAME {
        return None;
    }
    // Producers disagree on whether spaces and non-ASCII part names are
    // percent-encoded in the central directory. Normalize only for comparison.
    let decoded = decode_uri_path(name).ok();
    let normalized = canonical_entry_name(decoded.as_deref().unwrap_or(name))?;
    (!normalized.is_empty()).then(|| normalized.to_ascii_lowercase())
}

fn source_of_rel(name: &str) -> Option<String> {
    if name == "_rels/.rels" {
        return Some(String::new());
    }
    let (parent, leaf) = name.rsplit_once('/')?;
    let path = if parent == "_rels" {
        ""
    } else {
        parent.strip_suffix("_rels")?
    };
    if !path.is_empty() && !path.ends_with('/') {
        return None;
    }
    let part = leaf.strip_suffix(".rels")?;
    (!part.is_empty()).then(|| format!("{path}{part}"))
}

fn xml_string(bytes: &[u8]) -> Result<Cow<'_, str>, Unsupported> {
    let le = bytes.starts_with(&[0xff, 0xfe]) || bytes.starts_with(b"<\0");
    let be = bytes.starts_with(&[0xfe, 0xff]) || bytes.starts_with(b"\0<");
    if le || be {
        if !bytes.len().is_multiple_of(2) {
            return Err(Unsupported::Encoding);
        }
        let units = bytes.chunks_exact(2).map(|c| {
            if le {
                u16::from_le_bytes([c[0], c[1]])
            } else {
                u16::from_be_bytes([c[0], c[1]])
            }
        });
        let text = char::decode_utf16(units)
            .collect::<Result<String, _>>()
            .map_err(|_| Unsupported::Encoding)?;
        return Ok(Cow::Owned(text));
    }
    std::str::from_utf8(bytes)
        .map(Cow::Borrowed)
        .map_err(|_| Unsupported::Encoding)
}

#[derive(Default)]
struct Manifest {
    overrides: HashMap<String, String>,
    defaults: HashMap<String, String>,
}
impl Manifest {
    fn parse(
        &mut self,
        doc: &Document<'_>,
        entry: usize,
        seen: &mut Findings,
    ) -> Result<(), Unsupported> {
        let root = doc.root_element();
        if !root.has_tag_name((TYPES_NS, "Types")) {
            seen.add(Issue::InvalidContentTypes, Some(entry), None);
            return Ok(());
        }
        for n in root.children().filter(|n| n.is_element()) {
            let Some(value) = n.attribute("ContentType").filter(|s| !s.is_empty()) else {
                seen.add(Issue::InvalidContentTypes, Some(entry), None);
                continue;
            };
            if value.len() > MAX_NAME || self.defaults.len() + self.overrides.len() >= MAX_FILES {
                return Err(Unsupported::SizeLimit);
            }
            let duplicate = if n.has_tag_name((TYPES_NS, "Override")) {
                let Some(name) = n.attribute("PartName").and_then(path_key) else {
                    seen.add(Issue::InvalidPart, Some(entry), None);
                    continue;
                };
                self.overrides.insert(name, value.to_owned())
            } else if n.has_tag_name((TYPES_NS, "Default")) {
                let Some(ext) = n
                    .attribute("Extension")
                    .filter(|s| !s.is_empty() && s.len() <= MAX_NAME)
                else {
                    seen.add(Issue::InvalidContentTypes, Some(entry), None);
                    continue;
                };
                self.defaults
                    .insert(ext.to_ascii_lowercase(), value.to_owned())
            } else {
                seen.add(Issue::InvalidContentTypes, Some(entry), None);
                continue;
            };
            if duplicate.is_some() {
                seen.add(Issue::InvalidContentTypes, Some(entry), None);
            }
        }
        Ok(())
    }
    fn get(&self, key: &str) -> Option<&str> {
        self.overrides
            .get(key)
            .or_else(|| self.defaults.get(key.rsplit_once('.')?.1))
            .map(String::as_str)
    }
}

#[derive(Default)]
struct Relationships {
    ids: HashMap<String, HashSet<String>>,
    main: Option<String>,
    count: usize,
}
impl Relationships {
    fn parse(
        &mut self,
        doc: &Document<'_>,
        name: &str,
        entry: usize,
        index: &Index,
        seen: &mut Findings,
    ) -> Result<(), Unsupported> {
        let Some(source) = source_of_rel(name) else {
            seen.add(Issue::InvalidRelationships, Some(entry), None);
            return Ok(());
        };
        if (!source.is_empty() && !index.contains_key(&source))
            || !doc.root_element().has_tag_name((REL_NS, "Relationships"))
        {
            seen.add(Issue::InvalidRelationships, Some(entry), None);
            return Ok(());
        }
        let ids = self.ids.entry(source.clone()).or_default();
        for r in doc.root_element().children().filter(|n| n.is_element()) {
            self.count += 1;
            if self.count > MAX_RELATIONS {
                return Err(Unsupported::SizeLimit);
            }
            let id = r.attribute("Id").unwrap_or_default();
            let kind = r.attribute("Type").unwrap_or_default();
            let target = r.attribute("Target").unwrap_or_default();
            if !r.has_tag_name((REL_NS, "Relationship"))
                || id.is_empty()
                || kind.is_empty()
                || target.is_empty()
            {
                seen.add(Issue::InvalidRelationships, Some(entry), None);
                continue;
            }
            if id.len() > MAX_NAME || target.len() > MAX_PART as usize {
                return Err(Unsupported::SizeLimit);
            }
            if !ids.insert(id.to_owned()) {
                seen.add(Issue::DuplicateRelationship, Some(entry), None);
            }
            let is_main = source.is_empty()
                && kind
                    .strip_suffix("/officeDocument")
                    .is_some_and(|v| v == R || v == STRICT_R);
            match r.attribute("TargetMode") {
                Some("External") if !is_main => continue,
                Some("Internal") | None => {}
                _ => {
                    seen.add(Issue::InvalidTarget, Some(entry), None);
                    continue;
                }
            }
            if target.len() > MAX_NAME {
                return Err(Unsupported::SizeLimit);
            }
            let key = if target.starts_with('#') && !source.is_empty() {
                source.clone()
            } else {
                let Ok(resolved) = resolve_relationship_target(&source, target) else {
                    seen.add(Issue::InvalidTarget, Some(entry), None);
                    continue;
                };
                resolved.to_ascii_lowercase()
            };
            if !index.contains_key(&key) {
                seen.add(Issue::MissingTarget, Some(entry), None);
            }
            if is_main && self.main.replace(key).is_some() {
                seen.add(Issue::DuplicateRelationship, Some(entry), None);
            }
        }
        Ok(())
    }
    fn verify_references(&self, doc: &Document<'_>, name: &str, entry: usize, seen: &mut Findings) {
        let ids = self.ids.get(name);
        for node in doc.descendants().filter(|n| n.is_element()) {
            for attr in node.attributes() {
                if matches!(attr.namespace(), Some(R) | Some(STRICT_R))
                    && matches!(attr.name(), "id" | "embed" | "link")
                    && !attr.value().is_empty()
                    && !ids.is_some_and(|set| set.contains(attr.value()))
                {
                    seen.add(Issue::MissingReference, Some(entry), None);
                    return;
                }
            }
        }
    }
}

fn inspect_inner(bytes: &[u8], format: Format, seen: &mut Findings) -> Result<(), Unsupported> {
    if bytes.len() > MAX_INPUT {
        return Err(Unsupported::SizeLimit);
    }
    if bytes.starts_with(&[0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]) {
        return Err(Unsupported::Encrypted);
    }
    let Ok(mut z) = Archive::new(Cursor::new(bytes)) else {
        seen.add(Issue::InvalidZip, None, None);
        return Ok(());
    };
    if z.len() > MAX_FILES {
        return Err(Unsupported::SizeLimit);
    }
    if z.has_duplicate_names() {
        seen.add(Issue::DuplicatePart, None, None);
        return Ok(());
    }
    let mut index = Index::new();
    let mut xml_parts = vec![];
    let mut declared_total = 0u64;
    for i in 0..z.len() {
        let f = z.by_index_raw(i).map_err(|_| Unsupported::Compression)?;
        if f.encrypted() {
            return Err(Unsupported::Encrypted);
        }
        let raw = f.name().map_err(|_| Unsupported::Encoding)?;
        if raw.ends_with(['/', '\\']) {
            continue;
        }
        let Some(key) = path_key(&raw) else {
            seen.add(Issue::InvalidPart, Some(i), None);
            continue;
        };
        if index.insert(key.clone(), i).is_some() {
            seen.add(Issue::DuplicatePart, Some(i), None);
            return Ok(());
        }
        if key.ends_with(".xml") || key.ends_with(".rels") {
            declared_total = declared_total.saturating_add(f.size());
            if f.size() > MAX_PART || declared_total > MAX_XML {
                return Err(Unsupported::SizeLimit);
            }
            // Establish content types and all relationships before reading references.
            let priority = if key.eq_ignore_ascii_case(CONTENT_TYPES) {
                0
            } else if key.ends_with(".rels") {
                1
            } else {
                2
            };
            xml_parts.push((priority, key, i));
        }
    }
    if !index.contains_key("[content_types].xml") {
        seen.add(Issue::MissingContentTypes, None, None);
    }
    if !index.contains_key("_rels/.rels") {
        seen.add(Issue::MissingRootRelationship, None, None);
    }
    let mut manifest = Manifest::default();
    let mut links = Relationships::default();
    let mut buffer = Vec::new();
    let mut total = 0u64;
    xml_parts.sort_by_key(|(order, _, _)| *order);
    for (priority, name, i) in xml_parts {
        let part = z.by_index(i).map_err(|_| Unsupported::Compression)?;
        let declared = part.size();
        buffer.clear();
        let Ok(n) = part.take(declared + 1).read_to_end(&mut buffer) else {
            seen.add(Issue::InvalidZip, Some(i), None);
            return Ok(());
        };
        total += n as u64;
        if n as u64 != declared || total > MAX_XML {
            seen.add(Issue::InvalidZip, Some(i), None);
            return Ok(());
        }
        let text = xml_string(&buffer)?;
        let opts = ParsingOptions {
            allow_dtd: false,
            nodes_limit: 300_000,
            ..Default::default()
        };
        seen.parts += 1;
        let doc = match Document::parse_with_options(&text, opts) {
            Ok(doc) => doc,
            Err(roxmltree::Error::NodesLimitReached) => return Err(Unsupported::SizeLimit),
            Err(roxmltree::Error::DtdDetected) => return Err(Unsupported::Dtd),
            Err(error) => {
                let issue = if matches!(error, roxmltree::Error::UnknownNamespace(..)) {
                    Issue::UnboundPrefix
                } else {
                    Issue::InvalidXml
                };
                seen.add(issue, Some(i), Some(error.pos().row));
                continue;
            }
        };
        match priority {
            0 => manifest.parse(&doc, i, seen)?,
            1 => links.parse(&doc, &name, i, &index, seen)?,
            _ => {
                if links.main.as_deref() == Some(&name) && !format.matches_root(&doc) {
                    seen.add(Issue::WrongRoot, Some(i), None);
                }
                links.verify_references(&doc, &name, i, seen)
            }
        }
    }
    if let Some(main) = links.main {
        if !main.ends_with(".xml") {
            return Err(Unsupported::UnsupportedVariant);
        }
        let mime = manifest.get(&main).unwrap_or_default();
        if mime.contains("macroEnabled") {
            return Err(Unsupported::UnsupportedVariant);
        }
        if !format.matches_mime(mime) {
            seen.add(Issue::WrongMainType, index.get(&main).copied(), None);
        }
    } else {
        seen.add(Issue::MissingMainPart, None, None);
    }
    // A .rels file whose content type is plain XML will not be treated as
    // a relationship part by all readers. Keep diagnostics in archive order
    // even when a producer omits the default for many parts.
    let mut invalid_types: Vec<usize> = index
        .iter()
        .filter_map(|(name, entry)| {
            if name.eq_ignore_ascii_case(CONTENT_TYPES) {
                return None;
            }
            let valid = manifest.get(name).is_some_and(|mime| {
                !name.ends_with(".rels") || mime.eq_ignore_ascii_case(REL_MIME)
            });
            (!valid).then_some(*entry)
        })
        .collect();
    invalid_types.sort_unstable();
    for entry in invalid_types {
        seen.add(Issue::InvalidContentTypes, Some(entry), None);
    }
    Ok(())
}

pub fn inspect(bytes: &[u8], format: Format) -> Inspection {
    let mut findings = Findings::default();
    match inspect_inner(bytes, format, &mut findings) {
        Err(reason) => Inspection::Inconclusive { reason },
        Ok(()) => findings.report(),
    }
}
