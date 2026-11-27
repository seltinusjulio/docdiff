use quick_xml::events::Event;
use quick_xml::Reader;
use serde::{Deserialize, Serialize};
use similar::{Algorithm, ChangeTag, TextDiff};
use std::collections::HashMap;
use std::io::{Cursor, Read};
use wasm_bindgen::prelude::*;
use zip::ZipArchive;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum CompareMode {
    /// Mode cepat: hanya ekstraksi teks & tabel, melewati <w:rPr> dan word/media/*
    Text,
    /// Mode lengkap: ekstraksi teks, tabel, properti format (<w:rPr>/<w:pPr>), serta hash gambar tertanam
    Full,
}

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
pub struct BlockStyle {
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub color: Option<String>,
    pub font_size_half_pt: Option<u32>,
    pub align: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct ImageMeta {
    pub file_name: String,
    pub byte_length: usize,
    pub hash: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct DocBlock {
    pub kind: String,
    pub text: String,
    pub style: Option<BlockStyle>,
    pub image: Option<ImageMeta>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct DiffOp {
    pub tag: String,
    pub old_index: Option<usize>,
    pub new_index: Option<usize>,
    pub style_changes: Vec<String>,
}

/// FNV-1a 64-bit hash untuk komparasi biner gambar & teks secara deterministik
pub fn fnv1a_bytes(bytes: &[u8]) -> u64 {
    let mut hash: u64 = 0xcbf29ce484222325;
    for &b in bytes {
        hash ^= b as u64;
        hash = hash.wrapping_mul(0x100000001b3);
    }
    hash
}

fn parse_relationships(rels_xml: &str) -> HashMap<String, String> {
    let mut map = HashMap::new();
    let mut reader = Reader::from_str(rels_xml);
    let mut buf = Vec::new();
    while let Ok(ev) = reader.read_event_into(&mut buf) {
        match ev {
            Event::Empty(e) | Event::Start(e) if e.name().as_ref().ends_with(b"Relationship") => {
                let mut id = None;
                let mut target = None;
                for attr in e.attributes().flatten() {
                    let key = attr.key.as_ref();
                    if key == b"Id" {
                        id = attr.unescape_value().ok().map(|v| v.into_owned());
                    } else if key == b"Target" {
                        target = attr.unescape_value().ok().map(|v| v.into_owned());
                    }
                }
                if let (Some(k), Some(v)) = (id, target) {
                    map.insert(k, v);
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    map
}

/// Membaca berkas .docx secara streaming menggunakan zip + quick-xml.
/// Pada `CompareMode::Text`, seluruh arsip media (`word/media/*`) dilewati sepenuhnya
/// sehingga penggunaan memori tetap minimal bahkan untuk dokumen ratusan halaman.
pub fn parse_docx_bytes(bytes: &[u8], mode: CompareMode) -> Result<Vec<DocBlock>, String> {
    let cursor = Cursor::new(bytes);
    let mut archive = ZipArchive::new(cursor).map_err(|e| format!("Arsip DOCX tidak valid: {e}"))?;

    let mut document_xml = String::new();
    archive
        .by_name("word/document.xml")
        .map_err(|_| "Struktur word/document.xml tidak ditemukan".to_string())?
        .read_to_string(&mut document_xml)
        .map_err(|e| format!("Gagal membaca word/document.xml: {e}"))?;

    let rels = if mode == CompareMode::Full {
        let mut rels_xml = String::new();
        if let Ok(mut f) = archive.by_name("word/_rels/document.xml.rels") {
            let _ = f.read_to_string(&mut rels_xml);
        }
        parse_relationships(&rels_xml)
    } else {
        HashMap::new()
    };

    let mut reader = Reader::from_str(&document_xml);
    let mut buf = Vec::new();
    let mut blocks = Vec::new();

    let mut in_paragraph = false;
    let mut in_text = false;
    let mut cur_text = String::new();
    let mut cur_kind = "paragraph".to_string();
    let mut cur_style = BlockStyle::default();
    let mut cur_image_rid: Option<String> = None;

    while let Ok(ev) = reader.read_event_into(&mut buf) {
        match ev {
            Event::Start(e) => {
                let name = e.name();
                let local = name.as_ref();
                if local == b"w:p" {
                    in_paragraph = true;
                    cur_text.clear();
                    cur_kind = "paragraph".to_string();
                    cur_style = BlockStyle::default();
                    cur_image_rid = None;
                } else if local == b"w:t" && in_paragraph {
                    in_text = true;
                } else if mode == CompareMode::Full && in_paragraph {
                    inspect_style_or_media_tag(&e, &mut cur_kind, &mut cur_style, &mut cur_image_rid);
                }
            }
            Event::Empty(e) if in_paragraph => {
                let local = e.name();
                if local.as_ref() == b"w:br" {
                    cur_text.push('\n');
                } else if local.as_ref() == b"w:tab" {
                    cur_text.push('\t');
                } else if mode == CompareMode::Full {
                    inspect_style_or_media_tag(&e, &mut cur_kind, &mut cur_style, &mut cur_image_rid);
                }
            }
            Event::Text(t) if in_text => {
                if let Ok(decoded) = t.unescape() {
                    cur_text.push_str(&decoded);
                }
            }
            Event::End(e) => {
                let local = e.name();
                if local.as_ref() == b"w:t" {
                    in_text = false;
                } else if local.as_ref() == b"w:p" && in_paragraph {
                    in_paragraph = false;
                    let trimmed = cur_text.trim().to_string();
                    let image_meta = if mode == CompareMode::Full {
                        cur_image_rid.as_deref().and_then(|rid| {
                            let target = rels.get(rid)?;
                            let path = if target.starts_with("word/") {
                                target.clone()
                            } else {
                                format!("word/{}", target.trim_start_matches("../"))
                            };
                            let mut entry = archive.by_name(&path).ok()?;
                            let mut media_bytes = Vec::new();
                            entry.read_to_end(&mut media_bytes).ok()?;
                            let file_name = path.rsplit('/').next().unwrap_or(&path).to_string();
                            Some(ImageMeta {
                                file_name,
                                byte_length: media_bytes.len(),
                                hash: format!("{:016x}", fnv1a_bytes(&media_bytes)),
                            })
                        })
                    } else {
                        None
                    };

                    if let Some(img) = image_meta {
                        let label = if trimmed.is_empty() {
                            format!("[Gambar: {}]", img.file_name)
                        } else {
                            trimmed
                        };
                        blocks.push(DocBlock {
                            kind: if cur_text.trim().is_empty() {
                                "image".to_string()
                            } else {
                                cur_kind.clone()
                            },
                            text: label,
                            style: Some(cur_style.clone()),
                            image: Some(img),
                        });
                    } else if !trimmed.is_empty() {
                        blocks.push(DocBlock {
                            kind: cur_kind.clone(),
                            text: trimmed,
                            style: if mode == CompareMode::Full {
                                Some(cur_style.clone())
                            } else {
                                None
                            },
                            image: None,
                        });
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    Ok(blocks)
}

fn inspect_style_or_media_tag(
    e: &quick_xml::events::BytesStart<'_>,
    cur_kind: &mut String,
    cur_style: &mut BlockStyle,
    cur_image_rid: &mut Option<String>,
) {
    match e.name().as_ref() {
        b"w:pStyle" => {
            for attr in e.attributes().flatten() {
                if attr.key.as_ref() == b"w:val" {
                    if let Ok(v) = attr.unescape_value() {
                        let low = v.to_lowercase();
                        if low.contains("heading1") || low == "title" {
                            *cur_kind = "heading1".to_string();
                        } else if low.contains("heading2") {
                            *cur_kind = "heading2".to_string();
                        } else if low.contains("heading3") {
                            *cur_kind = "heading3".to_string();
                        }
                    }
                }
            }
        }
        b"w:b" => cur_style.bold = true,
        b"w:i" => cur_style.italic = true,
        b"w:u" => cur_style.underline = true,
        b"w:color" => {
            for attr in e.attributes().flatten() {
                if attr.key.as_ref() == b"w:val" {
                    if let Ok(v) = attr.unescape_value() {
                        if v != "auto" {
                            cur_style.color = Some(format!("#{}", v.to_uppercase()));
                        }
                    }
                }
            }
        }
        b"w:sz" => {
            for attr in e.attributes().flatten() {
                if attr.key.as_ref() == b"w:val" {
                    if let Ok(v) = attr.unescape_value() {
                        cur_style.font_size_half_pt = v.parse::<u32>().ok();
                    }
                }
            }
        }
        b"w:jc" => {
            for attr in e.attributes().flatten() {
                if attr.key.as_ref() == b"w:val" {
                    if let Ok(v) = attr.unescape_value() {
                        cur_style.align = Some(v.into_owned());
                    }
                }
            }
        }
        b"a:blip" => {
            for attr in e.attributes().flatten() {
                if attr.key.as_ref() == b"r:embed" {
                    if let Ok(v) = attr.unescape_value() {
                        *cur_image_rid = Some(v.into_owned());
                    }
                }
            }
        }
        _ => {}
    }
}

fn describe_style_diff(old_b: &DocBlock, new_b: &DocBlock) -> Vec<String> {
    let mut notes = Vec::new();
    let a = old_b.style.clone().unwrap_or_default();
    let b = new_b.style.clone().unwrap_or_default();
    if a.bold != b.bold {
        notes.push(if b.bold { "Tebal ditambahkan" } else { "Tebal dihapus" }.to_string());
    }
    if a.italic != b.italic {
        notes.push(if b.italic { "Miring ditambahkan" } else { "Miring dihapus" }.to_string());
    }
    if a.underline != b.underline {
        notes.push(
            if b.underline {
                "Garis bawah ditambahkan"
            } else {
                "Garis bawah dihapus"
            }
            .to_string(),
        );
    }
    if a.color != b.color {
        notes.push(format!(
            "Warna {} → {}",
            a.color.as_deref().unwrap_or("Standar"),
            b.color.as_deref().unwrap_or("Standar")
        ));
    }
    if a.font_size_half_pt != b.font_size_half_pt {
        let fmt = |v: Option<u32>| v.map(|n| format!("{}pt", n as f32 / 2.0)).unwrap_or_else(|| "Standar".into());
        notes.push(format!("Ukuran {} → {}", fmt(a.font_size_half_pt), fmt(b.font_size_half_pt)));
    }
    if let (Some(img_a), Some(img_b)) = (&old_b.image, &new_b.image) {
        if img_a.hash != img_b.hash {
            notes.push(format!("Gambar diperbarui ({} B → {} B)", img_a.byte_length, img_b.byte_length));
        }
    }
    notes
}

/// Entrypoint WebAssembly: bandingkan dua berkas DOCX biner dalam mode `text` atau `full`
/// menggunakan algoritma Patience dari crate `similar`.
#[wasm_bindgen]
pub fn compare_docx_wasm(
    old_docx: &[u8],
    new_docx: &[u8],
    mode_str: &str,
) -> Result<JsValue, JsValue> {
    let mode = if mode_str == "full" {
        CompareMode::Full
    } else {
        CompareMode::Text
    };

    let old_blocks = parse_docx_bytes(old_docx, mode).map_err(|e| JsValue::from_str(&e))?;
    let new_blocks = parse_docx_bytes(new_docx, mode).map_err(|e| JsValue::from_str(&e))?;

    let old_keys: Vec<String> = old_blocks
        .iter()
        .map(|b| match &b.image {
            Some(img) if b.kind == "image" => format!("@@IMG:{}", img.hash),
            _ => b.text.clone(),
        })
        .collect();
    let new_keys: Vec<String> = new_blocks
        .iter()
        .map(|b| match &b.image {
            Some(img) if b.kind == "image" => format!("@@IMG:{}", img.hash),
            _ => b.text.clone(),
        })
        .collect();

    let diff = TextDiff::configure()
        .algorithm(Algorithm::Patience)
        .diff_slices(&old_keys, &new_keys);

    let mut ops = Vec::new();
    for change in diff.iter_all_changes() {
        match change.tag() {
            ChangeTag::Equal => {
                let oi = change.old_index();
                let ni = change.new_index();
                let style_changes = if mode == CompareMode::Full {
                    match (oi, ni) {
                        (Some(a), Some(b)) => describe_style_diff(&old_blocks[a], &new_blocks[b]),
                        _ => Vec::new(),
                    }
                } else {
                    Vec::new()
                };
                ops.push(DiffOp {
                    tag: if style_changes.is_empty() { "equal" } else { "modify" }.to_string(),
                    old_index: oi,
                    new_index: ni,
                    style_changes,
                });
            }
            ChangeTag::Delete => ops.push(DiffOp {
                tag: "delete".to_string(),
                old_index: change.old_index(),
                new_index: None,
                style_changes: Vec::new(),
            }),
            ChangeTag::Insert => ops.push(DiffOp {
                tag: "insert".to_string(),
                old_index: None,
                new_index: change.new_index(),
                style_changes: Vec::new(),
            }),
        }
    }

    serde_wasm_bindgen::to_value(&ops).map_err(|e| JsValue::from_str(&e.to_string()))
}
