use crate::fs_retry::{rename_with_retry, temp_sibling};
use lopdf::{dictionary, Dictionary, Document, Object, ObjectId};
use serde::Serialize;
use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::fs;
use std::path::Path;

const INHERITABLE_PAGE_KEYS: &[&[u8]] = &[b"Resources", b"MediaBox", b"CropBox", b"Rotate"];

fn materialize_inherited(doc: &mut Document, page_id: ObjectId) {
    let mut missing: Vec<&[u8]> = {
        let Ok(page_dict) = doc.get_dictionary(page_id) else {
            return;
        };
        INHERITABLE_PAGE_KEYS
            .iter()
            .copied()
            .filter(|key| !page_dict.has(key))
            .collect()
    };

    if missing.is_empty() {
        return;
    }

    let mut found: Vec<(&[u8], Object)> = Vec::new();
    let mut current_id = page_id;
    let mut visited = HashSet::new();
    visited.insert(page_id);

    while !missing.is_empty() {
        let parent_id = doc
            .get_dictionary(current_id)
            .ok()
            .and_then(|d| d.get(b"Parent").ok())
            .and_then(|o| o.as_reference().ok());

        let Some(pid) = parent_id else {
            break;
        };
        if !visited.insert(pid) {
            break;
        }

        if let Ok(parent_dict) = doc.get_dictionary(pid) {
            missing.retain(|key| {
                if let Ok(val) = parent_dict.get(key) {
                    found.push((key, val.clone()));
                    false
                } else {
                    true
                }
            });
        }

        current_id = pid;
    }

    if !found.is_empty() {
        if let Ok(page_dict) = doc.get_dictionary_mut(page_id) {
            for (key, val) in found {
                page_dict.set(key, val);
            }
        }
    }
}

#[derive(Serialize)]
pub struct PdfInfo {
    pub page_count: usize,
    pub title: Option<String>,
    pub author: Option<String>,
    pub subject: Option<String>,
    pub creator: Option<String>,
    pub producer: Option<String>,
    pub encrypted: bool,
    pub file_size_bytes: u64,
}

#[derive(Serialize)]
pub struct PageText {
    pub page: u32,
    pub text: String,
}

#[derive(Serialize)]
pub struct ExtractTextResult {
    pub page_count: usize,
    pub pages: Vec<PageText>,
}

#[derive(Serialize)]
pub struct MarkdownExportResult {
    pub output_path: String,
    pub page_count: usize,
    pub chars_written: usize,
}

#[derive(Serialize)]
pub struct OpSuccess {
    pub ok: bool,
    pub output_path: String,
    pub page_count: usize,
}

fn encode_pdf_text(s: &str) -> Object {
    if s.is_ascii() {
        Object::String(s.as_bytes().to_vec(), lopdf::StringFormat::Literal)
    } else {
        let mut bytes = Vec::with_capacity(2 + s.len() * 2);
        bytes.push(0xFE);
        bytes.push(0xFF);
        for u in s.encode_utf16() {
            bytes.extend_from_slice(&u.to_be_bytes());
        }
        Object::String(bytes, lopdf::StringFormat::Hexadecimal)
    }
}

pub fn pdf_set_meta(
    input_path: &str,
    title: Option<&str>,
    producer: Option<&str>,
) -> Result<OpSuccess, String> {
    let mut doc = load_pdf_resilient(input_path)?;
    let existing_info_id = doc.trailer.get(b"Info").ok().and_then(|o| o.as_reference().ok());
    let mut info_dict = existing_info_id
        .and_then(|id| doc.get_dictionary(id).ok())
        .cloned()
        .unwrap_or_default();

    if let Some(t) = title {
        let trimmed = t.trim();
        if !trimmed.is_empty() {
            let existing_title = read_info_str(&doc, b"Title")
                .map(|s| s.trim().to_string())
                .filter(|s| !s.is_empty());
            let keep_existing = trimmed.eq_ignore_ascii_case("PatruFoi")
                && existing_title
                    .as_deref()
                    .map(|e| !e.eq_ignore_ascii_case("PatruFoi"))
                    .unwrap_or(false);
            if !keep_existing {
                info_dict.set("Title", encode_pdf_text(trimmed));
            }
        }
    }
    if let Some(p) = producer {
        let trimmed = p.trim();
        if !trimmed.is_empty() {
            info_dict.set("Producer", encode_pdf_text(trimmed));
        }
    }

    if let Some(id) = existing_info_id {
        doc.objects.insert(id, Object::Dictionary(info_dict));
    } else {
        let info_id = doc.add_object(Object::Dictionary(info_dict));
        doc.trailer.set("Info", Object::Reference(info_id));
    }

    let page_count = doc.get_pages().len();
    save_pdf_atomic(&mut doc, input_path, "Failed to update PDF metadata")?;
    Ok(OpSuccess {
        ok: true,
        output_path: input_path.to_string(),
        page_count,
    })
}

fn read_info_str(doc: &Document, key: &[u8]) -> Option<String> {
    let info_id = doc.trailer.get(b"Info").ok()?.as_reference().ok()?;
    let info_dict = doc.get_dictionary(info_id).ok()?;
    let obj = info_dict.get(key).ok()?;
    match obj {
        Object::String(bytes, _) => {
            if bytes.len() >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF {
                let u16s: Vec<u16> = bytes[2..]
                    .chunks_exact(2)
                    .map(|c| u16::from_be_bytes([c[0], c[1]]))
                    .collect();
                Some(String::from_utf16_lossy(&u16s).trim().to_string())
            } else {
                Some(String::from_utf8_lossy(bytes).trim().to_string())
            }
        }
        _ => None,
    }
}

fn load_pdf_resilient(input_path: &str) -> Result<Document, String> {
    match Document::load(input_path) {
        Ok(doc) => Ok(doc),
        Err(first_err) => {
            // Fallback: some real-world PDFs have trailing bytes after %%EOF that confuse strict parsers
            let bytes = fs::read(input_path).map_err(|e| format!("Cannot read file: {e}"))?;
            if let Some(eof_pos) = bytes.windows(5).rposition(|w| w == b"%%EOF") {
                let end = (eof_pos + 5).min(bytes.len());
                if let Ok(doc) = Document::load_mem(&bytes[..end]) {
                    return Ok(doc);
                }
            }
            Err(format!("Failed to load PDF: {first_err}"))
        }
    }
}

pub fn pdf_info(input_path: &str) -> Result<PdfInfo, String> {
    let meta = fs::metadata(input_path).map_err(|e| format!("Cannot read file: {e}"))?;
    let doc = load_pdf_resilient(input_path)?;
    let page_count = doc.get_pages().len();
    Ok(PdfInfo {
        page_count,
        title: read_info_str(&doc, b"Title"),
        author: read_info_str(&doc, b"Author"),
        subject: read_info_str(&doc, b"Subject"),
        creator: read_info_str(&doc, b"Creator"),
        producer: read_info_str(&doc, b"Producer"),
        encrypted: doc.is_encrypted(),
        file_size_bytes: meta.len(),
    })
}

pub fn pdf_extract_text(input_path: &str) -> Result<ExtractTextResult, String> {
    let doc = load_pdf_resilient(input_path)?;
    let page_nums: Vec<u32> = doc.get_pages().keys().copied().collect();
    let mut pages = Vec::with_capacity(page_nums.len());
    for page_num in &page_nums {
        let text = doc.extract_text(&[*page_num]).unwrap_or_default();
        pages.push(PageText {
            page: *page_num,
            text,
        });
    }
    Ok(ExtractTextResult {
        page_count: pages.len(),
        pages,
    })
}

fn save_bytes_atomic(output_path: &str, bytes: &[u8], err_ctx: &str) -> Result<(), String> {
    let out = Path::new(output_path);
    let tmp = temp_sibling(out);
    if let Err(e) = fs::write(&tmp, bytes) {
        let _ = fs::remove_file(&tmp);
        return Err(format!("{err_ctx}: {e}"));
    }
    if let Err(e) = rename_with_retry(&tmp, out) {
        let _ = fs::remove_file(&tmp);
        return Err(format!("{err_ctx}: {e}"));
    }
    Ok(())
}

fn save_pdf_atomic(doc: &mut Document, output_path: &str, err_ctx: &str) -> Result<(), String> {
    let out = Path::new(output_path);
    let tmp = temp_sibling(out);
    if let Err(e) = doc.save(&tmp) {
        let _ = fs::remove_file(&tmp);
        return Err(format!("{err_ctx}: {e}"));
    }
    if let Err(e) = rename_with_retry(&tmp, out) {
        let _ = fs::remove_file(&tmp);
        return Err(format!("{err_ctx}: {e}"));
    }
    Ok(())
}

pub fn pdf_export_markdown(input_path: &str, output_path: &str) -> Result<MarkdownExportResult, String> {
    let extracted = pdf_extract_text(input_path)?;
    let stem = Path::new(input_path)
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or("Document");

    let mut md = String::new();
    md.push_str(&format!("# {}\n\n", stem));
    for p in &extracted.pages {
        if extracted.page_count > 1 {
            md.push_str(&format!("## Pagina {}\n\n", p.page));
        }
        let cleaned = p
            .text
            .lines()
            .map(|l| l.trim_end())
            .collect::<Vec<_>>()
            .join("\n");
        md.push_str(cleaned.trim());
        md.push_str("\n\n");
    }

    save_bytes_atomic(output_path, md.as_bytes(), "Failed to write Markdown")?;
    Ok(MarkdownExportResult {
        output_path: output_path.to_string(),
        page_count: extracted.page_count,
        chars_written: md.len(),
    })
}

pub fn pdf_rotate_pages(
    input_path: &str,
    output_path: &str,
    target_pages: Option<&[u32]>,
    delta_deg: i64,
) -> Result<OpSuccess, String> {
    let mut doc = load_pdf_resilient(input_path)?;
    if doc.is_encrypted() {
        return Err("PDF cu parolă: operațiile pe pagini nu sunt disponibile.".to_string());
    }
    let pages = doc.get_pages();

    let page_ids: Vec<ObjectId> = match target_pages {
        None => pages.values().copied().collect(),
        Some(list) => {
            if list.is_empty() {
                return Err("No pages specified for rotation".to_string());
            }
            let mut seen = BTreeSet::new();
            let mut ids = Vec::with_capacity(list.len());
            for &page_num in list {
                if seen.insert(page_num) {
                    let page_id = *pages
                        .get(&page_num)
                        .ok_or_else(|| format!("Page {page_num} out of range"))?;
                    ids.push(page_id);
                }
            }
            ids
        }
    };

    for page_id in page_ids {
        materialize_inherited(&mut doc, page_id);

        let current_rot = doc
            .get_dictionary(page_id)
            .ok()
            .and_then(|d| d.get(b"Rotate").ok())
            .and_then(|o| doc.dereference(o).ok())
            .and_then(|(_, obj)| obj.as_i64().ok())
            .unwrap_or(0);
        let next_rot = ((current_rot + delta_deg) % 360 + 360) % 360;

        if let Ok(dict) = doc.get_dictionary_mut(page_id) {
            dict.set("Rotate", Object::Integer(next_rot));
        }
    }

    let count = doc.get_pages().len();
    doc.compress();
    doc.save(output_path)
        .map_err(|e| format!("Failed to save rotated PDF: {e}"))?;
    Ok(OpSuccess {
        ok: true,
        output_path: output_path.to_string(),
        page_count: count,
    })
}

#[cfg(test)]
pub fn pdf_rotate(input_path: &str, output_path: &str, page_num: u32, delta_deg: i64) -> Result<OpSuccess, String> {
    pdf_rotate_pages(input_path, output_path, Some(&[page_num]), delta_deg)
}

pub fn pdf_reorder_or_delete(input_path: &str, output_path: &str, keep_order: &[u32]) -> Result<OpSuccess, String> {
    if keep_order.is_empty() {
        return Err("Cannot save a PDF with 0 pages".to_string());
    }
    let mut doc = load_pdf_resilient(input_path)?;
    if doc.is_encrypted() {
        return Err("PDF cu parolă: operațiile pe pagini nu sunt disponibile.".to_string());
    }
    let all_pages = doc.get_pages();

    // Validate requested page numbers
    let mut kept_ids: Vec<ObjectId> = Vec::with_capacity(keep_order.len());
    let mut new_kids: Vec<Object> = Vec::with_capacity(keep_order.len());
    for &num in keep_order {
        let id = *all_pages
            .get(&num)
            .ok_or_else(|| format!("Page {num} does not exist"))?;
        kept_ids.push(id);
        new_kids.push(Object::Reference(id));
    }

    // Materialize inherited attributes before modifying or flattening the Pages tree
    for &page_id in &kept_ids {
        materialize_inherited(&mut doc, page_id);
    }

    // Delete any pages not in keep_order
    let to_delete: Vec<u32> = all_pages
        .keys()
        .copied()
        .filter(|p| !keep_order.contains(p))
        .collect();
    if !to_delete.is_empty() {
        doc.delete_pages(&to_delete);
    }

    // Update root Pages tree Kids & Count to match exact requested order
    let catalog_id = doc
        .trailer
        .get(b"Root")
        .and_then(|o| o.as_reference())
        .map_err(|_| "Invalid PDF catalog".to_string())?;
    let pages_id = doc
        .get_dictionary(catalog_id)
        .and_then(|d| d.get(b"Pages"))
        .and_then(|o| o.as_reference())
        .map_err(|_| "Invalid PDF Pages tree".to_string())?;

    // Reparent every kept page directly under root Pages node
    for kid in &new_kids {
        if let Ok(page_id) = kid.as_reference() {
            if let Ok(page_dict) = doc.get_dictionary_mut(page_id) {
                page_dict.set("Parent", Object::Reference(pages_id));
            }
        }
    }

    if let Ok(pages_dict) = doc.get_dictionary_mut(pages_id) {
        pages_dict.set("Count", Object::Integer(new_kids.len() as i64));
        pages_dict.set("Kids", Object::Array(new_kids));
    }

    doc.prune_objects();
    let final_count = doc.get_pages().len();
    doc.compress();
    save_pdf_atomic(&mut doc, output_path, "Failed to save reordered PDF")?;

    Ok(OpSuccess {
        ok: true,
        output_path: output_path.to_string(),
        page_count: final_count,
    })
}

pub fn pdf_insert_blank(
    input_path: &str,
    output_path: &str,
    after_page: Option<u32>,
) -> Result<OpSuccess, String> {
    let mut doc = load_pdf_resilient(input_path)?;
    if doc.is_encrypted() {
        return Err("PDF cu parolă: operațiile pe pagini nu sunt disponibile.".to_string());
    }
    let all_pages = doc.get_pages();
    let total = all_pages.len();

    let ordered_ids: Vec<ObjectId> = all_pages.values().copied().collect();
    for &pid in &ordered_ids {
        materialize_inherited(&mut doc, pid);
    }

    let insert_idx = match after_page {
        None => total,
        Some(p) => (p as usize).min(total),
    };

    let neighbor_id = if insert_idx > 0 {
        ordered_ids.get(insert_idx - 1).copied()
    } else {
        ordered_ids.first().copied()
    };

    let default_a4 = Object::Array(vec![
        Object::Integer(0),
        Object::Integer(0),
        Object::Real(595.28),
        Object::Real(841.89),
    ]);

    let media_box = neighbor_id
        .and_then(|pid| doc.get_dictionary(pid).ok())
        .and_then(|d| d.get(b"MediaBox").ok())
        .cloned()
        .unwrap_or(default_a4);

    let catalog_id = doc
        .trailer
        .get(b"Root")
        .and_then(|o| o.as_reference())
        .map_err(|_| "Invalid PDF catalog".to_string())?;
    let pages_id = doc
        .get_dictionary(catalog_id)
        .and_then(|d| d.get(b"Pages"))
        .and_then(|o| o.as_reference())
        .map_err(|_| "Invalid PDF Pages tree".to_string())?;

    let mut blank_dict = Dictionary::new();
    blank_dict.set("Type", Object::Name(b"Page".to_vec()));
    blank_dict.set("Parent", Object::Reference(pages_id));
    blank_dict.set("MediaBox", media_box);
    blank_dict.set("Resources", Object::Dictionary(Dictionary::new()));
    let blank_id = doc.add_object(Object::Dictionary(blank_dict));

    let mut new_kids: Vec<Object> = ordered_ids.into_iter().map(Object::Reference).collect();
    new_kids.insert(insert_idx, Object::Reference(blank_id));

    for kid in &new_kids {
        if let Ok(page_id) = kid.as_reference() {
            if let Ok(page_dict) = doc.get_dictionary_mut(page_id) {
                page_dict.set("Parent", Object::Reference(pages_id));
            }
        }
    }

    if let Ok(pages_dict) = doc.get_dictionary_mut(pages_id) {
        pages_dict.set("Count", Object::Integer(new_kids.len() as i64));
        pages_dict.set("Kids", Object::Array(new_kids));
    }

    let final_count = doc.get_pages().len();
    doc.compress();
    save_pdf_atomic(&mut doc, output_path, "Failed to save PDF with blank page")?;

    Ok(OpSuccess {
        ok: true,
        output_path: output_path.to_string(),
        page_count: final_count,
    })
}

pub fn pdf_merge(output_path: &str, inputs: &[String]) -> Result<OpSuccess, String> {
    if inputs.is_empty() {
        return Err("Provide at least one input PDF to merge".to_string());
    }

    let mut max_id = 1u32;
    let mut documents_pages: Vec<(ObjectId, Object)> = Vec::new();
    let mut documents_objects: BTreeMap<ObjectId, Object> = BTreeMap::new();
    let mut merged = Document::with_version("1.5");
    let mut merged_acro_fields: Vec<Object> = Vec::new();
    let mut base_acroform_dict: Option<Dictionary> = None;
    let mut first_title: Option<String> = None;

    for (idx, path) in inputs.iter().enumerate() {
        let mut doc = load_pdf_resilient(path).map_err(|e| format!("Failed to load {path}: {e}"))?;
        if doc.is_encrypted() {
            return Err("PDF cu parolă: operațiile pe pagini nu sunt disponibile.".to_string());
        }
        if idx == 0 {
            first_title = read_info_str(&doc, b"Title").filter(|t| !t.trim().is_empty());
        }
        doc.renumber_objects_with(max_id);
        max_id = doc.max_id + 1;

        if let Ok(root_ref) = doc.trailer.get(b"Root").and_then(|o| o.as_reference()) {
            if let Ok(catalog_dict) = doc.get_dictionary(root_ref) {
                if let Ok(acro_obj) = catalog_dict.get(b"AcroForm") {
                    if let Ok((_, Object::Dictionary(acro_dict))) = doc.dereference(acro_obj) {
                        if base_acroform_dict.is_none() {
                            base_acroform_dict = Some(acro_dict.clone());
                        }
                        if let Ok(fields_obj) = acro_dict.get(b"Fields") {
                            if let Ok((_, Object::Array(fields))) = doc.dereference(fields_obj) {
                                merged_acro_fields.extend(fields.iter().cloned());
                            }
                        }
                    }
                }
            }
        }

        let pages = doc.get_pages();
        for (_, object_id) in pages {
            materialize_inherited(&mut doc, object_id);
            if let Ok(obj) = doc.get_object(object_id) {
                documents_pages.push((object_id, obj.clone()));
            }
        }
        documents_objects.extend(doc.objects);
    }

    let mut catalog_object: Option<(ObjectId, Object)> = None;
    let mut pages_id_opt: Option<ObjectId> = None;

    for (object_id, object) in documents_objects.iter() {
        match object.type_name().unwrap_or(b"") {
            b"Catalog" => {
                if catalog_object.is_none() {
                    catalog_object = Some((*object_id, object.clone()));
                }
            }
            b"Pages" => {
                if pages_id_opt.is_none() {
                    pages_id_opt = Some(*object_id);
                }
            }
            b"Page" | b"Outlines" | b"Outline" => {}
            _ => {
                merged.objects.insert(*object_id, object.clone());
            }
        }
    }

    let pages_id = pages_id_opt.ok_or("No Pages root found in input PDFs")?;
    for (object_id, object) in documents_pages.iter() {
        if let Ok(dict) = object.as_dict() {
            let mut dict = dict.clone();
            dict.set("Parent", pages_id);
            merged.objects.insert(*object_id, Object::Dictionary(dict));
        }
    }

    let (catalog_id, catalog_obj) = catalog_object.ok_or("No Catalog root found in input PDFs")?;

    let mut pages_dict = Dictionary::new();
    pages_dict.set("Type", Object::Name(b"Pages".to_vec()));
    pages_dict.set("Count", Object::Integer(documents_pages.len() as i64));
    pages_dict.set(
        "Kids",
        Object::Array(
            documents_pages
                .iter()
                .map(|(id, _)| Object::Reference(*id))
                .collect(),
        ),
    );
    merged
        .objects
        .insert(pages_id, Object::Dictionary(pages_dict));

    merged.max_id = max_id;

    let merged_acroform_id = if base_acroform_dict.is_some() || !merged_acro_fields.is_empty() {
        let mut acro_dict = base_acroform_dict.unwrap_or_default();
        acro_dict.set("Fields", Object::Array(merged_acro_fields));
        acro_dict.set("NeedAppearances", Object::Boolean(true));
        Some(merged.add_object(Object::Dictionary(acro_dict)))
    } else {
        None
    };

    if let Ok(dict) = catalog_obj.as_dict() {
        let mut dict = dict.clone();
        dict.set("Pages", pages_id);
        dict.remove(b"Outlines");
        if let Some(acro_id) = merged_acroform_id {
            dict.set("AcroForm", Object::Reference(acro_id));
        } else {
            dict.remove(b"AcroForm");
        }
        merged.objects.insert(catalog_id, Object::Dictionary(dict));
    }

    merged.trailer.set("Root", catalog_id);
    if let Some(title) = first_title {
        let mut info_dict = Dictionary::new();
        info_dict.set("Title", encode_pdf_text(&title));
        info_dict.set("Producer", encode_pdf_text("PatruFoi"));
        let info_id = merged.add_object(Object::Dictionary(info_dict));
        merged.trailer.set("Info", Object::Reference(info_id));
    }
    merged.prune_objects();
    merged.renumber_objects();
    merged.adjust_zero_pages();

    let count = merged.get_pages().len();
    merged.compress();
    save_pdf_atomic(&mut merged, output_path, "Failed to save merged PDF")?;

    Ok(OpSuccess {
        ok: true,
        output_path: output_path.to_string(),
        page_count: count,
    })
}

/// Reads the JPEG EXIF Orientation tag (0x0112) from APP1 if present; defaults to 1.
fn read_jpeg_exif_orientation(bytes: &[u8]) -> u16 {
    if bytes.len() < 4 || bytes[0] != 0xFF || bytes[1] != 0xD8 {
        return 1;
    }
    let mut pos = 2usize;
    while pos + 4 <= bytes.len() {
        if bytes[pos] != 0xFF {
            break;
        }
        let marker = bytes[pos + 1];
        if marker == 0xDA || marker == 0xD9 {
            break;
        }
        let seg_len = u16::from_be_bytes([bytes[pos + 2], bytes[pos + 3]]) as usize;
        if seg_len < 2 || pos + 2 + seg_len > bytes.len() {
            break;
        }
        if marker == 0xE1 && seg_len >= 16 && &bytes[pos + 4..pos + 10] == b"Exif\0\0" {
            let tiff = &bytes[pos + 10..pos + 2 + seg_len];
            if tiff.len() < 8 {
                return 1;
            }
            let le = match &tiff[0..2] {
                b"II" => true,
                b"MM" => false,
                _ => return 1,
            };
            let read_u16 = |off: usize| -> u16 {
                if le {
                    u16::from_le_bytes([tiff[off], tiff[off + 1]])
                } else {
                    u16::from_be_bytes([tiff[off], tiff[off + 1]])
                }
            };
            let read_u32 = |off: usize| -> u32 {
                if le {
                    u32::from_le_bytes([tiff[off], tiff[off + 1], tiff[off + 2], tiff[off + 3]])
                } else {
                    u32::from_be_bytes([tiff[off], tiff[off + 1], tiff[off + 2], tiff[off + 3]])
                }
            };
            let ifd_off = read_u32(4) as usize;
            if ifd_off + 2 > tiff.len() {
                return 1;
            }
            let count = read_u16(ifd_off) as usize;
            for i in 0..count {
                let entry = ifd_off + 2 + i * 12;
                if entry + 12 > tiff.len() {
                    break;
                }
                if read_u16(entry) == 0x0112 {
                    return read_u16(entry + 8);
                }
            }
            return 1;
        }
        pos += 2 + seg_len;
    }
    1
}

fn apply_exif_orientation(img: image::DynamicImage, orientation: u16) -> image::DynamicImage {
    match orientation {
        2 => img.fliph(),
        3 => img.rotate180(),
        4 => img.flipv(),
        5 => img.rotate90().fliph(),
        6 => img.rotate90(),
        7 => img.rotate270().fliph(),
        8 => img.rotate270(),
        _ => img,
    }
}

fn flatten_on_white(img: &image::DynamicImage) -> image::RgbImage {
    let rgba = img.to_rgba8();
    let (w, h) = rgba.dimensions();
    image::RgbImage::from_fn(w, h, |x, y| {
        let p = rgba.get_pixel(x, y).0;
        let a = p[3] as u16;
        if a == 255 {
            image::Rgb([p[0], p[1], p[2]])
        } else {
            let inv = 255 - a;
            let r = ((p[0] as u16 * a + 255 * inv) / 255) as u8;
            let g = ((p[1] as u16 * a + 255 * inv) / 255) as u8;
            let b = ((p[2] as u16 * a + 255 * inv) / 255) as u8;
            image::Rgb([r, g, b])
        }
    })
}

pub fn pdf_from_images(
    output_path: &str,
    page_mode: &str,
    image_paths: &[String],
) -> Result<OpSuccess, String> {
    if image_paths.is_empty() {
        return Err("Selectează cel puțin o imagine (JPG sau PNG).".to_string());
    }

    let use_a4 = !page_mode.eq_ignore_ascii_case("auto");
    let mut doc = Document::with_version("1.5");
    let pages_id = doc.new_object_id();
    let mut page_ids: Vec<Object> = Vec::with_capacity(image_paths.len());

    for img_path in image_paths {
        let raw = fs::read(img_path)
            .map_err(|e| format!("Nu s-a putut citi imaginea '{img_path}': {e}"))?;
        let orientation = read_jpeg_exif_orientation(&raw);
        let decoded = image::load_from_memory(&raw)
            .map_err(|e| format!("Imagine invalidă sau nesuportată '{img_path}': {e}"))?;
        let oriented = apply_exif_orientation(decoded, orientation);
        let resized = if oriented.width() > 1600 || oriented.height() > 1600 {
            oriented.resize(1600, 1600, image::imageops::FilterType::Triangle)
        } else {
            oriented
        };
        let rgb = flatten_on_white(&resized);
        let (img_w, img_h) = rgb.dimensions();

        let mut jpeg_buf: Vec<u8> = Vec::new();
        {
            let mut encoder = image::codecs::jpeg::JpegEncoder::new_with_quality(&mut jpeg_buf, 80);
            encoder
                .encode_image(&rgb)
                .map_err(|e| format!("Eroare la comprimarea JPEG pentru '{img_path}': {e}"))?;
        }

        let (page_w, page_h, draw_w, draw_h, draw_x, draw_y) = if use_a4 {
            let (pw, ph) = if img_w > img_h {
                (842.0_f32, 595.0_f32)
            } else {
                (595.0_f32, 842.0_f32)
            };
            let margin = 20.0_f32;
            let avail_w = pw - 2.0 * margin;
            let avail_h = ph - 2.0 * margin;
            let scale = (avail_w / img_w as f32).min(avail_h / img_h as f32);
            let dw = img_w as f32 * scale;
            let dh = img_h as f32 * scale;
            let dx = (pw - dw) * 0.5;
            let dy = (ph - dh) * 0.5;
            (pw, ph, dw, dh, dx, dy)
        } else {
            let pw = (img_w as f32 * 72.0 / 150.0).max(72.0);
            let ph = (img_h as f32 * 72.0 / 150.0).max(72.0);
            (pw, ph, pw, ph, 0.0_f32, 0.0_f32)
        };

        let img_stream = lopdf::Stream::new(
            lopdf::dictionary! {
                "Type" => "XObject",
                "Subtype" => "Image",
                "Width" => img_w as i64,
                "Height" => img_h as i64,
                "ColorSpace" => "DeviceRGB",
                "BitsPerComponent" => 8,
                "Filter" => "DCTDecode",
            },
            jpeg_buf,
        );
        let img_id = doc.add_object(img_stream);

        let content_str = format!(
            "q\n{draw_w:.2} 0 0 {draw_h:.2} {draw_x:.2} {draw_y:.2} cm\n/Im1 Do\nQ\n"
        );
        let content_id = doc.add_object(lopdf::Stream::new(
            lopdf::dictionary! {},
            content_str.into_bytes(),
        ));

        let resources_id = doc.add_object(lopdf::dictionary! {
            "XObject" => lopdf::dictionary! {
                "Im1" => img_id,
            },
        });

        let page_id = doc.add_object(lopdf::dictionary! {
            "Type" => "Page",
            "Parent" => pages_id,
            "MediaBox" => vec![0.into(), 0.into(), page_w.into(), page_h.into()],
            "Resources" => resources_id,
            "Contents" => content_id,
        });
        page_ids.push(page_id.into());
    }

    let page_count = page_ids.len();
    doc.objects.insert(
        pages_id,
        Object::Dictionary(lopdf::dictionary! {
            "Type" => "Pages",
            "Kids" => page_ids,
            "Count" => page_count as i64,
        }),
    );

    let catalog_id = doc.add_object(lopdf::dictionary! {
        "Type" => "Catalog",
        "Pages" => pages_id,
    });
    doc.trailer.set("Root", catalog_id);
    doc.compress();
    save_pdf_atomic(
        &mut doc,
        output_path,
        &format!("Nu s-a putut salva PDF-ul '{output_path}'"),
    )?;

    Ok(OpSuccess {
        ok: true,
        output_path: output_path.to_string(),
        page_count,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use lopdf::content::{Content, Operation};
    use lopdf::{dictionary, Stream};
    use std::path::PathBuf;
    use std::sync::atomic::{AtomicUsize, Ordering};

    static TEST_COUNTER: AtomicUsize = AtomicUsize::new(0);

    fn temp_pdf_path(name: &str) -> PathBuf {
        let idx = TEST_COUNTER.fetch_add(1, Ordering::SeqCst);
        let pid = std::process::id();
        std::env::temp_dir().join(format!("patrufoi_test_{pid}_{idx}_{name}.pdf"))
    }

    fn text_stream(label: &str) -> Stream {
        let content = Content {
            operations: vec![
                Operation::new("BT", vec![]),
                Operation::new("Tf", vec![Object::Name(b"F1".to_vec()), Object::Integer(12)]),
                Operation::new("Td", vec![Object::Integer(72), Object::Integer(720)]),
                Operation::new("Tj", vec![Object::string_literal(label)]),
                Operation::new("ET", vec![]),
            ],
        };
        Stream::new(dictionary! {}, content.encode().unwrap())
    }

    fn build_two_level_inherited_pdf(
        path: &Path,
        page_texts: &[&str],
        inherited_rotate: Option<i64>,
    ) {
        let mut doc = Document::with_version("1.5");
        let font_id = doc.add_object(dictionary! {
            "Type" => "Font",
            "Subtype" => "Type1",
            "BaseFont" => "Helvetica",
        });
        let resources_id = doc.add_object(dictionary! {
            "Font" => dictionary! {
                "F1" => font_id,
            },
        });

        let root_pages_id = doc.new_object_id();
        let mid_pages_id = doc.new_object_id();

        let mut page_ids = Vec::new();
        for &txt in page_texts {
            let content_id = doc.add_object(text_stream(txt));
            // Notice: no Resources, no MediaBox, no Rotate on the page itself!
            let page_id = doc.add_object(dictionary! {
                "Type" => "Page",
                "Parent" => mid_pages_id,
                "Contents" => content_id,
            });
            page_ids.push(page_id);
        }

        let mut mid_dict = dictionary! {
            "Type" => "Pages",
            "Parent" => root_pages_id,
            "Resources" => resources_id,
            "MediaBox" => vec![0.into(), 0.into(), 595.into(), 842.into()],
            "Count" => page_ids.len() as i64,
            "Kids" => page_ids.iter().map(|&id| Object::Reference(id)).collect::<Vec<_>>(),
        };
        if let Some(rot) = inherited_rotate {
            mid_dict.set("Rotate", Object::Integer(rot));
        }
        doc.objects.insert(mid_pages_id, Object::Dictionary(mid_dict));

        doc.objects.insert(
            root_pages_id,
            Object::Dictionary(dictionary! {
                "Type" => "Pages",
                "Count" => page_ids.len() as i64,
                "Kids" => vec![Object::Reference(mid_pages_id)],
            }),
        );

        let catalog_id = doc.add_object(dictionary! {
            "Type" => "Catalog",
            "Pages" => root_pages_id,
        });
        doc.trailer.set("Root", catalog_id);
        doc.save(path).unwrap();
    }

    fn build_labeled_pdf(
        path: &Path,
        page_texts: &[&str],
        reverse_object_ids: bool,
        acro_field_name: Option<&str>,
    ) {
        let mut doc = Document::with_version("1.5");
        let font_id = doc.add_object(dictionary! {
            "Type" => "Font",
            "Subtype" => "Type1",
            "BaseFont" => "Helvetica",
        });
        let resources_id = doc.add_object(dictionary! {
            "Font" => dictionary! {
                "F1" => font_id,
            },
        });
        let pages_id = doc.new_object_id();

        let mut created: Vec<(&str, ObjectId)> = Vec::new();
        let iter_texts: Vec<&str> = if reverse_object_ids {
            page_texts.iter().rev().copied().collect()
        } else {
            page_texts.to_vec()
        };

        for txt in iter_texts {
            let content_id = doc.add_object(text_stream(txt));
            let page_id = doc.add_object(dictionary! {
                "Type" => "Page",
                "Parent" => pages_id,
                "MediaBox" => vec![0.into(), 0.into(), 595.into(), 842.into()],
                "Resources" => resources_id,
                "Contents" => content_id,
            });
            created.push((txt, page_id));
        }

        // Order Kids according to page_texts, even if ObjectIds are reversed
        let kids: Vec<Object> = page_texts
            .iter()
            .map(|&wanted| {
                let (_, id) = created.iter().find(|(t, _)| *t == wanted).unwrap();
                Object::Reference(*id)
            })
            .collect();

        doc.objects.insert(
            pages_id,
            Object::Dictionary(dictionary! {
                "Type" => "Pages",
                "Count" => kids.len() as i64,
                "Kids" => kids,
            }),
        );

        let mut catalog = dictionary! {
            "Type" => "Catalog",
            "Pages" => pages_id,
        };

        if let Some(field_name) = acro_field_name {
            let field_id = doc.add_object(dictionary! {
                "FT" => "Tx",
                "T" => Object::string_literal(field_name),
                "V" => Object::string_literal(""),
                "Rect" => vec![50.into(), 700.into(), 250.into(), 720.into()],
            });
            let acro_id = doc.add_object(dictionary! {
                "Fields" => vec![Object::Reference(field_id)],
            });
            catalog.set("AcroForm", Object::Reference(acro_id));
        }

        let catalog_id = doc.add_object(catalog);
        doc.trailer.set("Root", catalog_id);
        doc.save(path).unwrap();
    }

    #[test]
    fn reorder_preserves_inherited_resources() {
        let input = temp_pdf_path("reorder_in");
        let output = temp_pdf_path("reorder_out");
        build_two_level_inherited_pdf(&input, &["P1", "P2"], None);

        let res = pdf_reorder_or_delete(
            input.to_str().unwrap(),
            output.to_str().unwrap(),
            &[2, 1],
        )
        .expect("reorder should succeed");
        assert_eq!(res.page_count, 2);

        let reloaded = Document::load(&output).expect("reordered PDF should load");
        for (_, page_id) in reloaded.get_pages() {
            let dict = reloaded.get_dictionary(page_id).unwrap();
            assert!(
                dict.has(b"Resources"),
                "reordered page must have materialized Resources"
            );
            assert!(
                dict.has(b"MediaBox"),
                "reordered page must have materialized MediaBox"
            );
        }

        let extracted = pdf_extract_text(output.to_str().unwrap()).unwrap();
        assert_eq!(extracted.page_count, 2);
        assert!(extracted.pages[0].text.contains("P2"));
        assert!(extracted.pages[1].text.contains("P1"));

        let _ = fs::remove_file(&input);
        let _ = fs::remove_file(&output);
    }

    #[test]
    fn rotate_respects_inherited_rotation() {
        let input = temp_pdf_path("rotate_in");
        let output = temp_pdf_path("rotate_out");
        build_two_level_inherited_pdf(&input, &["R1"], Some(90));

        let res = pdf_rotate(input.to_str().unwrap(), output.to_str().unwrap(), 1, 90)
            .expect("rotate should succeed");
        assert_eq!(res.page_count, 1);

        let reloaded = Document::load(&output).expect("rotated PDF should load");
        let page_id = *reloaded.get_pages().get(&1).unwrap();
        let rot = reloaded
            .get_dictionary(page_id)
            .unwrap()
            .get(b"Rotate")
            .unwrap()
            .as_i64()
            .unwrap();
        assert_eq!(rot, 180);

        let _ = fs::remove_file(&input);
        let _ = fs::remove_file(&output);
    }

    #[test]
    fn merge_preserves_deterministic_page_order() {
        let doc_a = temp_pdf_path("merge_a");
        let doc_b = temp_pdf_path("merge_b");
        let output = temp_pdf_path("merge_order_out");

        // Reverse ObjectIds in doc_a to prove BTreeMap<ObjectId, _> would have broken order
        build_labeled_pdf(&doc_a, &["A1", "A2", "A3"], true, None);
        build_labeled_pdf(&doc_b, &["B1", "B2"], true, None);

        let res = pdf_merge(
            output.to_str().unwrap(),
            &[
                doc_a.to_str().unwrap().to_string(),
                doc_b.to_str().unwrap().to_string(),
            ],
        )
        .expect("merge should succeed");
        assert_eq!(res.page_count, 5);

        let extracted = pdf_extract_text(output.to_str().unwrap()).unwrap();
        assert_eq!(extracted.page_count, 5);
        let labels: Vec<&str> = vec!["A1", "A2", "A3", "B1", "B2"];
        for (idx, expected) in labels.iter().enumerate() {
            assert!(
                extracted.pages[idx].text.contains(expected),
                "page {} expected to contain {:?}, got {:?}",
                idx + 1,
                expected,
                extracted.pages[idx].text
            );
        }

        let _ = fs::remove_file(&doc_a);
        let _ = fs::remove_file(&doc_b);
        let _ = fs::remove_file(&output);
    }

    #[test]
    fn merge_combines_acroform_fields() {
        let doc_a = temp_pdf_path("acro_a");
        let doc_b = temp_pdf_path("acro_b");
        let output = temp_pdf_path("acro_out");

        build_labeled_pdf(&doc_a, &["FormA"], false, Some("NumeElev"));
        build_labeled_pdf(&doc_b, &["FormB"], false, Some("Clasa"));

        let res = pdf_merge(
            output.to_str().unwrap(),
            &[
                doc_a.to_str().unwrap().to_string(),
                doc_b.to_str().unwrap().to_string(),
            ],
        )
        .expect("merge with AcroForms should succeed");
        assert_eq!(res.page_count, 2);

        let reloaded = Document::load(&output).expect("merged AcroForm PDF should load");
        let root_id = reloaded.trailer.get(b"Root").unwrap().as_reference().unwrap();
        let catalog = reloaded.get_dictionary(root_id).unwrap();
        let acro_obj = catalog.get(b"AcroForm").expect("Catalog must have AcroForm");
        let (_, Object::Dictionary(acro_dict)) = reloaded.dereference(acro_obj).unwrap() else {
            panic!("AcroForm must be a dictionary");
        };

        assert_eq!(
            acro_dict
                .get(b"NeedAppearances")
                .and_then(|o| o.as_bool())
                .unwrap_or(false),
            true,
            "NeedAppearances must be true"
        );

        let fields_obj = acro_dict.get(b"Fields").expect("AcroForm must have Fields");
        let (_, Object::Array(fields)) = reloaded.dereference(fields_obj).unwrap() else {
            panic!("Fields must be an array");
        };
        assert_eq!(fields.len(), 2, "Merged AcroForm must contain both fields");

        let mut field_names: Vec<String> = Vec::new();
        for f in fields {
            if let Ok((_, Object::Dictionary(fd))) = reloaded.dereference(f) {
                if let Ok(Object::String(bytes, _)) = fd.get(b"T") {
                    field_names.push(String::from_utf8_lossy(bytes).to_string());
                }
            }
        }
        assert!(field_names.contains(&"NumeElev".to_string()));
        assert!(field_names.contains(&"Clasa".to_string()));

        let _ = fs::remove_file(&doc_a);
        let _ = fs::remove_file(&doc_b);
        let _ = fs::remove_file(&output);
    }

    #[test]
    fn rotate_all_and_left_negative_90() {
        let input = temp_pdf_path("rot_all_in");
        let step1 = temp_pdf_path("rot_all_step1");
        let step2 = temp_pdf_path("rot_all_step2");

        build_labeled_pdf(&input, &["P1", "P2", "P3"], false, None);

        pdf_rotate_pages(input.to_str().unwrap(), step1.to_str().unwrap(), None, -90)
            .expect("rotate all -90 should succeed");

        let d1 = Document::load(&step1).expect("step1 should load");
        for (_num, pid) in d1.get_pages() {
            let rot = d1
                .get_dictionary(pid)
                .unwrap()
                .get(b"Rotate")
                .unwrap()
                .as_i64()
                .unwrap();
            assert_eq!(rot, 270, "all pages should be rotated to 270 deg");
        }

        pdf_rotate_pages(step1.to_str().unwrap(), step2.to_str().unwrap(), Some(&[1, 3]), 90)
            .expect("rotate subset +90 should succeed");

        let d2 = Document::load(&step2).expect("step2 should load");
        let pages2 = d2.get_pages();
        let rot_of = |n: u32| {
            d2.get_dictionary(pages2[&n])
                .unwrap()
                .get(b"Rotate")
                .unwrap()
                .as_i64()
                .unwrap()
        };
        assert_eq!(rot_of(1), 0);
        assert_eq!(rot_of(2), 270);
        assert_eq!(rot_of(3), 0);

        let _ = fs::remove_file(&input);
        let _ = fs::remove_file(&step1);
        let _ = fs::remove_file(&step2);
    }

    #[test]
    fn from_images_creates_valid_a4_pdf_and_downscales() {
        let img_path = temp_pdf_path("from_images_in").with_extension("png");
        let out_pdf = temp_pdf_path("from_images_out");

        let big_img = image::RgbImage::from_fn(2000, 1000, |x, _| {
            if x < 1000 {
                image::Rgb([220, 40, 40])
            } else {
                image::Rgb([40, 80, 220])
            }
        });
        big_img.save(&img_path).expect("test PNG should save");

        let res = pdf_from_images(
            out_pdf.to_str().unwrap(),
            "a4",
            &[img_path.to_str().unwrap().to_string()],
        )
        .expect("from_images should succeed");
        assert_eq!(res.page_count, 1);

        let info = pdf_info(out_pdf.to_str().unwrap()).expect("generated PDF should parse");
        assert_eq!(info.page_count, 1);

        let _ = fs::remove_file(&img_path);
        let _ = fs::remove_file(&out_pdf);
    }

    #[test]
    fn insert_blank_adds_page_with_neighbor_mediabox() {
        let src = temp_pdf_path("insert_blank_src");
        let out = temp_pdf_path("insert_blank_out");

        // Build a 1-page PDF with custom MediaBox [0, 0, 500, 700]
        let mut doc = Document::with_version("1.5");
        let pages_id = doc.new_object_id();
        let page_id = doc.add_object(Object::Dictionary({
            let mut d = Dictionary::new();
            d.set("Type", Object::Name(b"Page".to_vec()));
            d.set("Parent", Object::Reference(pages_id));
            d.set(
                "MediaBox",
                Object::Array(vec![
                    Object::Integer(0),
                    Object::Integer(0),
                    Object::Integer(500),
                    Object::Integer(700),
                ]),
            );
            d.set("Resources", Object::Dictionary(Dictionary::new()));
            d
        }));
        let mut pages = Dictionary::new();
        pages.set("Type", Object::Name(b"Pages".to_vec()));
        pages.set("Kids", Object::Array(vec![Object::Reference(page_id)]));
        pages.set("Count", Object::Integer(1));
        doc.objects.insert(pages_id, Object::Dictionary(pages));
        let catalog_id = doc.add_object(Object::Dictionary({
            let mut d = Dictionary::new();
            d.set("Type", Object::Name(b"Catalog".to_vec()));
            d.set("Pages", Object::Reference(pages_id));
            d
        }));
        doc.trailer.set("Root", Object::Reference(catalog_id));
        doc.save(&src).expect("save src");

        let res = pdf_insert_blank(src.to_str().unwrap(), out.to_str().unwrap(), Some(1))
            .expect("insert_blank should succeed");
        assert_eq!(res.page_count, 2);

        let loaded = Document::load(&out).expect("load output");
        let pages_map = loaded.get_pages();
        assert_eq!(pages_map.len(), 2);
        let p2_id = *pages_map.get(&2).unwrap();
        let p2_mb = loaded.get_dictionary(p2_id).unwrap().get(b"MediaBox").unwrap();
        assert_eq!(
            p2_mb,
            &Object::Array(vec![
                Object::Integer(0),
                Object::Integer(0),
                Object::Integer(500),
                Object::Integer(700),
            ])
        );

        let _ = fs::remove_file(&src);
        let _ = fs::remove_file(&out);
    }

    #[test]
    fn pdf_set_meta_and_merge_keep_title() {
        let dir = std::env::temp_dir();
        let src1 = dir.join("patrufoi_meta_src1.pdf");
        let src2 = dir.join("patrufoi_meta_src2.pdf");
        let merged_out = dir.join("patrufoi_meta_merged.pdf");

        for p in [&src1, &src2] {
            let mut doc = Document::with_version("1.5");
            let pages_id = doc.new_object_id();
            let page_id = doc.add_object(Object::Dictionary({
                let mut d = Dictionary::new();
                d.set("Type", Object::Name(b"Page".to_vec()));
                d.set("Parent", Object::Reference(pages_id));
                d.set(
                    "MediaBox",
                    Object::Array(vec![
                        Object::Integer(0),
                        Object::Integer(0),
                        Object::Integer(595),
                        Object::Integer(842),
                    ]),
                );
                d.set("Resources", Object::Dictionary(Dictionary::new()));
                d
            }));
            let mut pages = Dictionary::new();
            pages.set("Type", Object::Name(b"Pages".to_vec()));
            pages.set("Kids", Object::Array(vec![Object::Reference(page_id)]));
            pages.set("Count", Object::Integer(1));
            doc.objects.insert(pages_id, Object::Dictionary(pages));
            let catalog_id = doc.add_object(Object::Dictionary({
                let mut d = Dictionary::new();
                d.set("Type", Object::Name(b"Catalog".to_vec()));
                d.set("Pages", Object::Reference(pages_id));
                d
            }));
            doc.trailer.set("Root", Object::Reference(catalog_id));
            doc.save(p).expect("save src");
        }

        pdf_set_meta(src1.to_str().unwrap(), Some("Referat școală"), Some("PatruFoi"))
            .expect("set_meta should succeed");
        let info1 = pdf_info(src1.to_str().unwrap()).expect("info1");
        assert_eq!(info1.title.as_deref(), Some("Referat școală"));
        assert_eq!(info1.producer.as_deref(), Some("PatruFoi"));

        pdf_merge(
            merged_out.to_str().unwrap(),
            &[src1.to_string_lossy().to_string(), src2.to_string_lossy().to_string()],
        )
        .expect("merge should succeed");
        let info_m = pdf_info(merged_out.to_str().unwrap()).expect("info merged");
        assert_eq!(info_m.title.as_deref(), Some("Referat școală"));
        assert_eq!(info_m.producer.as_deref(), Some("PatruFoi"));

        let _ = fs::remove_file(&src1);
        let _ = fs::remove_file(&src2);
        let _ = fs::remove_file(&merged_out);
    }

    #[test]
    fn pdf_save_operations_preserve_original_title() {
        let dir = std::env::temp_dir();
        let src = dir.join(format!("patrufoi_keep_title_src_{}.pdf", std::process::id()));
        let rot = dir.join(format!("patrufoi_keep_title_rot_{}.pdf", std::process::id()));

        let mut doc = Document::with_version("1.5");
        let pages_id = doc.new_object_id();
        let page_id = doc.add_object(dictionary! {
            "Type" => "Page",
            "Parent" => pages_id,
            "MediaBox" => vec![0.into(), 0.into(), 595.into(), 842.into()],
        });
        doc.objects.insert(
            pages_id,
            Object::Dictionary(dictionary! {
                "Type" => "Pages",
                "Kids" => vec![page_id.into()],
                "Count" => 1,
            }),
        );
        let catalog_id = doc.add_object(dictionary! {
            "Type" => "Catalog",
            "Pages" => pages_id,
        });
        doc.trailer.set("Root", catalog_id);
        let info_id = doc.add_object(Object::Dictionary(dictionary! {
            "Title" => encode_pdf_text("Raport original"),
        }));
        doc.trailer.set("Info", Object::Reference(info_id));
        doc.save(&src).expect("save src");

        // pdf_set_meta with "PatruFoi" as title must not clobber existing original title
        pdf_set_meta(src.to_str().unwrap(), Some("PatruFoi"), Some("PatruFoi"))
            .expect("set_meta");
        let info1 = pdf_info(src.to_str().unwrap()).expect("info1");
        assert_eq!(info1.title.as_deref(), Some("Raport original"));
        assert_eq!(info1.producer.as_deref(), Some("PatruFoi"));

        // Rotating and saving keeps the original title
        pdf_rotate(src.to_str().unwrap(), rot.to_str().unwrap(), 1, 90).expect("rotate");
        let info2 = pdf_info(rot.to_str().unwrap()).expect("info2");
        assert_eq!(info2.title.as_deref(), Some("Raport original"));

        // Explicit new title (e.g. export from H1 in smoke 83) still updates Title
        pdf_set_meta(rot.to_str().unwrap(), Some("Titlu nou din H1"), Some("PatruFoi"))
            .expect("set_meta explicit");
        let info3 = pdf_info(rot.to_str().unwrap()).expect("info3");
        assert_eq!(info3.title.as_deref(), Some("Titlu nou din H1"));

        let _ = fs::remove_file(&src);
        let _ = fs::remove_file(&rot);
    }
}
