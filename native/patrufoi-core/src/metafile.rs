//! `image metafile <intrare> <iesire.png> <latime maxima>`: desenează EMF, EMF+, WMF și variantele comprimate
//! (.emz/.wmz) într-un PNG cu fundal transparent, prin GDI+. În afara Windows întoarce eroare.

use serde::Serialize;
use std::io::Read;

/// Fișierul de intrare și cel decomprimat nu trec de atât.
const MAX_INPUT: usize = 32 * 1024 * 1024;
const MAX_SIDE: u32 = 4096;
/// 8 milioane de pixeli = 32 MB de bitmap.
const MAX_PIXELS: u64 = 8_000_000;

#[derive(Serialize, Debug)]
pub struct MetafileResult {
    pub width: u32,
    pub height: u32,
}

/// Fișierele .emz/.wmz sunt gzip. Fluxul deflate e pus într-o arhivă zip din memorie, ca să îl citim cu
/// `zip`, fără alt pachet.
fn gunzip(data: &[u8]) -> Result<Vec<u8>, String> {
    let bad = || "Fișierul comprimat este stricat.".to_string();
    if data.len() < 18 || data[2] != 8 {
        return Err(bad());
    }
    let flags = data[3];
    let mut at = 10usize;
    if flags & 4 != 0 {
        let len = u16::from_le_bytes([*data.get(at).ok_or_else(bad)?, *data.get(at + 1).ok_or_else(bad)?]);
        at += 2 + len as usize;
    }
    for bit in [8u8, 16] {
        if flags & bit != 0 {
            at += data.get(at..).ok_or_else(bad)?.iter().position(|&b| b == 0).ok_or_else(bad)? + 1;
        }
    }
    if flags & 2 != 0 {
        at += 2;
    }
    let body = data.get(at..data.len() - 8).ok_or_else(bad)?;
    let crc = &data[data.len() - 8..data.len() - 4];
    let size = u32::from_le_bytes(data[data.len() - 4..].try_into().unwrap());
    if size as usize > MAX_INPUT {
        return Err("Imaginea este prea mare.".into());
    }

    let name = b"m";
    let mut zip: Vec<u8> = Vec::with_capacity(body.len() + 100);
    let sizes = |z: &mut Vec<u8>| {
        z.extend_from_slice(crc);
        z.extend_from_slice(&(body.len() as u32).to_le_bytes());
        z.extend_from_slice(&size.to_le_bytes());
        z.extend_from_slice(&(name.len() as u16).to_le_bytes());
    };
    zip.extend_from_slice(&[0x50, 0x4b, 3, 4, 20, 0, 0, 0, 8, 0, 0, 0, 0x21, 0]);
    sizes(&mut zip);
    zip.extend_from_slice(&[0, 0]);
    zip.extend_from_slice(name);
    zip.extend_from_slice(body);
    let central = zip.len() as u32;
    zip.extend_from_slice(&[0x50, 0x4b, 1, 2, 20, 0, 20, 0, 0, 0, 8, 0, 0, 0, 0x21, 0]);
    sizes(&mut zip);
    zip.extend_from_slice(&[0; 16]);
    zip.extend_from_slice(name);
    let central_len = zip.len() as u32 - central;
    zip.extend_from_slice(&[0x50, 0x4b, 5, 6, 0, 0, 0, 0, 1, 0, 1, 0]);
    zip.extend_from_slice(&central_len.to_le_bytes());
    zip.extend_from_slice(&central.to_le_bytes());
    zip.extend_from_slice(&[0, 0]);

    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(zip)).map_err(|_| bad())?;
    let file = archive.by_index(0).map_err(|_| bad())?;
    let mut out = Vec::new();
    file.take(MAX_INPUT as u64 + 1).read_to_end(&mut out).map_err(|_| bad())?;
    if out.len() > MAX_INPUT {
        return Err("Imaginea este prea mare.".into());
    }
    Ok(out)
}

fn is_emf(d: &[u8]) -> bool {
    d.len() > 88 && d[0..4] == [1, 0, 0, 0] && &d[40..44] == b" EMF"
}

fn is_placeable(d: &[u8]) -> bool {
    d.len() > 40 && d[0..4] == [0xd7, 0xcd, 0xc6, 0x9a]
}

fn is_bare_wmf(d: &[u8]) -> bool {
    d.len() > 24 && (d[0] == 1 || d[0] == 2) && d[1] == 0 && d[2] == 9 && d[3] == 0
}

/// Un WMF fără antet plasabil nu spune cât e de mare: îi punem unul, după fereastra din înregistrări.
fn add_placeable_header(d: &[u8]) -> Vec<u8> {
    let word = |at: usize| d.get(at..at + 2).map(|b| i16::from_le_bytes([b[0], b[1]]));
    let (mut org, mut ext) = ((0i16, 0i16), None);
    let mut at = 18usize;
    while let Some(size) = d.get(at..at + 4).map(|b| u32::from_le_bytes(b.try_into().unwrap()) as usize) {
        if size < 3 || size > d.len() {
            break;
        }
        let function = word(at + 4).unwrap_or(0) as u16;
        if let (Some(y), Some(x)) = (word(at + 6), word(at + 8)) {
            if function == 0x020B {
                org = (x, y);
            } else if function == 0x020C && ext.is_none() {
                ext = Some((x, y));
            }
        }
        if function == 0 {
            break;
        }
        at = match at.checked_add(size * 2) {
            Some(next) => next,
            None => break,
        };
    }
    let (w, h) = ext.unwrap_or((1024, 768));
    let right = org.0.saturating_add(w.saturating_abs().max(1));
    let bottom = org.1.saturating_add(h.saturating_abs().max(1));
    let mut head: Vec<u8> = vec![0xd7, 0xcd, 0xc6, 0x9a, 0, 0];
    for v in [org.0, org.1, right, bottom] {
        head.extend_from_slice(&v.to_le_bytes());
    }
    head.extend_from_slice(&1440u16.to_le_bytes());
    head.extend_from_slice(&[0; 4]);
    let check = head.chunks(2).fold(0u16, |acc, c| acc ^ u16::from_le_bytes([c[0], c[1]]));
    head.extend_from_slice(&check.to_le_bytes());
    head.extend_from_slice(d);
    head
}

/// Octeții gata de dat lui GDI+; eroare pentru orice alt format.
fn prepare(data: Vec<u8>) -> Result<Vec<u8>, String> {
    let data = if data.starts_with(&[0x1f, 0x8b]) { gunzip(&data)? } else { data };
    if is_emf(&data) || is_placeable(&data) {
        Ok(data)
    } else if is_bare_wmf(&data) {
        Ok(add_placeable_header(&data))
    } else {
        Err("Fișierul nu este o imagine EMF sau WMF.".into())
    }
}

/// Mărimea PNG-ului: lățimea cerută, raportul imaginii, în limitele de memorie.
fn target_size(w: f32, h: f32, max_width: u32) -> Result<(u32, u32), String> {
    if !(w.is_finite() && h.is_finite()) || w <= 0.0 || h <= 0.0 {
        return Err("Imaginea nu are o mărime validă.".into());
    }
    let ratio = f64::from(h) / f64::from(w);
    let mut width = f64::from(max_width.clamp(1, MAX_SIDE));
    let mut height = width * ratio;
    if height > f64::from(MAX_SIDE) {
        width *= f64::from(MAX_SIDE) / height;
        height = f64::from(MAX_SIDE);
    }
    let pixels = width * height;
    if pixels > MAX_PIXELS as f64 {
        let k = (MAX_PIXELS as f64 / pixels).sqrt();
        width *= k;
        height *= k;
    }
    Ok((width.floor().max(1.0) as u32, height.floor().max(1.0) as u32))
}

#[cfg(windows)]
mod gdi {
    use std::ffi::c_void;
    use std::os::windows::ffi::OsStrExt;
    use std::ptr::{null, null_mut};

    #[repr(C)]
    struct StartupInput {
        version: u32,
        debug_callback: *const c_void,
        suppress_background_thread: i32,
        suppress_external_codecs: i32,
    }

    #[repr(C)]
    struct Guid(u32, u16, u16, [u8; 8]);

    const PNG_ENCODER: Guid = Guid(0x557c_f406, 0x1a04, 0x11d3, [0x9a, 0x73, 0x00, 0x00, 0xf8, 0x1e, 0xf3, 0x2e]);
    const PIXEL_FORMAT_32BPP_ARGB: i32 = 0x0026_200A;

    #[link(name = "gdiplus")]
    extern "system" {
        fn GdiplusStartup(token: *mut usize, input: *const StartupInput, output: *mut c_void) -> i32;
        fn GdiplusShutdown(token: usize);
        fn GdipLoadImageFromFile(path: *const u16, image: *mut *mut c_void) -> i32;
        fn GdipGetImageDimension(image: *mut c_void, width: *mut f32, height: *mut f32) -> i32;
        fn GdipCreateBitmapFromScan0(w: i32, h: i32, stride: i32, format: i32, scan0: *mut u8, bitmap: *mut *mut c_void) -> i32;
        fn GdipGetImageGraphicsContext(image: *mut c_void, graphics: *mut *mut c_void) -> i32;
        fn GdipGraphicsClear(graphics: *mut c_void, argb: u32) -> i32;
        fn GdipSetSmoothingMode(graphics: *mut c_void, mode: i32) -> i32;
        fn GdipSetTextRenderingHint(graphics: *mut c_void, hint: i32) -> i32;
        fn GdipSetInterpolationMode(graphics: *mut c_void, mode: i32) -> i32;
        fn GdipDrawImageRectI(graphics: *mut c_void, image: *mut c_void, x: i32, y: i32, w: i32, h: i32) -> i32;
        fn GdipSaveImageToFile(image: *mut c_void, path: *const u16, encoder: *const Guid, params: *const c_void) -> i32;
        fn GdipDeleteGraphics(graphics: *mut c_void) -> i32;
        fn GdipDisposeImage(image: *mut c_void) -> i32;
    }

    fn wide(path: &std::path::Path) -> Vec<u16> {
        path.as_os_str().encode_wide().chain(Some(0)).collect()
    }

    fn check(status: i32) -> Result<(), String> {
        if status == 0 {
            Ok(())
        } else {
            Err(format!("Imaginea nu a putut fi desenată (GDI+ {status})."))
        }
    }

    pub fn render(
        input: &std::path::Path,
        output: &std::path::Path,
        size: impl FnOnce(f32, f32) -> Result<(u32, u32), String>,
    ) -> Result<(u32, u32), String> {
        unsafe {
            let mut token = 0usize;
            let startup = StartupInput {
                version: 1,
                debug_callback: null(),
                suppress_background_thread: 0,
                suppress_external_codecs: 0,
            };
            check(GdiplusStartup(&mut token, &startup, null_mut()))?;
            let (mut image, mut bitmap, mut graphics) = (null_mut(), null_mut(), null_mut());
            let result = (|| {
                check(GdipLoadImageFromFile(wide(input).as_ptr(), &mut image))?;
                let (mut w, mut h) = (0f32, 0f32);
                check(GdipGetImageDimension(image, &mut w, &mut h))?;
                let (width, height) = size(w, h)?;
                check(GdipCreateBitmapFromScan0(width as i32, height as i32, 0, PIXEL_FORMAT_32BPP_ARGB, null_mut(), &mut bitmap))?;
                check(GdipGetImageGraphicsContext(bitmap, &mut graphics))?;
                check(GdipGraphicsClear(graphics, 0))?;
                // Netezire și text antialias; dacă un mod nu e primit, desenul rămâne valid.
                GdipSetSmoothingMode(graphics, 4);
                GdipSetTextRenderingHint(graphics, 4);
                GdipSetInterpolationMode(graphics, 7);
                check(GdipDrawImageRectI(graphics, image, 0, 0, width as i32, height as i32))?;
                check(GdipSaveImageToFile(bitmap, wide(output).as_ptr(), &PNG_ENCODER, null()))?;
                Ok((width, height))
            })();
            if !graphics.is_null() {
                GdipDeleteGraphics(graphics);
            }
            if !bitmap.is_null() {
                GdipDisposeImage(bitmap);
            }
            if !image.is_null() {
                GdipDisposeImage(image);
            }
            GdiplusShutdown(token);
            result
        }
    }
}

pub fn render(input: &str, output: &str, max_width: u32) -> Result<MetafileResult, String> {
    let meta = std::fs::metadata(input).map_err(|e| format!("Nu am putut citi imaginea: {e}"))?;
    if meta.len() > MAX_INPUT as u64 {
        return Err("Imaginea este prea mare.".into());
    }
    let data = prepare(std::fs::read(input).map_err(|e| format!("Nu am putut citi imaginea: {e}"))?)?;
    draw(&data, output, max_width)
}

#[cfg(windows)]
fn draw(data: &[u8], output: &str, max_width: u32) -> Result<MetafileResult, String> {
    // GDI+ citește dintr-un fișier: cel pregătit stă lângă ieșire și dispare la final.
    let temp = std::path::PathBuf::from(format!("{output}.src"));
    std::fs::write(&temp, data).map_err(|e| format!("Nu am putut scrie fișierul temporar: {e}"))?;
    let drawn = gdi::render(&temp, std::path::Path::new(output), |w, h| target_size(w, h, max_width));
    let _ = std::fs::remove_file(&temp);
    drawn.map(|(width, height)| MetafileResult { width, height })
}

#[cfg(not(windows))]
fn draw(_data: &[u8], _output: &str, _max_width: u32) -> Result<MetafileResult, String> {
    Err("Imaginile EMF și WMF se pot desena doar în Windows.".into())
}

#[cfg(test)]
mod tests {
    use super::*;

    /// WMF fără antet: fereastră 200 × 100 și un dreptunghi.
    fn bare_wmf() -> Vec<u8> {
        let mut records: Vec<u8> = Vec::new();
        let mut record = |function: u16, params: &[i16]| {
            records.extend_from_slice(&(3 + params.len() as u32).to_le_bytes());
            records.extend_from_slice(&function.to_le_bytes());
            for p in params {
                records.extend_from_slice(&p.to_le_bytes());
            }
        };
        record(0x020B, &[0, 0]);
        record(0x020C, &[100, 200]);
        record(0x041B, &[90, 190, 10, 10]);
        record(0, &[]);
        let mut out: Vec<u8> = Vec::new();
        for w in [1u16, 9, 0x0300] {
            out.extend_from_slice(&w.to_le_bytes());
        }
        out.extend_from_slice(&((18 + records.len()) as u32 / 2).to_le_bytes());
        out.extend_from_slice(&[0, 0]);
        out.extend_from_slice(&8u32.to_le_bytes());
        out.extend_from_slice(&[0, 0]);
        out.extend(records);
        out
    }

    fn temp(name: &str) -> String {
        std::env::temp_dir().join(format!("pf-metafile-{}-{name}", std::process::id())).to_string_lossy().into_owned()
    }

    #[test]
    fn size_keeps_ratio_and_limits() {
        assert_eq!(target_size(200.0, 100.0, 800).unwrap(), (800, 400));
        assert_eq!(target_size(10.0, 1000.0, 800).unwrap(), (40, 4096));
        let (w, h) = target_size(100.0, 100.0, 100_000).unwrap();
        assert!(u64::from(w) * u64::from(h) <= MAX_PIXELS);
        assert!(target_size(0.0, 10.0, 100).is_err());
    }

    #[cfg(windows)]
    #[test]
    fn draws_wmf_with_and_without_header() {
        for (name, data) in [("bare", bare_wmf()), ("placeable", add_placeable_header(&bare_wmf()))] {
            let (input, output) = (temp(&format!("{name}.wmf")), temp(&format!("{name}.png")));
            std::fs::write(&input, data).unwrap();
            let res = render(&input, &output, 400).unwrap();
            assert_eq!(res.width, 400, "{name}");
            let png = image::open(&output).unwrap().to_rgba8();
            assert_eq!(png.get_pixel(0, 0)[3], 0, "fundal transparent");
            assert!(png.pixels().any(|p| p[3] > 0), "desen vizibil");
            let _ = std::fs::remove_file(&input);
            let _ = std::fs::remove_file(&output);
        }
    }

    #[test]
    fn rejects_broken_input_cleanly() {
        let (input, output) = (temp("bad.emf"), temp("bad.png"));
        std::fs::write(&input, [1u8, 2, 3, 4, 5]).unwrap();
        assert!(render(&input, &output, 100).is_err());
        std::fs::write(&input, [0x1f, 0x8b, 8, 0, 0, 0, 0, 0, 0, 0, 1, 2, 3, 4, 5, 6, 7, 8]).unwrap();
        assert!(render(&input, &output, 100).is_err());
        let _ = std::fs::remove_file(&input);
    }
}
