//! Oxi GDI Renderer: Render .docx layout using Windows GDI for pixel-accurate comparison with Word.
//!
//! Usage: oxi-gdi-renderer input.docx output_prefix
//!   Produces: output_prefix_p1.png, output_prefix_p2.png, ...

use std::path::Path;

/// 2026-09-25: hard commit-charge cap for this process (default 4 GiB;
/// `OXI_MEM_CAP_MB` overrides, 0 disables). A layout loop that stops making
/// progress otherwise grows until Windows' auto-managed pagefile is exhausted
/// and the machine hard-resets (three unclean reboots 2026-09-24/25 from a
/// renderer at 24-46 GB). Under the cap the allocation fails, Rust aborts with
/// "memory allocation of N bytes failed", and the caller sees an error row.
#[cfg(windows)]
fn install_memory_cap() {
    use windows::Win32::System::JobObjects::*;
    use windows::Win32::System::Threading::GetCurrentProcess;
    let cap_mb: u64 = std::env::var("OXI_MEM_CAP_MB")
        .ok()
        .and_then(|v| v.parse().ok())
        .unwrap_or(4096);
    if cap_mb == 0 {
        return;
    }
    unsafe {
        let Ok(job) = CreateJobObjectW(None, windows::core::PCWSTR::null()) else {
            return;
        };
        let mut info = JOBOBJECT_EXTENDED_LIMIT_INFORMATION::default();
        info.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_PROCESS_MEMORY | JOB_OBJECT_LIMIT_JOB_MEMORY;
        let bytes = (cap_mb as usize).saturating_mul(1024 * 1024);
        info.ProcessMemoryLimit = bytes;
        info.JobMemoryLimit = bytes;
        if SetInformationJobObject(
            job,
            JobObjectExtendedLimitInformation,
            &info as *const _ as *const core::ffi::c_void,
            std::mem::size_of::<JOBOBJECT_EXTENDED_LIMIT_INFORMATION>() as u32,
        )
        .is_err()
        {
            return;
        }
        let _ = AssignProcessToJobObject(job, GetCurrentProcess());
    }
}

#[cfg(not(windows))]
fn install_memory_cap() {}

/// Lay out one document and write its layout dump (the `--dump-layout` path).
fn layout_and_dump(docx_path: &str, dump_path: &str) {
    let data = std::fs::read(docx_path).expect("Cannot read docx file");
    let doc = oxidocs_core::parser::parse_docx(&data).expect("Cannot parse docx");
    let engine = oxidocs_core::layout::LayoutEngine::for_document(&doc);
    let engine = if std::env::var("OXI_S483_DISABLE").is_ok() {
        engine
    } else {
        engine.with_show_revisions(oxidocs_core::ir::ShowRevisions::Final)
    };
    let engine = if std::env::var("OXI_S980_DISABLE").is_ok() {
        engine
    } else {
        engine.with_show_comments(false)
    };
    let result = engine.layout(&doc);
    if std::env::var_os("OXI_LAYOUT_FINGERPRINT").is_some() {
        write_layout_fingerprint(&result, dump_path);
    } else {
        dump_layout_json(&result, dump_path);
    }
}

/// OXI_LAYOUT_FINGERPRINT: instead of the dump, write one hash per page of the
/// page's FULL layout (every element and field, `Debug` form), as
/// `{"pages":["<hex>",...]}`. tools/metrics/ssim_ab.py lays out every document
/// under A and B this way and draws only those whose fingerprints differ: the
/// dump leaves out colours, borders and shading, the fingerprint does not.
fn write_layout_fingerprint(result: &oxidocs_core::layout::LayoutResult, path: &str) {
    use std::hash::Hasher;
    struct H(std::collections::hash_map::DefaultHasher);
    impl std::fmt::Write for H {
        fn write_str(&mut self, s: &str) -> std::fmt::Result {
            self.0.write(s.as_bytes());
            Ok(())
        }
    }
    let hashes: Vec<String> = result
        .pages
        .iter()
        .map(|p| {
            let mut h = H(Default::default());
            let _ = std::fmt::write(&mut h, format_args!("{:?}", p));
            format!("\"{:016x}\"", h.0.finish())
        })
        .collect();
    std::fs::write(path, format!("{{\"pages\":[{}]}}", hashes.join(",")))
        .expect("Failed to write layout fingerprint");
}

/// `--batch=LIST`: lay out many documents in ONE process. Each line of LIST is
/// `input.docx<TAB>dump.json`. A cold start costs ~1.25s (the embedded font
/// metrics are parsed once per process, `FontMetricsRegistry::load`), against a
/// median of ~1.6s for a whole document, so per-document processes spent most
/// of a pagination gate starting up. A document that panics prints
/// `BATCH-ERR <path>` and the batch carries on; each finished one prints
/// `BATCH-OK <path>`.
fn run_batch(list_path: &str) {
    let list = std::fs::read_to_string(list_path).expect("Cannot read batch list");
    for line in list.lines() {
        let Some((docx, dump)) = line.split_once('\t') else { continue };
        let (docx, dump) = (docx.trim().to_string(), dump.trim().to_string());
        let ok = std::panic::catch_unwind(|| layout_and_dump(&docx, &dump)).is_ok();
        println!("{} {}", if ok { "BATCH-OK" } else { "BATCH-ERR" }, docx);
        use std::io::Write;
        let _ = std::io::stdout().flush();
    }
}

/// OXI_DW_CLOUD_FONTS (GDI twin, same opt-out): make the Office cloud-cache and
/// per-user font files drawable in this process (FR_PRIVATE), as the layout
/// already measures them (core font::runtime). See the DirectWrite renderer.
fn register_cloud_fonts() {
    if std::env::var_os("OXI_DW_CLOUD_FONTS_DISABLE").is_some() {
        return;
    }
    let Ok(local) = std::env::var("LOCALAPPDATA") else { return };
    let mut files: Vec<std::path::PathBuf> = Vec::new();
    let cloud = std::path::Path::new(&local).join(r"Microsoft\FontCache\4\CloudFonts");
    if let Ok(rd) = std::fs::read_dir(&cloud) {
        for fam in rd.flatten() {
            if let Ok(inner) = std::fs::read_dir(fam.path()) {
                files.extend(inner.flatten().map(|e| e.path()));
            }
        }
    }
    if let Ok(rd) = std::fs::read_dir(std::path::Path::new(&local).join(r"Microsoft\Windows\Fonts")) {
        files.extend(rd.flatten().map(|e| e.path()));
    }
    for path in files {
        let ok = path.extension().and_then(|e| e.to_str())
            .is_some_and(|e| matches!(e.to_ascii_lowercase().as_str(), "ttf" | "otf" | "ttc"));
        if !ok {
            continue;
        }
        let w: Vec<u16> = path.to_string_lossy().encode_utf16().chain(std::iter::once(0)).collect();
        unsafe {
            let _ = windows::Win32::Graphics::Gdi::AddFontResourceExW(
                windows::core::PCWSTR(w.as_ptr()),
                windows::Win32::Graphics::Gdi::FR_PRIVATE,
                None,
            );
        }
    }
}

fn main() {
    install_memory_cap();
    register_cloud_fonts();
    let args: Vec<String> = std::env::args().collect();
    if let Some(list) = args.get(1).and_then(|a| a.strip_prefix("--batch=")) {
        run_batch(list);
        return;
    }
    if args.len() < 3 {
        eprintln!("Usage: {} <input.docx> <output_prefix> [dpi] [--exclude=text,border,shading,box,image,clip] [--supersample=N]", args[0]);
        std::process::exit(1);
    }

    let docx_path = &args[1];
    let output_prefix = &args[2];
    let dpi: u32 = args.get(3).and_then(|s| s.parse().ok()).unwrap_or(150);

    // Parse --exclude flag and --supersample=N flag from any argument
    let mut exclude: Vec<String> = Vec::new();
    // 2x supersampling is the default as of 2026-04-16: CJK fonts ≤10.5pt hit the GDI
    // no-AA fallback with CLEARTYPE_QUALITY, but supersampling + Lanczos downscale
    // restores grayscale AA matching Word EMF output.
    let mut supersample: u32 = 2;
    let mut dump_layout: Option<String> = None;
    // S494 (2026-06-04): --dump-glyphs=PATH emits each rendered glyph's EXACT
    // per-char position (GetCharWidthW + character_spacing cumulative, the same
    // advances TextOutW uses), so the MuPDF render-truth tool can place glyphs
    // faithfully (with Oxi's autoSpace / char_spacing / charGrid), not fitz's
    // natural advance. Output: {pages:[{page,width,height,glyphs:[{char,x,top,
    // font_size,font_family}]}]} in pt.
    let mut dump_glyphs: Option<String> = None;
    for arg in &args[3..] {
        if let Some(list) = arg.strip_prefix("--exclude=") {
            exclude = list.split(',').map(|s| s.trim().to_lowercase()).collect();
        }
        if let Some(n) = arg.strip_prefix("--supersample=") {
            supersample = n.parse().unwrap_or(2);
        }
        if let Some(path) = arg.strip_prefix("--dump-layout=") {
            dump_layout = Some(path.to_string());
        }
        if let Some(path) = arg.strip_prefix("--dump-glyphs=") {
            dump_glyphs = Some(path.to_string());
        }
    }

    // Parse document
    let data = std::fs::read(docx_path).expect("Cannot read docx file");
    let doc = oxidocs_core::parser::parse_docx(&data).expect("Cannot parse docx");

    // Layout. S483: render in Word's "final" view (hide <w:del>, show <w:ins>)
    // to match the final/clean-view Word ground-truth PNGs. Opt-out OXI_S483_DISABLE.
    let engine = oxidocs_core::layout::LayoutEngine::for_document(&doc);
    let engine = if std::env::var("OXI_S483_DISABLE").is_ok() {
        engine
    } else {
        engine.with_show_revisions(oxidocs_core::ir::ShowRevisions::Final)
    };
    // S980 (2026-07-22, opt-out OXI_S980_DISABLE): render Word's final/clean
    // view — comment balloons hidden — like S483 hides <w:del>. The engine
    // default keeps show_comments=true for the web/WASM comment UI; the
    // Word-ground-truth renderers must match Word's PDF export, which omits the
    // comment balloon. A single comment otherwise reserves a 317.8pt balloon
    // column on EVERY body page (technical__0061c884: text width 453.5 -> 135.7,
    // wrapping everything to 3-10x lines, 14 -> 34 pages). Corpus scan: real
    // comments = 1/677 docs (golden 0, real_en 0, JP 0) -> byte-identical
    // elsewhere by construction.
    let engine = if std::env::var("OXI_S980_DISABLE").is_ok() {
        engine
    } else {
        engine.with_show_comments(false)
    };
    let result = engine.layout(&doc);

    eprintln!("Parsed {} pages, DPI={} supersample={}x", result.pages.len(), dpi, supersample);
    if !exclude.is_empty() {
        eprintln!("Excluding: {:?}", exclude);
    }

    if let Some(ref path) = dump_layout {
        dump_layout_json(&result, path);
        eprintln!("Layout dumped to {}", path);
        return;
    }

    // Render each page with GDI
    #[cfg(windows)]
    {
        render_pages_gdi(&result, output_prefix, dpi, supersample, &exclude, dump_glyphs.as_deref());
    }

    #[cfg(not(windows))]
    {
        eprintln!("GDI rendering requires Windows");
        std::process::exit(1);
    }
}

#[cfg(windows)]
/// Parse a `#RRGGBB` hex color into (r, g, b) bytes. Defaults to (0, 0, 0)
/// for malformed input — used by R-05g balloon + connector renderers.
fn parse_hex_rgb(s: &str) -> (u8, u8, u8) {
    let c = s.strip_prefix('#').unwrap_or(s);
    if c.len() != 6 {
        return (0, 0, 0);
    }
    let r = u8::from_str_radix(&c[0..2], 16).unwrap_or(0);
    let g = u8::from_str_radix(&c[2..4], 16).unwrap_or(0);
    let b = u8::from_str_radix(&c[4..6], 16).unwrap_or(0);
    (r, g, b)
}

#[cfg(windows)]
unsafe fn draw_gdi_text(dc: windows::Win32::Graphics::Gdi::HDC, indexed: bool,
    x:i32,y:i32,text:&[u16]) {
    use windows::Win32::Graphics::Gdi::*;
    if indexed {
        assert!(ExtTextOutW(dc,x,y,ETO_GLYPH_INDEX,None,windows::core::PCWSTR(text.as_ptr()),text.len() as u32,None).as_bool());
    } else { TextOutW(dc,x,y,text); }
}

#[cfg(windows)]
/// S1264: the ascent Word puts above a baseline, for the glyph-origin fix in
/// the text branch. Loaded once — the layout keeps its own copy privately.
fn font_registry() -> &'static oxidocs_core::font::FontMetricsRegistry {
    static REG: std::sync::OnceLock<oxidocs_core::font::FontMetricsRegistry> =
        std::sync::OnceLock::new();
    REG.get_or_init(oxidocs_core::font::FontMetricsRegistry::load)
}

fn render_pages_gdi(result: &oxidocs_core::layout::LayoutResult, prefix: &str, dpi: u32, supersample: u32, exclude: &[String], dump_glyphs: Option<&str>) {
    use windows::Win32::Graphics::Gdi::*;
    use windows::Win32::Foundation::*;
    use windows::core::*;

    // Supersample: render at render_dpi internally, then downscale to output dpi.
    let render_dpi = dpi * supersample.max(1);
    let scale = render_dpi as f64 / 72.0;

    // S494: per-page collected glyphs for --dump-glyphs. Each is
    // (char, x_pt, top_pt, font_size_pt, font_family, baseline_pt).
    let mut glyph_pages: Vec<(f32, f32, Vec<(char, f32, f32, f32, String, f32)>)> = Vec::new();

    for (page_idx, page) in result.pages.iter().enumerate() {
        let out_w = (page.width as f64 * dpi as f64 / 72.0).round() as u32;
        let out_h = (page.height as f64 * dpi as f64 / 72.0).round() as u32;
        let w = (page.width as f64 * scale).round() as i32;
        let h = (page.height as f64 * scale).round() as i32;
        // S494: per-page glyph buffer (only filled when dump_glyphs is set)
        let mut page_glyphs: Vec<(char, f32, f32, f32, String, f32)> = Vec::new();

        unsafe {
            // Create memory DC and bitmap
            let screen_dc = GetDC(HWND(std::ptr::null_mut()));
            let mem_dc = CreateCompatibleDC(screen_dc);
            let bitmap = CreateCompatibleBitmap(screen_dc, w, h);
            let old_bmp = SelectObject(mem_dc, bitmap);

            // Fill white background
            let white_brush = CreateSolidBrush(COLORREF(0x00FFFFFF));
            let rect = RECT { left: 0, top: 0, right: w, bottom: h };
            FillRect(mem_dc, &rect, white_brush);
            let _ = DeleteObject(white_brush);

            // Set text mode
            SetBkMode(mem_dc, TRANSPARENT);

            // Render each element (skip excluded types)
            for elem in &page.elements {
                let type_name = match &elem.content {
                    oxidocs_core::layout::LayoutContent::Text { .. } => "text",
                    oxidocs_core::layout::LayoutContent::TableBorder { .. } => "border",
                    oxidocs_core::layout::LayoutContent::CellShading { .. } => "shading",
                    oxidocs_core::layout::LayoutContent::BoxRect { .. } => "box",
                    oxidocs_core::layout::LayoutContent::AlphaRect { .. } => "box",
                    oxidocs_core::layout::LayoutContent::VectorPath { .. } => "path",
                    oxidocs_core::layout::LayoutContent::Image { .. } => "image",
                    oxidocs_core::layout::LayoutContent::ClipStart => "clip",
                    oxidocs_core::layout::LayoutContent::ClipEnd => "clip",
                    oxidocs_core::layout::LayoutContent::PresetShape { .. } => "shape",
                    // R-05a: balloon variants are layout-only stubs for now;
                    // the GDI renderer will gain real handlers in R-05g.
                    oxidocs_core::layout::LayoutContent::Balloon { .. } => "balloon",
                    oxidocs_core::layout::LayoutContent::BalloonConnector { .. } => "balloon_connector",
                    // WATERMARK (2026-07-08): drawn by the DWrite renderer
                    // (the SSIM pipeline); GDI (pagination dump / fallback)
                    // skips it — no flow impact either way.
                    oxidocs_core::layout::LayoutContent::WatermarkText { .. } => "watermark",
                };
                if exclude.iter().any(|e| e == type_name) {
                    continue;
                }

                let x = (elem.x as f64 * scale).round() as i32;
                let y = (elem.y as f64 * scale).round() as i32;
                let ew = (elem.width as f64 * scale).round() as i32;
                let eh = (elem.height as f64 * scale).round() as i32;

                match &elem.content {
                    oxidocs_core::layout::LayoutContent::Text {
                        text, font_size, font_family, bold, italic, color, underline, underline_style, strikethrough, double_strikethrough, highlight, character_spacing, text_scale, is_vertical, effects, ..
                    } => {
                        // Session 75 Phase D (2026-05-17): elem.y is LINE BOX TOP;
                        // glyph_y = LBT + text_y_off is where TextOutW/underline/
                        // strikethrough/highlight should draw to preserve pre-Phase-D
                        // pixel positions. See memory/session71_y_convention_refactor_design.md.
                        let text_y_off_px = (elem.text_y_off as f64 * scale).round() as i32;
                        let mut glyph_y = y + text_y_off_px;
                        let fs = (*font_size as f64 * scale).round() as i32;
                        // 2026-04-19: Apply horizontal text scale (OOXML w:w).
                        // CreateFontW lfWidth=0 → default aspect; positive value → specified glyph width.
                        let lf_width = if (*text_scale - 100.0).abs() > 0.01 {
                            (*font_size as f64 * (*text_scale as f64 / 100.0) * scale * 0.5).round() as i32
                        } else { 0 };
                        let family = oxidocs_core::font::render_family_name(
                            font_family.as_deref().unwrap_or("Calibri"));
                        // Create font
                        // Session 132 (2026-05-20): vertical writing — set
                        // lfEscapement = lfOrientation = -900 (tenths of CCW
                        // degrees) for 90° CW rotation. tbRlV cells flow top-
                        // to-bottom with each character rotated 90° CW. GDI
                        // takes the TextOutW origin as the rotated baseline
                        // start. For the simple case (vAlign=top, single
                        // paragraph), the layout-emitted x,y is at cell left-
                        // top; we shift x by font_size to anchor at the right
                        // edge of the first (top-most) rotated character
                        // since rotated chars extend leftward from origin.
                        // OXI_UD_KYOKASHO_ALIAS: a renamed face drawn under its current family.
                        let ud_alias = oxidocs_core::font::legacy_face_alias(family);
                        let family = ud_alias.map_or(family, |(f, _)| f);
                        let weight = if *bold || ud_alias.is_some_and(|(_, b)| b) { 700i32 } else { 400i32 };
                        let ital = if *italic { 1u32 } else { 0u32 };
                        let family_wide: Vec<u16> = family.encode_utf16().chain(std::iter::once(0)).collect();
                        // S489 (2026-06-02): Japanese vertical writing draws CJK
                        // glyphs UPRIGHT (stacked), NOT rotated 90° (S132 rotated
                        // the glyphs sideways — wrong for CJK; Word keeps them
                        // upright). Upright font (no escapement) + per-char
                        // TextOutW below. Legacy rotation via OXI_S489_ROTATE_LEGACY.
                        let s489_upright = *is_vertical
                            && std::env::var("OXI_S489_ROTATE_LEGACY").is_err();
                        let (escapement, orientation) = if *is_vertical && !s489_upright {
                            (-900i32, -900i32)
                        } else {
                            (0i32, 0i32)
                        };
                        let font = CreateFontW(
                            -fs, lf_width, escapement, orientation, weight,
                            ital, 0, 0,
                            1, // DEFAULT_CHARSET
                            0, 0,
                            5, // CLEARTYPE_QUALITY — matches Word GDI rendering
                            0,
                            PCWSTR(family_wide.as_ptr()),
                        );
                        let old_font = SelectObject(mem_dc, font);

                        // S1264 (2026-08-31, opt-out OXI_S1264_DISABLE): GDI draws top-
                        // aligned and puts the baseline at glyph_top + tmAscent, which is
                        // GDI's OWN integer ascent -- NOT the ascent Word uses. Measured
                        // against Word's PDF at 600 DPI (_pb_inktop.py) the GDI leg landed
                        // 0..9 device pixels (0 .. 1.08pt) below Word's own first ink row
                        // on 9 arms while the DWrite leg landed ON it for 7 of them, so a
                        // GDI render was never comparable to Word by the pixel and an ink
                        // probe run through it read the renderer, not the layout. Place the
                        // baseline where the layout means it (`baseline_ascent`, 69/69 arms
                        // within one 600-DPI quantum of Word) and let GDI keep its own
                        // tmAscent for the glyph_top it wants: shift the origin so the two
                        // agree. Everything hung off glyph_y downstream (highlight box,
                        // underline, strikethrough, the shadow/outline passes) follows.
                        // Vertical (S489 upright CJK) text stacks by the em, not off a
                        // baseline, so it keeps the raw origin.
                        // The unrounded baseline the layout meant (S1264), for --dump-glyphs.
                        let mut layout_baseline_pt: Option<f32> = None;
                        if !*is_vertical && (elem.baseline_offset.is_some() || std::env::var("OXI_S1264_DISABLE").is_err()) {
                            let mut tm = TEXTMETRICW::default();
                            if GetTextMetricsW(mem_dc, &mut tm).as_bool() {
                                let asc = font_registry().get(&family).baseline_ascent();
                                let baseline_pt =
                                    elem.baseline_offset.map(|b| elem.y + b)
                                        .unwrap_or(elem.y + elem.text_y_off - 1.0 + asc * *font_size);
                                glyph_y = (baseline_pt as f64 * scale).round() as i32
                                    - tm.tmAscent;
                                layout_baseline_pt = Some(baseline_pt);
                            }
                        }

                        // Parse color
                        let rgb = color.as_deref()
                            .and_then(|c| {
                                let c = c.strip_prefix('#').unwrap_or(c);
                                if c.len() == 6 {
                                    let r = u8::from_str_radix(&c[0..2], 16).ok()?;
                                    let g = u8::from_str_radix(&c[2..4], 16).ok()?;
                                    let b = u8::from_str_radix(&c[4..6], 16).ok()?;
                                    Some(COLORREF((r as u32) | ((g as u32) << 8) | ((b as u32) << 16)))
                                } else { None }
                            })
                            .unwrap_or(COLORREF(0x00000000));

                        // Draw highlight background before text
                        if let Some(ref hl) = highlight {
                            let hl_rgb = {
                                let c = hl.strip_prefix('#').unwrap_or(hl);
                                if c.len() == 6 {
                                    let r = u8::from_str_radix(&c[0..2], 16).unwrap_or(255);
                                    let g = u8::from_str_radix(&c[2..4], 16).unwrap_or(255);
                                    let b = u8::from_str_radix(&c[4..6], 16).unwrap_or(0);
                                    COLORREF((r as u32) | ((g as u32) << 8) | ((b as u32) << 16))
                                } else {
                                    COLORREF(0x0000FFFF) // default yellow
                                }
                            };
                            let hl_brush = CreateSolidBrush(hl_rgb);
                            // Phase D: highlight tracks glyph (not line box) to preserve pre-Phase-D pixels.
                            let r = RECT { left: x, top: glyph_y, right: x + ew, bottom: glyph_y + eh };
                            FillRect(mem_dc, &r, hl_brush);
                            let _ = DeleteObject(hl_brush);
                        }

                        SetTextColor(mem_dc, rgb);

                        // Apply character spacing (justify gap, explicit cs from XML)
                        let cs_px = (*character_spacing as f64 * scale).round() as i32;
                        if cs_px != 0 {
                            SetTextCharacterExtra(mem_dc, cs_px);
                        }

                        // Draw text
                        let text_wide: Vec<u16> = elem.font_glyph.map(|g|vec![g.index])
                            .unwrap_or_else(||text.encode_utf16().collect());
                        if s489_upright {
                            // S489: upright CJK vertical writing — each full-width
                            // glyph centred in the cell column [x, x+ew], stacked
                            // downward by one em (fs). Matches the DWrite renderer.
                            let cx = x + ((ew - fs) / 2).max(0);
                            let mut cy = glyph_y;
                            for ch in text.chars() {
                                if !ch.is_whitespace() {
                                    // OXI_VERT_FORMS: vertical presentation forms;
                                    // the long-vowel mark and dashes turn a quarter.
                                    if oxidocs_core::font::vertical_rotated_char(ch) {
                                        let rfont = CreateFontW(
                                            -fs, lf_width, -900, -900, weight,
                                            ital, 0, 0, 1, 0, 0, 5, 0,
                                            PCWSTR(family_wide.as_ptr()),
                                        );
                                        let prev = SelectObject(mem_dc, rfont);
                                        let cw: Vec<u16> = ch.to_string().encode_utf16().collect();
                                        TextOutW(mem_dc, cx + fs, cy, &cw);
                                        SelectObject(mem_dc, prev);
                                        let _ = DeleteObject(rfont);
                                    } else {
                                        let v = oxidocs_core::font::vertical_presentation_form(ch).unwrap_or(ch);
                                        let cw: Vec<u16> = v.to_string()
                                            .encode_utf16().collect();
                                        TextOutW(mem_dc, cx, cy, &cw);
                                    }
                                }
                                cy += fs;
                            }
                        } else {
                            // For LEGACY vertical text, anchor the rotated glyphs
                            // along the right edge of the cell (origin shifted by
                            // fs); horizontal text draws at (x, glyph_y).
                            let (x_draw, y_draw) = if *is_vertical {
                                (x + fs, glyph_y)
                            } else {
                                (x, glyph_y)
                            };
                            // S702 (2026-06-30): faithful Word character effects.
                            // off ≈ 1px at this scale; extra TextOutW passes recolour
                            // via SetTextColor, restored to `rgb` afterward.
                            let off = (scale.max(1.0)).round() as i32;
                            // S1330: zero-width format characters leave no ink.
                            if elem.font_glyph.is_none() && text.chars().all(oxidocs_core::font::is_zero_width_char)
                                && std::env::var("OXI_S1330_DISABLE").is_err()
                            {
                                continue;
                            }
                            // S1327: a no-fill run paints nothing (Word's
                            // transparent Text Fill); it already took its advance.
                            if effects.no_fill && std::env::var("OXI_S1327_DISABLE").is_err() {
                                continue;
                            }
                            if effects.shadow {
                                SetTextColor(mem_dc, COLORREF(0x00808080));
                                draw_gdi_text(mem_dc, elem.font_glyph.is_some(), x_draw + off, y_draw + off, &text_wide);
                                SetTextColor(mem_dc, rgb);
                            }
                            if effects.emboss || effects.imprint {
                                let d = if effects.emboss { off } else { -off };
                                SetTextColor(mem_dc, COLORREF(0x00606060));
                                draw_gdi_text(mem_dc, elem.font_glyph.is_some(), x_draw + d, y_draw + d, &text_wide);
                                SetTextColor(mem_dc, COLORREF(0x00C8C8C8)); // light fill
                            }
                            if effects.outline {
                                for (dx, dy) in [(-off,0),(off,0),(0,-off),(0,off),(-off,-off),(off,-off),(-off,off),(off,off)] {
                                    draw_gdi_text(mem_dc, elem.font_glyph.is_some(), x_draw + dx, y_draw + dy, &text_wide);
                                }
                                SetTextColor(mem_dc, COLORREF(0x00FFFFFF)); // white interior
                            }
                            draw_gdi_text(mem_dc, elem.font_glyph.is_some(), x_draw, y_draw, &text_wide);
                            if effects.emboss || effects.imprint || effects.outline {
                                SetTextColor(mem_dc, rgb); // restore for subsequent glyphs
                            }

                            // S494: per-char EXACT positions for --dump-glyphs.
                            // Use GetTextExtentExPointW for the cumulative RENDERED
                            // extents (lpndx[i] = x after UTF-16 unit i) — this captures
                            // GDI's CJK<->half-width-digit autoSpace that TextOutW adds
                            // (GetCharWidthW does NOT report it → the prior cumsum was
                            // tight/wrong). Add cs_px per char (char-extra is separate
                            // from the text extent). Horizontal text only.
                            if dump_glyphs.is_some() && !*is_vertical && !text_wide.is_empty() {
                                let n = text_wide.len() as i32;
                                let mut dx: Vec<i32> = vec![0; text_wide.len()];
                                let mut fit: i32 = 0;
                                let mut sz = SIZE::default();
                                let ok = GetTextExtentExPointW(
                                    mem_dc, PCWSTR(text_wide.as_ptr()), n, i32::MAX,
                                    Some(&mut fit), Some(dx.as_mut_ptr()), &mut sz).as_bool();
                                // The baseline the glyphs sit on: S1264's (unrounded), else
                                // glyph_y + the SELECTED face's tmAscent. A face GDI cannot
                                // resolve (e.g. Open Sans held only in Word's cloud-font
                                // cache) is drawn in a substitute whose ascent differs from
                                // the layout face's, so top + winAscent(layout face)
                                // misreads the line (policies__0098c921: +2.14).
                                let mut tm = TEXTMETRICW::default();
                                let base_pt = if let Some(b) = layout_baseline_pt {
                                    b
                                } else if GetTextMetricsW(mem_dc, &mut tm).as_bool() {
                                    ((glyph_y + tm.tmAscent) as f64 / scale) as f32
                                } else {
                                    f32::NAN
                                };
                                if ok {
                                    // map chars -> UTF-16 index; left edge of char =
                                    // x_draw + dx[u16_idx-1] + cs_px*(char_index)
                                    let mut u16i: usize = 0;
                                    for (ci, ch) in text.chars().enumerate() {
                                        let left_extent = if u16i == 0 { 0 } else { dx[u16i - 1] };
                                        // S1647 (2026-10-02): GetTextExtentExPointW already counts the
                                        // SetTextCharacterExtra spacing, so adding cs_px per glyph
                                        // doubled it in the dump (09422f63 «危険»: 険 dumped at
                                        // 101.5 while TextOutW drew it at 80.9 = Word's 81.0).
                                        let _ = ci;
                                        let cx = x_draw as f64 + left_extent as f64;
                                        if !ch.is_whitespace() {
                                            page_glyphs.push((
                                                ch,
                                                (cx / scale) as f32,
                                                (glyph_y as f64 / scale) as f32,
                                                *font_size,
                                                family.to_string(),
                                                base_pt,
                                            ));
                                        }
                                        u16i += ch.len_utf16();
                                    }
                                }
                            }
                        }

                        // Reset character extra
                        if cs_px != 0 {
                            SetTextCharacterExtra(mem_dc, 0);
                        }

                        // Underline: use OTM metrics for correct positioning
                        if *underline {
                            let mut tm = TEXTMETRICW::default();
                            GetTextMetricsW(mem_dc, &mut tm);
                            let ascent = tm.tmAscent;
                            // OTM underline metrics (font-specific)
                            let (ul_offset, ul_size) = {
                                let mut otm_buf = vec![0u8; 512];
                                let got = GetOutlineTextMetricsW(mem_dc, 512,
                                    Some(otm_buf.as_mut_ptr() as *mut OUTLINETEXTMETRICW));
                                if got > 0 {
                                    let otm = &*(otm_buf.as_ptr() as *const OUTLINETEXTMETRICW);
                                    (otm.otmsUnderscorePosition.abs(), otm.otmsUnderscoreSize.max(1) as i32)
                                } else {
                                    (3_i32, 1_i32) // fallback
                                }
                            };
                            let pen = CreatePen(PS_SOLID, ul_size, rgb);
                            let old_pen = SelectObject(mem_dc, pen);
                            let is_double = underline_style.as_deref() == Some("double");
                            if is_double {
                                let ul_y1 = glyph_y + ascent + ul_offset;
                                let ul_y2 = ul_y1 + ul_size + 2;
                                MoveToEx(mem_dc, x, ul_y1, None);
                                LineTo(mem_dc, x + ew, ul_y1);
                                MoveToEx(mem_dc, x, ul_y2, None);
                                LineTo(mem_dc, x + ew, ul_y2);
                            } else {
                                let ul_y = glyph_y + ascent + ul_offset;
                                MoveToEx(mem_dc, x, ul_y, None);
                                LineTo(mem_dc, x + ew, ul_y);
                            }
                            SelectObject(mem_dc, old_pen);
                            let _ = DeleteObject(pen);
                        }

                        if *strikethrough || *double_strikethrough {
                            let mut tm = TEXTMETRICW::default();
                            GetTextMetricsW(mem_dc, &mut tm);
                            let st_y = glyph_y + tm.tmAscent / 2;
                            let st_pen = CreatePen(PS_SOLID, 1, rgb);
                            let old_pen = SelectObject(mem_dc, st_pen);
                            if *double_strikethrough {
                                // R66: two parallel lines around the single-strike y.
                                // Gap is 0.18 × fs (supersampled px) — larger than the
                                // DWrite 0.08 because GDI here renders in a supersampled
                                // DC then downsamples, halving the visual separation.
                                let gap = ((fs as f64 * 0.18).round() as i32).max(3);
                                let st_y1 = st_y - gap / 2;
                                let st_y2 = st_y1 + gap;
                                MoveToEx(mem_dc, x, st_y1, None);
                                LineTo(mem_dc, x + ew, st_y1);
                                MoveToEx(mem_dc, x, st_y2, None);
                                LineTo(mem_dc, x + ew, st_y2);
                            } else {
                                MoveToEx(mem_dc, x, st_y, None);
                                LineTo(mem_dc, x + ew, st_y);
                            }
                            SelectObject(mem_dc, old_pen);
                            let _ = DeleteObject(st_pen);
                        }

                        SelectObject(mem_dc, old_font);
                        let _ = DeleteObject(font);
                    }

                    oxidocs_core::layout::LayoutContent::TableBorder { x1, y1, x2, y2, color, width, style } => {
                        let bw = (*width as f64 * scale).max(1.0) as i32;
                        let rgb = color.as_deref()
                            .and_then(|c| {
                                let c = c.strip_prefix('#').unwrap_or(c);
                                if c.len() == 6 {
                                    let r = u8::from_str_radix(&c[0..2], 16).ok()?;
                                    let g = u8::from_str_radix(&c[2..4], 16).ok()?;
                                    let b = u8::from_str_radix(&c[4..6], 16).ok()?;
                                    Some(COLORREF((r as u32) | ((g as u32) << 8) | ((b as u32) << 16)))
                                } else { None }
                            })
                            .unwrap_or(COLORREF(0x00000000));

                        // S480: map OOXML border art style -> GDI cosmetic dash pen.
                        // (Cosmetic PS_DASH/PS_DOT draw at 1px width; GDI is the
                        // pagination/fallback path, not the SSIM gate, so the dash
                        // appearance is approximate. OXI_S480_DISABLE -> solid.)
                        let pen_style = if std::env::var("OXI_S480_DISABLE").is_ok() {
                            PS_SOLID
                        } else {
                            // S480: only the heavy "Stroked" art borders (see DWrite
                            // s480_dash_style); thin line-style borders stay solid.
                            match style.as_deref() {
                                Some("dashDotStroked") => PS_DASHDOT,
                                Some("dashDotDotStroked") => PS_DASHDOTDOT,
                                _ => PS_SOLID,
                            }
                        };
                        // Cosmetic dashed pens require width 1; geometric solid keeps bw.
                        let pen = if pen_style == PS_SOLID {
                            CreatePen(PS_SOLID, bw, rgb)
                        } else {
                            CreatePen(pen_style, 1, rgb)
                        };
                        let old_pen = SelectObject(mem_dc, pen);
                        let bx1 = (*x1 as f64 * scale) as i32;
                        // OXI_RULE_BELOW (same as the DWrite renderer): a horizontal
                        // rule is the band [y, y + width] below its boundary.
                        let rb = if std::env::var_os("OXI_RULE_BELOW_DISABLE").is_none() && (*y1 - *y2).abs() < 0.01 { *width / 2.0 } else { 0.0 };
                        let by1 = ((*y1 + rb) as f64 * scale) as i32;
                        let bx2 = (*x2 as f64 * scale) as i32;
                        let by2 = ((*y2 + rb) as f64 * scale) as i32;
                        MoveToEx(mem_dc, bx1, by1, None);
                        LineTo(mem_dc, bx2, by2);
                        SelectObject(mem_dc, old_pen);
                        let _ = DeleteObject(pen);
                    }

                    oxidocs_core::layout::LayoutContent::CellShading { color: shade_color } => {
                        let rgb = {
                            let c = shade_color.strip_prefix('#').unwrap_or(shade_color);
                            if c.len() == 6 {
                                let r = u8::from_str_radix(&c[0..2], 16).unwrap_or(240);
                                let g = u8::from_str_radix(&c[2..4], 16).unwrap_or(240);
                                let b = u8::from_str_radix(&c[4..6], 16).unwrap_or(240);
                                COLORREF((r as u32) | ((g as u32) << 8) | ((b as u32) << 16))
                            } else {
                                COLORREF(0x00F0F0F0)
                            }
                        };
                        let brush = CreateSolidBrush(rgb);
                        let r = RECT { left: x, top: y, right: x + ew, bottom: y + eh };
                        FillRect(mem_dc, &r, brush);
                        let _ = DeleteObject(brush);
                    }

                    // OXI_TXBX_FILL_ALPHA: GDI has no translucent fill here; the colour is
                    // blended with what the box covers, pixel by pixel.
                    oxidocs_core::layout::LayoutContent::AlphaRect { fill, alpha } => {
                        let c = fill.strip_prefix('#').unwrap_or(fill);
                        if c.len() == 6 {
                            let ch = |i: usize| u8::from_str_radix(&c[i..i + 2], 16).unwrap_or(255) as f32;
                            let (fr, fg, fb) = (ch(0), ch(2), ch(4));
                            let a = alpha.clamp(0.0, 1.0);
                            for py in y..(y + eh) {
                                for px in x..(x + ew) {
                                    let old = GetPixel(mem_dc, px, py).0;
                                    if old == 0xFFFFFFFF { continue; }
                                    let mix = |o: u32, f: f32| ((o as f32) * (1.0 - a) + f * a).round() as u32;
                                    let nr = mix(old & 0xFF, fr);
                                    let ng = mix((old >> 8) & 0xFF, fg);
                                    let nb = mix((old >> 16) & 0xFF, fb);
                                    SetPixel(mem_dc, px, py, COLORREF(nr | (ng << 8) | (nb << 16)));
                                }
                            }
                        }
                    }

                    oxidocs_core::layout::LayoutContent::VectorPath { ref segs, ref fill, ref stroke_color, stroke_width } => {
                        // S1120: custGeom outline (hmrc crown). Segments are
                        // normalized 0..1 over the element box; scale by (ew, eh)
                        // and offset by (x, y). GDI path + winding fill.
                        use oxidocs_core::ir::PathSeg;
                        let hex = |h: &str| -> Option<u32> {
                            let c = h.strip_prefix('#').unwrap_or(h);
                            if c.len() == 6 {
                                let r = u8::from_str_radix(&c[0..2], 16).ok()?;
                                let g = u8::from_str_radix(&c[2..4], 16).ok()?;
                                let b = u8::from_str_radix(&c[4..6], 16).ok()?;
                                Some((r as u32) | ((g as u32) << 8) | ((b as u32) << 16))
                            } else {
                                None
                            }
                        };
                        let px = |nx: f32| -> i32 { x + (nx * ew as f32).round() as i32 };
                        let py = |ny: f32| -> i32 { y + (ny * eh as f32).round() as i32 };
                        SetPolyFillMode(mem_dc, WINDING);
                        let _ = BeginPath(mem_dc);
                        let mut started = false;
                        for seg in segs {
                            match *seg {
                                PathSeg::M(nx, ny) => {
                                    let _ = MoveToEx(mem_dc, px(nx), py(ny), None);
                                    started = true;
                                }
                                PathSeg::L(nx, ny) => {
                                    if started { let _ = LineTo(mem_dc, px(nx), py(ny)); }
                                }
                                PathSeg::C(x1, y1, x2, y2, nx, ny) => {
                                    if started {
                                        let pts = [
                                            windows::Win32::Foundation::POINT { x: px(x1), y: py(y1) },
                                            windows::Win32::Foundation::POINT { x: px(x2), y: py(y2) },
                                            windows::Win32::Foundation::POINT { x: px(nx), y: py(ny) },
                                        ];
                                        let _ = PolyBezierTo(mem_dc, &pts);
                                    }
                                }
                                PathSeg::Z => { let _ = CloseFigure(mem_dc); }
                            }
                        }
                        let _ = EndPath(mem_dc);
                        let fill_brush = fill.as_deref().and_then(hex).map(|c| CreateSolidBrush(COLORREF(c)));
                        let pen = stroke_color.as_deref().and_then(hex)
                            .map(|c| CreatePen(PS_SOLID, ((*stroke_width) as f64 * scale).max(1.0) as i32, COLORREF(c)));
                        let ob = fill_brush.map(|b| SelectObject(mem_dc, b));
                        let op = pen.map(|p| SelectObject(mem_dc, p));
                        match (fill_brush.is_some(), pen.is_some()) {
                            (true, true) => { let _ = StrokeAndFillPath(mem_dc); }
                            (true, false) => { let _ = FillPath(mem_dc); }
                            (false, true) => { let _ = StrokePath(mem_dc); }
                            (false, false) => { let _ = AbortPath(mem_dc); }
                        }
                        if let Some(o) = ob { SelectObject(mem_dc, o); }
                        if let Some(o) = op { SelectObject(mem_dc, o); }
                        if let Some(b) = fill_brush { let _ = DeleteObject(b); }
                        if let Some(p) = pen { let _ = DeleteObject(p); }
                    }
                    oxidocs_core::layout::LayoutContent::BoxRect { fill, stroke_color, stroke_width, corner_radius } => {
                        // Word optimizes out BoxRect with white fill and no border — they
                        // paint white-over-white and are visually indistinguishable from
                        // the page background. Oxi's naive paint obscures text beneath.
                        // COM-confirmed on b35_tokumei_08_01 p1 textbox (白fill + noFill枠).
                        let is_invisible_white = match fill.as_deref() {
                            Some(f) => {
                                let c = f.strip_prefix('#').unwrap_or(f);
                                c.eq_ignore_ascii_case("ffffff") || c.eq_ignore_ascii_case("fff")
                            }
                            None => false,
                        } && stroke_color.is_none();
                        if is_invisible_white {
                            continue;
                        }
                        let cr = (*corner_radius as f64 * scale) as i32;
                        // Create fill brush
                        let fill_brush = if let Some(ref fill_hex) = fill {
                            let c = fill_hex.strip_prefix('#').unwrap_or(fill_hex);
                            if c.len() == 6 {
                                let r = u8::from_str_radix(&c[0..2], 16).unwrap_or(255);
                                let g = u8::from_str_radix(&c[2..4], 16).unwrap_or(255);
                                let b = u8::from_str_radix(&c[4..6], 16).unwrap_or(255);
                                Some(CreateSolidBrush(COLORREF((r as u32) | ((g as u32) << 8) | ((b as u32) << 16))))
                            } else { None }
                        } else { None };
                        // Create stroke pen
                        let stroke_pen = if let Some(ref sc) = stroke_color {
                            let c = sc.strip_prefix('#').unwrap_or(sc);
                            if c.len() == 6 {
                                let r = u8::from_str_radix(&c[0..2], 16).unwrap_or(0);
                                let g = u8::from_str_radix(&c[2..4], 16).unwrap_or(0);
                                let b = u8::from_str_radix(&c[4..6], 16).unwrap_or(0);
                                let sw = (*stroke_width as f64 * scale).max(1.0) as i32;
                                Some(CreatePen(PS_SOLID, sw, COLORREF((r as u32) | ((g as u32) << 8) | ((b as u32) << 16))))
                            } else { None }
                        } else { None };
                        // Select brush and pen
                        let old_brush = fill_brush.map(|b| SelectObject(mem_dc, b));
                        let no_brush = if fill_brush.is_none() { Some(SelectObject(mem_dc, GetStockObject(NULL_BRUSH))) } else { None };
                        let old_pen = stroke_pen.map(|p| SelectObject(mem_dc, p));
                        let no_pen = if stroke_pen.is_none() { Some(SelectObject(mem_dc, GetStockObject(NULL_PEN))) } else { None };
                        // Draw rounded or regular rectangle
                        if cr > 0 {
                            RoundRect(mem_dc, x, y, x + ew, y + eh, cr * 2, cr * 2);
                        } else {
                            Rectangle(mem_dc, x, y, x + ew, y + eh);
                        }
                        // Cleanup
                        if let Some(ob) = old_brush { SelectObject(mem_dc, ob); }
                        if let Some(nb) = no_brush { SelectObject(mem_dc, nb); }
                        if let Some(op) = old_pen { SelectObject(mem_dc, op); }
                        if let Some(np) = no_pen { SelectObject(mem_dc, np); }
                        if let Some(ref _f) = fill_brush { /* DeleteObject handled by HGDIOBJ drop */ }
                        if let Some(ref _s) = stroke_pen { /* DeleteObject handled by HGDIOBJ drop */ }
                    }

                    oxidocs_core::layout::LayoutContent::ClipStart => {
                        SaveDC(mem_dc);
                        let rgn = CreateRectRgn(x, y, x + ew, y + eh);
                        SelectClipRgn(mem_dc, rgn);
                        let _ = DeleteObject(rgn);
                    }
                    oxidocs_core::layout::LayoutContent::ClipEnd => {
                        RestoreDC(mem_dc, -1);
                    }
                    oxidocs_core::layout::LayoutContent::Image { ref data, ref crop, rotation, .. } => {
                        if !data.is_empty() {
                            // EMF/WMF: the `image` crate cannot decode a metafile, so
                            // `load_from_memory` just returns Err and the whole branch is
                            // skipped — the box is reserved and painted NOTHING. Measured
                            // on reference__0042471c p7: the 737x309px chart area came out
                            // with luminance range (255,255) and ZERO non-white pixels,
                            // while Word draws the chart's axis labels, legend and stats
                            // box in there (22 "lines" per page in the PDF text stream).
                            // GDI can play it directly. Corpus: EMF 28 docs, WMF 20.
                            // Opt-out OXI_EMF_DISABLE.
                            let is_emf = data.len() > 44
                                && data[40..44] == [0x20, 0x45, 0x4D, 0x46]; // " EMF"
                            // WMF: convert to EMF and play through the same path.
                            // A placeable header (D7 CD C6 9A) is not part of the
                            // metafile proper and must be stripped first. Corpus:
                            // 20 docs incl. golden 3a4f/model/tokyoshugyo.
                            let wmf_body: Option<&[u8]> = if data.len() > 22
                                && data[0..4] == [0xD7, 0xCD, 0xC6, 0x9A]
                            {
                                Some(&data[22..])
                            } else if data.len() > 18
                                && (data[0] == 1 || data[0] == 2)
                                && data[1] == 0
                                && data[2] == 9
                                && data[3] == 0
                            {
                                Some(&data[..])
                            } else {
                                None
                            };
                            if let Some(body) = wmf_body {
                                if std::env::var("OXI_EMF_DISABLE").is_err() {
                                    let hemf = windows::Win32::System::DataExchange::SetWinMetaFileBits(
                                        body, HDC::default(), None);
                                    if !hemf.is_invalid() {
                                        let rc = RECT { left: x, top: y, right: x + ew, bottom: y + eh };
                                        let _ = PlayEnhMetaFile(mem_dc, hemf, &rc);
                                        let _ = DeleteEnhMetaFile(hemf);
                                    }
                                }
                            }
                            if is_emf && std::env::var("OXI_EMF_DISABLE").is_err() {
                                let hemf = SetEnhMetaFileBits(data);
                                if !hemf.is_invalid() {
                                    let rc = RECT {
                                        left: x,
                                        top: y,
                                        right: x + ew,
                                        bottom: y + eh,
                                    };
                                    let _ = PlayEnhMetaFile(mem_dc, hemf, &rc);
                                    let _ = DeleteEnhMetaFile(hemf);
                                }
                            }
                            // Decode image and draw via GDI StretchDIBits
                            if let Ok(img) = image::load_from_memory(data) {
                                // S775: a:srcRect — crop the source (percent
                                // insets); the remainder stretches to the dest.
                                let img = match *crop {
                                    Some((t, r, b, l)) if (t > 0.0 || r > 0.0 || b > 0.0 || l > 0.0)
                            && std::env::var("OXI_S775_DISABLE").is_err() => {
                                        let (pw, ph) = (img.width(), img.height());
                                        let x0 = (pw as f32 * l / 100.0).round().max(0.0) as u32;
                                        let y0 = (ph as f32 * t / 100.0).round().max(0.0) as u32;
                                        let cw = (pw as f32 * (100.0 - l - r) / 100.0).round().max(1.0) as u32;
                                        let ch = (ph as f32 * (100.0 - t - b) / 100.0).round().max(1.0) as u32;
                                        if x0.saturating_add(cw) <= pw && y0.saturating_add(ch) <= ph {
                                            img.crop_imm(x0, y0, cw, ch)
                                        } else { img }
                                    }
                                    _ => img,
                                };
                                // OXI_PICTURE_ROTATION: a quarter or half turn rotates the pixels; the element
                                // box is already the turned one. Other angles draw unturned.
                                let turn_deg = rotation.rem_euclid(360.0).round() as i32;
                                // A quarter turn whose box still has the image's own aspect is an anchored
                                // picture's unturned box: turn the drawing about the centre instead.
                                let box_unturned = (turn_deg == 90 || turn_deg == 270) && {
                                    let (iw, ih) = (img.width() as f32, img.height() as f32);
                                    let ba = ew as f32 / (eh as f32).max(1e-3);
                                    (ba - iw / ih.max(1.0)).abs() < (ba - ih / iw.max(1.0)).abs()
                                };
                                let img = match turn_deg {
                                    90 if !box_unturned => img.rotate90(),
                                    180 => img.rotate180(),
                                    270 if !box_unturned => img.rotate270(),
                                    _ => img,
                                };
                                let rgba = img.to_rgba8();
                                let (pw, ph) = rgba.dimensions();
                                // Create DIB and draw
                                let mut bmi = BITMAPINFO {
                                    bmiHeader: BITMAPINFOHEADER {
                                        biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
                                        biWidth: pw as i32,
                                        biHeight: -(ph as i32), // top-down
                                        biPlanes: 1,
                                        biBitCount: 32,
                                        biCompression: 0,
                                        ..Default::default()
                                    },
                                    ..Default::default()
                                };
                                // BGRA pixel data
                                let mut pixels: Vec<u8> = Vec::with_capacity((pw * ph * 4) as usize);
                                for pixel in rgba.pixels() {
                                    pixels.push(pixel[2]); // B
                                    pixels.push(pixel[1]); // G
                                    pixels.push(pixel[0]); // R
                                    pixels.push(pixel[3]); // A
                                }
                                // OXI_PICTURE_ROTATION: an angle that is not a quarter turn draws the
                                // unturned box turned about its centre (quarter turns were done on the pixels).
                                let turn = rotation.rem_euclid(360.0);
                                let free_turn = box_unturned || ((turn / 90.0).round() * 90.0 - turn).abs() > 0.01;
                                let old_mode = if free_turn {
                                    let mode = SetGraphicsMode(mem_dc, GM_ADVANCED);
                                    let (sin, cos) = turn.to_radians().sin_cos();
                                    let (cx, cy) = (x as f32 + ew as f32 / 2.0, y as f32 + eh as f32 / 2.0);
                                    let xf = XFORM { eM11: cos, eM12: sin, eM21: -sin, eM22: cos,
                                        eDx: cx - cx * cos + cy * sin, eDy: cy - cx * sin - cy * cos };
                                    let _ = SetWorldTransform(mem_dc, &xf);
                                    Some(mode)
                                } else { None };
                                // OXI_GDI_IMAGE_ALPHA (2026-10-30, default ON, opt-out _DISABLE): a
                                // picture with transparent pixels blends over the page. SRCCOPY
                                // copied the colour under alpha 0 — black in an RGBA PNG — so
                                // ja/reports__60bc67b6's logo and icons came out as black boxes
                                // here while the DWrite renderer (premultiplied D2D) and Word
                                // draw them on white.
                                let has_alpha = rgba.pixels().any(|p| p[3] < 255);
                                if has_alpha && std::env::var_os("OXI_GDI_IMAGE_ALPHA_DISABLE").is_none() {
                                    for px in pixels.chunks_exact_mut(4) {
                                        let a = px[3] as u16;
                                        for c in &mut px[..3] {
                                            *c = ((*c as u16 * a + 127) / 255) as u8;
                                        }
                                    }
                                    let src_dc = CreateCompatibleDC(mem_dc);
                                    let mut bits: *mut core::ffi::c_void = std::ptr::null_mut();
                                    if let Ok(dib) = CreateDIBSection(mem_dc, &bmi, DIB_RGB_COLORS, &mut bits, None, 0) {
                                        std::ptr::copy_nonoverlapping(pixels.as_ptr(), bits as *mut u8, pixels.len());
                                        let old_src = SelectObject(src_dc, dib);
                                        let blend = BLENDFUNCTION {
                                            BlendOp: AC_SRC_OVER as u8,
                                            BlendFlags: 0,
                                            SourceConstantAlpha: 255,
                                            AlphaFormat: AC_SRC_ALPHA as u8,
                                        };
                                        let _ = AlphaBlend(mem_dc, x, y, ew, eh, src_dc, 0, 0, pw as i32, ph as i32, blend);
                                        SelectObject(src_dc, old_src);
                                        let _ = DeleteObject(dib);
                                    }
                                    let _ = DeleteDC(src_dc);
                                } else {
                                    StretchDIBits(mem_dc, x, y, ew, eh,
                                        0, 0, pw as i32, ph as i32,
                                        Some(pixels.as_ptr() as *const _),
                                        &bmi, DIB_RGB_COLORS, SRCCOPY);
                                }
                                if let Some(mode) = old_mode {
                                    let _ = ModifyWorldTransform(mem_dc, None, MWT_IDENTITY);
                                    SetGraphicsMode(mem_dc, GRAPHICS_MODE(mode));
                                }
                            }
                        }
                    }
                    oxidocs_core::layout::LayoutContent::PresetShape { shape_type, stroke_color, stroke_width, .. } => {
                        // Parse stroke color once — used by all shape branches.
                        let (sr, sg, sb) = if let Some(ref sc) = stroke_color {
                            let c = sc.strip_prefix('#').unwrap_or(sc);
                            if c.len() == 6 {
                                (
                                    u8::from_str_radix(&c[0..2], 16).unwrap_or(0),
                                    u8::from_str_radix(&c[2..4], 16).unwrap_or(0),
                                    u8::from_str_radix(&c[4..6], 16).unwrap_or(0),
                                )
                            } else { (0, 0, 0) }
                        } else { (0, 0, 0) };
                        let color_ref = COLORREF((sr as u32) | ((sg as u32) << 8) | ((sb as u32) << 16));
                        let sw_px = (*stroke_width as f64 * scale).round().max(1.0) as i32;

                        match shape_type.as_str() {
                            "bracketPair" => {
                                let pen = CreatePen(PS_SOLID, sw_px, color_ref);
                                let old_pen = SelectObject(mem_dc, pen);
                                let old_brush = SelectObject(mem_dc, GetStockObject(NULL_BRUSH));
                                // OOXML bracketPair: corner radius = 8.387% of min(w,h)
                                let r = ((ew.min(eh) as f64) * 0.08387).round().max(2.0) as i32;
                                let k = 0.5522847;
                                let kr = (r as f64 * k).round() as i32;
                                // Left bracket
                                {
                                    let pts = [
                                        POINT { x: x + r, y },
                                        POINT { x: x + r - kr, y },
                                        POINT { x: x, y: y + r - kr },
                                        POINT { x: x, y: y + r },
                                        POINT { x: x, y: y + eh - r },
                                        POINT { x: x, y: y + eh - r },
                                        POINT { x: x, y: y + eh - r },
                                        POINT { x: x, y: y + eh - r + kr },
                                        POINT { x: x + r - kr, y: y + eh },
                                        POINT { x: x + r, y: y + eh },
                                    ];
                                    PolyBezier(mem_dc, &pts);
                                }
                                // Right bracket
                                {
                                    let pts = [
                                        POINT { x: x + ew - r, y },
                                        POINT { x: x + ew - r + kr, y },
                                        POINT { x: x + ew, y: y + r - kr },
                                        POINT { x: x + ew, y: y + r },
                                        POINT { x: x + ew, y: y + eh - r },
                                        POINT { x: x + ew, y: y + eh - r },
                                        POINT { x: x + ew, y: y + eh - r },
                                        POINT { x: x + ew, y: y + eh - r + kr },
                                        POINT { x: x + ew - r + kr, y: y + eh },
                                        POINT { x: x + ew - r, y: y + eh },
                                    ];
                                    PolyBezier(mem_dc, &pts);
                                }
                                SelectObject(mem_dc, old_brush);
                                SelectObject(mem_dc, old_pen);
                                let _ = DeleteObject(pen);
                            }
                            // OOXML prstGeom prst="line": diagonal line from top-left to
                            // bottom-right of the bounding box. With width=0 → vertical;
                            // with height=0 → horizontal. Used as divider/separator.
                            // 3a4f9fbe1a83 uses 27 of these (24 inside textboxes).
                            "line" => {
                                let pen = CreatePen(PS_SOLID, sw_px, color_ref);
                                let old_pen = SelectObject(mem_dc, pen);
                                let pts = [
                                    POINT { x, y },
                                    POINT { x: x + ew, y: y + eh },
                                ];
                                Polyline(mem_dc, &pts);
                                SelectObject(mem_dc, old_pen);
                                let _ = DeleteObject(pen);
                            }
                            // S490: OOXML prstGeom prst="ellipse" (or VML oval) —
                            // outline ring, e.g. ○ circling an option marker.
                            // Was unhandled (Word drew the ring, Oxi nothing).
                            // Stroke-only (NULL_BRUSH); fits the shape bbox.
                            "ellipse" | "oval" => {
                                let pen = CreatePen(PS_SOLID, sw_px, color_ref);
                                let old_pen = SelectObject(mem_dc, pen);
                                let old_brush = SelectObject(mem_dc, GetStockObject(NULL_BRUSH));
                                let _ = Ellipse(mem_dc, x, y, x + ew, y + eh);
                                SelectObject(mem_dc, old_brush);
                                SelectObject(mem_dc, old_pen);
                                let _ = DeleteObject(pen);
                            }
                            // OOXML prstGeom prst="leftBracket" | "rightBracket":
                            // single "[" or "]" shape, outline-only (no fill),
                            // drawn as rounded-corner path along one side of the bbox.
                            // Shape adj default = 8.387% corner radius (same as bracketPair).
                            "leftBracket" | "rightBracket" => {
                                let pen = CreatePen(PS_SOLID, sw_px, color_ref);
                                let old_pen = SelectObject(mem_dc, pen);
                                let old_brush = SelectObject(mem_dc, GetStockObject(NULL_BRUSH));
                                let r = ((ew.min(eh) as f64) * 0.08387).round().max(2.0) as i32;
                                let k = 0.5522847;
                                let kr = (r as f64 * k).round() as i32;
                                let pts = if shape_type == "leftBracket" {
                                    // "[" — curves at top-left + bottom-left of bbox
                                    [
                                        POINT { x: x + r, y },                       // top start (a bit right of corner)
                                        POINT { x: x + r - kr, y },                   // cubic handle 1
                                        POINT { x, y: y + r - kr },                    // cubic handle 2
                                        POINT { x, y: y + r },                          // top-left curve end
                                        POINT { x, y: y + eh - r },                    // straight down
                                        POINT { x, y: y + eh - r },                    // (duplicate for cubic)
                                        POINT { x, y: y + eh - r },                    //
                                        POINT { x, y: y + eh - r + kr },               // cubic handle
                                        POINT { x: x + r - kr, y: y + eh },            // cubic handle
                                        POINT { x: x + r, y: y + eh },                // bottom end
                                    ]
                                } else {
                                    // "]" — curves at top-right + bottom-right of bbox
                                    [
                                        POINT { x: x + ew - r, y },
                                        POINT { x: x + ew - r + kr, y },
                                        POINT { x: x + ew, y: y + r - kr },
                                        POINT { x: x + ew, y: y + r },
                                        POINT { x: x + ew, y: y + eh - r },
                                        POINT { x: x + ew, y: y + eh - r },
                                        POINT { x: x + ew, y: y + eh - r },
                                        POINT { x: x + ew, y: y + eh - r + kr },
                                        POINT { x: x + ew - r + kr, y: y + eh },
                                        POINT { x: x + ew - r, y: y + eh },
                                    ]
                                };
                                PolyBezier(mem_dc, &pts);
                                SelectObject(mem_dc, old_brush);
                                SelectObject(mem_dc, old_pen);
                                let _ = DeleteObject(pen);
                            }
                            _ => {}
                        }
                    }
                    // WATERMARK: GDI no-op (DWrite draws it; see type_name map).
                    oxidocs_core::layout::LayoutContent::WatermarkText { .. } => {}
                    // R-05g: render comment balloon as a rounded-rect filled
                    // with the author's tint, then draw author header line +
                    // body + indented reply blocks inside.
                    oxidocs_core::layout::LayoutContent::Balloon {
                        author, author_color_index, resolved, body, replies, ..
                    } => {
                        let tint_hex = oxidocs_core::layout::comment_balloon_fill(*author_color_index, *resolved);
                        let (br, bg, bb) = parse_hex_rgb(tint_hex);
                        let fill = CreateSolidBrush(COLORREF((br as u32) | ((bg as u32) << 8) | ((bb as u32) << 16)));
                        // Subtle border in a slightly darker shade of the tint.
                        let border_pen = CreatePen(PS_SOLID, 1, COLORREF(((br.saturating_sub(40)) as u32) | (((bg.saturating_sub(40)) as u32) << 8) | (((bb.saturating_sub(40)) as u32) << 16)));
                        let old_brush = SelectObject(mem_dc, fill);
                        let old_pen = SelectObject(mem_dc, border_pen);
                        let radius = (4.0 * scale).round().max(1.0) as i32;
                        RoundRect(mem_dc, x, y, x + ew, y + eh, radius * 2, radius * 2);
                        SelectObject(mem_dc, old_brush);
                        SelectObject(mem_dc, old_pen);
                        let _ = DeleteObject(fill);
                        let _ = DeleteObject(border_pen);

                        // Header + body text. Use 9pt-equivalent for compactness.
                        let header_fs = (9.0 * scale).round() as i32;
                        let body_fs = (10.0 * scale).round() as i32;
                        let family_wide: Vec<u16> = "Calibri".encode_utf16().chain(std::iter::once(0)).collect();
                        let header_font = CreateFontW(-header_fs, 0, 0, 0, 700, 0, 0, 0, 1, 0, 0, 5, 0, PCWSTR(family_wide.as_ptr()));
                        let body_font = CreateFontW(-body_fs, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 5, 0, PCWSTR(family_wide.as_ptr()));

                        let pad = (4.0 * scale).round() as i32;
                        let mut text_y = y + pad;
                        let text_x = x + pad;
                        let text_right = x + ew - pad;

                        // Author header (bold, slightly darker than body color).
                        SetBkMode(mem_dc, TRANSPARENT);
                        SetTextColor(mem_dc, COLORREF(0x00404040));
                        let old_f = SelectObject(mem_dc, header_font);
                        let header_str = format!("{}", author);
                        let header_wide: Vec<u16> = header_str.encode_utf16().collect();
                        let mut header_rect = RECT { left: text_x, top: text_y, right: text_right, bottom: text_y + header_fs + pad };
                        DrawTextW(mem_dc, &mut header_wide.clone(), &mut header_rect, DT_LEFT | DT_TOP | DT_NOCLIP);
                        text_y = header_rect.bottom + 1;
                        SelectObject(mem_dc, old_f);
                        let _ = DeleteObject(header_font);

                        // Body text — wrap inside balloon width.
                        SetTextColor(mem_dc, COLORREF(0x00000000));
                        let old_f = SelectObject(mem_dc, body_font);
                        let body_wide: Vec<u16> = body.encode_utf16().collect();
                        let mut body_rect = RECT { left: text_x, top: text_y, right: text_right, bottom: y + eh - pad };
                        let body_h = DrawTextW(mem_dc, &mut body_wide.clone(), &mut body_rect, DT_LEFT | DT_TOP | DT_WORDBREAK);
                        text_y += body_h + pad;
                        SelectObject(mem_dc, old_f);

                        // Replies (R-08) — indented ~10pt, each with its own author chip.
                        let indent_px = (10.0 * scale).round() as i32;
                        for reply in replies.iter() {
                            // Reply author chip
                            SetTextColor(mem_dc, COLORREF(0x00606060));
                            let header_font2 = CreateFontW(-header_fs, 0, 0, 0, 700, 0, 0, 0, 1, 0, 0, 5, 0, PCWSTR(family_wide.as_ptr()));
                            let oldf = SelectObject(mem_dc, header_font2);
                            let h_str = format!("{}", reply.author);
                            let h_wide: Vec<u16> = h_str.encode_utf16().collect();
                            let mut hr = RECT { left: text_x + indent_px, top: text_y, right: text_right, bottom: text_y + header_fs + pad };
                            DrawTextW(mem_dc, &mut h_wide.clone(), &mut hr, DT_LEFT | DT_TOP | DT_NOCLIP);
                            text_y = hr.bottom + 1;
                            SelectObject(mem_dc, oldf);
                            let _ = DeleteObject(header_font2);
                            // Reply body
                            let body_font2 = CreateFontW(-body_fs, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 5, 0, PCWSTR(family_wide.as_ptr()));
                            let oldf = SelectObject(mem_dc, body_font2);
                            SetTextColor(mem_dc, COLORREF(0x00000000));
                            let r_wide: Vec<u16> = reply.body.encode_utf16().collect();
                            let mut rr = RECT { left: text_x + indent_px, top: text_y, right: text_right, bottom: y + eh - pad };
                            let rh = DrawTextW(mem_dc, &mut r_wide.clone(), &mut rr, DT_LEFT | DT_TOP | DT_WORDBREAK);
                            text_y += rh + pad;
                            SelectObject(mem_dc, oldf);
                            let _ = DeleteObject(body_font2);
                        }

                        let _ = DeleteObject(body_font);
                    }
                    // R-05g: dotted connector line from the inline anchor to
                    // the balloon's left edge, in the author's tint hue.
                    // Word's connector is roughly 0.75pt thick — dim grey
                    // dotted, visible against white background. We use a
                    // medium grey (#808080) at 1pt for v1 since PS_DOT with
                    // a colored pen is hard to see at small thickness.
                    oxidocs_core::layout::LayoutContent::BalloonConnector {
                        from_x, from_y, to_x, to_y, color_hex: _,
                    } => {
                        // Slightly thicker grey dotted line so it's visible
                        // at typical screen DPI without being intrusive.
                        let pen = CreatePen(
                            PS_DOT,
                            (1.0 * scale).round().max(1.0) as i32,
                            COLORREF(0x00808080),
                        );
                        let old_pen = SelectObject(mem_dc, pen);
                        let fx = (*from_x as f64 * scale).round() as i32;
                        let fy = (*from_y as f64 * scale).round() as i32;
                        let tx = (*to_x as f64 * scale).round() as i32;
                        let ty = (*to_y as f64 * scale).round() as i32;
                        let _ = MoveToEx(mem_dc, fx, fy, None);
                        let _ = LineTo(mem_dc, tx, ty);
                        SelectObject(mem_dc, old_pen);
                        let _ = DeleteObject(pen);
                    }
                }
            }

            // Extract bitmap pixels
            let mut bmi = BITMAPINFO {
                bmiHeader: BITMAPINFOHEADER {
                    biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
                    biWidth: w,
                    biHeight: -h, // top-down
                    biPlanes: 1,
                    biBitCount: 32,
                    biCompression: 0, // BI_RGB
                    ..Default::default()
                },
                ..Default::default()
            };

            let mut pixels = vec![0u8; (w * h * 4) as usize];
            GetDIBits(mem_dc, bitmap, 0, h as u32, Some(pixels.as_mut_ptr() as *mut _), &mut bmi, DIB_RGB_COLORS);

            // Convert BGRA to RGB and save as PNG
            let mut rgb_pixels = Vec::with_capacity((w * h * 3) as usize);
            for i in 0..(w * h) as usize {
                rgb_pixels.push(pixels[i * 4 + 2]); // R
                rgb_pixels.push(pixels[i * 4 + 1]); // G
                rgb_pixels.push(pixels[i * 4]);      // B
            }

            let img = image::RgbImage::from_raw(w as u32, h as u32, rgb_pixels)
                .expect("Failed to create image");
            let final_img = if supersample > 1 && (w as u32 != out_w || h as u32 != out_h) {
                let dynamic = image::DynamicImage::ImageRgb8(img);
                dynamic.resize_exact(out_w, out_h, image::imageops::FilterType::Lanczos3).to_rgb8()
            } else {
                img
            };
            let out_path = format!("{}_p{}.png", prefix, page_idx + 1);
            final_img.save(&out_path).expect("Failed to save PNG");
            eprintln!("  Saved {} ({}x{})", out_path, final_img.width(), final_img.height());

            // Cleanup
            SelectObject(mem_dc, old_bmp);
            let _ = DeleteObject(bitmap);
            DeleteDC(mem_dc);
            ReleaseDC(HWND(std::ptr::null_mut()), screen_dc);
        }
        if dump_glyphs.is_some() {
            glyph_pages.push((page.width, page.height, std::mem::take(&mut page_glyphs)));
        }
    }

    if let Some(path) = dump_glyphs {
        dump_glyphs_json(&glyph_pages, path);
        eprintln!("Glyphs dumped to {}", path);
    }
}

/// S494: write per-char EXACT glyph positions (pt) for the MuPDF render-truth tool.
/// Schema: {"pages":[{"page":N,"width":W,"height":H,"glyphs":[
///   {"char":"あ","x":X,"top":T,"font_size":FS,"font_family":"MS Mincho","baseline":B}, ...]}]}
/// `baseline` is the drawn baseline (top + the selected GDI face's tmAscent).
fn dump_glyphs_json(pages: &[(f32, f32, Vec<(char, f32, f32, f32, String, f32)>)], path: &str) {
    use std::fmt::Write;
    let mut out = String::from("{\n  \"pages\": [\n");
    for (pi, (pw, ph, glyphs)) in pages.iter().enumerate() {
        if pi > 0 { out.push_str(",\n"); }
        write!(&mut out, "    {{\"page\": {}, \"width\": {:.3}, \"height\": {:.3}, \"glyphs\": [\n",
               pi + 1, pw, ph).unwrap();
        let mut first = true;
        for (ch, x, top, fs, fam, base) in glyphs {
            let esc_ch = match *ch {
                '\\' => "\\\\".to_string(),
                '"' => "\\\"".to_string(),
                c => c.to_string(),
            };
            let esc_fam = fam.replace('\\', "\\\\").replace('"', "\\\"");
            if !first { out.push_str(",\n"); }
            first = false;
            write!(&mut out,
                "      {{\"char\": \"{}\", \"x\": {:.3}, \"top\": {:.3}, \"font_size\": {:.2}, \"font_family\": \"{}\"",
                esc_ch, x, top, fs, esc_fam).unwrap();
            if base.is_finite() {
                write!(&mut out, ", \"baseline\": {:.3}", base).unwrap();
            }
            out.push('}');
        }
        out.push_str("\n    ]}");
    }
    out.push_str("\n  ]\n}\n");
    std::fs::write(path, out).expect("Failed to write dump-glyphs JSON");
}

/// Dump layout elements to JSON for per-element x/y diffing against Word DML.
/// Minimal schema — enough to locate each text fragment in document space.
fn dump_layout_json(result: &oxidocs_core::layout::LayoutResult, path: &str) {
    use oxidocs_core::layout::LayoutContent;
    use std::fmt::Write;
    let mut out = String::from("{\n  \"pages\": [\n");
    for (pi, page) in result.pages.iter().enumerate() {
        if pi > 0 { out.push_str(",\n"); }
        write!(&mut out, "    {{\"page\": {}, \"width\": {:.3}, \"height\": {:.3}, \"elements\": [\n",
               pi + 1, page.width, page.height).unwrap();
        let mut first = true;
        for el in &page.elements {
            let font_identity_json=match &el.content {
                LayoutContent::Text {font_family,bold,italic,..}=>format!(", \"font_family\": {}, \"bold\": {}, \"italic\": {}",serde_json::to_string(font_family).unwrap(),bold,italic),
                _=>String::new(),
            };
            // OXI_DUMP_CS=1: also emit each text element's character_spacing
            // (off by default so dumps of different versions stay comparable).
            let cs_json = match &el.content {
                LayoutContent::Text { character_spacing, .. } if std::env::var_os("OXI_DUMP_CS").is_some() =>
                    format!(", \"cs\": {:.3}", character_spacing),
                _ => String::new(),
            };
            let cs_json = format!("{}{}{}",cs_json,font_identity_json, el.font_glyph.map(|g|
                format!(", \"font_glyph\": {}",serde_json::to_string(&g).unwrap())).unwrap_or_default());
            let (kind, text_json, font_size, vert) = match &el.content {
                LayoutContent::Text { text, font_size, is_vertical, .. } => {
                    let mut esc = String::with_capacity(text.len());
                    for c in text.chars() {
                        match c {
                            '\\' => esc.push_str("\\\\"),
                            '"'  => esc.push_str("\\\""),
                            '\n' => esc.push_str("\\n"),
                            '\r' => esc.push_str("\\r"),
                            '\t' => esc.push_str("\\t"),
                            c if (c as u32) < 0x20 => {
                                use std::fmt::Write as _;
                                write!(&mut esc, "\\u{:04x}", c as u32).unwrap();
                            }
                            c => esc.push(c),
                        }
                    }
                    ("text", format!("\"{}\"", esc), *font_size, *is_vertical)
                }
                LayoutContent::Image { .. } => ("image", "null".to_string(), 0.0, false),
                LayoutContent::TableBorder { .. } => ("border", "null".to_string(), 0.0, false),
                LayoutContent::CellShading { .. } => ("shading", "null".to_string(), 0.0, false),
                _ => ("other", "null".to_string(), 0.0, false),
            };
            if !first { out.push_str(",\n"); }
            first = false;
            let pi_json = el.paragraph_index.map(|v| v.to_string()).unwrap_or_else(|| "null".to_string());
            let ri_json = el.run_index.map(|v| v.to_string()).unwrap_or_else(|| "null".to_string());
            let co_json = el.char_offset.map(|v| v.to_string()).unwrap_or_else(|| "null".to_string());
            // R7.32: emit cell_para_idx so aggregate_dump can split cell paragraphs
            let cpi_json = el.cell_paragraph_index.map(|v| v.to_string()).unwrap_or_else(|| "null".to_string());
            // R7.44: emit cell_row_idx / cell_col_idx so aggregate_dump can
            // distinguish cells sharing (block_idx, cpi=0) — fixes the
            // "千円千円千円千円" collapse.
            let cri_json = el.cell_row_index.map(|v| v.to_string()).unwrap_or_else(|| "null".to_string());
            let cci_json = el.cell_col_index.map(|v| v.to_string()).unwrap_or_else(|| "null".to_string());
            // Session 73 Phase B (2026-05-17): emit text_y_off so element_iou_diff.py
            // and measure_pagination_oxi.py can subtract it to compare against Word's
            // Information(6) (LINE BOX TOP convention). See
            // memory/session71_y_convention_refactor_design.md.
            // S724: emit "vert": true for vertical-writing text elements so
            // aggregate_dump can concatenate a paragraph's vertical lines in
            // READING order (columns right→left) instead of (y, x) — without
            // this the text-prefix matcher can never match vertical docs and
            // the gate goes blind (probevert truncation scored PASS 1.0).
            let vert_json = if vert { ", \"vert\": true" } else { "" };
            // S1616: the ancestor (row, cell, block) path of a NESTED table cell,
            // so aggregate_dump can tell a nested cell from the outer cell that
            // shares its (para, cell_para, row, col) key.
            let path_json = if el.cell_ancestor_path.is_empty() {
                String::new()
            } else {
                let parts: Vec<String> = el.cell_ancestor_path.iter()
                    .map(|(r, c, b)| format!("[{},{},{}]", r, c, b)).collect();
                format!(", \"cell_path\": [{}]", parts.join(","))
            };
            let mut source_json = el.source_text.as_ref().map(|text| {
                format!(", \"source_text\": {}, \"source_char_len\": {}",
                    serde_json::to_string(text).unwrap(), el.source_char_len.unwrap_or(0))
            }).unwrap_or_default();
            if let Some(container) = el.source_container_index {
                source_json.push_str(&format!(", \"source_container_idx\": {}", container));
            }
            if let Some((count, controls)) = el.source_paragraph_extent {
                source_json.push_str(&format!(", \"source_paragraph_chars\": {}, \"source_paragraph_controls\": {}", count, controls));
            }
            if let Some(columns) = el.source_paragraph_column_controls {
                source_json.push_str(&format!(", \"source_paragraph_column_controls\": {}", columns));
            }
            if let Some(prefix) = &el.source_paragraph_prefix {
                source_json.push_str(&format!(", \"source_paragraph_prefix\": {}", serde_json::to_string(prefix).unwrap()));
            }
            if el.source_boundary_attachment {
                source_json.push_str(", \"source_boundary_attachment\": true");
            }
            let baseline_json = el.baseline_offset
                .map(|b| format!(", \"baseline_offset\": {:.6}", b)).unwrap_or_default();
            write!(&mut out,
                "      {{\"type\": \"{}\", \"x\": {:.3}, \"y\": {:.3}, \"w\": {:.3}, \"h\": {:.3}, \"text\": {}, \"font_size\": {:.2}, \"para_idx\": {}, \"run_idx\": {}, \"char_offset\": {}, \"cell_para_idx\": {}, \"cell_row_idx\": {}, \"cell_col_idx\": {}, \"text_y_off\": {:.3}{}{}{}{}}}",
                kind, el.x, el.y, el.width, el.height, text_json, font_size, pi_json, ri_json, co_json, cpi_json, cri_json, cci_json, el.text_y_off, vert_json, source_json, path_json, format!("{}{}", cs_json, baseline_json)).unwrap();
        }
        out.push_str("\n    ]}");
    }
    out.push_str("\n  ]\n}\n");
    std::fs::write(path, out).expect("Failed to write dump-layout JSON");
}
