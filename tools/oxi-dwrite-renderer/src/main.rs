//! Oxi DirectWrite/Direct2D Renderer.
//!
//! Replaces the GDI renderer (`tools/oxi-gdi-renderer`) with DirectWrite for
//! text and Direct2D for shapes/images. Goal: match Word's rendering pipeline
//! (Word uses DirectWrite + Direct2D internally) for pixel-accurate SSIM.
//!
//! Usage: oxi-dwrite-renderer input.docx output_prefix [dpi] [--exclude=...] [--supersample=N] [--dump-layout=PATH]
//!   Produces: output_prefix_p1.png, output_prefix_p2.png, ...

use std::path::Path;

/// RENDER_KERN experiment (2026-07-07, opt-in OXI_RENDER_KERN=1): the doc's
/// docDefaults carries an active w:kern (Word kerns its Latin text — the
/// KERNBREAK derivation; S668's "no doc sets w:kern" check missed the
/// docDefaults level). When set AND the env is on, the S668 kerning disable
/// is skipped so DWrite kerns like Word.
static DOC_KERN_ACTIVE: std::sync::atomic::AtomicBool = std::sync::atomic::AtomicBool::new(false);

// S494: per-glyph dump buffer (thread-local to avoid threading through render_text's
// many params). Each page: (width_pt, height_pt, Vec<(char, x_pt, top_pt, baseline_pt, fs_pt, family)>).
// baseline_pt (S494 gate fix) = the EXACT y where DWrite draws the glyph origin
// (top + the font's DWrite ascent via GetLineMetrics). Emitting the baseline directly
// lets the per-glyph gate place glyphs without guessing a per-font ascent K (the fixed
// K=0.859 systematically mis-placed non-Mincho/Latin baselines, e.g. Calibri winAscent
// 0.952 — the cause of the spurious Latin-doc "drops" in the first per-glyph baseline).
thread_local! {
    static GLYPH_DUMP: std::cell::RefCell<Option<Vec<(f32, f32, Vec<(char, f32, f32, f32, f32, String)>)>>>
        = const { std::cell::RefCell::new(None) };
}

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

fn main() {
    install_memory_cap();
    let args: Vec<String> = std::env::args().collect();
    if args.len() < 3 {
        eprintln!("Usage: {} <input.docx> <output_prefix> [dpi] [--exclude=text,border,shading,box,image,clip] [--supersample=N]", args[0]);
        std::process::exit(1);
    }

    let docx_path = &args[1];
    let output_prefix = &args[2];
    let dpi: u32 = args.get(3).and_then(|s| s.parse().ok()).unwrap_or(150);

    let mut exclude: Vec<String> = Vec::new();
    // S493d (2026-06-04) — default supersample 1->2. Even with the S460 OUTLINE
    // grayscale AA, native-res (1x) leaves the dense-CJK glyph cores HARDER than
    // Word's ClearType-screenshot grayscale (render-truth confirmed 0e7af positions
    // are perfect, so the residual is weight/AA texture). 2x supersample softens the
    // coverage AA toward Word: full-corpus ss1->ss2 canary (235 docs, RGB SSIM gate)
    // bottom-10 sum +0.0375 (strictly up = Phase-3 primary), mean +0.0009, 10 docs
    // improve >0.005, only d77a regresses (-0.008, non-bottom-10). 0e7af doc-mean
    // 0.8758->0.8907 (+0.0149; p2 +0.028, p7 +0.033). Render-only (positions/pagination
    // unchanged -> Phase-1 safe). 4x render cost (was deliberately avoided pre-S493 but
    // the bottom-N gain is real). Override with --supersample=1 for the legacy fast path.
    // S501 SHIP (2026-06-07, default supersample 2->3, user-approved the 3x verify cost) —
    // ss3 softens the coverage AA further toward Word's smooth grayscale. PASSES Phase-3
    // bottom-N: bottom-20 SUM ss2 16.3152 -> ss3 16.3330 (+0.0178, 15 up / 5 down). Weight-
    // capped gains (0e7af +0.0113, 683f +0.0056, d77a +0.0036, 1ec1 +0.0033, 15076 +0.0023)
    // outweigh position-capped regressions (b35 -0.0054 over-softens its mispositioned
    // glyphs; 4 others). ss4 = no further gain (16x cost). Render-only (Phase-1 safe) and
    // verify-pipeline-only (browser product renders at native res, unaffected). COST: 9x
    // render (vs ss2 4x) -> every verify/gate run ~3x (full baseline refresh ~90 min);
    // accepted. --supersample=1/2 overrides for a fast verify.
    // S622 (2026-06-19): env override OXI_SUPERSAMPLE for A/B testing (the
    // --supersample flag still wins if given). Default 3 (S501).
    let mut supersample: u32 = std::env::var("OXI_SUPERSAMPLE")
        .ok().and_then(|v| v.parse().ok()).unwrap_or(3);
    let mut dump_layout: Option<String> = None;
    // S494: --dump-glyphs=PATH emits each glyph's EXACT per-char position from
    // DirectWrite (IDWriteTextLayout::HitTestTextPosition), which includes DWrite's
    // CJK<->half-width autoSpace AND charGrid stretch — the gate-render positions
    // (dwrite ≈ Word). Faithful for ALL docs incl. tables (unlike GDI dump-glyphs).
    let mut dump_glyphs: Option<String> = None;
    for arg in &args[3..] {
        if let Some(list) = arg.strip_prefix("--exclude=") {
            exclude = list.split(',').map(|s| s.trim().to_lowercase()).collect();
        }
        if let Some(n) = arg.strip_prefix("--supersample=") {
            supersample = n.parse().unwrap_or(1);
        }
        if let Some(path) = arg.strip_prefix("--dump-layout=") {
            dump_layout = Some(path.to_string());
        }
        if let Some(path) = arg.strip_prefix("--dump-glyphs=") {
            dump_glyphs = Some(path.to_string());
        }
    }
    if dump_glyphs.is_some() {
        GLYPH_DUMP.with(|g| *g.borrow_mut() = Some(Vec::new()));
    }

    let data = std::fs::read(docx_path).expect("Cannot read docx file");
    let doc = oxidocs_core::parser::parse_docx(&data).expect("Cannot parse docx");
    DOC_KERN_ACTIVE.store(
        doc.styles.effective_doc_default_run_style().and_then(|r| r.kern).map_or(false, |k| k > 0.0),
        std::sync::atomic::Ordering::Relaxed,
    );

    // S483: render in Word's "final" view (accept revisions: hide <w:del>
    // content, show <w:ins> as normal text) to match the Word ground-truth
    // PNGs, which are captured in final/clean view. Oxi defaulted to
    // ShowRevisions::All (deletion markup shown). Opt-out OXI_S483_DISABLE.
    let engine = oxidocs_core::layout::LayoutEngine::for_document(&doc);
    let engine = if std::env::var("OXI_S483_DISABLE").is_ok() {
        engine
    } else {
        engine.with_show_revisions(oxidocs_core::ir::ShowRevisions::Final)
    };
    // S980 (2026-07-22, opt-out OXI_S980_DISABLE): Word final/clean view —
    // comment balloons hidden (like S483 hides <w:del>). See the GDI renderer
    // comment: a single comment reserves a 317.8pt balloon column on every body
    // page (technical__0061c884: 14 -> 34 pages). Corpus scan: 1/677 docs has a
    // real comment -> byte-identical elsewhere by construction.
    let engine = if std::env::var("OXI_S980_DISABLE").is_ok() {
        engine
    } else {
        engine.with_show_comments(false)
    };
    let result = engine.layout(&doc);

    eprintln!("Parsed {} pages, DPI={} supersample={}x (DirectWrite renderer)",
              result.pages.len(), dpi, supersample);
    if !exclude.is_empty() {
        eprintln!("Excluding: {:?}", exclude);
    }

    if let Some(ref path) = dump_layout {
        dump_layout_json(&result, path);
        eprintln!("Layout dumped to {}", path);
        return;
    }

    #[cfg(windows)]
    {
        render_pages_dwrite(&result, output_prefix, dpi, supersample, &exclude)
            .expect("DirectWrite rendering failed");
    }

    if let Some(path) = dump_glyphs {
        GLYPH_DUMP.with(|g| {
            if let Some(pages) = g.borrow().as_ref() {
                dump_glyphs_json(pages, &path);
                eprintln!("Glyphs dumped to {}", path);
            }
        });
    }

    #[cfg(not(windows))]
    {
        eprintln!("DirectWrite rendering requires Windows");
        std::process::exit(1);
    }
}

#[cfg(windows)]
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
fn rgb_to_d2d_color(r: u8, g: u8, b: u8) -> windows::Win32::Graphics::Direct2D::Common::D2D1_COLOR_F {
    windows::Win32::Graphics::Direct2D::Common::D2D1_COLOR_F {
        r: r as f32 / 255.0,
        g: g as f32 / 255.0,
        b: b as f32 / 255.0,
        a: 1.0,
    }
}

#[cfg(windows)]
fn render_pages_dwrite(
    result: &oxidocs_core::layout::LayoutResult,
    prefix: &str,
    dpi: u32,
    supersample: u32,
    exclude: &[String],
) -> windows::core::Result<()> {
    use windows::core::*;
    use windows::Win32::System::Com::*;
    use windows::Win32::Graphics::Direct2D::*;
    use windows::Win32::Graphics::Direct2D::Common::*;
    use windows::Win32::Graphics::DirectWrite::*;
    use windows::Win32::Graphics::Imaging::*;

    // S1352 (2026-09-07): Word's own underline geometry, measured with
    // `_pb_underline_probe.py` (14 fonts x 7 sizes, Word PDF): the offset below
    // the baseline is `0.70 * winDescent * size + 0.49pt` for a font with CJK
    // coverage and the font's own underlinePosition for one without, and the
    // thickness is `size / 20` whatever the font (Word's is font-INDEPENDENT;
    // the font's own underlineThickness drew MS PGothic 60% too heavy).
    //
    // A CJK document still gets its underlines only with OXI_S1352=1. The
    // geometry is right (1ec1's missing payment-plan rules come back, +0.0056)
    // but two corpus documents lose more than that: 2ea81a and c7b923 underline
    // runs of FULL-WIDTH SPACES, and Oxi resolves those runs to a different
    // family than Word does, so the rule is drawn from a different baseline
    // (~1.5pt low) however correct its offset. Fix that resolution first; the
    // Latin-document gate below is the pre-S1352 behaviour, unchanged.
    let doc_has_cjk = result.pages.iter().any(|p| p.elements.iter().any(|el| {
        if let oxidocs_core::layout::LayoutContent::Text { text, .. } = &el.content {
            text.chars().any(|c| matches!(c as u32,
                0x3040..=0x30FF | 0x3400..=0x4DBF | 0x4E00..=0x9FFF |
                0xF900..=0xFAFF | 0xFF66..=0xFF9F))
        } else { false }
    }));
    // S1352 default ON since 2026-11-02 (opt-out OXI_S1352_DISABLE): golden ssim_ab
    // with today's font resolution, CJK documents WITH underlines vs without:
    // +0.0431 net, 15 better (kojin +0.0245, 1ec1 +0.0067, c7b923 +0.0061,
    // 2ea81a +0.0047 -- the two that used to lose), 8 worse (worst
    // kyodokenkyuyoushiki06 -0.0049, tokyoshugyo -0.0041). ja/reports__6ea8e1cc's
    // underlined hyperlinks were missing.
    let s1352 = std::env::var("OXI_S1352").ok().as_deref() == Some("1")
        || std::env::var_os("OXI_S1352_DISABLE").is_none();
    if (!doc_has_cjk || s1352) && std::env::var("OXI_UNDERLINE_DISABLE").is_err() {
        std::env::set_var("OXI_UNDERLINE", "1");
    }

    unsafe {
        // 1. Initialize COM (for WIC factory)
        CoInitializeEx(None, COINIT_MULTITHREADED).ok()?;

        // 2. Create WIC factory for PNG output
        let wic_factory: IWICImagingFactory = CoCreateInstance(
            &CLSID_WICImagingFactory,
            None,
            CLSCTX_INPROC_SERVER,
        )?;

        // 3. Create Direct2D factory
        let d2d_factory: ID2D1Factory = D2D1CreateFactory::<ID2D1Factory>(
            D2D1_FACTORY_TYPE_SINGLE_THREADED,
            None,
        )?;

        // 4. Create DirectWrite factory
        let dwrite_factory: IDWriteFactory = DWriteCreateFactory(
            DWRITE_FACTORY_TYPE_SHARED,
        )?;

        let render_dpi = dpi * supersample.max(1);
        let scale_dpi = render_dpi as f32;

        for (page_idx, page) in result.pages.iter().enumerate() {
            // the [UL]/[TYO] traces print a per-PAGE y; without the page number a
            // reader compares page 1's rules against page 13's (2026-09-07).
            std::env::set_var("OXI_DBG_PAGE", (page_idx + 1).to_string());
            // S494: open a new page entry in the glyph-dump buffer (if dumping).
            GLYPH_DUMP.with(|g| {
                if let Some(v) = g.borrow_mut().as_mut() {
                    v.push((page.width, page.height, Vec::new()));
                }
            });
            let out_w = (page.width as f64 * dpi as f64 / 72.0).round() as u32;
            let out_h = (page.height as f64 * dpi as f64 / 72.0).round() as u32;
            let render_w = (page.width as f64 * render_dpi as f64 / 72.0).round() as u32;
            let render_h = (page.height as f64 * render_dpi as f64 / 72.0).round() as u32;

            // 5. Create WIC bitmap (BGRA premul)
            let wic_bitmap: IWICBitmap = wic_factory.CreateBitmap(
                render_w,
                render_h,
                &GUID_WICPixelFormat32bppPBGRA,
                WICBitmapCacheOnLoad,
            )?;

            // 6. Create WIC bitmap render target
            let rt_props = D2D1_RENDER_TARGET_PROPERTIES {
                r#type: D2D1_RENDER_TARGET_TYPE_DEFAULT,
                pixelFormat: D2D1_PIXEL_FORMAT {
                    format: windows::Win32::Graphics::Dxgi::Common::DXGI_FORMAT_B8G8R8A8_UNORM,
                    alphaMode: D2D1_ALPHA_MODE_PREMULTIPLIED,
                },
                dpiX: scale_dpi,
                dpiY: scale_dpi,
                usage: D2D1_RENDER_TARGET_USAGE_NONE,
                minLevel: D2D1_FEATURE_LEVEL_DEFAULT,
            };
            let rt: ID2D1RenderTarget = d2d_factory.CreateWicBitmapRenderTarget(
                &wic_bitmap,
                &rt_props,
            )?;

            // 7. Begin draw
            rt.BeginDraw();
            rt.Clear(Some(&D2D1_COLOR_F { r: 1.0, g: 1.0, b: 1.0, a: 1.0 }));

            // S460 (2026-05-31) ★ SHIP — the default WIC bitmap text rendering
            // produced a coarse GDI-compatible 4-bit (17-level) grayscale alpha
            // with SHARP edges, while Word's EMF output is smooth 255-level AA
            // (measured: Oxi 17 unique gray values vs Word 255 on 0e7af p2). On
            // dense small CJK body pages this edge mismatch capped SSIM ~0.7.
            // The prior CLAUDE.md premise "Direct2D produces grayscale ClearType-
            // equivalent AA so 1x supersample matches Word" was never pixel-
            // verified and is FALSE. Fix: set GRAYSCALE antialias + an OUTLINE
            // custom rendering params (unhinted pure-coverage AA) → smooth
            // 256-level AA at NATIVE resolution (no supersample perf cost).
            // outline beat natural (9 lvl, hinted, no gain) and natural_sym
            // (17 lvl, +0.044 on 0e7af) on 0e7af; gamma has no effect on outline.
            // GATE (full 410-page recompute): mean 0.9067→0.9079 (+0.0011),
            // bottom-3 sum +0.0019 / bottom-10 +0.0239, <0.70 8→7, ≥0.95
            // 174→176; 0e7af doc-mean 0.821→0.876 (p6 +0.119, p2 +0.087), only
            // 4 pages regress >0.005 (worst LOD p11 −0.0099, MS Gothic code).
            // Rendering-only (no layout change) → element.y / pagination / Phase-1
            // unaffected. Opt out / override via OXI_S460_RMODE ("off"/"legacy"
            // disables; "natural"/"natural_sym"/"aliased" alternatives);
            // OXI_S460_GAMMA overrides gamma (no-op for outline).
            let s460_mode = std::env::var("OXI_S460_RMODE")
                .unwrap_or_else(|_| "outline".to_string());
            if s460_mode != "off" && s460_mode != "legacy" {
                rt.SetTextAntialiasMode(D2D1_TEXT_ANTIALIAS_MODE_GRAYSCALE);
                let gamma: f32 = std::env::var("OXI_S460_GAMMA").ok()
                    .and_then(|v| v.parse().ok()).unwrap_or(1.8);
                let rmode = match s460_mode.as_str() {
                    "natural" => DWRITE_RENDERING_MODE_NATURAL,
                    "natural_sym" => DWRITE_RENDERING_MODE_NATURAL_SYMMETRIC,
                    "aliased" => DWRITE_RENDERING_MODE_ALIASED,
                    _ => DWRITE_RENDERING_MODE_OUTLINE,
                };
                if let Ok(params) = dwrite_factory.CreateCustomRenderingParams(
                    gamma, 0.0, 0.0,
                    DWRITE_PIXEL_GEOMETRY_FLAT,
                    rmode,
                ) {
                    rt.SetTextRenderingParams(&params);
                }
            }

            // TODO: render page elements (text, shapes, borders, images, clipping)
            // Step 3+ in the porting plan. For now scaffold only renders white.
            render_page_elements(&rt, &dwrite_factory, &d2d_factory, page, exclude)?;

            // 8. End draw
            rt.EndDraw(None, None)?;

            // 9. Encode WIC bitmap to PNG
            let out_path = format!("{}_p{}.png", prefix, page_idx + 1);
            save_wic_bitmap_as_png(&wic_factory, &wic_bitmap, &out_path, out_w, out_h)?;
            eprintln!("  Saved {} ({}x{})", out_path, out_w, out_h);
        }

        Ok(())
    }
}

#[cfg(windows)]
const PT_TO_DIP: f32 = 96.0 / 72.0;

#[cfg(windows)]
unsafe fn render_page_elements(
    rt: &windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
    dwrite_factory: &windows::Win32::Graphics::DirectWrite::IDWriteFactory,
    _d2d_factory: &windows::Win32::Graphics::Direct2D::ID2D1Factory,
    page: &oxidocs_core::layout::LayoutPage,
    exclude: &[String],
) -> windows::core::Result<()> {
    use oxidocs_core::layout::LayoutContent;
    use windows::Win32::Graphics::Direct2D::*;
    use windows::Win32::Graphics::Direct2D::Common::*;

    // S518 (2026-06-09): per-line BODY reference (font/size) for aligning a Symbol-font
    // list marker to its line's body baseline. The Symbol bullet () renders in the
    // Symbol font whose DWrite ascent is ~2pt smaller than the body font at fs11, so
    // (y+off-1+symbol_ascent) lands ~2pt ABOVE the body — runs on one line don't share a
    // baseline (DrawTextLayout uses each font's own ascent). Word draws the bullet on the
    // line baseline. SCOPED to Symbol-font markers (paragraph_index None + family "Symbol")
    // so b837 number markers (S517, body font) and / bullets (body font) are untouched.
    // Key by line-box top (el.y) rounded to 0.25pt; first body text element wins.
    let mut line_body_ref: std::collections::HashMap<i32, (f32, String, f32, bool, bool)> =
        std::collections::HashMap::new();
    for el in &page.elements {
        if let LayoutContent::Text { font_size, font_family, bold, italic, .. } = &el.content {
            if el.paragraph_index.is_some() {
                let key = (el.y * 4.0).round() as i32;
                line_body_ref.entry(key).or_insert_with(|| (
                    el.y + el.text_y_off,
                    font_family.as_deref().unwrap_or("Calibri").to_string(),
                    *font_size, *bold, *italic,
                ));
            }
        }
    }

    for el in &page.elements {
        match &el.content {
            LayoutContent::Text {
                text, font_size, font_family, bold, italic, color,
                underline: single_underline, underline_style, strikethrough, double_strikethrough,
                highlight, character_spacing,
                text_scale, is_vertical, effects, ..
            } => {
                if exclude.iter().any(|e| e == "text") { continue; }
                // S1243 (2026-08-27): a run can declare <w:sz w:val="0"/>
                // (correspondence__00075980's space run) — DirectWrite's
                // CreateTextFormat rejects a zero size with E_INVALIDARG and
                // the whole render died. Draw nothing, like Word and GDI.
                if *font_size <= 0.1 { continue; }
                // Session 75 Phase D (2026-05-17): el.y is LINE BOX TOP; pass
                // el.y + el.text_y_off as the glyph-top y to preserve pre-Phase-D
                // pixel positions. See memory/session71_y_convention_refactor_design.md.
                let is_double_underline = underline_style.as_deref() == Some("double");
                // S518: align a Symbol-font marker to its line's body baseline.
                let mut glyph_top_y = el.y + el.text_y_off;
                // S844: hand DirectWrite the SUBSTITUTED family for uninstalled
                // Latin fonts (Humnst777* -> Calibri, CG Times -> TNR) — the raw
                // name fell to a mismatched DWrite fallback over substituted
                // metrics (uk_framework: visually fused words).
                let fam = oxidocs_core::font::render_family_name(
                    font_family.as_deref().unwrap_or("Calibri"));
                if el.paragraph_index.is_none() && fam == "Symbol"
                    && std::env::var("OXI_S518_BULLET_DISABLE").is_err()
                {
                    if let Some((body_top, body_fam, body_fs, body_b, body_i)) =
                        line_body_ref.get(&((el.y * 4.0).round() as i32))
                    {
                        let body_asc = font_ascent_pt(dwrite_factory, body_fam, *body_fs, *body_b, *body_i);
                        let mark_asc = font_ascent_pt(dwrite_factory, fam, *font_size, *bold, *italic);
                        // marker baseline := body baseline (both share el.y+text_y_off after S517)
                        glyph_top_y = *body_top + (body_asc - mark_asc);
                    }
                }
                // S546 (2026-06-12): FALSIFIED full-corpus — naive element-x
                // 96dpi snap (round(x/0.75)*0.75) regressed 216/410 pages net
                // −1.1369 (the horizontal analog of S468 VSNAP). Word snaps the
                // TRUE cumulative per-char x; Oxi element x already carries
                // compression/justify adjustments, so snapping injects ±0.375
                // noise instead of aligning. Kept opt-IN for experiments.
                let snap_x = if std::env::var("OXI_S546_XSNAP").is_ok() {
                    (el.x / 0.75).round() * 0.75
                } else { el.x };
                // S1330: zero-width format characters leave no ink.
                if el.font_glyph.is_none() && text.chars().all(oxidocs_core::font::is_zero_width_char)
                    && std::env::var("OXI_S1330_DISABLE").is_err()
                {
                    continue;
                }
                // S1327: a no-fill run paints nothing (Word's transparent
                // Text Fill); it already took its advance.
                if effects.no_fill && std::env::var("OXI_S1327_DISABLE").is_err() {
                    continue;
                }
                // OXI_WORDART_TEXTPLAIN: the line's ink stretched into its band of the box
                if let Some(rect) = effects.fit_box {
                    render_fit_text(rt, dwrite_factory, rect, text, fam, *bold, *italic,
                        color.as_deref(), effects.line)?;
                    continue;
                }
                if let Some(glyph)=el.font_glyph {
                    render_font_glyph(rt,dwrite_factory,el.x,el.y+el.baseline_offset.unwrap_or(0.0),
                        glyph.index,el.width,*font_size,fam,*bold,*italic,color.as_deref())?;
                    continue;
                }
                render_text(
                    rt, dwrite_factory,
                    snap_x, glyph_top_y, el.width, el.height,
                    el.baseline_offset.map(|b| el.y + b),
                    text, fam,
                    *font_size, *bold, *italic, color.as_deref(),
                    *strikethrough, *double_strikethrough, is_double_underline,
                    *single_underline && !is_double_underline,
                    highlight.as_deref(), *character_spacing,
                    *is_vertical, *text_scale,
                    effects.shadow, effects.emboss, effects.imprint, effects.outline,
                    effects.glow, effects.line,
                )?;
            }
            LayoutContent::BoxRect { fill, stroke_color, stroke_width, corner_radius } => {
                if exclude.iter().any(|e| e == "box") { continue; }
                render_box_rect(rt, el.x, el.y, el.width, el.height,
                    fill.as_deref(), stroke_color.as_deref(), *stroke_width, *corner_radius)?;
            }
            // OXI_TXBX_FILL_ALPHA: a translucent box fill over what is beneath.
            LayoutContent::AlphaRect { fill, alpha } => {
                if exclude.iter().any(|e| e == "box") { continue; }
                let (r, g, b) = parse_hex_rgb(fill);
                let mut c = rgb_to_d2d_color(r, g, b);
                c.a = alpha.clamp(0.0, 1.0);
                let brush = rt.CreateSolidColorBrush(&c, None)?;
                let rect = D2D_RECT_F {
                    left:   el.x * PT_TO_DIP,
                    top:    el.y * PT_TO_DIP,
                    right:  (el.x + el.width)  * PT_TO_DIP,
                    bottom: (el.y + el.height) * PT_TO_DIP,
                };
                rt.FillRectangle(&rect, &brush);
            }
            LayoutContent::VectorPath { ref segs, ref fill, ref stroke_color, stroke_width } => {
                if exclude.iter().any(|e| e == "box") { continue; }
                render_vector_path(rt, el.x, el.y, el.width, el.height,
                    segs, fill.as_deref(), stroke_color.as_deref(), *stroke_width)?;
            }
            LayoutContent::CellShading { color } => {
                if exclude.iter().any(|e| e == "shading") { continue; }
                render_filled_rect(rt, el.x, el.y, el.width, el.height, color)?;
            }
            LayoutContent::TableBorder { x1, y1, x2, y2, color, width, style } => {
                if exclude.iter().any(|e| e == "border") { continue; }
                // OXI_RULE_BELOW (2026-11-07, default ON, opt-out _DISABLE): Word draws a
                // horizontal table rule as the band [y, y + width] BELOW its boundary,
                // not centred on it. blind-J ja/forms__036beb01 p6: rules 87.60-88.08 /
                // 110.66-111.14 against row boundaries 87.55 / 110.70; 03a0b38a's
                // underline 93.62-94.10 under 93.55. blind-J 50 A/B net +0.326.
                let dy = if std::env::var_os("OXI_RULE_BELOW_DISABLE").is_none() && (*y1 - *y2).abs() < 0.01 { *width / 2.0 } else { 0.0 };
                render_line(rt, *x1, *y1 + dy, *x2, *y2 + dy, color.as_deref(), *width, style.as_deref())?;
            }
            LayoutContent::ClipStart => {
                if exclude.iter().any(|e| e == "clip") { continue; }
                let r = D2D_RECT_F {
                    left:   el.x * PT_TO_DIP,
                    top:    el.y * PT_TO_DIP,
                    right:  (el.x + el.width)  * PT_TO_DIP,
                    bottom: (el.y + el.height) * PT_TO_DIP,
                };
                rt.PushAxisAlignedClip(&r, D2D1_ANTIALIAS_MODE_PER_PRIMITIVE);
            }
            LayoutContent::ClipEnd => {
                if exclude.iter().any(|e| e == "clip") { continue; }
                rt.PopAxisAlignedClip();
            }
            LayoutContent::Image { ref data, ref crop, rotation, soft_edge, ellipse_clip, .. } => {
                if exclude.iter().any(|e| e == "image") { continue; }
                if !data.is_empty() {
                    render_image(rt, &page_factory_handle(rt)?, el.x, el.y, el.width, el.height, data, *crop, *rotation, *soft_edge, *ellipse_clip)?;
                }
            }
            LayoutContent::PresetShape { shape_type, stroke_color, stroke_width, flip_h, flip_v, arrow_head, arrow_tail, dash } => {
                if let (Some(dash), "line") = (dash.as_deref(), shape_type.as_str()) {
                    let (x1, x2) = if *flip_h { (el.x + el.width, el.x) } else { (el.x, el.x + el.width) };
                    let (y1, y2) = if *flip_v { (el.y + el.height, el.y) } else { (el.y, el.y + el.height) };
                    render_line(rt, x1, y1, x2, y2, stroke_color.as_deref(), *stroke_width, Some(dash))?;
                } else {
                    render_preset_shape(rt, el.x, el.y, el.width, el.height,
                        shape_type, stroke_color.as_deref(), *stroke_width, *flip_h, *flip_v, *arrow_head, *arrow_tail)?;
                }
            }
            LayoutContent::WatermarkText { text, color, rotation, font_family, opacity } => {
                if exclude.iter().any(|e| e == "watermark") { continue; }
                render_watermark(rt, dwrite_factory, el.x, el.y, el.width, el.height,
                    text, color.as_deref(), *rotation, font_family.as_deref(), *opacity)?;
            }
            // TODO Step 7: Balloon, BalloonConnector (low priority for SSIM)
            _ => {}
        }
    }
    Ok(())
}

/// OXI_WORDART_TEXTPLAIN: draw `text` with its ink box stretched to fill `rect`
/// (x, y, w, h in points); a w14:textOutline is drawn as the usual 8 offset copies.
#[cfg(windows)]
unsafe fn render_fit_text(
    rt: &windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
    dwrite_factory: &windows::Win32::Graphics::DirectWrite::IDWriteFactory,
    rect: [f32; 4], text: &str, family: &str, bold: bool, italic: bool,
    color: Option<&str>, line: Option<(f32, u32)>,
) -> windows::core::Result<()> {
    use windows::Win32::Graphics::Direct2D::Common::*;
    use windows::Win32::Graphics::DirectWrite::*;
    use windows::core::PCWSTR;
    let fam_w: Vec<u16> = family.encode_utf16().chain(std::iter::once(0)).collect();
    let loc: Vec<u16> = "ja-jp".encode_utf16().chain(std::iter::once(0)).collect();
    let size = 100.0f32;
    let doc_coll = doc_font_collection(dwrite_factory);
    let format = dwrite_factory.CreateTextFormat(
        PCWSTR(fam_w.as_ptr()), doc_coll.as_ref(),
        if bold { DWRITE_FONT_WEIGHT_BOLD } else { DWRITE_FONT_WEIGHT_NORMAL },
        if italic { DWRITE_FONT_STYLE_ITALIC } else { DWRITE_FONT_STYLE_NORMAL },
        DWRITE_FONT_STRETCH_NORMAL, size, PCWSTR(loc.as_ptr()))?;
    let text_w: Vec<u16> = text.encode_utf16().collect();
    let probe = dwrite_factory.CreateTextLayout(&text_w, &format, 1.0e6, 1.0e6)?;
    let mut m = DWRITE_TEXT_METRICS::default();
    probe.GetMetrics(&mut m)?;
    if m.width <= 0.0 { return Ok(()); }
    let layout = dwrite_factory.CreateTextLayout(&text_w, &format, m.width + 1.0, m.height + 1.0)?;
    let om: DWRITE_OVERHANG_METRICS = layout.GetOverhangMetrics()?;
    let (ink_l, ink_t) = (-om.left, -om.top);
    let (ink_r, ink_b) = (m.width + 1.0 + om.right, m.height + 1.0 + om.bottom);
    let (ink_w, ink_h) = (ink_r - ink_l, ink_b - ink_t);
    if ink_w <= 0.0 || ink_h <= 0.0 { return Ok(()); }
    let (rx, ry, rw, rh) = (rect[0] * PT_TO_DIP, rect[1] * PT_TO_DIP, rect[2] * PT_TO_DIP, rect[3] * PT_TO_DIP);
    let (sx, sy) = (rw / ink_w, rh / ink_h);
    let m2 = windows::Foundation::Numerics::Matrix3x2 {
        M11: sx, M12: 0.0, M21: 0.0, M22: sy,
        M31: rx - ink_l * sx, M32: ry - ink_t * sy,
    };
    let mut saved = windows::Foundation::Numerics::Matrix3x2::default();
    rt.GetTransform(&mut saved);
    let full = windows::Foundation::Numerics::Matrix3x2 {
        M11: m2.M11 * saved.M11 + m2.M12 * saved.M21,
        M12: m2.M11 * saved.M12 + m2.M12 * saved.M22,
        M21: m2.M21 * saved.M11 + m2.M22 * saved.M21,
        M22: m2.M21 * saved.M12 + m2.M22 * saved.M22,
        M31: m2.M31 * saved.M11 + m2.M32 * saved.M21 + saved.M31,
        M32: m2.M31 * saved.M12 + m2.M32 * saved.M22 + saved.M32,
    };
    rt.SetTransform(&full);
    let rgb = |c: u32| ((c >> 16) as u8, (c >> 8) as u8, c as u8);
    let origin = D2D_POINT_2F { x: 0.0, y: 0.0 };
    if let Some((w, c)) = line {
        let (r, g, b) = rgb(c);
        if let Ok(lb) = rt.CreateSolidColorBrush(&rgb_to_d2d_color(r, g, b), None) {
            let (dx, dy) = ((w * 0.5).max(0.25) * PT_TO_DIP / sx, (w * 0.5).max(0.25) * PT_TO_DIP / sy);
            for k in 0..8 {
                let a = (k as f32) * std::f32::consts::PI / 4.0;
                rt.DrawTextLayout(D2D_POINT_2F { x: a.cos() * dx, y: a.sin() * dy }, &layout, &lb,
                    windows::Win32::Graphics::Direct2D::D2D1_DRAW_TEXT_OPTIONS_NONE);
            }
        }
    }
    let hex = color.unwrap_or("000000");
    let p = |i: usize| u8::from_str_radix(hex.get(i..i + 2).unwrap_or("00"), 16).unwrap_or(0);
    let brush = rt.CreateSolidColorBrush(&rgb_to_d2d_color(p(0), p(2), p(4)), None)?;
    rt.DrawTextLayout(origin, &layout, &brush, windows::Win32::Graphics::Direct2D::D2D1_DRAW_TEXT_OPTIONS_NONE);
    rt.SetTransform(&saved);
    Ok(())
}

/// WATERMARK (2026-07-08): draw a VML WordArt watermark — `text` stretched
/// to fill the (x,y,w,h) box (WordArt fitshape: caps ink fits the box) and
/// rotated `rotation` degrees clockwise about the box center (VML style
/// rotation:315 = the diagonal SAMPLE/DRAFT idiom). Painted first (element
/// index 0) = behind the body.
#[cfg(windows)]
unsafe fn render_watermark(
    rt: &windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
    dwrite_factory: &windows::Win32::Graphics::DirectWrite::IDWriteFactory,
    x_pt: f32, y_pt: f32, w_pt: f32, h_pt: f32,
    text: &str, color: Option<&str>, rotation: f32, font_family: Option<&str>, opacity: f32,
) -> windows::core::Result<()> {
    use windows::Win32::Graphics::Direct2D::Common::*;
    use windows::Win32::Graphics::DirectWrite::*;
    use windows::core::PCWSTR;
    // CG Times (a PS Times clone, not installed) → Times New Roman.
    let fam = match font_family {
        Some(f) if !f.trim().is_empty() && !f.eq_ignore_ascii_case("CG Times") => f,
        _ => "Times New Roman",
    };
    let fam_w: Vec<u16> = fam.encode_utf16().chain(std::iter::once(0)).collect();
    let empty_w: Vec<u16> = "en-us".encode_utf16().chain(std::iter::once(0)).collect();
    let trial_size_dip = 100.0 * PT_TO_DIP;
    let doc_coll = doc_font_collection(dwrite_factory);
    let format = dwrite_factory.CreateTextFormat(
        PCWSTR(fam_w.as_ptr()), doc_coll.as_ref(),
        DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STYLE_NORMAL, DWRITE_FONT_STRETCH_NORMAL,
        trial_size_dip, PCWSTR(empty_w.as_ptr()))?;
    let text_w: Vec<u16> = text.encode_utf16().collect();
    let layout = dwrite_factory.CreateTextLayout(&text_w, &format, 1.0e6, 1.0e6)?;
    let mut metrics = DWRITE_TEXT_METRICS::default();
    layout.GetMetrics(&mut metrics)?;
    if metrics.width <= 0.0 { return Ok(()); }
    // fitshape: stretch the text INK box to fill the shape box. Measure the
    // ink via OverhangMetrics on a tight layout (no font-fraction guessing —
    // the asc/cap-fraction first cut landed the ink +34pt low pre-rotation).
    let layout = dwrite_factory.CreateTextLayout(
        &text_w, &format, metrics.width + 1.0, metrics.height + 1.0)?;
    let om: DWRITE_OVERHANG_METRICS = layout.GetOverhangMetrics()?;
    let ink_l = -om.left;
    let ink_t = -om.top;
    let ink_r = (metrics.width + 1.0) + om.right;
    let ink_b = (metrics.height + 1.0) + om.bottom;
    let (ink_w, ink_h) = (ink_r - ink_l, ink_b - ink_t);
    if ink_w <= 0.0 || ink_h <= 0.0 { return Ok(()); }
    // WordArt t136 (2026-07-09): fit the font's EM box (height) and ADVANCE
    // (width) to the shape box — NOT the visible cap-ink. Fitting ink_h→box_h
    // (the prior code) made the caps ~1.38x too tall/bold: measured nyserda p1
    // Oxi cap/box=0.968 vs Word 0.699. em-fit gives cap/box = ink_h/em = 0.724
    // (== the 0.72 empirical sweep winner = Word); advance-fit gives width 0.97x
    // the ink-fit (= Word, ink_w/adv=0.972). The ink_l/ink_t/ink_w/ink_h
    // centering below stays (measured correct, "center 5pt 以内").
    let mut sx = (w_pt * PT_TO_DIP) / metrics.width;
    let mut sy = (h_pt * PT_TO_DIP) / trial_size_dip;
    if let Ok(v) = std::env::var("OXI_WM_SX") { if let Ok(f) = v.parse::<f32>() { sx *= f; } }
    if let Ok(v) = std::env::var("OXI_WM_SY") { if let Ok(f) = v.parse::<f32>() { sy *= f; } }
    let cx = (x_pt + w_pt / 2.0) * PT_TO_DIP;
    let cy = (y_pt + h_pt / 2.0) * PT_TO_DIP;
    // scale about (cx,cy), then rotate about (cx,cy)
    let scale = windows::Foundation::Numerics::Matrix3x2 {
        M11: sx, M12: 0.0, M21: 0.0, M22: sy,
        M31: cx * (1.0 - sx), M32: cy * (1.0 - sy),
    };
    let mut rot = windows::Foundation::Numerics::Matrix3x2::default();
    windows::Win32::Graphics::Direct2D::D2D1MakeRotateMatrix(
        rotation, D2D_POINT_2F { x: cx, y: cy }, &mut rot);
    let m = windows::Foundation::Numerics::Matrix3x2 {
        M11: scale.M11 * rot.M11 + scale.M12 * rot.M21,
        M12: scale.M11 * rot.M12 + scale.M12 * rot.M22,
        M21: scale.M21 * rot.M11 + scale.M22 * rot.M21,
        M22: scale.M21 * rot.M12 + scale.M22 * rot.M22,
        M31: scale.M31 * rot.M11 + scale.M32 * rot.M21 + rot.M31,
        M32: scale.M31 * rot.M12 + scale.M32 * rot.M22 + rot.M32,
    };
    let mut saved = windows::Foundation::Numerics::Matrix3x2::default();
    rt.GetTransform(&mut saved);
    rt.SetTransform(&m);
    // position the un-scaled layout so its INK center sits at (cx,cy)
    let origin = D2D_POINT_2F {
        x: cx - (ink_l + ink_w / 2.0),
        y: cy - (ink_t + ink_h / 2.0),
    };
    let hex = color.unwrap_or("C0C0C0");
    let (r, g, b) = (
        u8::from_str_radix(&hex[0..2], 16).unwrap_or(0xC0),
        u8::from_str_radix(&hex[2..4], 16).unwrap_or(0xC0),
        u8::from_str_radix(&hex[4..6], 16).unwrap_or(0xC0),
    );
    let brush = rt.CreateSolidColorBrush(&D2D1_COLOR_F {
        r: r as f32 / 255.0, g: g as f32 / 255.0, b: b as f32 / 255.0, a: opacity,
    }, None)?;
    rt.DrawTextLayout(origin, &layout, &brush,
        windows::Win32::Graphics::Direct2D::D2D1_DRAW_TEXT_OPTIONS_NONE);
    rt.SetTransform(&saved);
    Ok(())
}

#[cfg(windows)]
fn page_factory_handle(
    rt: &windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
) -> windows::core::Result<windows::Win32::Graphics::Direct2D::ID2D1Factory> {
    unsafe { rt.GetFactory() }
}

#[cfg(windows)]
/// Rasterize an EMF via a GDI memory DC (D2D cannot play metafiles).
/// Returns None if anything fails, so the caller falls back to the old path.
unsafe fn rasterize_emf(
    data: &[u8],
    wmf_body: Option<&[u8]>,
    w: i32,
    h: i32,
) -> Option<image::DynamicImage> {
    use windows::Win32::Graphics::Gdi::*;
    use windows::Win32::Foundation::RECT;
    if w <= 0 || h <= 0 {
        return None;
    }
    let hemf = match wmf_body {
        Some(body) => windows::Win32::System::DataExchange::SetWinMetaFileBits(
            body, HDC::default(), None),
        None => SetEnhMetaFileBits(data),
    };
    if hemf.is_invalid() {
        return None;
    }
    let screen = GetDC(None);
    let mem = CreateCompatibleDC(screen);
    let bmi = BITMAPINFO {
        bmiHeader: BITMAPINFOHEADER {
            biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
            biWidth: w,
            biHeight: -h, // top-down
            biPlanes: 1,
            biBitCount: 32,
            biCompression: 0,
            ..Default::default()
        },
        ..Default::default()
    };
    let mut bits: *mut core::ffi::c_void = std::ptr::null_mut();
    let dib = CreateDIBSection(mem, &bmi, DIB_RGB_COLORS, &mut bits, None, 0).ok();
    let out = dib.and_then(|dib| {
        let old = SelectObject(mem, dib);
        let rc = RECT { left: 0, top: 0, right: w, bottom: h };
        // white ground, like the page
        let white = CreateSolidBrush(windows::Win32::Foundation::COLORREF(0x00FFFFFF));
        FillRect(mem, &rc, white);
        let _ = DeleteObject(white);
        let ok = PlayEnhMetaFile(mem, hemf, &rc).as_bool();
        let img = if ok && !bits.is_null() {
            let n = (w * h * 4) as usize;
            let raw = std::slice::from_raw_parts(bits as *const u8, n);
            // BGRA -> RGBA
            let mut rgba = Vec::with_capacity(n);
            for px in raw.chunks_exact(4) {
                rgba.extend_from_slice(&[px[2], px[1], px[0], 255]);
            }
            image::RgbaImage::from_raw(w as u32, h as u32, rgba)
                .map(image::DynamicImage::ImageRgba8)
        } else {
            None
        };
        SelectObject(mem, old);
        let _ = DeleteObject(dib);
        img
    });
    let _ = DeleteDC(mem);
    ReleaseDC(None, screen);
    let _ = DeleteEnhMetaFile(hemf);
    out
}

unsafe fn render_image(
    rt: &windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
    _d2d_factory: &windows::Win32::Graphics::Direct2D::ID2D1Factory,
    x_pt: f32, y_pt: f32, w_pt: f32, h_pt: f32,
    data: &[u8],
    crop: Option<(f32, f32, f32, f32)>,
    rotation: f32,
    soft_edge: f32,
    ellipse_clip: bool,
) -> windows::core::Result<()> {
    use windows::Win32::Graphics::Direct2D::*;
    use windows::Win32::Graphics::Direct2D::Common::*;

    // Decode via image crate (jpg/png/etc.)
    // EMF: the image crate cannot decode a metafile, so these boxes rendered
    // BLANK (the GDI renderer's finding, reference__0042471c p7: zero non-white
    // pixels where Word draws a full statistics chart). D2D cannot play an EMF
    // either, so rasterize it through a GDI memory DC at 2x the dest size and
    // feed the pixels into the existing bitmap path. Opt-out OXI_EMF_DISABLE.
    let is_emf = data.len() > 44 && data[40..44] == [0x20, 0x45, 0x4D, 0x46];
    // WMF: strip the placeable header (D7 CD C6 9A) if present, convert with
    // SetWinMetaFileBits, and rasterize through the same path.
    let wmf_body: Option<&[u8]> = if data.len() > 22 && data[0..4] == [0xD7, 0xCD, 0xC6, 0x9A] {
        Some(&data[22..])
    } else if data.len() > 18 && (data[0] == 1 || data[0] == 2) && data[1] == 0
        && data[2] == 9 && data[3] == 0
    {
        Some(&data[..])
    } else {
        None
    };
    let emf_img = if (is_emf || wmf_body.is_some()) && std::env::var("OXI_EMF_DISABLE").is_err() {
        rasterize_emf(data, wmf_body, (w_pt * 2.0).ceil() as i32, (h_pt * 2.0).ceil() as i32)
    } else {
        None
    };
    let img = match emf_img {
        Some(i) => i,
        None => match image::load_from_memory(data) {
            Ok(i) => i,
            Err(_) => return Ok(()),
        },
    };
    // S775: a:srcRect — crop the source (percent insets), the remainder
    // stretches to the full dest rect (Word's picture-crop semantics).
    let img = match crop {
        Some((t, r, b, l)) if (t > 0.0 || r > 0.0 || b > 0.0 || l > 0.0)
                            && std::env::var("OXI_S775_DISABLE").is_err() => {
            let (pw, ph) = (img.width(), img.height());
            let x0 = (pw as f32 * l / 100.0).round().max(0.0) as u32;
            let y0 = (ph as f32 * t / 100.0).round().max(0.0) as u32;
            let cw = (pw as f32 * (100.0 - l - r) / 100.0).round().max(1.0) as u32;
            let ch = (ph as f32 * (100.0 - t - b) / 100.0).round().max(1.0) as u32;
            if x0.saturating_add(cw) <= pw && y0.saturating_add(ch) <= ph
                && t >= 0.0 && r >= 0.0 && b >= 0.0 && l >= 0.0
            {
                img.crop_imm(x0, y0, cw, ch)
            } else if std::env::var_os("OXI_CROP_NEGATIVE_DISABLE").is_none() {
                // OXI_CROP_NEGATIVE (2026-11-06, default ON, opt-out _DISABLE): a
                // negative srcRect inset reaches past that edge -- the extra is empty
                // (transparent) and the rest still crops. blind-J en/policies__
                // 00d4d26d's footer skyline (srcRect t 57.611 r -0.496): Word's PDF
                // draws the lower 42% of the picture across the 520 x 57 box; the
                // whole-image fallback squeezed the full picture into it on every page.
                let (fw, fh) = (pw as f32, ph as f32);
                let (sx, sy) = (fw * l / 100.0, fh * t / 100.0);
                let (sw, sh) = (fw * (100.0 - l - r) / 100.0, fh * (100.0 - t - b) / 100.0);
                let (ix0, iy0) = (sx.max(0.0), sy.max(0.0));
                let (ix1, iy1) = ((sx + sw).min(fw), (sy + sh).min(fh));
                if sw >= 1.0 && sh >= 1.0 && ix1 - ix0 >= 1.0 && iy1 - iy0 >= 1.0 {
                    let mut canvas = image::RgbaImage::new(sw.round() as u32, sh.round() as u32);
                    let part = img.crop_imm(ix0.round() as u32, iy0.round() as u32,
                        (ix1 - ix0).round() as u32, (iy1 - iy0).round() as u32).to_rgba8();
                    image::imageops::overlay(&mut canvas, &part,
                        (ix0 - sx).round() as i64, (iy0 - sy).round() as i64);
                    image::DynamicImage::ImageRgba8(canvas)
                } else { img }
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
        let ba = w_pt / (h_pt).max(1e-3);
        (ba - iw / ih.max(1.0)).abs() < (ba - ih / iw.max(1.0)).abs()
    };
    let img = match turn_deg {
        90 if !box_unturned => img.rotate90(),
        180 => img.rotate180(),
        270 if !box_unturned => img.rotate270(),
        _ => img,
    };
    let mut rgba = img.to_rgba8();
    let (pw, ph) = rgba.dimensions();
    // OXI_PICTURE_SOFT_EDGE: fade / clip the pixels in the drawn box's frame
    if soft_edge > 0.0 || ellipse_clip {
        let (kx, ky) = (w_pt / pw.max(1) as f32, h_pt / ph.max(1) as f32);
        for (px, py, p) in rgba.enumerate_pixels_mut() {
            let c = oxidocs_core::layout::picture_edge_coverage(
                (px as f32 + 0.5) * kx, (py as f32 + 0.5) * ky, w_pt, h_pt, soft_edge, ellipse_clip, kx.max(ky));
            p.0[3] = (p.0[3] as f32 * c).round() as u8;
        }
    }

    // BGRA premul for D2D
    let mut bgra: Vec<u8> = Vec::with_capacity((pw * ph * 4) as usize);
    for px in rgba.pixels() {
        let a = px[3];
        let pre = |c: u8| ((c as u16 * a as u16 + 127) / 255) as u8;
        bgra.push(pre(px[2])); // B
        bgra.push(pre(px[1])); // G
        bgra.push(pre(px[0])); // R
        bgra.push(a);
    }

    let bmp_props = D2D1_BITMAP_PROPERTIES {
        pixelFormat: D2D1_PIXEL_FORMAT {
            format: windows::Win32::Graphics::Dxgi::Common::DXGI_FORMAT_B8G8R8A8_UNORM,
            alphaMode: D2D1_ALPHA_MODE_PREMULTIPLIED,
        },
        dpiX: 96.0,
        dpiY: 96.0,
    };
    let size = D2D_SIZE_U { width: pw, height: ph };
    let bitmap = rt.CreateBitmap(size, Some(bgra.as_ptr() as *const _), pw * 4, &bmp_props)?;

    let dest = D2D_RECT_F {
        left:   x_pt * PT_TO_DIP,
        top:    y_pt * PT_TO_DIP,
        right:  (x_pt + w_pt) * PT_TO_DIP,
        bottom: (y_pt + h_pt) * PT_TO_DIP,
    };
    // OXI_PICTURE_ROTATION: an angle that is not a quarter turn draws the
    // unturned box turned about its centre (quarter turns were done on the pixels).
    let turn = rotation.rem_euclid(360.0);
    let mut saved = windows::Foundation::Numerics::Matrix3x2::default();
    rt.GetTransform(&mut saved);
    if box_unturned || ((turn / 90.0).round() * 90.0 - turn).abs() > 0.01 {
        let mut rot = windows::Foundation::Numerics::Matrix3x2::default();
        D2D1MakeRotateMatrix(turn, D2D_POINT_2F {
            x: (x_pt + w_pt / 2.0) * PT_TO_DIP,
            y: (y_pt + h_pt / 2.0) * PT_TO_DIP,
        }, &mut rot);
        let m = windows::Foundation::Numerics::Matrix3x2 {
            M11: rot.M11 * saved.M11 + rot.M12 * saved.M21,
            M12: rot.M11 * saved.M12 + rot.M12 * saved.M22,
            M21: rot.M21 * saved.M11 + rot.M22 * saved.M21,
            M22: rot.M21 * saved.M12 + rot.M22 * saved.M22,
            M31: rot.M31 * saved.M11 + rot.M32 * saved.M21 + saved.M31,
            M32: rot.M31 * saved.M12 + rot.M32 * saved.M22 + saved.M32,
        };
        rt.SetTransform(&m);
    }
    rt.DrawBitmap(&bitmap, Some(&dest), 1.0,
        D2D1_BITMAP_INTERPOLATION_MODE_LINEAR, None);
    rt.SetTransform(&saved);
    Ok(())
}

#[cfg(windows)]
unsafe fn render_preset_shape(
    rt: &windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
    x_pt: f32, y_pt: f32, w_pt: f32, h_pt: f32,
    shape_type: &str,
    stroke_color: Option<&str>,
    stroke_width: f32,
    flip_h: bool,
    flip_v: bool,
    arrow_head: bool,
    arrow_tail: bool,
) -> windows::core::Result<()> {
    use windows::Win32::Graphics::Direct2D::Common::*;

    let (r, g, b) = stroke_color.map(parse_hex_rgb).unwrap_or((0, 0, 0));
    let brush = rt.CreateSolidColorBrush(&rgb_to_d2d_color(r, g, b), None)?;
    let sw_dip = stroke_width.max(0.5) * PT_TO_DIP;

    let x = x_pt * PT_TO_DIP;
    let y = y_pt * PT_TO_DIP;
    let w = w_pt * PT_TO_DIP;
    let h = h_pt * PT_TO_DIP;

    match shape_type {
        // S493h: connector shapes — flipH/flipV-aware endpoints (the S490 attempt drew a
        // fixed TL→BR diagonal, wrong when flipped → regressed 3a4f). The connector runs
        // between two diagonal corners of its bbox; flipH/flipV pick which corners.
        //   start = (flipH? x+w : x, flipV? y+h : y);  end = opposite corner.
        // straightConnector1 = the diagonal; bentConnector3 = an H–V–H Z through the bend.
        // (3a4f is Phase-1-broken — gate on 2ea81a/1636d28, not 3a4f.)
        "line" | "straightConnector1" | "bentConnector3" | "bentConnector2" => {
            let sx = if flip_h { x + w } else { x };
            let sy = if flip_v { y + h } else { y };
            let ex = if flip_h { x } else { x + w };
            let ey = if flip_v { y } else { y + h };
            // arrowhead anchors: (tip, point the segment comes FROM)
            let (tail_from_x, tail_from_y, head_from_x, head_from_y);
            if shape_type == "bentConnector3" || shape_type == "bentConnector2" {
                // Z/L bend: horizontal to mid-x, vertical, horizontal to end.
                let mx = (sx + ex) * 0.5;
                rt.DrawLine(D2D_POINT_2F { x: sx, y: sy }, D2D_POINT_2F { x: mx, y: sy }, &brush, sw_dip, None);
                rt.DrawLine(D2D_POINT_2F { x: mx, y: sy }, D2D_POINT_2F { x: mx, y: ey }, &brush, sw_dip, None);
                rt.DrawLine(D2D_POINT_2F { x: mx, y: ey }, D2D_POINT_2F { x: ex, y: ey }, &brush, sw_dip, None);
                tail_from_x = mx; tail_from_y = ey; head_from_x = mx; head_from_y = sy;
            } else {
                rt.DrawLine(D2D_POINT_2F { x: sx, y: sy }, D2D_POINT_2F { x: ex, y: ey }, &brush, sw_dip, None);
                tail_from_x = sx; tail_from_y = sy; head_from_x = ex; head_from_y = ey;
            }
            // S493i: filled-triangle arrowheads (a:tailEnd at end, a:headEnd at start).
            if arrow_tail {
                draw_arrowhead(rt, ex, ey, ex - tail_from_x, ey - tail_from_y, sw_dip, &brush)?;
            }
            if arrow_head {
                draw_arrowhead(rt, sx, sy, sx - head_from_x, sy - head_from_y, sw_dip, &brush)?;
            }
        }
        // S490: ellipse/oval outline (e.g. ○ option markers circling a choice).
        // Was unhandled → Word drew the ring, Oxi drew nothing. Stroke-only
        // (render_preset_shape has no fill; these markers are noFill rings).
        "ellipse" | "oval" => {
            use windows::Win32::Graphics::Direct2D::D2D1_ELLIPSE;
            let ellipse = D2D1_ELLIPSE {
                point: D2D_POINT_2F { x: x + w * 0.5, y: y + h * 0.5 },
                radiusX: w * 0.5,
                radiusY: h * 0.5,
            };
            rt.DrawEllipse(&ellipse, &brush, sw_dip, None);
        }
        // bracketPair, leftBracket, rightBracket: bezier-curved brackets.
        // For first cut, approximate with simple lines (3% radius).
        // Pixel-perfect bezier port can be Step 5b.
        "bracketPair" | "leftBracket" | "rightBracket" => {
            let radius = (w.min(h) * 0.08387).max(2.0);
            if shape_type == "bracketPair" || shape_type == "leftBracket" {
                rt.DrawLine(D2D_POINT_2F { x: x + radius, y },
                    D2D_POINT_2F { x, y: y + radius }, &brush, sw_dip, None);
                rt.DrawLine(D2D_POINT_2F { x, y: y + radius },
                    D2D_POINT_2F { x, y: y + h - radius }, &brush, sw_dip, None);
                rt.DrawLine(D2D_POINT_2F { x, y: y + h - radius },
                    D2D_POINT_2F { x: x + radius, y: y + h }, &brush, sw_dip, None);
            }
            if shape_type == "bracketPair" || shape_type == "rightBracket" {
                rt.DrawLine(D2D_POINT_2F { x: x + w - radius, y },
                    D2D_POINT_2F { x: x + w, y: y + radius }, &brush, sw_dip, None);
                rt.DrawLine(D2D_POINT_2F { x: x + w, y: y + radius },
                    D2D_POINT_2F { x: x + w, y: y + h - radius }, &brush, sw_dip, None);
                rt.DrawLine(D2D_POINT_2F { x: x + w, y: y + h - radius },
                    D2D_POINT_2F { x: x + w - radius, y: y + h }, &brush, sw_dip, None);
            }
        }
        _ => {}
    }
    Ok(())
}

/// S493i: draw a filled-triangle connector arrowhead. Tip at (tx,ty); (dx,dy) is the line
/// direction INTO the tip. Size scales with the stroke width (Word's "med" triangle ≈ a few
/// line-widths). DIP coordinates.
#[cfg(windows)]
unsafe fn draw_arrowhead(
    rt: &windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
    tx: f32, ty: f32, dx: f32, dy: f32, sw_dip: f32,
    brush: &windows::Win32::Graphics::Direct2D::ID2D1SolidColorBrush,
) -> windows::core::Result<()> {
    use windows::Win32::Graphics::Direct2D::*;
    use windows::Win32::Graphics::Direct2D::Common::*;
    let len = (dx * dx + dy * dy).sqrt();
    if len < 0.01 { return Ok(()); }
    let (ux, uy) = (dx / len, dy / len);   // unit direction into the tip
    let (px, py) = (-uy, ux);              // perpendicular
    let alen = (sw_dip * 3.0).max(5.0);    // arrowhead length
    let ahw = (sw_dip * 1.8).max(3.0);     // arrowhead half-width
    let (bx, by) = (tx - ux * alen, ty - uy * alen); // base centre
    let tip = D2D_POINT_2F { x: tx, y: ty };
    let p1 = D2D_POINT_2F { x: bx + px * ahw, y: by + py * ahw };
    let p2 = D2D_POINT_2F { x: bx - px * ahw, y: by - py * ahw };
    let factory = rt.GetFactory()?;
    let geom: ID2D1PathGeometry = factory.CreatePathGeometry()?;
    let sink = geom.Open()?;
    sink.BeginFigure(tip, D2D1_FIGURE_BEGIN_FILLED);
    sink.AddLine(p1);
    sink.AddLine(p2);
    sink.EndFigure(D2D1_FIGURE_END_CLOSED);
    sink.Close()?;
    rt.FillGeometry(&geom, brush, None);
    Ok(())
}

#[cfg(windows)]
unsafe fn render_vector_path(
    rt: &windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
    x_pt: f32, y_pt: f32, w_pt: f32, h_pt: f32,
    segs: &[oxidocs_core::ir::PathSeg],
    fill: Option<&str>, stroke: Option<&str>, stroke_width: f32,
) -> windows::core::Result<()> {
    // S1120: custGeom outline (hmrc crown). Segments are normalized 0..1 over
    // the element box; scale by (w, h), offset by (x, y), winding fill.
    use windows::Win32::Graphics::Direct2D::*;
    use windows::Win32::Graphics::Direct2D::Common::*;
    use oxidocs_core::ir::PathSeg;
    let px = |nx: f32| (x_pt + nx * w_pt) * PT_TO_DIP;
    let py = |ny: f32| (y_pt + ny * h_pt) * PT_TO_DIP;
    let factory = rt.GetFactory()?;
    let geom: ID2D1PathGeometry = factory.CreatePathGeometry()?;
    let sink = geom.Open()?;
    sink.SetFillMode(D2D1_FILL_MODE_WINDING);
    let mut open = false;
    for seg in segs {
        match *seg {
            PathSeg::M(nx, ny) => {
                if open {
                    sink.EndFigure(D2D1_FIGURE_END_OPEN);
                }
                sink.BeginFigure(D2D_POINT_2F { x: px(nx), y: py(ny) },
                                 D2D1_FIGURE_BEGIN_FILLED);
                open = true;
            }
            PathSeg::L(nx, ny) => {
                if open {
                    sink.AddLine(D2D_POINT_2F { x: px(nx), y: py(ny) });
                }
            }
            PathSeg::C(x1, y1, x2, y2, nx, ny) => {
                if open {
                    sink.AddBezier(&D2D1_BEZIER_SEGMENT {
                        point1: D2D_POINT_2F { x: px(x1), y: py(y1) },
                        point2: D2D_POINT_2F { x: px(x2), y: py(y2) },
                        point3: D2D_POINT_2F { x: px(nx), y: py(ny) },
                    });
                }
            }
            PathSeg::Z => {
                if open {
                    sink.EndFigure(D2D1_FIGURE_END_CLOSED);
                    open = false;
                }
            }
        }
    }
    if open {
        sink.EndFigure(D2D1_FIGURE_END_OPEN);
    }
    sink.Close()?;
    if let Some(f) = fill {
        let (r, g, b) = parse_hex_rgb(f);
        let brush = rt.CreateSolidColorBrush(&rgb_to_d2d_color(r, g, b), None)?;
        rt.FillGeometry(&geom, &brush, None);
    }
    if let Some(sc) = stroke {
        let (r, g, b) = parse_hex_rgb(sc);
        let brush = rt.CreateSolidColorBrush(&rgb_to_d2d_color(r, g, b), None)?;
        rt.DrawGeometry(&geom, &brush, stroke_width * PT_TO_DIP, None);
    }
    Ok(())
}

#[cfg(windows)]
unsafe fn render_filled_rect(
    rt: &windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
    x_pt: f32, y_pt: f32, w_pt: f32, h_pt: f32,
    color: &str,
) -> windows::core::Result<()> {
    use windows::Win32::Graphics::Direct2D::Common::*;
    let (r, g, b) = parse_hex_rgb(color);
    let brush = rt.CreateSolidColorBrush(&rgb_to_d2d_color(r, g, b), None)?;
    let rect = D2D_RECT_F {
        left:   x_pt * PT_TO_DIP,
        top:    y_pt * PT_TO_DIP,
        right:  (x_pt + w_pt) * PT_TO_DIP,
        bottom: (y_pt + h_pt) * PT_TO_DIP,
    };
    rt.FillRectangle(&rect, &brush);
    Ok(())
}

#[cfg(windows)]
unsafe fn render_box_rect(
    rt: &windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
    x_pt: f32, y_pt: f32, w_pt: f32, h_pt: f32,
    fill: Option<&str>,
    stroke_color: Option<&str>,
    stroke_width: f32,
    corner_radius: f32,
) -> windows::core::Result<()> {
    use windows::Win32::Graphics::Direct2D::*;
    use windows::Win32::Graphics::Direct2D::Common::*;

    // White-with-no-border: skip (matches GDI optimization).
    let is_invisible_white = match fill {
        Some(f) => {
            let c = f.strip_prefix('#').unwrap_or(f);
            c.eq_ignore_ascii_case("ffffff") || c.eq_ignore_ascii_case("fff")
        }
        None => false,
    } && stroke_color.is_none();
    if is_invisible_white {
        return Ok(());
    }

    let rect = D2D_RECT_F {
        left:   x_pt * PT_TO_DIP,
        top:    y_pt * PT_TO_DIP,
        right:  (x_pt + w_pt) * PT_TO_DIP,
        bottom: (y_pt + h_pt) * PT_TO_DIP,
    };
    let cr_dip = corner_radius * PT_TO_DIP;

    // Fill
    if let Some(fill_hex) = fill {
        let (r, g, b) = parse_hex_rgb(fill_hex);
        let brush = rt.CreateSolidColorBrush(&rgb_to_d2d_color(r, g, b), None)?;
        if cr_dip > 0.0 {
            let rounded = D2D1_ROUNDED_RECT { rect, radiusX: cr_dip, radiusY: cr_dip };
            rt.FillRoundedRectangle(&rounded, &brush);
        } else {
            rt.FillRectangle(&rect, &brush);
        }
    }
    // Stroke
    if let Some(stroke) = stroke_color {
        let (r, g, b) = parse_hex_rgb(stroke);
        let brush = rt.CreateSolidColorBrush(&rgb_to_d2d_color(r, g, b), None)?;
        let sw_dip = stroke_width * PT_TO_DIP;
        if cr_dip > 0.0 {
            let rounded = D2D1_ROUNDED_RECT { rect, radiusX: cr_dip, radiusY: cr_dip };
            rt.DrawRoundedRectangle(&rounded, &brush, sw_dip, None);
        } else {
            rt.DrawRectangle(&rect, &brush, sw_dip, None);
        }
    }
    Ok(())
}

// S480: map an OOXML border art style (w:val) to a D2D1 dash style.
// None = solid stroke. OXI_S480_DISABLE forces solid (pre-S480 behavior).
#[cfg(windows)]
fn s480_dash_style(style: Option<&str>)
    -> Option<windows::Win32::Graphics::Direct2D::D2D1_DASH_STYLE>
{
    use windows::Win32::Graphics::Direct2D::*;
    if std::env::var("OXI_S480_DISABLE").is_ok() { return None; }
    // The HEAVY ornamental "Stroked" art borders use the built-in cadence
    // (gate-confirmed +0.0044 on the tokumei dashDotStroked box family).
    match style? {
        "dashDotStroked" => Some(D2D1_DASH_STYLE_DASH_DOT),
        "dashDotDotStroked" => Some(D2D1_DASH_STYLE_DASH_DOT_DOT),
        _ => None,
    }
}

// S711b (2026-07-01): thin line-style borders (dashed/dotted/dotDash/
// dashSmallGap) as a FIXED-CADENCE dash — the dash lengths are absolute points,
// independent of the stroke width. The old S480 left these SOLID because a
// built-in width-SCALED dash matched WORSE than solid (459f05/3a4f regressed) —
// but that was a bad approximation, not evidence that solid is correct: Word
// draws these as visible dashes/dots. Word-MEASURED cadence: tokyoshugyo (注)
// dotDash @0.5pt = on≈0.96pt / off≈1.92pt (a fine dotted line, NOT scaled by
// the 0.5pt width). D2D dash arrays are in units of stroke width, so we divide
// the absolute pt cadence by the width. Opt-out OXI_DASHFIX_DISABLE.
#[cfg(windows)]
fn s711b_dash_units(style: Option<&str>, width_pt: f32) -> Option<Vec<f32>> {
    if std::env::var("OXI_S480_DISABLE").is_ok() { return None; }
    // OXI_DASH_SMALLGAP (2026-11-18, default ON, opt-out _DISABLE): Word draws
    // dashSmallGap 3.6 w on / 1.2 w off from the border's start (Word PDF rasters,
    // 05a78ecd sz 8 = 3.60 / 1.20, 039036e4 sz 4 = 1.8 / 0.6); the CLI PDF draws the
    // same cadence (oxidocs-cli dash_pattern_widths).
    if style == Some("dashSmallGap") && std::env::var_os("OXI_DASH_SMALLGAP_DISABLE").is_none() {
        let _ = width_pt;
        return Some(vec![3.6, 1.2]);
    }
    // OPT-IN (default solid) until the sub-pixel border-POSITION wall is fixed:
    // a correct-cadence dotted border still SSIM-regresses (3a4f -0.0033) because
    // Oxi's border position differs from Word's by sub-pixel, so the dots
    // anti-correlate (phase) with Word's dots. Enable with OXI_DASHFIX=1 for
    // visual inspection / once border positions are sub-pixel-accurate.
    if std::env::var("OXI_DASHFIX").is_err() { return None; }
    // absolute (on, off) in points — DPI- and width-independent.
    // ONLY dotDash: Word-MEASURED (tokyoshugyo (注) 0.5pt border = on0.96/off1.92,
    // a clearly-visible dotted line). "dashed" was measured NEARLY-SOLID in Word
    // (on1.44/off0.48, ~1px gaps) so solid is already a close match — a coarse
    // dash there matches WORSE (S480). dotted/dashSmallGap not yet Word-measured,
    // so they stay solid until measured (no speculation).
    let (on, off): (f32, f32) = match style? {
        "dotDash" => (0.96, 1.92),
        _ => return None,
    };
    let w = width_pt.max(0.25);
    Some(vec![on / w, off / w])
}

#[cfg(windows)]
unsafe fn render_line(
    rt: &windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
    x1_pt: f32, y1_pt: f32, x2_pt: f32, y2_pt: f32,
    color: Option<&str>,
    width_pt: f32,
    style: Option<&str>,
) -> windows::core::Result<()> {
    use windows::Win32::Graphics::Direct2D::*;
    use windows::Win32::Graphics::Direct2D::Common::*;
    let (r, g, b) = color.map(parse_hex_rgb).unwrap_or((0, 0, 0));
    let brush = rt.CreateSolidColorBrush(&rgb_to_d2d_color(r, g, b), None)?;
    // Build a dashed stroke style when the border declares a dash art style.
    // Thin styles (S711b) use a FIXED-cadence CUSTOM dash; the heavy "Stroked"
    // art borders (S480) use the built-in cadence.
    // OXI_TXBX_DASH (layout): "prst:<units,...>:<offset>" -- a DrawingML preset
    // dash in multiples of the line width, continuing at <offset> widths.
    // OXI_LINE_CAP_ROUND: "prstr:" = the same, drawn with round caps.
    let prst_round = style.map_or(false, |st| st.starts_with("prstr:"));
    let prst_dash: Option<(Vec<f32>, f32)> = style
        .and_then(|st| st.strip_prefix("prst:").or_else(|| st.strip_prefix("prstr:")))
        .and_then(|rest| {
            let (pat, off) = rest.rsplit_once(':')?;
            let units: Vec<f32> = pat.split(',').filter_map(|u| u.parse().ok()).collect();
            (!units.is_empty()).then(|| (units, off.parse().unwrap_or(0.0)))
        });
    let stroke_style: Option<ID2D1StrokeStyle> =
        if let Some((units, offset)) = prst_dash {
            let factory: ID2D1Factory = rt.GetFactory()?;
            let cap = if prst_round { D2D1_CAP_STYLE_ROUND } else { D2D1_CAP_STYLE_FLAT };
            let props = D2D1_STROKE_STYLE_PROPERTIES {
                startCap: cap,
                endCap: cap,
                dashCap: cap,
                lineJoin: D2D1_LINE_JOIN_MITER,
                miterLimit: 10.0,
                dashStyle: D2D1_DASH_STYLE_CUSTOM,
                dashOffset: offset,
            };
            factory.CreateStrokeStyle(&props, Some(&units)).ok()
        } else if let Some(dashes) = s711b_dash_units(style, width_pt) {
            let factory: ID2D1Factory = rt.GetFactory()?;
            let props = D2D1_STROKE_STYLE_PROPERTIES {
                startCap: D2D1_CAP_STYLE_FLAT,
                endCap: D2D1_CAP_STYLE_FLAT,
                dashCap: D2D1_CAP_STYLE_FLAT,
                lineJoin: D2D1_LINE_JOIN_MITER,
                miterLimit: 10.0,
                dashStyle: D2D1_DASH_STYLE_CUSTOM,
                dashOffset: 0.0,
            };
            factory.CreateStrokeStyle(&props, Some(&dashes)).ok()
        } else {
            match s480_dash_style(style) {
                Some(dash) => {
                    let factory: ID2D1Factory = rt.GetFactory()?;
                    let props = D2D1_STROKE_STYLE_PROPERTIES {
                        startCap: D2D1_CAP_STYLE_FLAT,
                        endCap: D2D1_CAP_STYLE_FLAT,
                        dashCap: if dash == D2D1_DASH_STYLE_DOT { D2D1_CAP_STYLE_ROUND } else { D2D1_CAP_STYLE_FLAT },
                        lineJoin: D2D1_LINE_JOIN_MITER,
                        miterLimit: 10.0,
                        dashStyle: dash,
                        dashOffset: 0.0,
                    };
                    factory.CreateStrokeStyle(&props, None).ok()
                }
                None => None,
            }
        };
    rt.DrawLine(
        D2D_POINT_2F { x: x1_pt * PT_TO_DIP, y: y1_pt * PT_TO_DIP },
        D2D_POINT_2F { x: x2_pt * PT_TO_DIP, y: y2_pt * PT_TO_DIP },
        &brush,
        width_pt * PT_TO_DIP,
        stroke_style.as_ref(),
    );
    Ok(())
}

#[cfg(windows)]
// S518 (2026-06-09): the DWrite ascent (GetLineMetrics[0].baseline) for a font/size,
// in points — the SAME value DrawTextLayout uses to place the baseline below the
// layout-rect top. Used to align a Symbol-font list marker (whose ascent is ~2pt
// smaller than the body at fs11) to its line's BODY baseline. Returns fs*0.8 on any
// DWrite error (harmless fallback; the caller only uses the DIFFERENCE of two ascents).
/// S1265: can `CreateTextFormat` match this family at all? When it cannot, the
/// text layout still maps glyphs through fallback but its LINE metrics — the
/// ascent DrawTextLayout puts the baseline at — come from the fallback face.
/// Cached per family: the answer costs a system-font-collection lookup and the
/// question is asked once per drawn run.
/// OXI_DW_SIMBOLD_OVERPRINT (2026-11-02, default ON, opt-out _DISABLE): a family
/// with no bold face (DirectWrite answers a BOLD request with a simulated
/// emboldening of the regular face). DirectWrite's simulation also WIDENS every
/// advance, so a word drawn as one layout outgrows the layout's regular-width
/// slot and swallows the following space; Word emboldens in place (its PDF
/// keeps FranklinGothic-Book at the regular advances). en/administrative__00777f39:
/// bold Franklin Gothic Book agenda items, Word «Recovering» 144.0..195.6 with
/// the space to 198.4 = the Book advances; Oxi drew «RecoveringAmerica's».
unsafe fn dwrite_bold_is_simulated(
    dwrite_factory: &windows::Win32::Graphics::DirectWrite::IDWriteFactory,
    font_family: &str,
    italic: bool,
) -> bool {
    use windows::core::PCWSTR;
    use windows::Win32::Foundation::BOOL;
    use windows::Win32::Graphics::DirectWrite::*;
    if std::env::var_os("OXI_DW_SIMBOLD_OVERPRINT_DISABLE").is_some() {
        return false;
    }
    thread_local! {
        static SIM: std::cell::RefCell<std::collections::HashMap<(String, bool), bool>> =
            std::cell::RefCell::new(std::collections::HashMap::new());
    }
    let key = (font_family.to_string(), italic);
    if let Some(hit) = SIM.with(|k| k.borrow().get(&key).copied()) {
        return hit;
    }
    let mut ans = false;
    let mut coll: Option<IDWriteFontCollection> = doc_font_collection(dwrite_factory);
    if coll.is_some() || dwrite_factory.GetSystemFontCollection(&mut coll, BOOL(0)).is_ok() {
        if let Some(c) = coll {
            let fw: Vec<u16> = font_family.encode_utf16().chain(std::iter::once(0)).collect();
            let mut idx = 0u32;
            let mut exists = BOOL(0);
            if c.FindFamilyName(PCWSTR(fw.as_ptr()), &mut idx, &mut exists).is_ok() && exists.as_bool() {
                if let Ok(fam) = c.GetFontFamily(idx) {
                    if let Ok(font) = fam.GetFirstMatchingFont(DWRITE_FONT_WEIGHT_BOLD, DWRITE_FONT_STRETCH_NORMAL,
                        if italic { DWRITE_FONT_STYLE_ITALIC } else { DWRITE_FONT_STYLE_NORMAL })
                    {
                        // A CJK face keeps DirectWrite's emboldening: golden
                        // kojin_000505813's bold HGPｺﾞｼｯｸM lost 0.0205 overprinted
                        // (its glyphs draw one element per character, so the
                        // widened advance never overran a space).
                        ans = (font.GetSimulations().0 & DWRITE_FONT_SIMULATIONS_BOLD.0) != 0
                            && !font.HasCharacter(0x3042).map(|b| b.as_bool()).unwrap_or(false);
                    }
                }
            }
        }
    }
    SIM.with(|k| k.borrow_mut().insert(key, ans));
    ans
}

/// OXI_DW_CLOUD_FONTS (2026-11-03, default ON, opt-out _DISABLE): the faces Word
/// draws with include the Office cloud cache (%LOCALAPPDATA%\Microsoft\FontCache\
/// 4\CloudFonts\<Family>\<id>.ttf) and the per-user font folder, which the layout
/// already measures (core font::runtime, S1171) but DirectWrite's system
/// collection does not list -- the text was laid out in the real face and drawn in
/// a fallback. en/technical__014b42f2 (Poppins, a cloud font): Word's PDF embeds
/// Poppins, Oxi drew Segoe-like fallback glyphs at Poppins positions. One
/// collection = the system font set + those files; None on any error (= the
/// system collection, as before).
unsafe fn doc_font_collection(
    dwrite_factory: &windows::Win32::Graphics::DirectWrite::IDWriteFactory,
) -> Option<windows::Win32::Graphics::DirectWrite::IDWriteFontCollection> {
    use windows::core::{Interface, PCWSTR};
    use windows::Win32::Graphics::DirectWrite::*;
    thread_local! {
        static COLL: std::cell::RefCell<Option<Option<IDWriteFontCollection>>> =
            std::cell::RefCell::new(None);
    }
    if let Some(hit) = COLL.with(|c| c.borrow().clone()) {
        return hit;
    }
    let build = || -> Option<IDWriteFontCollection> {
        if std::env::var_os("OXI_DW_CLOUD_FONTS_DISABLE").is_some() {
            return None;
        }
        let local = std::env::var("LOCALAPPDATA").ok()?;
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
        files.retain(|p| p.extension().and_then(|e| e.to_str())
            .is_some_and(|e| matches!(e.to_ascii_lowercase().as_str(), "ttf" | "otf" | "ttc")));
        if files.is_empty() {
            return None;
        }
        files.sort();
        let f5: IDWriteFactory5 = dwrite_factory.cast().ok()?;
        let builder: IDWriteFontSetBuilder1 = f5.CreateFontSetBuilder().ok()?;
        builder.AddFontSet(&f5.GetSystemFontSet().ok()?).ok()?;
        for path in &files {
            let w: Vec<u16> = path.to_string_lossy().encode_utf16().chain(std::iter::once(0)).collect();
            if let Ok(file) = dwrite_factory.CreateFontFileReference(PCWSTR(w.as_ptr()), None) {
                let _ = builder.AddFontFile(&file);
            }
        }
        let set = builder.CreateFontSet().ok()?;
        let coll = f5.CreateFontCollectionFromFontSet(&set).ok()?;
        coll.cast::<IDWriteFontCollection>().ok()
    };
    let got = build();
    COLL.with(|c| *c.borrow_mut() = Some(got.clone()));
    got
}

unsafe fn dwrite_knows_family(
    dwrite_factory: &windows::Win32::Graphics::DirectWrite::IDWriteFactory,
    font_family: &str,
) -> bool {
    use windows::core::PCWSTR;
    use windows::Win32::Foundation::BOOL;
    use windows::Win32::Graphics::DirectWrite::*;
    thread_local! {
        static KNOWN: std::cell::RefCell<std::collections::HashMap<String, bool>> =
            std::cell::RefCell::new(std::collections::HashMap::new());
    }
    if let Some(hit) = KNOWN.with(|k| k.borrow().get(font_family).copied()) {
        return hit;
    }
    let mut coll: Option<IDWriteFontCollection> = doc_font_collection(dwrite_factory);
    let ans = if coll.is_none() && dwrite_factory.GetSystemFontCollection(&mut coll, BOOL(0)).is_err() {
        true // cannot tell — leave the placement alone
    } else if let Some(c) = coll {
        let fw: Vec<u16> = font_family.encode_utf16().chain(std::iter::once(0)).collect();
        let mut idx = 0u32;
        let mut exists = BOOL(0);
        match c.FindFamilyName(PCWSTR(fw.as_ptr()), &mut idx, &mut exists) {
            Ok(()) => exists.as_bool(),
            Err(_) => true,
        }
    } else {
        true
    };
    KNOWN.with(|k| k.borrow_mut().insert(font_family.to_string(), ans));
    ans
}

/// S1265: the ascent Word puts above a baseline, for the glyph-origin fix in
/// `render_text`. Loaded once — the layout keeps its own copy privately.
fn font_registry() -> &'static oxidocs_core::font::FontMetricsRegistry {
    static REG: std::sync::OnceLock<oxidocs_core::font::FontMetricsRegistry> =
        std::sync::OnceLock::new();
    REG.get_or_init(oxidocs_core::font::FontMetricsRegistry::load)
}

unsafe fn font_ascent_pt(
    dwrite_factory: &windows::Win32::Graphics::DirectWrite::IDWriteFactory,
    font_family: &str, font_size_pt: f32, bold: bool, italic: bool,
) -> f32 {
    use windows::core::*;
    use windows::Win32::Graphics::DirectWrite::*;
    let weight = if bold { DWRITE_FONT_WEIGHT_BOLD } else { DWRITE_FONT_WEIGHT_NORMAL };
    let style = if italic { DWRITE_FONT_STYLE_ITALIC } else { DWRITE_FONT_STYLE_NORMAL };
    let family_wide: Vec<u16> = font_family.encode_utf16().chain(std::iter::once(0)).collect();
    let locale_wide: Vec<u16> = "ja-jp".encode_utf16().chain(std::iter::once(0)).collect();
    let doc_coll = doc_font_collection(dwrite_factory);
    let fmt = match dwrite_factory.CreateTextFormat(
        PCWSTR(family_wide.as_ptr()), doc_coll.as_ref(), weight, style,
        DWRITE_FONT_STRETCH_NORMAL, font_size_pt * PT_TO_DIP, PCWSTR(locale_wide.as_ptr())) {
        Ok(f) => f, Err(_) => return font_size_pt * 0.8,
    };
    let text_wide: Vec<u16> = "X".encode_utf16().collect();
    let layout = match dwrite_factory.CreateTextLayout(
        &text_wide, &fmt, 1000.0, font_size_pt * 2.0 * PT_TO_DIP) {
        Ok(l) => l, Err(_) => return font_size_pt * 0.8,
    };
    let mut lcount: u32 = 0;
    let _ = layout.GetLineMetrics(None, &mut lcount);
    if lcount > 0 {
        let mut lm = vec![DWRITE_LINE_METRICS::default(); lcount as usize];
        if layout.GetLineMetrics(Some(&mut lm), &mut lcount).is_ok() {
            return lm[0].baseline / PT_TO_DIP;
        }
    }
    font_size_pt * 0.8
}

/// S771u (2026-07-09): the font's underline geometry as em fractions —
/// (offset_below_baseline, thickness). Mirrors GDI's OTM otmsUnderscorePosition/
/// Size path (which matches Word) via IDWriteFontFace::GetMetrics, so the single
/// underline is drawn at the font-correct y/thickness (fix-path B from
/// dwrite_underline_investigation_2026-05-02.md — the SetUnderline auto-draw it
/// replaces regressed −0.18). Falls back to a TNR-measured heuristic.
unsafe fn font_underline_ratios(
    dwrite_factory: &windows::Win32::Graphics::DirectWrite::IDWriteFactory,
    font_family: &str, bold: bool, italic: bool,
) -> (f32, f32, f32) {
    use windows::Win32::Graphics::DirectWrite::*;
    use windows::core::PCWSTR;
    use windows::Win32::Foundation::BOOL;
    // (offset em fraction, offset constant in pt, thickness em fraction)
    let fb = (0.10_f32, 0.0_f32, 0.05_f32);
    let mut coll: Option<IDWriteFontCollection> = None;
    if dwrite_factory.GetSystemFontCollection(&mut coll, BOOL(0)).is_err() { return fb; }
    let coll = match coll { Some(c) => c, None => return fb };
    let fw: Vec<u16> = font_family.encode_utf16().chain(std::iter::once(0)).collect();
    let mut idx = 0u32;
    let mut exists = BOOL(0);
    if coll.FindFamilyName(PCWSTR(fw.as_ptr()), &mut idx, &mut exists).is_err() || !exists.as_bool() {
        return fb;
    }
    let fam = match coll.GetFontFamily(idx) { Ok(f) => f, Err(_) => return fb };
    let weight = if bold { DWRITE_FONT_WEIGHT_BOLD } else { DWRITE_FONT_WEIGHT_NORMAL };
    let style = if italic { DWRITE_FONT_STYLE_ITALIC } else { DWRITE_FONT_STYLE_NORMAL };
    let font = match fam.GetFirstMatchingFont(weight, DWRITE_FONT_STRETCH_NORMAL, style) {
        Ok(f) => f, Err(_) => return fb,
    };
    let face = match font.CreateFontFace() { Ok(f) => f, Err(_) => return fb };
    let mut m = DWRITE_FONT_METRICS::default();
    face.GetMetrics(&mut m);
    let em = m.designUnitsPerEm as f32;
    if em <= 0.0 { return fb; }
    // S1352: a face that has a Han glyph is one Word measures the CJK way.
    let mut gi = [0u16; 1];
    let cjk = face.GetGlyphIndices(&0x4E00u32, 1, gi.as_mut_ptr()).is_ok() && gi[0] != 0;
    if cjk {
        // dy = 0.70 * winDescent * size + 0.49pt (probe: MS/SimSun/HGS 0.1198,
        // Meiryo 0.3419, Meiryo UI 0.1737, Yu 0.2275/0.2335, Malgun 0.1976,
        // YaHei 0.2036, BIZ UD 0.1078 em at 20pt -- max residual 0.09pt).
        ((m.descent as f32 / em) * 0.70, 0.49, 0.05)
    } else {
        // A Latin face keeps its own underlinePosition, which Word follows to
        // the twip (Century 0.1001 -> 0.1018, Times 0.1089 -> 0.1078).
        (((-(m.underlinePosition as f32)) / em).max(0.03), 0.0, 0.05)
    }
}

unsafe fn render_font_glyph(
    rt:&windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
    factory:&windows::Win32::Graphics::DirectWrite::IDWriteFactory,
    x:f32,baseline:f32,index:u16,advance:f32,size:f32,family:&str,bold:bool,italic:bool,color:Option<&str>
) -> windows::core::Result<()> {
    use windows::Win32::Graphics::DirectWrite::*;
    use windows::Win32::Graphics::Direct2D::Common::*;
    use windows::Win32::Foundation::{BOOL,E_FAIL};
    use windows::core::PCWSTR;
    let mut collection=None;factory.GetSystemFontCollection(&mut collection,BOOL(0))?;
    let collection=collection.ok_or_else(||windows::core::Error::from_hresult(E_FAIL))?;
    let name:Vec<u16>=family.encode_utf16().chain(std::iter::once(0)).collect();
    let mut position=0;let mut exists=BOOL(0);
    collection.FindFamilyName(PCWSTR(name.as_ptr()),&mut position,&mut exists)?;
    if !exists.as_bool(){return Err(windows::core::Error::from_hresult(E_FAIL));}
    let family=collection.GetFontFamily(position)?;
    let font=family.GetFirstMatchingFont(if bold{DWRITE_FONT_WEIGHT_BOLD}else{DWRITE_FONT_WEIGHT_NORMAL},
        DWRITE_FONT_STRETCH_NORMAL,if italic{DWRITE_FONT_STYLE_ITALIC}else{DWRITE_FONT_STYLE_NORMAL})?;
    let face=font.CreateFontFace()?;
    let value=color.unwrap_or("000000").trim_start_matches('#');
    let rgb=u32::from_str_radix(value,16).unwrap_or(0);
    let brush=rt.CreateSolidColorBrush(&D2D1_COLOR_F{r:((rgb>>16)&255) as f32/255.0,
        g:((rgb>>8)&255) as f32/255.0,b:(rgb&255) as f32/255.0,a:1.0},None)?;
    let advance=advance*PT_TO_DIP;
    let mut run=DWRITE_GLYPH_RUN{fontFace:std::mem::ManuallyDrop::new(Some(face)),
        fontEmSize:size*PT_TO_DIP,glyphCount:1,glyphIndices:&index,glyphAdvances:&advance,
        glyphOffsets:std::ptr::null(),isSideways:BOOL(0),bidiLevel:0};
    rt.DrawGlyphRun(D2D_POINT_2F{x:x*PT_TO_DIP,y:baseline*PT_TO_DIP},&run,&brush,DWRITE_MEASURING_MODE_NATURAL);
    std::mem::ManuallyDrop::drop(&mut run.fontFace);
    Ok(())
}

/// A weight-named family ("Calibri Light") that DirectWrite's collection does
/// not list by that name is one face of its base family there: draw the base
/// family at that weight rather than a fallback face (policies__003e3c66: the
/// Calibri Light body drew as Calibri Regular, wider than the layout's Light
/// advances, so the words ran together). Bold Light is the Light face
/// emboldened -- Word's PDF headings stay Calibri-Light, half as heavy as
/// Calibri Bold -- so the caller overprints it like the MS faux bold.
unsafe fn weight_named_family<'a>(
    dwrite_factory: &windows::Win32::Graphics::DirectWrite::IDWriteFactory,
    font_family: &'a str,
) -> (&'a str, Option<windows::Win32::Graphics::DirectWrite::DWRITE_FONT_WEIGHT>) {
    use windows::Win32::Graphics::DirectWrite::*;
    if std::env::var_os("OXI_DW_WEIGHT_FAMILY_DISABLE").is_some() {
        return (font_family, None);
    }
    for (suffix, weight) in [
        ("Semilight", DWRITE_FONT_WEIGHT_SEMI_LIGHT),
        ("SemiLight", DWRITE_FONT_WEIGHT_SEMI_LIGHT),
        ("ExtraLight", DWRITE_FONT_WEIGHT_EXTRA_LIGHT),
        ("Light", DWRITE_FONT_WEIGHT_LIGHT),
        ("Thin", DWRITE_FONT_WEIGHT_THIN),
    ] {
        if let Some(base) = font_family.strip_suffix(suffix).and_then(|b| b.strip_suffix(' ')) {
            if !dwrite_knows_family(dwrite_factory, font_family)
                && dwrite_knows_family(dwrite_factory, base)
            {
                return (base, Some(weight));
            }
            break;
        }
    }
    (font_family, None)
}

/// OXI_DW_GDI_FAMILY (2026-11-04, default ON, opt-out _DISABLE): a GDI family
/// name DirectWrite lists under another family -- it re-groups legacy names
/// around a style word, so «Eras Demi ITC» (ERASDEMI.TTF, name ID 1, no
/// typographic names) is the Demi face of «Eras ITC» there and FindFamilyName
/// misses it. Resolve it through GDI interop and draw that font's DirectWrite
/// family at its own weight / stretch / style. blind-J en/policies__00cb6db7:
/// «Letter-join 16» -> altName Eras Demi ITC (Word's PDF: ErasITC-Demi); Oxi laid
/// it out in Eras Demi and DirectWrite drew a fallback face, thinner and narrower.
unsafe fn gdi_named_family(
    dwrite_factory: &windows::Win32::Graphics::DirectWrite::IDWriteFactory,
    font_family: &str,
) -> Option<(String, windows::Win32::Graphics::DirectWrite::DWRITE_FONT_WEIGHT,
    windows::Win32::Graphics::DirectWrite::DWRITE_FONT_STRETCH,
    windows::Win32::Graphics::DirectWrite::DWRITE_FONT_STYLE)> {
    use windows::Win32::Foundation::BOOL;
    use windows::Win32::Graphics::DirectWrite::*;
    use windows::Win32::Graphics::Gdi::LOGFONTW;
    type Hit = Option<(String, DWRITE_FONT_WEIGHT, DWRITE_FONT_STRETCH, DWRITE_FONT_STYLE)>;
    thread_local! {
        static SEEN: std::cell::RefCell<std::collections::HashMap<String, Hit>> =
            std::cell::RefCell::new(std::collections::HashMap::new());
    }
    if std::env::var_os("OXI_DW_GDI_FAMILY_DISABLE").is_some() || font_family.is_empty() {
        return None;
    }
    if let Some(hit) = SEEN.with(|m| m.borrow().get(font_family).cloned()) {
        return hit;
    }
    let lookup = || -> Hit {
        if dwrite_knows_family(dwrite_factory, font_family) {
            return None;
        }
        let interop = dwrite_factory.GetGdiInterop().ok()?;
        let mut lf = LOGFONTW::default();
        let wide: Vec<u16> = font_family.encode_utf16().collect();
        if wide.len() >= lf.lfFaceName.len() {
            return None;
        }
        lf.lfFaceName[..wide.len()].copy_from_slice(&wide);
        lf.lfWeight = 400;
        let font = interop.CreateFontFromLOGFONT(&lf).ok()?;
        // GDI maps an unknown name to some other face: keep only an exact match.
        let mut win32: Option<IDWriteLocalizedStrings> = None;
        let mut exists = BOOL(0);
        font.GetInformationalStrings(DWRITE_INFORMATIONAL_STRING_WIN32_FAMILY_NAMES, &mut win32, &mut exists).ok()?;
        let read = |names: &IDWriteLocalizedStrings, i: u32| -> Option<String> {
            let n = names.GetStringLength(i).ok()? as usize;
            let mut buf = vec![0u16; n + 1];
            names.GetString(i, &mut buf).ok()?;
            Some(String::from_utf16_lossy(&buf[..n]))
        };
        let win32 = win32.filter(|_| exists.as_bool())?;
        let matches = (0..win32.GetCount()).any(|i| read(&win32, i)
            .is_some_and(|n| n.eq_ignore_ascii_case(font_family)));
        if !matches {
            return None;
        }
        let names = font.GetFontFamily().ok()?.GetFamilyNames().ok()?;
        let mut idx = 0u32;
        let mut found = BOOL(0);
        let en: Vec<u16> = "en-us".encode_utf16().chain(std::iter::once(0)).collect();
        let _ = names.FindLocaleName(windows::core::PCWSTR(en.as_ptr()), &mut idx, &mut found);
        let fam = read(&names, if found.as_bool() { idx } else { 0 })?;
        if fam.eq_ignore_ascii_case(font_family) {
            return None;
        }
        Some((fam, font.GetWeight(), font.GetStretch(), font.GetStyle()))
    };
    let hit = lookup();
    SEEN.with(|m| m.borrow_mut().insert(font_family.to_string(), hit.clone()));
    hit
}

unsafe fn render_text(
    rt: &windows::Win32::Graphics::Direct2D::ID2D1RenderTarget,
    dwrite_factory: &windows::Win32::Graphics::DirectWrite::IDWriteFactory,
    x_pt: f32, y_pt: f32, w_pt: f32, h_pt: f32,
    baseline_pt: Option<f32>,
    text: &str,
    font_family: &str,
    font_size_pt: f32,
    bold: bool,
    italic: bool,
    color: Option<&str>,
    strikethrough: bool,
    double_strikethrough: bool,
    double_underline: bool,
    underline: bool,
    highlight: Option<&str>,
    character_spacing_pt: f32,
    is_vertical: bool,
    text_scale_pct: f32,
    fx_shadow: bool,
    fx_emboss: bool,
    fx_imprint: bool,
    fx_outline: bool,
    fx_glow: Option<(f32, u32, f32)>,
    fx_line: Option<(f32, u32)>,
) -> windows::core::Result<()> {
    use windows::core::*;
    use windows::Win32::Graphics::Direct2D::*;
    use windows::Win32::Graphics::Direct2D::Common::*;
    use windows::Win32::Graphics::DirectWrite::*;

    if text.is_empty() {
        return Ok(());
    }

    // S1265 (2026-08-31, opt-out OXI_S1265_DISABLE): put the baseline where the
    // face the LAYOUT used wants it, not where whatever DirectWrite resolved
    // wants it. DrawTextLayout places the line at origin.y + the TEXT FORMAT's
    // own ascent, and when CreateTextFormat cannot match the family (Arial
    // Narrow — a stretch variant, not a WSS family; Aptos — an Office CLOUD
    // font outside the system collection; Franklin Gothic Medium) the glyphs
    // still map through fallback but that ascent comes from the fallback face.
    // Measured against Word's own PDF span origins on 23 faces x {11,12,20}pt
    // (`tools/metrics/_pb_baseasc.py`): DWrite's ascent is off by 1.55..3.20pt
    // on those three and within one 600-DPI quantum on the other twenty, while
    // `baseline_ascent` (S1264) is within a quantum on all 69 arms — the two
    // are statistically identical where DWrite CAN resolve (mean |Δ| 0.0386 vs
    // 0.0373pt, both max ≤ 0.12), so this is a repair of the fallback case, not
    // a new placement law. Shifting y_pt carries the glyph dump's `top` and
    // `baseline_pt` with it, so the S494 gate keeps reporting where the glyphs
    // actually land. Vertical (S489 upright CJK) stacks by the em, not off a
    // baseline, and keeps the raw origin.
    // SCOPE: only a family DirectWrite CANNOT match. Where it can, `want` and
    // `have` are the same font tables read twice and the shift is exactly 0 (13
    // corpus docs: 0 changed bytes). Where the table and DWrite genuinely
    // DISAGREE the disagreement is not a fallback bug and must not be "fixed"
    // here: Yu Gothic's DWrite ascent is 0.315em above this rule's, and the CJK
    // vertical stack (S455/S457/S614/S629) is calibrated ON TOP of the DWrite
    // number — moving it regressed bunkacontract_93901101 by −0.0999 over 9
    // pages. So the trigger is "DWrite does not know this family", not "the two
    // numbers differ", and the registry must know the face itself (otherwise we
    // would swap DWrite's fallback for the table's fallback, no better).
    // OXI_DWRITE_TABLE_ASCENT (2026-10-13, default ON, opt-out _DISABLE): the
    // baseline the LAYOUT meant (S1264's table ascent) for every face the
    // registry knows by its own entry (exact / normalized / base name), not only
    // the ones DirectWrite cannot match. 游ゴシック: DWrite's ascent is 1.30 em
    // (its hhea box), the table's 0.995 (usWin) -- Word's PDF puts the baseline
    // at top + 0.98 em (`_pb_gridbox_probe.py` GB_FONT=游ゴシック 12/18/22/24 on
    // 1ec1: the GDI renderer within 0.4, DWrite +3.8 / +5.7 / +7.3 / +7.8 =
    // 0.315 em; `_pb_txbxgrid_gen.py` 游ゴシック 18 +5.2 in all four grids). The
    // S1265 caveat (bunkacontract −0.0999 when the shift was unconditional)
    // predates S1354 / NATBOX / S1261, which place CJK lines from Word's PDFs
    // rather than on top of DWrite's number. Where the two tables agree (the
    // ＭＳ / HG / Latin faces) the shift is 0 and the output is byte-identical.
    // The face DirectWrite will actually draw (see `weight_named_family`); the
    // baseline below is measured on it, not on a fallback for the raw name.
    let (render_family, light_weight) = weight_named_family(dwrite_factory, font_family);
    let gdi_family = if light_weight.is_none() { gdi_named_family(dwrite_factory, font_family) } else { None };
    let render_family: &str = gdi_family.as_ref().map_or(render_family, |g| g.0.as_str());
    let ascent_bold = bold && light_weight.is_none();
    let table_ascent_on = std::env::var_os("OXI_DWRITE_TABLE_ASCENT_DISABLE").is_none();
    let y_pt = if is_vertical
        || std::env::var("OXI_S1265_DISABLE").is_ok()
        || (!table_ascent_on && dwrite_knows_family(dwrite_factory, font_family))
    {
        y_pt
    } else {
        let m = font_registry().get(font_family);
        let own_entry = m.family.eq_ignore_ascii_case(font_family)
            || (table_ascent_on && font_registry().knows_family(font_family));
        if own_entry {
            let want = m.baseline_ascent() * font_size_pt;
            let have = font_ascent_pt(dwrite_factory, render_family, font_size_pt, ascent_bold, italic);
            y_pt + (want - have)
        } else {
            y_pt
        }
    };

    let y_pt = if !is_vertical {
        baseline_pt.map(|b| b + 1.0
            - font_ascent_pt(dwrite_factory, render_family, font_size_pt, ascent_bold, italic))
            .unwrap_or(y_pt)
    } else {
        y_pt
    };

    // Highlight background covers the element rect before glyphs are drawn.
    if let Some(hl) = highlight {
        let (hr, hg, hb) = parse_hex_rgb(hl);
        let hl_brush = rt.CreateSolidColorBrush(&rgb_to_d2d_color(hr, hg, hb), None)?;
        let rect = D2D_RECT_F {
            left:   x_pt * PT_TO_DIP,
            top:    y_pt * PT_TO_DIP,
            right:  (x_pt + w_pt) * PT_TO_DIP,
            bottom: (y_pt + h_pt) * PT_TO_DIP,
        };
        rt.FillRectangle(&rect, &hl_brush);
    }

    // Create IDWriteTextFormat. font_size in DIPs at 96 DPI standard.
    let weight = if bold { DWRITE_FONT_WEIGHT_BOLD } else { DWRITE_FONT_WEIGHT_NORMAL };
    let style = if italic { DWRITE_FONT_STYLE_ITALIC } else { DWRITE_FONT_STYLE_NORMAL };
    // CG Times (a PostScript Times clone, not installed) → Times New Roman.
    // Without this, DWrite gets the missing "CG Times" and, under the ja-jp
    // locale, its per-char fallback renders CURLY QUOTES (U+2018-201D) in a
    // Japanese font at FULLWIDTH advance (nyserda «(“NYSERDA”)» — the ASCII
    // maps to a Latin fallback but the ambiguous quotes go CJK). Real TNR has
    // the narrow quotes so no fallback fires. Matches render_watermark's map.
    let font_family = if font_family.eq_ignore_ascii_case("CG Times")
        && std::env::var("OXI_CGTIMES_DISABLE").is_err()
    {
        "Times New Roman"
    } else { font_family };
    let (font_family, weight, light_faux_bold) = match light_weight {
        Some(w) => (render_family, w, bold),
        None => (font_family, weight, false),
    };
    let gdi_owned: String;
    // OXI_GDI_FAMILY_FAUX_BOLD (2026-11-06, default ON, opt-out _DISABLE): a GDI
    // family that is one weight of a larger DirectWrite family (Eras Demi ITC = Eras
    // ITC Demi) is its own family to Word, so bold is that face emboldened, at its
    // own advances -- not the family's Bold member. blind-J en/policies__00cb6db7's
    // bold «Letter-join 16» headings (altName Eras Demi ITC): Word's PDF draws
    // ErasITC-Demi at the Demi advances (Exceptional = 66.8); Oxi drew Eras Bold
    // ITC, 7% wider, over the layout's Demi positions and the words ran together.
    let mut gdi_faux = false;
    let (font_family, weight, gdi_stretch, gdi_style) = match gdi_family.clone() {
        Some((fam, w, st, sy)) => {
            gdi_owned = fam;
            let keep = bold && w.0 < DWRITE_FONT_WEIGHT_BOLD.0
                && std::env::var_os("OXI_GDI_FAMILY_FAUX_BOLD_DISABLE").is_none();
            gdi_faux = keep;
            (&gdi_owned[..], if bold && !keep { DWRITE_FONT_WEIGHT_BOLD } else { w }, Some(st), Some(sy))
        }
        None => (font_family, weight, None, None),
    };
    // OXI_UD_KYOKASHO_ALIAS: a renamed face drawn under its current family.
    let ud_alias = oxidocs_core::font::legacy_face_alias(font_family);
    let (font_family, weight) = match ud_alias {
        Some((base, b)) => (base, if b || bold { DWRITE_FONT_WEIGHT_BOLD } else { DWRITE_FONT_WEIGHT_NORMAL }),
        None => (font_family, weight),
    };
    let family_wide: Vec<u16> = font_family.encode_utf16()
        .chain(std::iter::once(0)).collect();
    let locale_wide: Vec<u16> = "ja-jp".encode_utf16()
        .chain(std::iter::once(0)).collect();

    // S493f (env OXI_S493F_FAUXBOLD): faux-bold for fonts WITHOUT a real bold face.
    // Word (GDI/DWrite) synthesizes bold for MS Mincho/Gothic (+~40% ink, measured
    // bold/reg=1.40); DWrite's CreateTextFormat with BOLD weight silently falls back to
    // the REGULAR face for these (no simulation) → Oxi rendered bold CJK at regular
    // weight (bold/reg=1.00). Detect "no bold face" via the system collection; if so,
    // OVERPRINT the layout at +dx (GDI's faux-bold mechanism). Latin fonts with a real
    // bold face keep it (no overprint). OXI_FAUXBOLD_DX (pt) tunes the smear.
    // DWrite's system collection reports a nominal bold FACE for MS Gothic/Mincho
    // (GetFirstMatchingFont(BOLD) returns weight 700) yet DrawTextLayout renders it at
    // REGULAR weight (clean per-line repro: bold/reg ink = 1.000 vs Word's 1.396). So the
    // collection's bold-face report is NOT a reliable "real bold renders" signal. The
    // legacy MS bitmap-era families (ＭＳ 明朝/ゴシック/Ｐ明朝/Ｐゴシック/UI Gothic) lack a
    // real bold face and need faux-bold; Word (GDI) synthesizes it (+~40% ink). SCOPED to
    // the "ＭＳ"/"MS " families only — modern CJK fonts (游ゴシック/メイリオ = Yu/Meiryo)
    // DO have a real bold face DWrite renders, so faux-bolding them would DOUBLE-bold.
    let is_ms_legacy = font_family.starts_with("ＭＳ")
        || font_family.to_ascii_lowercase().starts_with("ms ");
    // Default ON (opt-out OXI_S493F_DISABLE): faux-bold MS-legacy CJK bold to match Word.
    let sim_bold = bold && !is_ms_legacy && !light_faux_bold
        && dwrite_bold_is_simulated(dwrite_factory, font_family, italic);
    let weight = if sim_bold { DWRITE_FONT_WEIGHT_NORMAL } else { weight };
    let faux_bold: bool = (bold && is_ms_legacy && std::env::var("OXI_S493F_DISABLE").is_err())
        || light_faux_bold || sim_bold || gdi_faux;
    // dx=0.4pt overprint => bold-line ink ratio 1.41 ≈ Word's measured 1.396 (calibrated
    // on the MS Gothic/Mincho repro: REG vs BOLD lines, Word bold/reg=1.396).
    let faux_dx: f32 = std::env::var("OXI_FAUXBOLD_DX").ok()
        .and_then(|v| v.parse().ok()).unwrap_or(0.4_f32) * PT_TO_DIP;

    let doc_coll = doc_font_collection(dwrite_factory);
    let format: IDWriteTextFormat = dwrite_factory.CreateTextFormat(
        PCWSTR(family_wide.as_ptr()),
        doc_coll.as_ref(),
        weight,
        if italic { style } else { gdi_style.unwrap_or(style) },
        gdi_stretch.unwrap_or(DWRITE_FONT_STRETCH_NORMAL),
        font_size_pt * PT_TO_DIP,
        PCWSTR(locale_wide.as_ptr()),
    )?;

    // Disable wrapping for per-char elements (each char is its own element)
    format.SetWordWrapping(DWRITE_WORD_WRAPPING_NO_WRAP)?;

    // Create solid color brush
    let (r, g, b) = color.map(parse_hex_rgb).unwrap_or((0, 0, 0));
    let brush_color = rgb_to_d2d_color(r, g, b);
    let brush: ID2D1SolidColorBrush = rt.CreateSolidColorBrush(&brush_color, None)?;

    // Convert UTF-16 for DirectWrite
    let text_wide: Vec<u16> = text.encode_utf16().collect();

    // Create text layout. Width/height generous enough so text doesn't clip.
    // Use 10000 DIPs ≈ 7500pt to avoid wrapping or clipping at element bounds.
    let _ = (w_pt, h_pt); // currently unused; element bounds may be tight
    let layout_w_dip = 10000.0_f32;
    let layout_h_dip = (font_size_pt * 2.0) * PT_TO_DIP;

    let layout: IDWriteTextLayout = dwrite_factory.CreateTextLayout(
        &text_wide,
        &format,
        layout_w_dip,
        layout_h_dip,
    )?;

    // S668 (2026-06-25): DWrite's CreateTextLayout applies KERNING by default, but
    // Word does NOT kern unless the run has w:kern set. The Cambria 'Ro' pair (and
    // others) gets a ~-0.3pt kern in Oxi that Word's PDF render does not apply →
    // Latin text drifts left across the line (gen_tables: Oxi 'R' adv 6.6 vs Word
    // 6.9, → 6.83 with kern off). Disable kerning to match Word's default.
    // Default ON, opt-out OXI_S668_DISABLE.
    let render_kern = std::env::var("OXI_RENDER_KERN").is_ok()
        && DOC_KERN_ACTIVE.load(std::sync::atomic::Ordering::Relaxed);
    if std::env::var("OXI_S668_DISABLE").is_err() && !render_kern {
        if let Ok(typo) = dwrite_factory.CreateTypography() {
            let _ = typo.AddFontFeature(DWRITE_FONT_FEATURE {
                nameTag: DWRITE_FONT_FEATURE_TAG_KERNING,
                parameter: 0,
            });
            let range = DWRITE_TEXT_RANGE { startPosition: 0, length: text_wide.len() as u32 };
            let _ = layout.SetTypography(&typo, range);
        }
    }

    // OOXML w:spacing val="N" gives extra inter-glyph advance in 20ths of a
    // point. Oxi's IR converts that to points before reaching the renderer.
    // GDI applies it via SetTextCharacterExtra (one int trailing pixels per
    // char). DirectWrite's equivalent is IDWriteTextLayout1::SetCharacterSpacing
    // (leading, trailing, minAdvance, range) — putting the whole offset on
    // trailing matches GDI.
    if character_spacing_pt.abs() > 0.001 {
        if let Ok(layout1) = layout.cast::<IDWriteTextLayout1>() {
            // S627 (2026-06-19) FALSIFIED+REVERTED: a renderer-side discrete
            // error-diffused justify here was INERT (justified CJK lines are
            // ~1-char-per-fragment with character_spacing=0; the justify expansion
            // lives in the layout's frag_spacing_after, not here). The layout-side
            // version (mod.rs ~5716) was then tried and also regressed — Word's exact
            // justify bump PLACEMENT differs from error-diffusion. See mod.rs.
            let trailing = character_spacing_pt * PT_TO_DIP;
            let range = DWRITE_TEXT_RANGE { startPosition: 0, length: text_wide.len() as u32 };
            let _ = layout1.SetCharacterSpacing(0.0, trailing, 0.0, range);
        }
    }

    // S919 (2026-07-18, default ON, opt-out OXI_S919_DISABLE): DirectWrite
    // resolves Arial Narrow bold to a normal-width face on this system even
    // when the family name is explicit (requesting CONDENSED stretch is inert).
    // Word and Oxi layout agree on the narrow advance, so fit only an
    // over-wide Narrow-family render to that already-resolved element width.
    // Shrink-only avoids expanding legitimately tighter native faces.
    let ww_scale = text_scale_pct / 100.0;
    let narrow_fit_scale = if !is_vertical
        && font_family.to_ascii_lowercase().contains("narrow")
        && std::env::var("OXI_S919_DISABLE").is_err()
        && w_pt > 0.01
    {
        let mut metrics = DWRITE_TEXT_METRICS::default();
        if layout.GetMetrics(&mut metrics).is_ok() {
            let native_w_pt = metrics.widthIncludingTrailingWhitespace / PT_TO_DIP;
            let target_unscaled = if ww_scale.abs() > 0.005 {
                w_pt / ww_scale
            } else {
                w_pt
            };
            if native_w_pt > target_unscaled + 0.25 {
                (target_unscaled / native_w_pt).clamp(0.5, 1.0)
            } else {
                1.0
            }
        } else {
            1.0
        }
    } else {
        1.0
    };

    // S494: per-char EXACT positions for --dump-glyphs. HitTestTextPosition gives
    // each char's x (DIP, relative to the layout origin), which includes DWrite's
    // autoSpace + charGrid spacing — the gate-render positions. Horizontal text only.
    if !is_vertical {
        let dumping = GLYPH_DUMP.with(|g| g.borrow().is_some());
        if dumping {
            // S494 gate fix: the EXACT baseline = render origin (y_pt - 1.0) + the font's
            // DWrite ascent. GetLineMetrics[0].baseline is that ascent in DIP (what
            // DrawTextLayout uses to place the baseline below the layout-rect top). This
            // is the per-font ground truth (Calibri ~0.95em, Mincho ~0.86em), so the gate
            // no longer needs a fixed K to reconstruct it.
            let mut lcount: u32 = 0;
            let _ = layout.GetLineMetrics(None, &mut lcount);
            let asc_pt = if lcount > 0 {
                let mut lm = vec![DWRITE_LINE_METRICS::default(); lcount as usize];
                if layout.GetLineMetrics(Some(&mut lm), &mut lcount).is_ok() {
                    lm[0].baseline / PT_TO_DIP
                } else { font_size_pt * 0.8 }
            } else { font_size_pt * 0.8 };
            // Use the RENDER origin (y_pt - 1.0) — the SAME -1.0 glyph-top shift the actual
            // DrawTextLayout applies below — so the gate replicates where Oxi's product
            // ACTUALLY draws the baseline, then compares that to word_png. A/B on 4 docs
            // (0e7af/gen2_045 docGrid=none, b35/1ec1 table): including the -1.0 is decisively
            // better for the body docs (0e7af 0.784->0.905 = matches/exceeds the dwrite gate
            // = positions clean; gen2_045 0.931->0.950) and within ±0.02 (table vertical
            // noise) for the grid docs. Consistent with the `top` field (also y_pt - 1.0).
            let baseline_pt = (y_pt - 1.0) + asc_pt;
            let mut u16i: u32 = 0;
            let mut collected: Vec<(char, f32, f32, f32, f32, String)> = Vec::new();
            for ch in text.chars() {
                let mut px: f32 = 0.0;
                let mut py: f32 = 0.0;
                let mut hm = DWRITE_HIT_TEST_METRICS::default();
                let _ = layout.HitTestTextPosition(u16i, false, &mut px, &mut py, &mut hm);
                if !ch.is_whitespace() {
                    collected.push((
                        ch,
                        x_pt + (px / PT_TO_DIP) * narrow_fit_scale,
                                                // absolute x in pt (HitTest = DWrite's
                                                // actual autoSpace/charGrid positions)
                        y_pt - 1.0,             // glyph top = the dwrite RENDER origin.y
                                                // (the -1.0 glyph-top alignment fix), so the
                                                // dump matches where dwrite ACTUALLY draws =
                                                // word_png. (page-1-only bench hid this; the
                                                // DENSE continuation pages need it — 0e7af
                                                // p2 was 2px low without it.)
                        baseline_pt,            // S494: exact glyph-origin baseline y (pt)
                        font_size_pt,
                        font_family.to_string(),
                    ));
                }
                u16i += ch.len_utf16() as u32;
            }
            GLYPH_DUMP.with(|g| {
                if let Some(v) = g.borrow_mut().as_mut() {
                    if let Some(last) = v.last_mut() {
                        last.2.extend(collected);
                    }
                }
            });
        }
    }

    // DWrite glyph-top alignment fix (2026-05-03): shift origin UP 1.0pt to
    // align rendered glyph top with Oxi's IR element.y. DirectWrite's
    // DrawTextLayout places baseline at origin.y + font_ascent, with leading
    // gap above caps; the empirical 1.0pt offset is the residual between
    // Oxi IR's intended glyph-top y and DirectWrite's actual glyph-top
    // placement at default origin. Full-corpus canary swept -0.25 .. -1.25pt
    // (5 values) and -1.0pt produced peak NET +2.2198 (110 wins / 41 regs)
    // on 177-doc p.1 baseline. See pipeline_data/dwrite_origin_shift_2026-05-03.md.
    // Session 489 (2026-06-02): Japanese vertical writing (tategaki) draws CJK
    // glyphs UPRIGHT, stacked top-to-bottom. S133 (below) rotated the WHOLE run
    // 90° CW, which rotates the GLYPHS sideways too — correct only for Latin,
    // WRONG for CJK. Word keeps kanji/kana upright (pixel-confirmed on
    // 7ead52 申請者/連絡担当窓口, 2ea81a 予納する理由, 459f05, ed025c — all
    // pure-CJK vertical cell labels). Draw each char upright at its stacked y;
    // per-char vertical advance = one em (font_size), matching
    // layout::vert_para_height (Σ n_chars·font_size). Whitespace advances but
    // is not drawn. Legacy rotation kept behind OXI_S489_ROTATE_LEGACY.
    if is_vertical && std::env::var("OXI_S489_ROTATE_LEGACY").is_err() {
        // Per-char DOWN advance = one em + character_spacing (docGrid charSpace
        // 文字詰め for section vertical writing; 0 for tbRlV cells).
        let adv_dip = (font_size_pt + character_spacing_pt) * PT_TO_DIP;
        // Centre each full-width glyph (advance ≈ one em) horizontally within
        // the cell content column [x_pt, x_pt+w_pt] — Word centres tategaki
        // labels in their column. w_pt is the cell content width.
        let cx_dip = (x_pt + ((w_pt - font_size_pt) * 0.5).max(0.0)) * PT_TO_DIP;
        // OXI_VERT_GLYPH_TOP (2026-11-21, opt-in): an upright
        // vertical glyph's em box starts at the element top. The 1pt lift is the
        // horizontal glyph-top fix; `_pb_vert_top_gen.py` (tbRl, «対», 16..96pt, Word
        // PDF vs this renderer, first ink row at 600dpi) puts ＭＳ 明朝 and
        // HGP創英角ﾎﾟｯﾌﾟ体 exactly 0.96..1.08 above Word at every size.
        // Opt-in (OXI_VERT_GLYPH_TOP=1) until the メイリオ rule is derived: Word draws
        // メイリオ 0.023 x fs higher than ＭＳ 明朝 relative to this renderer, and the old
        // lift happened to cancel it (ja/educational__047ff775 / 015355870669 -0.013 / -0.009).
        let lift = if std::env::var("OXI_VERT_GLYPH_TOP").map_or(false, |v| v == "1") { 0.0 } else { 1.0 };
        let mut yy = (y_pt - lift) * PT_TO_DIP;
        for ch in text.chars() {
            if !ch.is_whitespace() {
                // OXI_VERT_FORMS: vertical presentation forms; the long-vowel
                // mark and dashes turn a quarter about the cell's top right.
                let rotated = oxidocs_core::font::vertical_rotated_char(ch);
                // OXI_DW_VERT_FEATURE (2026-11-02, default ON, opt-out _DISABLE):
                // the vertical form comes from the face's own `vert` substitution,
                // not the U+FE1x presentation code points -- ＭＳ 明朝/ゴシック carry
                // no U+FE10..FE48, so DirectWrite drew a fallback face's glyph
                // left of centre. ja/reference__6358c5e9 (tbRl section, ＭＳ 明朝):
                // Word's 、。 sit in the cell's upper right.
                let vert_feature = !rotated
                    && oxidocs_core::font::vertical_presentation_form(ch).is_some()
                    && std::env::var_os("OXI_DW_VERT_FEATURE_DISABLE").is_none();
                let v = if rotated || vert_feature { ch } else { oxidocs_core::font::vertical_presentation_form(ch).unwrap_or(ch) };
                let cw: Vec<u16> = v.to_string().encode_utf16().collect();
                if let Ok(clayout) = dwrite_factory.CreateTextLayout(
                    &cw, &format, layout_w_dip, layout_h_dip,
                ) {
                    if vert_feature {
                        if let Ok(typo) = dwrite_factory.CreateTypography() {
                            let _ = typo.AddFontFeature(DWRITE_FONT_FEATURE {
                                nameTag: DWRITE_FONT_FEATURE_TAG_VERTICAL_WRITING,
                                parameter: 1,
                            });
                            let _ = clayout.SetTypography(&typo, DWRITE_TEXT_RANGE {
                                startPosition: 0,
                                length: cw.len() as u32,
                            });
                        }
                    }
                    if rotated {
                        let mut saved = windows::Foundation::Numerics::Matrix3x2::default();
                        rt.GetTransform(&mut saved);
                        let pivot = D2D_POINT_2F { x: cx_dip + font_size_pt * PT_TO_DIP, y: yy };
                        let mut rot = windows::Foundation::Numerics::Matrix3x2::default();
                        windows::Win32::Graphics::Direct2D::D2D1MakeRotateMatrix(90.0, pivot, &mut rot);
                        rt.SetTransform(&(rot * saved));
                        rt.DrawTextLayout(pivot, &clayout, &brush, D2D1_DRAW_TEXT_OPTIONS_NONE);
                        rt.SetTransform(&saved);
                        yy += adv_dip;
                        continue;
                    }
                    let corigin = D2D_POINT_2F { x: cx_dip, y: yy };
                    rt.DrawTextLayout(
                        corigin, &clayout, &brush, D2D1_DRAW_TEXT_OPTIONS_NONE);
                    if faux_bold {
                        let c2 = D2D_POINT_2F { x: cx_dip + faux_dx, y: yy };
                        rt.DrawTextLayout(c2, &clayout, &brush, D2D1_DRAW_TEXT_OPTIONS_NONE);
                    }
                }
            }
            yy += adv_dip;
        }
        return Ok(());
    }
    // Session 133 (2026-05-20): vertical writing rotation (LEGACY — see S489).
    // For tbRlV cells: apply a 90° CW rotation around the pivot point
    // (x_pt + font_size_pt, y_pt). Pre-rotation, text would extend
    // rightward from this pivot; post-rotation, it extends downward
    // (and the rotated glyphs occupy x ∈ [x_pt, x_pt + font_size_pt],
    // matching the cell's right-edge anchor convention from GDI S132).
    let prior_transform = if is_vertical {
        let mut saved = windows::Foundation::Numerics::Matrix3x2::default();
        rt.GetTransform(&mut saved);
        let pivot = D2D_POINT_2F {
            x: (x_pt + font_size_pt) * PT_TO_DIP,
            y: y_pt * PT_TO_DIP,
        };
        let mut rot = windows::Foundation::Numerics::Matrix3x2::default();
        windows::Win32::Graphics::Direct2D::D2D1MakeRotateMatrix(90.0, pivot, &mut rot);
        rt.SetTransform(&rot);
        Some(saved)
    } else {
        None
    };

    let origin = if is_vertical {
        // Draw at pivot point; rotation matrix maps it to itself.
        // Text extends rightward in local frame, which after rotation
        // becomes downward in screen frame.
        D2D_POINT_2F {
            x: (x_pt + font_size_pt) * PT_TO_DIP,
            y: (y_pt - 1.0) * PT_TO_DIP,
        }
    } else {
        // Original origin: DWrite glyph-top alignment fix (2026-05-03)
        // shifts y up by 1pt; see comment in pre-S133 code path.
        D2D_POINT_2F {
            x: x_pt * PT_TO_DIP,
            y: (y_pt - 1.0) * PT_TO_DIP,
        }
    };

    // S529 (coverage): w:w character-width scaling (text_scale %). The layout
    // already narrows the per-char ADVANCE to text_scale%, but the renderer was
    // drawing each glyph at FULL width within the narrowed slot → CJK glyphs
    // overlapped/crammed for w:w<100 (and were spread for >100). Word compresses
    // each GLYPH horizontally. Apply a horizontal scale = text_scale/100 around
    // the glyph's left edge (origin.x) so the glyph fills exactly its (already
    // scaled) advance. Skips vertical text. Affects 5 corpus docs using <w:w>.
    let render_scale = ww_scale * narrow_fit_scale;
    let ww_applied = !is_vertical && (render_scale - 1.0).abs() > 0.005;
    let ww_saved = if ww_applied {
        let mut saved = windows::Foundation::Numerics::Matrix3x2::default();
        rt.GetTransform(&mut saved);
        let ax = origin.x; // left edge anchor (DIP)
        let m = windows::Foundation::Numerics::Matrix3x2 {
            M11: render_scale, M12: 0.0, M21: 0.0, M22: 1.0,
            M31: ax * (1.0 - render_scale), M32: 0.0,
        };
        rt.SetTransform(&(m * saved));
        Some(saved)
    } else { None };

    // S702 (2026-06-30): faithful Word character effects (shadow/emboss/imprint/
    // outline). Extra passes drawn UNDER the main glyph + the main glyph re-coloured.
    let pt2 = PT_TO_DIP;
    if fx_shadow {
        // Drop shadow: a 50%-gray copy ~1pt down-right, under the text.
        if let Ok(sh) = rt.CreateSolidColorBrush(&rgb_to_d2d_color(128, 128, 128), None) {
            let so = D2D_POINT_2F { x: origin.x + pt2, y: origin.y + pt2 };
            rt.DrawTextLayout(so, &layout, &sh, D2D1_DRAW_TEXT_OPTIONS_NONE);
        }
    }
    if fx_emboss || fx_imprint {
        // Raised (emboss) / sunken (imprint): a dark edge offset diagonally; the
        // main glyph is re-coloured light below so the 3D bevel reads on a white page.
        if let Ok(dk) = rt.CreateSolidColorBrush(&rgb_to_d2d_color(96, 96, 96), None) {
            let (dx, dy) = if fx_emboss { (0.7, 0.7) } else { (-0.7, -0.7) };
            let so = D2D_POINT_2F { x: origin.x + dx * pt2, y: origin.y + dy * pt2 };
            rt.DrawTextLayout(so, &layout, &dk, D2D1_DRAW_TEXT_OPTIONS_NONE);
        }
    }
    if fx_outline {
        // Hollow text: draw the glyph in the text colour offset in 8 directions
        // (a thick border ring), then the main pass (re-coloured white) fills the
        // interior — leaving an outline.
        for (dx, dy) in [(-0.8, 0.0), (0.8, 0.0), (0.0, -0.8), (0.0, 0.8),
                         (-0.6, -0.6), (0.6, -0.6), (-0.6, 0.6), (0.6, 0.6)] {
            let oo = D2D_POINT_2F { x: origin.x + dx * pt2, y: origin.y + dy * pt2 };
            rt.DrawTextLayout(oo, &layout, &brush, D2D1_DRAW_TEXT_OPTIONS_NONE);
        }
    }
    // OXI_TEXT_GLOW: the halo is the glyphs pushed out by a fifth of the radius
    // (copies on a ring of 16 directions) in the glow colour, composited once at
    // 0.7 x its opacity -- the visible core of Word's blurred glow (045bc787's
    // header region SSIM 0.6255 none / 0.6314 outline only / 0.6386 this; the
    // full radius at the full opacity 0.6160). The text outline is one ring at
    // half the line width.
    let rgb = |c: u32| ((c >> 16) as u8, (c >> 8) as u8, c as u8);
    if let Some((rad, c, alpha)) = fx_glow {
        let (r, g, b) = rgb(c);
        if let Ok(gb) = rt.CreateSolidColorBrush(&rgb_to_d2d_color(r, g, b), None) {
            let params = D2D1_LAYER_PARAMETERS {
                contentBounds: D2D_RECT_F { left: -1.0e6, top: -1.0e6, right: 1.0e6, bottom: 1.0e6 },
                geometricMask: std::mem::ManuallyDrop::new(None),
                maskAntialiasMode: D2D1_ANTIALIAS_MODE_PER_PRIMITIVE,
                maskTransform: windows::Foundation::Numerics::Matrix3x2::identity(),
                opacity: alpha.clamp(0.0, 1.0) * 0.7,
                opacityBrush: std::mem::ManuallyDrop::new(None),
                layerOptions: D2D1_LAYER_OPTIONS_NONE,
            };
            // on a highlight the halo stays inside the highlighted box (Word's
            // effect bitmap for 045bc787's header ends at the highlight edges)
            let clip = highlight.is_some();
            if clip {
                rt.PushAxisAlignedClip(&D2D_RECT_F {
                    left: x_pt * PT_TO_DIP, top: y_pt * PT_TO_DIP,
                    right: (x_pt + w_pt) * PT_TO_DIP, bottom: (y_pt + h_pt) * PT_TO_DIP,
                }, D2D1_ANTIALIAS_MODE_ALIASED);
            }
            rt.PushLayer(&params, None);
            for ring in [0.2f32] {
                for k in 0..16 {
                    let a = (k as f32) * std::f32::consts::PI / 8.0;
                    let oo = D2D_POINT_2F {
                        x: origin.x + a.cos() * rad * ring * pt2,
                        y: origin.y + a.sin() * rad * ring * pt2,
                    };
                    rt.DrawTextLayout(oo, &layout, &gb, D2D1_DRAW_TEXT_OPTIONS_NONE);
                }
            }
            rt.PopLayer();
            if clip {
                rt.PopAxisAlignedClip();
            }
        }
    }
    if let Some((w, c)) = fx_line {
        let (r, g, b) = rgb(c);
        if let Ok(lb) = rt.CreateSolidColorBrush(&rgb_to_d2d_color(r, g, b), None) {
            let d = (w * 0.5).max(0.25) * pt2;
            for k in 0..8 {
                let a = (k as f32) * std::f32::consts::PI / 4.0;
                let oo = D2D_POINT_2F { x: origin.x + a.cos() * d, y: origin.y + a.sin() * d };
                rt.DrawTextLayout(oo, &layout, &lb, D2D1_DRAW_TEXT_OPTIONS_NONE);
            }
        }
    }
    let effect_main: Option<ID2D1SolidColorBrush> = if fx_outline {
        rt.CreateSolidColorBrush(&rgb_to_d2d_color(255, 255, 255), None).ok()
    } else if fx_emboss || fx_imprint {
        rt.CreateSolidColorBrush(&rgb_to_d2d_color(200, 200, 200), None).ok()
    } else { None };
    let main_brush: &ID2D1SolidColorBrush = effect_main.as_ref().unwrap_or(&brush);
    rt.DrawTextLayout(
        origin,
        &layout,
        main_brush,
        D2D1_DRAW_TEXT_OPTIONS_NONE,
    );
    // S493f: faux-bold overprint (no real bold face) — second pass +faux_dx right.
    if faux_bold {
        let o2 = D2D_POINT_2F { x: origin.x + faux_dx, y: origin.y };
        rt.DrawTextLayout(o2, &layout, main_brush, D2D1_DRAW_TEXT_OPTIONS_NONE);
    }
    if let Some(saved) = ww_saved {
        rt.SetTransform(&saved);
    }

    // Restore prior transform if we changed it for rotation.
    if let Some(saved) = prior_transform {
        rt.SetTransform(&saved);
    }

    // Strikethrough drawn manually as a horizontal line spanning the element
    // width — matches GDI's MoveToEx/LineTo path. DirectWrite's SetStrikethrough
    // skips whitespace, which breaks Oxi's per-char element model. (Single
    // underline intentionally not ported — both SetUnderline and DrawLine
    // variants regressed -0.18 net p.1 SSIM on 19 underline-containing baseline
    // docs in the 2026-05-02 canary; see
    // pipeline_data/dwrite_underline_investigation_2026-05-02.md. Double
    // underline (w:val="double") is scoped to one baseline doc — 1ec1091177b1
    // — and rendered explicitly below per fix-path B from the same investigation.)
    if strikethrough || double_strikethrough {
        let mut count: u32 = 0;
        let _ = layout.GetLineMetrics(None, &mut count);
        let baseline_dip = if count > 0 {
            let mut metrics = vec![DWRITE_LINE_METRICS::default(); count as usize];
            if layout.GetLineMetrics(Some(&mut metrics), &mut count).is_ok() {
                metrics[0].baseline
            } else { font_size_pt * PT_TO_DIP * 0.8 }
        } else { font_size_pt * PT_TO_DIP * 0.8 };
        let thickness = (font_size_pt * PT_TO_DIP * 0.06).max(1.0);
        let y_dip = y_pt * PT_TO_DIP + baseline_dip - baseline_dip * 0.30;
        let x_start = x_pt * PT_TO_DIP;
        let x_end = (x_pt + w_pt) * PT_TO_DIP;
        if double_strikethrough {
            // R66 v1: two parallel lines centered on the single-strike y.
            // Gap mirrors the double_underline heuristic below (font_size * 0.08).
            let gap_dip = (font_size_pt * PT_TO_DIP * 0.08).max(1.0);
            let y1 = y_dip - gap_dip * 0.5;
            let y2 = y_dip + gap_dip * 0.5;
            rt.DrawLine(
                D2D_POINT_2F { x: x_start, y: y1 },
                D2D_POINT_2F { x: x_end,   y: y1 },
                &brush, thickness, None,
            );
            rt.DrawLine(
                D2D_POINT_2F { x: x_start, y: y2 },
                D2D_POINT_2F { x: x_end,   y: y2 },
                &brush, thickness, None,
            );
        } else {
            rt.DrawLine(
                D2D_POINT_2F { x: x_start, y: y_dip },
                D2D_POINT_2F { x: x_end,   y: y_dip },
                &brush, thickness, None,
            );
        }
    }

    // S771u (2026-07-09): single underline via explicit DrawLine at the font's
    // underline position (fix-path B — mirrors GDI, which matches Word). The
    // per-element DrawLine underlines whitespace/tab elements too (the
    // signature-line idiom: underlined U+0020/U+3000/tab runs), which DWrite's
    // SetUnderline auto-draw (the reverted −0.18 patch) got wrong. Opt-in
    // OXI_UNDERLINE while canary-validating the 19 underline docs.
    if underline && std::env::var("OXI_UNDERLINE").ok().as_deref() == Some("1") {
        let mut count: u32 = 0;
        let _ = layout.GetLineMetrics(None, &mut count);
        let baseline_dip = if count > 0 {
            let mut metrics = vec![DWRITE_LINE_METRICS::default(); count as usize];
            if layout.GetLineMetrics(Some(&mut metrics), &mut count).is_ok() {
                metrics[0].baseline
            } else { font_size_pt * PT_TO_DIP * 0.8 }
        } else { font_size_pt * PT_TO_DIP * 0.8 };
        let (off_ratio, off_pt, th_ratio) = font_underline_ratios(dwrite_factory, font_family, bold, italic);
        // OXI_UL_YADJ (pt): position nudge for experiments. Default 0 = the raw
        // font-metric position, which is the best SIMPLE version (canary net
        // +0.0037). A global nudge does NOT clean it up: −0.75 aligns 2ea81a
        // (DWrite underlinePosition ~0.75pt low there) but BREAKS d77a/c7b923/
        // ed025 (correct at 0) → net −0.0345. The correct offset is per-font/
        // per-doc, so clean default-ON needs per-font handling, not one nudge.
        let yadj: f32 = std::env::var("OXI_UL_YADJ").ok().and_then(|v| v.parse().ok()).unwrap_or(0.0);
        // S1352: measure from the SAME origin the glyphs are drawn at. The
        // horizontal origin carries the 2026-05-03 glyph-top alignment shift
        // (y_pt - 1.0), and the underline was measuring from y_pt -- so every
        // rule sat a point below its own text (2ea81a's rules: Word 180.5 /
        // 210.5 / 240.5, Oxi 182.2 / 211.9 / 242.2).
        let ul_y = origin.y + baseline_dip + (off_ratio * font_size_pt + off_pt + yadj) * PT_TO_DIP;
        // S1352: the floor is ONE DEVICE PIXEL, not one DIP. At 150dpi a DIP is
        // 1.5625px, so the old floor drew Word's 0.48pt rule (1px) two pixels
        // thick -- 2ea81a's every underlined line was a double-weight rule.
        let mut dpi_x = 96.0f32;
        let mut dpi_y = 96.0f32;
        rt.GetDpi(&mut dpi_x, &mut dpi_y);
        let device_px_dip = 96.0 / dpi_x.max(1.0);
        let thickness = (th_ratio * font_size_pt * PT_TO_DIP).max(device_px_dip);
        if std::env::var("OXI_DBG_UL").is_ok() {
            eprintln!("[UL] p{} fam={} size={:.2} x={:.2}..{:.2} y={:.2} ul_y={:.2}pt th={:.2}pt {:?}",
                std::env::var("OXI_DBG_PAGE").unwrap_or_default(),
                font_family, font_size_pt, x_pt, x_pt + w_pt, y_pt,
                ul_y / PT_TO_DIP, thickness / PT_TO_DIP,
                text.chars().take(8).collect::<String>());
        }
        rt.DrawLine(
            D2D_POINT_2F { x: x_pt * PT_TO_DIP, y: ul_y },
            D2D_POINT_2F { x: (x_pt + w_pt) * PT_TO_DIP, y: ul_y },
            &brush, thickness, None,
        );
    }

    if double_underline {
        let mut count: u32 = 0;
        let _ = layout.GetLineMetrics(None, &mut count);
        let baseline_dip = if count > 0 {
            let mut metrics = vec![DWRITE_LINE_METRICS::default(); count as usize];
            if layout.GetLineMetrics(Some(&mut metrics), &mut count).is_ok() {
                metrics[0].baseline
            } else { font_size_pt * PT_TO_DIP * 0.8 }
        } else { font_size_pt * PT_TO_DIP * 0.8 };
        // S493g (2026-06-04): the two underlines were touching ("looks like one line").
        // Word's double underline (1ec1 20pt title, pixel-measured @150dpi): two ~2px lines,
        // 5px center-to-center with a clear ~3px gap. Old gap 0.08·fs (center-to-center) ≈ the
        // 0.06·fs thickness → edge-to-edge ~0 → merged. Match Word: gap 0.12·fs (center 5px),
        // thinner lines 0.05·fs (~2px). Opt-out OXI_S493G_DISABLE restores the old 0.08/0.06.
        let legacy_du = std::env::var("OXI_S493G_DISABLE").is_ok();
        // S1353 (2026-09-07): for a CJK-covered face Word puts the FIRST rule
        // exactly where a single underline goes and the second `size/10` below
        // it, both at the single underline's thickness -- `_pb_underline_probe.py`
        // with UL_KIND=double: MS Gothic/Mincho 10/12/20pt give 1.44+1.08,
        // 1.68+1.20, 2.40+2.04, and the first column is the single-underline
        // table to the twip. The old 0.15/0.12 pair put 1ec1's 20pt title rules
        // at 3.00/5.40 against Word's 2.40/4.44. A Latin face keeps the old
        // geometry: Word draws ITS double underline differently again (two
        // half-thickness rules straddling the single position, Century 10pt
        // 0.48/1.68 at 0.24 thick), which no corpus document exercises.
        let (off_ratio, off_pt, th_ratio) = font_underline_ratios(dwrite_factory, font_family, bold, italic);
        // Opt-in until 1ec1's title line is placed right: its 20pt title sits
        // 1.44pt ABOVE Word's (the whole line, ink included -- Word centres a
        // 20pt em box in the two 17.85pt grid lines it needs), and the old
        // 0.15/0.12 geometry happened to cancel that. Correct rules on a wrong
        // line score worse than wrong rules on a wrong line.
        let s1353 = off_pt > 0.0 && std::env::var("OXI_S1353").ok().as_deref() == Some("1");
        let mut dpi_x = 96.0f32;
        let mut dpi_y = 96.0f32;
        rt.GetDpi(&mut dpi_x, &mut dpi_y);
        let device_px_dip = 96.0 / dpi_x.max(1.0);
        let thickness = if s1353 {
            (th_ratio * font_size_pt * PT_TO_DIP).max(device_px_dip)
        } else {
            (font_size_pt * PT_TO_DIP * if legacy_du { 0.06 } else { 0.05 }).max(1.0)
        };
        let offset_dip = if s1353 {
            (off_ratio * font_size_pt + off_pt) * PT_TO_DIP
        } else {
            (font_size_pt * PT_TO_DIP * 0.15).max(1.0)
        };
        let gap_dip = if s1353 {
            font_size_pt * PT_TO_DIP * 0.102
        } else {
            (font_size_pt * PT_TO_DIP * if legacy_du { 0.08 } else { 0.12 }).max(1.0)
        };
        let y1_dip = if s1353 { origin.y } else { y_pt * PT_TO_DIP } + baseline_dip + offset_dip;
        let y2_dip = y1_dip + gap_dip;
        let x_start = x_pt * PT_TO_DIP;
        let x_end = (x_pt + w_pt) * PT_TO_DIP;
        rt.DrawLine(
            D2D_POINT_2F { x: x_start, y: y1_dip },
            D2D_POINT_2F { x: x_end,   y: y1_dip },
            &brush, thickness, None,
        );
        rt.DrawLine(
            D2D_POINT_2F { x: x_start, y: y2_dip },
            D2D_POINT_2F { x: x_end,   y: y2_dip },
            &brush, thickness, None,
        );
    }

    Ok(())
}

#[cfg(windows)]
unsafe fn save_wic_bitmap_as_png(
    wic_factory: &windows::Win32::Graphics::Imaging::IWICImagingFactory,
    src_bitmap: &windows::Win32::Graphics::Imaging::IWICBitmap,
    path: &str,
    out_w: u32,
    out_h: u32,
) -> windows::core::Result<()> {
    use windows::core::*;
    use windows::Win32::Graphics::Imaging::*;

    // If supersampled, downscale via WIC scaler to output dimensions
    let mut src_w: u32 = 0;
    let mut src_h: u32 = 0;
    src_bitmap.GetSize(&mut src_w, &mut src_h)?;

    // S623 (2026-06-19): downscale filter knob. Fant (default) is area-averaging =
    // SOFT (spreads glyph ink ~8% wider than Word's MuPDF analytic rasterization).
    // OXI_DOWNSCALE={fant|cubic|hqcubic|linear} to test a sharper downscale toward
    // MuPDF's crisper coverage. Gated on full-corpus ssim_ab.
    let interp = match std::env::var("OXI_DOWNSCALE").ok().as_deref() {
        Some("cubic") => WICBitmapInterpolationModeCubic,
        Some("hqcubic") => WICBitmapInterpolationModeHighQualityCubic,
        Some("linear") => WICBitmapInterpolationModeLinear,
        _ => WICBitmapInterpolationModeFant,
    };
    let source: IWICBitmapSource = if src_w != out_w || src_h != out_h {
        let scaler = wic_factory.CreateBitmapScaler()?;
        scaler.Initialize(
            src_bitmap,
            out_w,
            out_h,
            interp,
        )?;
        scaler.cast()?
    } else {
        src_bitmap.cast()?
    };

    // Create stream — use Windows-style path separators
    let win_path: String = path.replace('/', "\\");
    let stream: IWICStream = wic_factory.CreateStream()?;
    let path_wide: Vec<u16> = win_path.encode_utf16().chain(std::iter::once(0)).collect();
    // GENERIC_WRITE = 0x40000000 (no need for full FILE_GENERIC_WRITE mask)
    stream.InitializeFromFilename(
        PCWSTR(path_wide.as_ptr()),
        0x40000000,
    )?;

    // Create PNG encoder
    let encoder: IWICBitmapEncoder = wic_factory.CreateEncoder(
        &GUID_ContainerFormatPng,
        std::ptr::null(),
    )?;
    encoder.Initialize(&stream, WICBitmapEncoderNoCache)?;

    let mut frame: Option<IWICBitmapFrameEncode> = None;
    let mut bag: Option<windows::Win32::System::Com::StructuredStorage::IPropertyBag2> = None;
    encoder.CreateNewFrame(&mut frame, &mut bag)?;
    let frame = frame.unwrap();
    frame.Initialize(bag.as_ref())?;
    frame.SetSize(out_w, out_h)?;

    // Use 32bpp BGRA pixel format (PNG supports it)
    let mut pixel_format = GUID_WICPixelFormat32bppBGRA;
    frame.SetPixelFormat(&mut pixel_format)?;

    frame.WriteSource(&source, std::ptr::null())?;
    frame.Commit()?;
    encoder.Commit()?;

    Ok(())
}

/// S494: per-char EXACT glyph positions (pt) from DirectWrite. Same schema as the
/// GDI --dump-glyphs so oxi_via_mupdf.py consumes either. dwrite positions include
/// DWrite's autoSpace + charGrid (the gate render), so faithful for tables too.
fn dump_glyphs_json(pages: &[(f32, f32, Vec<(char, f32, f32, f32, f32, String)>)], path: &str) {
    use std::fmt::Write;
    let mut out = String::from("{\n  \"pages\": [\n");
    for (pi, (pw, ph, glyphs)) in pages.iter().enumerate() {
        if pi > 0 { out.push_str(",\n"); }
        write!(&mut out, "    {{\"page\": {}, \"width\": {:.3}, \"height\": {:.3}, \"glyphs\": [\n",
               pi + 1, pw, ph).unwrap();
        let mut first = true;
        for (ch, x, top, baseline, fs, fam) in glyphs {
            let esc_ch = match *ch { '\\' => "\\\\".to_string(), '"' => "\\\"".to_string(), c => c.to_string() };
            let esc_fam = fam.replace('\\', "\\\\").replace('"', "\\\"");
            if !first { out.push_str(",\n"); }
            first = false;
            write!(&mut out,
                "      {{\"char\": \"{}\", \"x\": {:.3}, \"top\": {:.3}, \"baseline\": {:.3}, \"font_size\": {:.2}, \"font_family\": \"{}\"}}",
                esc_ch, x, top, baseline, fs, esc_fam).unwrap();
        }
        out.push_str("\n    ]}");
    }
    out.push_str("\n  ]\n}\n");
    std::fs::write(path, out).expect("Failed to write dump-glyphs JSON");
}

fn dump_layout_json(result: &oxidocs_core::layout::LayoutResult, path: &str) {
    // Reuse format from oxi-gdi-renderer for compatibility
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
            let cpi_json = el.cell_paragraph_index.map(|v| v.to_string()).unwrap_or_else(|| "null".to_string());
            let cri_json = el.cell_row_index.map(|v| v.to_string()).unwrap_or_else(|| "null".to_string());
            let cci_json = el.cell_col_index.map(|v| v.to_string()).unwrap_or_else(|| "null".to_string());
            // Session 73 Phase B: emit text_y_off for Y-convention refactor.
            // See memory/session71_y_convention_refactor_design.md.
            // S724: emit "vert": true for vertical text (see GDI dump).
            let vert_json = if vert { ", \"vert\": true" } else { "" };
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
            let source_json = format!("{}{}{}",source_json,font_identity_json,el.font_glyph.map(|g|
                format!(", \"font_glyph\": {}, \"baseline_offset\": {:.6}",serde_json::to_string(&g).unwrap(),el.baseline_offset.unwrap_or(0.0))).unwrap_or_default());
            write!(&mut out,
                "      {{\"type\": \"{}\", \"x\": {:.3}, \"y\": {:.3}, \"w\": {:.3}, \"h\": {:.3}, \"text\": {}, \"font_size\": {:.2}, \"para_idx\": {}, \"run_idx\": {}, \"char_offset\": {}, \"cell_para_idx\": {}, \"cell_row_idx\": {}, \"cell_col_idx\": {}, \"text_y_off\": {:.3}{}{}}}",
                kind, el.x, el.y, el.width, el.height, text_json, font_size, pi_json, ri_json, co_json, cpi_json, cri_json, cci_json, el.text_y_off, vert_json, source_json).unwrap();
        }
        out.push_str("\n    ]}");
    }
    out.push_str("\n  ]\n}\n");
    std::fs::write(path, out).expect("Failed to write dump-layout JSON");
}
