// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet};

/// A lookup owns dynamically registered metrics while callers use them.
/// Embedded catalogue metrics remain borrowed from their existing owner.
#[derive(Clone)]
pub enum FontMetricsRef<'a> {
    Borrowed(&'a FontMetrics),
    Registered(std::sync::Arc<FontMetrics>),
}

impl std::ops::Deref for FontMetricsRef<'_> {
    type Target = FontMetrics;
    fn deref(&self) -> &Self::Target {
        match self { Self::Borrowed(metrics) => metrics, Self::Registered(metrics) => metrics }
    }
}

impl<'a> From<&'a FontMetrics> for FontMetricsRef<'a> {
    fn from(metrics: &'a FontMetrics) -> Self { Self::Borrowed(metrics) }
}

impl<'a> From<std::sync::Arc<FontMetrics>> for FontMetricsRef<'a> {
    fn from(metrics: std::sync::Arc<FontMetrics>) -> Self { Self::Registered(metrics) }
}

pub mod runtime;
pub(crate) mod program_math;
mod glyph_bounds;
pub use glyph_bounds::static_glyph_bounds;
pub(crate) mod cjk_fallback;
pub(crate) mod system_spacing_fallback;
mod catalog;
mod gdi_widths;
pub(crate) use catalog::{CatalogGlyphMetrics, glyph_metrics as catalog_glyph_metrics, glyph_corner_kern as catalog_glyph_corner_kern, glyph_face_metrics as catalog_glyph_face_metrics, glyph_rule_thickness as catalog_glyph_rule_thickness, glyph_strikeout as catalog_glyph_strikeout};
pub use catalog::{MissingCatalogMember, take_missing_members as take_missing_catalog_members, register_member as register_catalog_member};
pub use catalog::glyph_strikeout as font_strikeout;
pub use catalog::{DeviceFontMetrics, glyph_device_metrics as font_device_metrics, glyph_device_metadata as font_device_metadata};
pub mod shape;
pub mod math_constants;
pub mod math_glyphs;
pub mod math_stretch;
pub mod math_script_glyphs;
pub mod math_kern;
pub mod math_substitute;
pub use math_constants::{MathConstants, MathTable};
pub use math_glyphs::{GlyphVariant, MathGlyphTables};
pub use math_substitute::{math_substitute, math_substitute_str};

fn default_upm() -> u16 {
    2048
}

/// S546 (2026-06-11): UPM=256 halfwidth chars (ASCII digits/letters AND
/// halfwidth katakana) advance exactly fontSize/2 in Word's layout space —
/// NOT floor-to-10tw (the 2026-04-11 rule, falsified by the S546 fs-sweep:
/// MS Mincho 10.5pt digit/letter/ｱｲｳ all measure 5.25 mid-cluster at
/// fs 9/10.5/12/14; repro_s546_digit_sweep.py). The old "5.0 not 5.25"
/// S1445 (2026-09-17, default ON, opt-out OXI_S1445_DISABLE): vertical (tbRl)
/// text advances each character by the face's own vertical advance table —
/// for the proportional faces (ＭＳ Ｐ明朝 / ＭＳ Ｐゴシック) that is the
/// proportional width Word uses (COM, tests/fixtures/vprop, 18 arms: ふ 9.75
/// と 10.5 、7.5 at 11pt = the hmtx widths snapped to 0.75; the full-width
/// faces stay at the em). The former opt-in OXI_VERTICAL_FONT_ADVANCE still
/// forces it on.
/// S1447 (2026-09-17, default ON, opt-out OXI_S1447_DISABLE): a vertical (tbRl)
/// section under `docGrid type="snapToChars"` advances every character by the
/// grid pitch = document default size + charSpace/4096 (COM, tests/fixtures/
/// vchargrid, 7 arms: 10.5+12.065 -> 22.5/23.25 for 10 / 10.5 / 12pt runs alike,
/// charSpace 0 -> the em, 2pt -> 12.75/12.0, 5pt -> 15.75/15.0) and each column
/// by the line pitch. creative__3d2bf04c packed three pages into one without it.
/// The former opt-in OXI_VERTICAL_CHAR_GRID still forces it on.
pub fn vertical_char_grid_on() -> bool {
    static V: std::sync::OnceLock<bool> = std::sync::OnceLock::new();
    *V.get_or_init(|| {
        crate::env_flag!("OXI_VERTICAL_CHAR_GRID")
            || !crate::env_flag!("OXI_S1447_DISABLE")
    })
}

pub fn vertical_font_advance_on() -> bool {
    static V: std::sync::OnceLock<bool> = std::sync::OnceLock::new();
    *V.get_or_init(|| {
        crate::env_flag!("OXI_VERTICAL_FONT_ADVANCE")
            || !crate::env_flag!("OXI_S1445_DISABLE")
    })
}

/// was a 96dpi paint-snap artifact. Opt-out: OXI_S546_DISABLE.
/// OXI_PMINCHO_PUNCT_EXACT (2026-11-24, default ON, opt-out _DISABLE): ＭＳ Ｐ明朝's CJK
/// punctuation advances by its design width too, as OXI_PMINCHO_EXACT does for its kana
/// and ideographs. The half-em brackets sit exactly on the 10tw tie (5.25 at 10.5pt) and
/// rounded up to 5.50. `_pb_0a4_paren_gen.py` (ja/reference__0a43e3b0, 10.5pt, jc left /
/// both): Word （ 5.16-5.28 ） 5.16-5.28 「 」 【 】 alike (600 dpi steps of 5.25); 12pt 6.00 on
/// both. S1202's tokyoshugyo PDF read: （5.164 ）5.207 「5.280 」5.280. 0a43e3b0 p2 wrapped
/// «…での感|染» one character early on the 0.25 x 2 excess.
pub fn pmincho_punct_exact(c: char, metrics: &FontMetrics) -> bool {
    metrics.units_per_em == 256
        && metrics.family == "MS PMincho"
        && matches!(c, '\u{3000}'..='\u{303F}' | '\u{FF01}'..='\u{FF60}')
        && !crate::env_flag!("OXI_PMINCHO_PUNCT_EXACT_DISABLE")
}

pub fn s1202_proportional_cjk_exact() -> bool {
    crate::env_flag!("OXI_S1202")
}

pub fn s546_exact_halfwidth() -> bool {
    static V: std::sync::OnceLock<bool> = std::sync::OnceLock::new();
    *V.get_or_init(|| !crate::env_flag!("OXI_S546_DISABLE"))
}

/// S892 (default ON, opt-out OXI_S892_DISABLE): U+00A0 NO-BREAK SPACE
/// prices at the ordinary space advance. Word renders it as a space —
/// VERIFIED by rawdict advances on both real docs (legal TNR Gazette
/// line: every space AND nbsp = 3.00; framework Calibri: uniform 4.07)
/// — while the metric tables lack 0xA0 so it fell to the 0.5em
/// unknown-char fallback (+2.9/nbsp @TNR12; legal's Gazette lines
/// wrapped one line early ×3). ★The initial hold ("flips uk_framework
/// {−1:2}") was the S559 pair of the S893 over-wide-marker bug: the
/// heading «32. [Companies…]» line had 18pt of phantom room because the
/// suffix tab went BACKWARD to ind_left (54) despite the marker ending
/// at 58.5 — with S893 tabbing to the grid stop 72 (= Word x 171.3),
/// framework is PASS 1.0000 with S892 ON.
pub fn s892_nbsp_as_space() -> bool {
    static V: std::sync::OnceLock<bool> = std::sync::OnceLock::new();
    *V.get_or_init(|| !crate::env_flag!("OXI_S892_DISABLE"))
}

/// S1088 (2026-08-07): use the MEASURED U+2026 advance now present in the
/// metric tables. The tables were extracted over an ASCII-ish codepoint set, so
/// the ellipsis fell to `char_width_em`'s `is_fullwidth` 1.0em heuristic —
/// right for Times/Arial (whose ellipsis really is 2048/2048) but far too wide
/// for Calibri (1414 = 0.690em), Segoe UI (1501), Comic Sans (1383), Courier
/// New (1229), Verdana (1676)… Word's own PDF draws forms__0020466f's dotted
/// leader in Calibri 12pt at an 8.28pt advance = 1414/2048 x 12 EXACTLY.
/// The opt-out makes the entry invisible again, which reproduces the 1.0em
/// fallback bit-for-bit (is_fullwidth('…') is true).
pub fn s1088_ellipsis_width() -> bool {
    static V: std::sync::OnceLock<bool> = std::sync::OnceLock::new();
    *V.get_or_init(|| !crate::env_flag!("OXI_S1088_DISABLE"))
}

/// Pixel-rounded multiplication matching Word's font metrics.
/// All font metric values are pre-normalized to [0,1] range (÷UPM),
/// so this is simply `round(value * ppem)`.
fn pixel_round(value_normalized: f32, ppem: f32) -> f32 {
    (value_normalized * ppem).round()
}

/// Raw metrics data as generated by tools/font-metrics-gen.
/// Widths are keyed by codepoint (u32) and stored in font units.
#[derive(Debug, Clone, Deserialize)]
struct RawFontMetrics {
    family: String,
    units_per_em: u16,
    ascender: i16,
    descender: i16,
    line_gap: i16,
    #[serde(default)]
    win_ascent: u16,
    #[serde(default)]
    win_descent: u16,
    #[serde(default)]
    typo_ascender: i16,
    #[serde(default)]
    typo_descender: i16,
    #[serde(default)]
    typo_line_gap: i16,
    /// OS/2 fsSelection USE_TYPO_METRICS (bit 7): the font asks renderers to
    /// use the typo metrics for line layout instead of the GDI win box.
    #[serde(default)]
    use_typo_metrics: bool,
    #[serde(default)]
    codepage_range1: Option<u32>,
    /// Hex bitmap of glyph coverage over SYM_RANGES, one bit per codepoint,
    /// LSB-first within each byte (tools/metrics/add_symbol_fallback_metrics.py).
    /// Empty when the generator could not read the face (e.g. symbol.ttf, whose
    /// cmap is not Unicode) — treated as "unknown", never as "absent".
    #[serde(default)]
    sym_coverage: String,
    #[serde(default)]
    average_width: Option<i16>,
    widths: HashMap<u32, u16>,
}

/// S1115's ambiguous ranges — the codepoints that rule routes to the ascii
/// font, hence exactly the set where Word's symbol fallback can bite.
pub const SYM_RANGES: [(u32, u32); 4] = [
    (0x2010, 0x2044),
    (0x2190, 0x22FF),
    (0x2460, 0x24FF),
    (0x2500, 0x27BF),
];

/// Index of `c` within SYM_RANGES, or None when it is outside them.
fn decode_hex(h: &str) -> Vec<u8> {
    if h.len() % 2 != 0 {
        return Vec::new();
    }
    let b = h.as_bytes();
    let mut out = Vec::with_capacity(h.len() / 2);
    for i in (0..b.len()).step_by(2) {
        let hi = (b[i] as char).to_digit(16);
        let lo = (b[i + 1] as char).to_digit(16);
        match (hi, lo) {
            (Some(a), Some(c)) => out.push((a * 16 + c) as u8),
            _ => return Vec::new(),
        }
    }
    out
}

/// Index of `c` within SYM_RANGES, or None when it is outside them.
pub fn sym_range_index(c: char) -> Option<usize> {
    let cp = c as u32;
    let mut base = 0usize;
    for (a, b) in SYM_RANGES {
        if cp >= a && cp <= b {
            return Some(base + (cp - a) as usize);
        }
        base += (b - a + 1) as usize;
    }
    None
}

/// OXI_SIMSUN_WIDTHS: SimSun advances (em) that differ from the MS Mincho table it
/// is aliased to (S858) or that MS Mincho lacks -- read from simsun.ttc hmtx (upm 256),
/// non-CJK-block code points only (ideographs are full width either way).
pub(crate) const SIMSUN_WIDTH_OVERRIDES: &[(u32, f32)] = &[
    (0x00A4, 1.0), (0x00B4, 0.5), (0x00B6, 0.5), (0x00B7, 1.0),
    (0x01CE, 0.5), (0x01D0, 0.5), (0x01D2, 0.5), (0x01D4, 0.5), (0x01D6, 0.5), (0x01D8, 0.5),
    (0x01DA, 0.5), (0x01DC, 0.5), (0x02C7, 1.0), (0x02C9, 1.0), (0x02CA, 1.0), (0x02CB, 1.0),
    (0x02D9, 1.0), (0x2013, 1.0), (0x2014, 1.0), (0x2020, 0.5), (0x2021, 0.5), (0x2035, 1.0),
    (0x20AC, 1.0), (0x2105, 1.0), (0x2109, 1.0), (0x2196, 1.0), (0x2197, 1.0), (0x2198, 1.0),
    (0x2199, 1.0), (0x220F, 1.0), (0x2215, 1.0), (0x2223, 1.0), (0x2236, 1.0), (0x2237, 1.0),
    (0x2248, 1.0), (0x224C, 1.0), (0x2264, 1.0), (0x2265, 1.0), (0x226E, 1.0), (0x226F, 1.0),
    (0x2295, 1.0), (0x2299, 1.0), (0x2504, 1.0), (0x2505, 1.0), (0x2506, 1.0), (0x2507, 1.0),
    (0x2508, 1.0), (0x2509, 1.0), (0x250A, 1.0), (0x250B, 1.0), (0x250D, 1.0), (0x250E, 1.0),
    (0x2511, 1.0), (0x2512, 1.0), (0x2515, 1.0), (0x2516, 1.0), (0x2519, 1.0), (0x251A, 1.0),
    (0x251E, 1.0), (0x251F, 1.0), (0x2521, 1.0), (0x2522, 1.0), (0x2526, 1.0), (0x2527, 1.0),
    (0x2529, 1.0), (0x252A, 1.0), (0x252D, 1.0), (0x252E, 1.0), (0x2531, 1.0), (0x2532, 1.0),
    (0x2535, 1.0), (0x2536, 1.0), (0x2539, 1.0), (0x253A, 1.0), (0x253D, 1.0), (0x253E, 1.0),
    (0x2540, 1.0), (0x2541, 1.0), (0x2543, 1.0), (0x2544, 1.0), (0x2545, 1.0), (0x2546, 1.0),
    (0x2547, 1.0), (0x2548, 1.0), (0x2549, 1.0), (0x254A, 1.0), (0x2550, 1.0), (0x2551, 1.0),
    (0x2552, 1.0), (0x2553, 1.0), (0x2554, 1.0), (0x2555, 1.0), (0x2556, 1.0), (0x2557, 1.0),
    (0x2558, 1.0), (0x2559, 1.0), (0x255A, 1.0), (0x255B, 1.0), (0x255C, 1.0), (0x255D, 1.0),
    (0x255E, 1.0), (0x255F, 1.0), (0x2560, 1.0), (0x2561, 1.0), (0x2562, 1.0), (0x2563, 1.0),
    (0x2564, 1.0), (0x2565, 1.0), (0x2566, 1.0), (0x2567, 1.0), (0x2568, 1.0), (0x2569, 1.0),
    (0x256A, 1.0), (0x256B, 1.0), (0x256C, 1.0), (0x256D, 1.0), (0x256E, 1.0), (0x256F, 1.0),
    (0x2570, 1.0), (0x2571, 1.0), (0x2572, 1.0), (0x2573, 1.0), (0x2581, 1.0), (0x2582, 1.0),
    (0x2583, 1.0), (0x2584, 1.0), (0x2585, 1.0), (0x2586, 1.0), (0x2587, 1.0), (0x2588, 1.0),
    (0x2589, 1.0), (0x258A, 1.0), (0x258B, 1.0), (0x258C, 1.0), (0x258D, 1.0), (0x258E, 1.0),
    (0x258F, 1.0), (0x2593, 1.0), (0x2594, 1.0), (0x2595, 1.0), (0x25E2, 1.0), (0x25E3, 1.0),
    (0x25E4, 1.0), (0x25E5, 1.0),
];

/// Per-character font metrics normalized to 1em.
/// All widths are expressed as a fraction of the em-square.
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct FontMetrics {
    /// Additional normalized advance when Word synthesizes a bold face.
    #[serde(skip)]
    pub synthetic_bold_advance: f32,
    pub family: String,
    /// Units per em (e.g. 256 for MS Gothic/Mincho, 2048 for most others)
    #[serde(default = "default_upm")]
    pub units_per_em: u16,
    /// OS/2 average character advance, normalized to em. None preserves the
    /// previous quarter-em gap when the metric source provides no average.
    #[serde(default)]
    pub average_width_em: Option<f32>,
    /// hhea ascent normalized to 1em
    pub ascent: f32,
    /// hhea descent normalized to 1em (positive value)
    pub descent: f32,
    /// hhea line gap normalized to 1em
    pub line_gap: f32,
    /// OS/2 usWinAscent normalized to 1em
    pub win_ascent: f32,
    /// OS/2 usWinDescent normalized to 1em (positive value)
    pub win_descent: f32,
    /// OS/2 sTypoAscender normalized to 1em
    pub typo_ascent: f32,
    /// OS/2 |sTypoDescender| normalized to 1em (positive value)
    pub typo_descent: f32,
    /// OS/2 sTypoLineGap normalized to 1em
    pub typo_line_gap: f32,
    /// OS/2 fsSelection USE_TYPO_METRICS (bit 7). S950: fonts that set it
    /// (Aptos family) take the typo box as the Latin line base instead of
    /// the GDI line (max(hhea, win)).
    #[serde(default)]
    pub use_typo_metrics: bool,
    /// OS/2 code-page signature. None means the source did not provide it.
    #[serde(default)]
    pub codepage_range1: Option<u32>,
    /// Decoded `sym_coverage` bitmap; empty = unknown (never "absent").
    /// Not part of the serialized form (the registry rebuilds it from the raw
    /// hex on load), so `#[serde(skip)]` keeps FontMetrics round-trippable.
    #[serde(skip)]
    pub sym_coverage: Vec<u8>,
    /// Per-character advance widths, normalized to 1em.
    pub char_widths: HashMap<char, f32>,
}

impl FontMetrics {
    /// The Windows font box is separate from glyph ink. East Asian external
    /// leading is rounded in design units and added equally to both sides.
    /// This lookup uses font signatures, not family-name exceptions.
    pub(crate) fn design_font_box_pt(&self,size:f32,external_leading:bool)->(f32,f32) {
        let ascent=self.win_ascent.max(0.0);let descent=self.win_descent.max(0.0);
        let padding=if external_leading && self.codepage_range1.is_some_and(|bits|bits & (0x1f << 17)!=0) {
            let upm=f32::from(self.units_per_em.max(1));
            let selected=if self.use_typo_metrics {self.typo_ascent+self.typo_descent+self.typo_line_gap}
                else {ascent+descent};
            let units=(selected*upm).round().max(0.0) as u32;
            ((units*3+10)/20) as f32/upm
        }else {0.0};
        ((ascent+padding)*size,(descent+padding)*size)
    }


    fn east_asian_design_line_height(&self, font_size: f32) -> f32 {
        let win_sum = self.win_ascent + self.win_descent;
        if self.codepage_range1.is_some() {
            let upm = f32::from(self.units_per_em.max(1));
            let selected_sum = if self.use_typo_metrics {
                self.typo_ascent + self.typo_descent + self.typo_line_gap
            } else {
                win_sum
            };
            let design_height = (selected_sum * upm).round().max(0.0) as u32;
            // Word adds the same rounded 15% design-unit padding to both
            // sides of the selected metric box. Rounding a combined 30%
            // instead loses one unit for boxes such as 230 or 258 units.
            let half_leading = (design_height * 3 + 10) / 20;
            (design_height + 2 * half_leading) as f32 * font_size / upm
        } else {
            // Legacy calibrated records without a font signature retain their
            // prior spacing until their source metrics can be identified.
            win_sum * font_size * (83.0 / 64.0)
        }
    }

    /// Look up the advance width for a character (normalized to 1em).
    /// Falls back to fullwidth/halfwidth heuristics for unmeasured chars.
    /// Does this face have a glyph for `c`?  `None` = no coverage data for
    /// this face (never assume "absent" — that would invent a fallback).
    pub fn has_symbol_glyph(&self, c: char) -> Option<bool> {
        let idx = sym_range_index(c)?;
        let byte = self.sym_coverage.get(idx >> 3)?;
        Some(byte & (1 << (idx & 7)) != 0)
    }

    pub fn char_width_em(&self, c: char) -> f32 {
        // S1330: a zero-width format character advances nothing (Word).
        if is_nonspacing_kana_mark(c)
            && !crate::env_flag!("OXI_KANA_COMBINING_DISABLE")
        {
            return 0.0;
        }
        if is_zero_width_char(c) && !crate::env_flag!("OXI_S1330_DISABLE") {
            return 0.0;
        }
        self.char_widths
            .get(&c)
            .copied()
            // S1088 opt-out: hide the measured U+2026 entry again.
            .filter(|_| c != '\u{2026}' || s1088_ellipsis_width())
            .unwrap_or_else(|| {
            // S888: U+2011 NON-BREAKING HYPHEN (the S747 noBreakHyphen
            // mapping) renders with the ordinary hyphen glyph in Word —
            // same advance as '-'. The metric tables lack U+2011, so it
            // fell to the 0.5em fallback (6.0pt @TNR12 vs the real 4.0)
            // — legal__0001482d's noBreakHyphen-riddled ISBN/Gazette
            // lines each measured +2pt per hyphen and wrapped one line
            // early where Word fits.
            if c == '\u{2011}' {
                if let Some(w) = self.char_widths.get(&'-') {
                    return *w;
                }
            }
            // S892: U+00A0 NO-BREAK SPACE renders at the ordinary space
            // advance in Word (TNR 0.25em). The metric tables lack it, so
            // it fell to the 0.5em fallback — legal__0001482d's Gazette
            // lines («2 Dec 2013 p. 5579; …», 5 NBSPs) measured +11.5pt
            // vs Word and wrapped one line early.
            if c == '\u{00A0}' && s892_nbsp_as_space() {
                if let Some(w) = self.char_widths.get(&' ') {
                    return *w;
                }
            }
            // S1416 (2026-09-15, default ON, opt-out OXI_S1416_DISABLE): a JIS
            // X 0208 Greek or Cyrillic letter, or the multiply / divide sign,
            // that an MS or Yu face lacks in its table is FULL-WIDTH in that
            // face. COM (tests/fixtures/greek_cjk, 30-char runs): sigma, pi,
            // alpha, Ya, x, / = 1.000em in MS Mincho / MS Gothic / MS PMincho /
            // Yu Mincho / Yu Gothic under an eastAsia hint (0.51..0.75em from
            // the ascii face without it; Meiryo keeps its own 0.60..0.80).
            // educational__0ad73366 p2: sigma/pi at the 0.5em fallback packed
            // 45 chars on a line Word ends at 43, one line short for the
            // paragraph and one paragraph over on the page.
            if s1416_jis_fullwidth(c)
                && self.is_jis_fullwidth_face()
                && !crate::env_flag!("OXI_S1416_DISABLE")
            {
                1.0
            } else if is_halfwidth_katakana(c) {
                0.5
            } else if is_fullwidth(c) {
                1.0
            } else {
                0.5
            }
        }) + self.synthetic_bold_advance
    }

    /// Character width in points at a given font size.
    ///
    /// Word uses GDI pixel-grid snapping for character placement:
    ///   ppem = round(fontSize_pt * 96 / 72)
    ///   char_width_px = round(advance_em * ppem)
    ///   char_width_pt = char_width_px * 72 / 96
    ///
    /// For CJK monospace fonts (UPM=256: MS Gothic/Mincho), fullwidth characters
    /// use even-pixel rounding: ceil_even(ppem). GDI-measured 2026-03-29.
    /// This matters at small font sizes (7-10pt) where ppem is odd.
    pub fn char_width_pt(&self, c: char, font_size: f32) -> f32 {
        // S1330 (2026-09-05, default ON, opt-out OXI_S1330_DISABLE): U+200B
        // ZERO WIDTH SPACE and its kin take NO advance and draw nothing --
        // educational__08709ff2's TOC rows carry a trailing U+200B in an
        // MS Mincho run; the 0.5em fallback (9pt at 18pt) wrapped it onto
        // a line of its own (line=576 exact) and cost the page a row.
        // Word keeps every such row on one line (PDF: 19 rows, none
        // ending in a lone mark).
        if is_nonspacing_kana_mark(c)
            && !crate::env_flag!("OXI_KANA_COMBINING_DISABLE")
        {
            return 0.0;
        }
        if is_zero_width_char(c) && !crate::env_flag!("OXI_S1330_DISABLE") {
            return 0.0;
        }
        let _ppem = (font_size * 96.0 / 72.0).round();
        let extra = self.synthetic_bold_advance * font_size;
        let advance_em = self.char_width_em(c) - self.synthetic_bold_advance;
        // The Soei collection contains monospaced, proportional, and
        // proportional-Latin faces. Their measured advances distinguish them.
        if is_soei_family(&self.family) {
            return advance_em * font_size + extra;
        }

        // CJK monospace fonts (UPM=256): COM confirmed — fullwidth = fontSize, halfwidth = fontSize/2
        // No GDI pixel rounding; Word uses the point value directly.
        if self.units_per_em == 256 && is_fullwidth(c) {
            if crate::env_flag!("OXI_DBG_CW") && (c as u32) == 0x3000 {
                eprintln!("[CW] fullwidth256 family={:?} fs={} -> {:.4}",
                    self.family, font_size, font_size + extra);
            }
            return font_size + extra;
        }
        if self.units_per_em == 256 && (is_halfwidth_katakana(c) || advance_em <= 0.51) {
            return font_size / 2.0 + extra;
        }

        // COM-confirmed (2026-04-14, 13 font/size combos, 181 chars):
        // Word rounds char widths to 10tw (0.5pt), not 1tw.
        let width_tw = (advance_em * font_size * 20.0 / 10.0 + 0.5).floor() * 10.0;
        let out = width_tw / 20.0 + extra;
        if crate::env_flag!("OXI_DBG_CW") && (c as u32) == 0x3000 {
            eprintln!("[CW] tail family={:?} upm={} em={:.6} fs={} extra={:.4} -> {:.4}",
                self.family, self.units_per_em, advance_em, font_size, extra, out);
        }
        out
    }

    /// Simple line height in points (no pixel rounding).
    /// Uses max(win, hhea) metrics normalized to 1em.
    pub fn line_height_pt(&self, font_size: f32) -> f32 {
        self.line_height_ratio() * font_size
    }

    /// The font's line height as a ratio of 1em.
    /// max(win, hhea) metrics — the raw font line height before any
    /// paragraph-level minimums or spacing multipliers.
    pub fn line_height_ratio(&self) -> f32 {
        let (wa, wd) = self.word_box_parts();
        let win_height = wa + wd;
        let hhea_height = self.ascent + self.descent + self.line_gap;
        win_height.max(hhea_height)
    }

    /// Line height calculation matching Word's behavior.
    ///
    /// All formulas below were derived by COM measurement: comparing
    /// `Range.Information(wdInformation)` line heights across many
    /// font/size combinations and fitting the formula to measured values.
    ///
    /// Two paths:
    /// 1. **CJK fonts** (MS Gothic, MS Mincho, Yu Gothic, Yu Mincho, Meiryo):
    ///    `lh = (winAscent + winDescent) / UPM × fontSize × 83/64`
    ///    The 83/64 ratio (≈1.296875) was determined by measuring CJK font
    ///    line heights via COM and solving for the multiplier.
    ///    Validated: Yu Gothic 10.5pt → COM reports 351tw (17.55pt).
    ///
    /// 2. **Western fonts**:
    ///    ppem = round(fontSize_pt × 96 / 72)
    ///    height_px = round(winAscent × ppem) + round(winDescent × ppem)
    ///    hhea_excess = max(0, hhea_total - win_total)
    ///    line_height_pt = (height_px + round(hhea_excess × ppem)) × 15/20
    ///    The 15/20 (=0.75) converts GDI pixels (at 96dpi) to points (at 72dpi):
    ///    72/96 = 0.75. This is a standard DPI conversion, not an internal constant.
    ///
    /// The `dpi` parameter is ignored — kept for API compatibility.
    pub fn word_line_height(&self, font_size: f32, _dpi: f32) -> f32 {
        self.word_ascent_pt(font_size) + self.word_descent_pt(font_size)
    }

    /// Ascent component in points (includes external leading).
    /// For mixed-run lines: use max(word_ascent_pt) across all runs.
    pub fn word_ascent_pt(&self, font_size: f32) -> f32 {
        if self.is_cjk_83_64_font() {
            let total = self.east_asian_design_line_height(font_size);
            // COM-confirmed: CJK 83/64 height uses floor quantization to 1/8pt
            let total = (total * 8.0).floor() / 8.0;
            return total * self.win_ascent / (self.win_ascent + self.win_descent);
        }

        let ppem = (font_size * 96.0 / 72.0).round();
        let (wa, wd) = self.word_box_parts();
        let font_ascent = pixel_round(wa, ppem);

        let win_total = wa + wd;
        let hhea_total = self.ascent + self.descent + self.line_gap;
        let hhea_excess = (hhea_total - win_total).max(0.0);
        let extra_leading = pixel_round(hhea_excess, ppem);

        (font_ascent + extra_leading) * 15.0 / 20.0
    }

    /// OXI_WORD_BOX_TYPO (2026-10-14, default ON, opt-out _DISABLE): the box
    /// `word_ascent_pt` / `word_descent_pt` fold from. A USE_TYPO_METRICS face
    /// whose win box is more than twice its typo box (Cambria Math: 5.58em
    /// against 1.17em, the stretchy math glyphs) folds its typo box instead --
    /// Word sizes an Arial line carrying a Cambria Math non-breaking hyphen at
    /// 13.94 (12pt), not 50 (en/legal__003ac6a4 once the hyphen became its own
    /// fragment). Every other face keeps its win box.
    fn word_box_parts(&self) -> (f32, f32) {
        let typo = self.typo_ascent + self.typo_descent + self.typo_line_gap;
        if self.use_typo_metrics
            && self.typo_descent > 0.0
            && typo > 0.0
            && (self.win_ascent + self.win_descent) > 2.0 * typo
            && !crate::env_flag!("OXI_WORD_BOX_TYPO_DISABLE")
        {
            (self.typo_ascent + self.typo_line_gap, self.typo_descent)
        } else {
            (self.win_ascent, self.win_descent)
        }
    }

    /// Descent component in points.
    /// For mixed-run lines: use max(word_descent_pt) across all runs.
    pub fn word_descent_pt(&self, font_size: f32) -> f32 {
        if self.is_cjk_83_64_font() {
            let total = self.east_asian_design_line_height(font_size);
            let total = (total * 8.0).floor() / 8.0;
            return total * self.win_descent / (self.win_ascent + self.win_descent);
        }

        let ppem = (font_size * 96.0 / 72.0).round();
        let (_, wd) = self.word_box_parts();
        let font_descent = pixel_round(wd, ppem);

        font_descent * 15.0 / 20.0
    }

    /// Glyph-ink height in points — the typographic em-occupancy of the line,
    /// NOT the line-spacing box. = (sTypoAscender + |sTypoDescender|) * font_size.
    /// S576 (2026-06-15): for the PAGE-BOTTOM break-fit check Word measures the
    /// glyph ink (≈ em), letting the line-spacing LEADING hang into the bottom
    /// margin. `word_ascent_pt + word_descent_pt` (the natural_lh) is the
    /// SPACING box: for CJK 83/64 fonts it = win_sum * 83/64 * fs = 1.297*em
    /// (MS Mincho 11pt → 14.25), ~3.2pt larger than the real glyph ink. PDF
    /// gold-standard (ikujidetail p9 "３ 請求…"): ink bbox h=11.04 ≈ em=11.0,
    /// fits with its 14.3pt grid box overhanging the margin; Oxi (using the
    /// 14.25 spacing box) rejected it → +1 page cascade. typo_sum = 1.0em for
    /// MS Mincho/Gothic and Yu Mincho/Gothic (measured font_metrics.json), so
    /// this returns the em. Falls back to the win-based natural height when
    /// typo metrics are absent (typo_sum ~ 0).
    pub fn glyph_ink_height_pt(&self, font_size: f32) -> f32 {
        let typo_sum = self.typo_ascent + self.typo_descent;
        if typo_sum < 0.1 {
            // No typo metrics — fall back to win-based ascent+descent.
            return self.word_ascent_pt(font_size) + self.word_descent_pt(font_size);
        }
        typo_sum * font_size
    }

    /// Line height for LayoutMode=0 (no document grid).
    /// COM-confirmed (2026-04-07): For CJK 83/64: returns the EXACT
    /// `win_sum * fontSize * 83/64` value (no quantization). The caller is
    /// responsible for the final rounding (typically round-to-0.5pt after
    /// multiple-spacing factor is applied).
    /// For non-CJK: floor(win_sum * fontSize * 20 / 10) * 10 / 20.
    /// Verified: Calibri 11pt=13.0pt, Cambria 11pt=12.5pt, MS Gothic 10.5pt=15.66pt (raw).
    pub fn word_line_height_no_grid(&self, font_size: f32) -> f32 {
        if self.is_cjk_83_64_font() {
            // CJK 83/64: return raw value, no quantization
            return self.east_asian_design_line_height(font_size);
        }
        // Non-CJK: direct twips calculation, no pixel rounding
        let (wa, wd) = self.word_box_parts();
        let win_sum = wa + wd;
        let tw = win_sum * font_size * 20.0;
        (tw / 10.0).floor() * 10.0 / 20.0
    }

    /// S671 (2026-06-25): the EXACT Word no-type-docGrid line-height base for a
    /// NON-CJK (Latin) font: the font's design line height = (hhea ascender +
    /// |hhea descender| + hhea lineGap) / unitsPerEm × fontSize. DERIVED from the
    /// test_line_heights Word PDF baselines (test_line_heights_rt.pdf, line1→line2
    /// gaps): Word's no-type-grid line = this natural × the line-spacing factor,
    /// snapped to the ~0.12pt (600-DPI) device grid. The font's natural ratio
    /// matches Word EXACTLY: Calibri (1536+512+452)/2048 = 1.2207, Cambria
    /// (1946+455+0)/2048 = 1.1724, Arial/Times (…+lineGap)/2048 = 1.1499. The
    /// OLD `word_line_height_no_grid` used win_ascent+win_descent (NO lineGap,
    /// floored to 0.5pt) → off by up to 0.85pt (Times 14pt x2.0: 33.0 vs 32.16);
    /// run_base (max_ascent+max_descent, win-based, 0.75pt-pixel-rounded) is also
    /// wrong. mean |O−W| over the 64 Latin combos: 0.266 (old) → 0.035 (this).
    /// CJK 83/64 fonts (MS Mincho/Gothic, Yu*) are EXCLUDED at the call site
    /// (gated on !dominant_cjk_83_64) — their 1.0 hhea ratio would lose the 83/64.
    pub fn natural_line_height_hhea(&self, font_size: f32) -> f32 {
        // ascent / descent / line_gap are stored already-normalized (em fractions),
        // descent stored positive. So natural ratio = ascent + descent + line_gap.
        let hhea = self.ascent + self.descent + self.line_gap;
        // S950 (2026-07-20, opt-out OXI_S950_DISABLE): the true Word rule is the
        // GDI line = tmHeight + tmExternalLeading = win_sum + max(0, hhea_sum −
        // win_sum) = max(hhea_sum, win_sum) — UNLESS the font sets fsSelection
        // USE_TYPO_METRICS, in which case the typo box governs (Aptos). DERIVED
        // via the lb_probe 5-font discriminating sweep (single-spacing intra-para
        // baseline pitch @12pt): TNR 13.800 = hhea 13.799 (hhea > win, gap 87);
        // Georgia 13.600 ≈ 13.635 (equal); ★Book Antiqua 14.920 = WIN 14.912
        // (hhea 14.467 rejected — the first corpus font with win > hhea);
        // Bookman 14.070 = hhea 14.086 (win 13.500 rejected); Aptos 14.680 =
        // typo 14.648 (win 15.416 rejected → USE_TYPO). Every previously-derived
        // font has hhea_sum >= win_sum, so S671/S805's "hhea-exact" doctrine was
        // numerically identical to this rule — Book Antiqua (reference__0029c1c,
        // reports__0013bcb8) is the discriminating specimen. Noto Sans JP (the
        // only other win>hhea entry) has 0 corpus references (censused).
        if self.use_typo_metrics {
            let typo = self.typo_ascent + self.typo_descent + self.typo_line_gap;
            if typo > 0.0 {
                return typo * font_size;
            }
        }
        if !crate::env_flag!("OXI_S950_DISABLE") {
            let win = self.win_ascent + self.win_descent;
            return hhea.max(win) * font_size;
        }
        hhea * font_size
    }

    /// S1264 (2026-08-31): how far below a line box's top Word puts the glyph
    /// BASELINE, as an em fraction. The sibling of `natural_line_height_hhea`:
    /// that one says which vertical box governs the line, this one says where
    /// inside that box the baseline sits — the box's own ascent, with the line
    /// gap sitting ABOVE the baseline rather than below it.
    ///
    /// DERIVED from Word's own PDF span origins: 23 installed faces × {11, 12,
    /// 20}pt, one short line each at a 72pt top margin, `A = (first_baseline −
    /// 72) / size` (`tools/metrics/_pb_baseasc.py`). Word snaps the em to a
    /// whole 600-DPI pixel first (11pt renders at 11.04, 20pt at 20.04) and the
    /// ascent to a whole pixel after, so the prediction is compared as
    /// `72 + round(A × em_px) × 0.12`: 69/69 arms within ONE 600-DPI quantum,
    /// mean |Δ| 0.036pt, max 0.120pt.
    ///
    /// The three branches are each carried by a discriminating specimen, so
    /// this is one rule and not a stack of carve-outs:
    ///   * Aptos (USE_TYPO_METRICS, typo 1923 vs win 2068) — Word takes the
    ///     TYPO ascent; the win branch would sit 0.84pt low at 12pt. Same bit
    ///     that governs the line height in S950.
    ///   * Arial / Times / Ebrima (hhea == win, non-zero gap) — the gap is
    ///     ADDED above the baseline: Arial 1854+67 = 1921, not 1854.
    ///   * Calibri / Candara / Constantia / Corbel / Consolas / Book Antiqua
    ///     (hhea ascent < win ascent) — the WIN ascent alone, with no gap:
    ///     Calibri 1950, though hhea+gap (1988) is the taller box and governs
    ///     the line HEIGHT. Constantia is the sharpest of these (1990 vs 1950).
    /// So "which box is taller" decides the line height and "which ascent" is a
    /// separate question — the two rules disagree on 6 of the 23 faces.
    pub fn baseline_ascent(&self) -> f32 {
        if self.use_typo_metrics {
            let typo = self.typo_ascent + self.typo_line_gap;
            if typo > 0.0 {
                return typo;
            }
        }
        if self.ascent >= self.win_ascent {
            self.ascent + self.line_gap
        } else if !self.is_cjk_83_64_font()
            && !crate::env_flag!("OXI_WINASC_LEAD_DISABLE")
        {
            // OXI_WINASC_LEAD (2026-10-16, default ON, opt-out _DISABLE): GDI puts the
            // external leading (hhea box - win box, when positive) ABOVE the win ascent
            // even when the hhea ascent is the smaller one. `_pb_winasc_lead_gen.py`
            // (Word PDF, body and text box alike): Modern No. 20 (hhea 791/209/70, win
            // 815/209 per 1000) 10.32 / 20.66 at 12 / 24pt = 0.861 em, Haettenschweiler
            // 11.40 / 22.70 = 0.947 em; win ascent alone gave 0.815 / 0.920 (blind-G
            // en/administrative__0063f992 0.54 low). 83/64 CJK faces keep their own law.
            let ext = (self.ascent + self.descent + self.line_gap
                - self.win_ascent - self.win_descent)
                .max(0.0);
            self.win_ascent + ext
        } else {
            self.win_ascent
        }
    }

    /// Standard line height WITHOUT CJK 83/64 multiplier.
    /// Used when adjustLineHeightInTable=true (compat65).
    pub fn word_line_height_standard(&self, font_size: f32) -> f32 {
        let ppem = (font_size * 96.0 / 72.0).round();
        let (wa, wd) = self.word_box_parts();
        let font_ascent = pixel_round(wa, ppem);
        let win_total = wa + wd;
        let hhea_total = self.ascent + self.descent + self.line_gap;
        let hhea_excess = (hhea_total - win_total).max(0.0);
        let extra_leading = pixel_round(hhea_excess, ppem);
        let font_descent = pixel_round(self.win_descent, ppem);
        (font_ascent + extra_leading + font_descent) * 15.0 / 20.0
    }

    /// Line height for table cells: uses floor for descent rounding.
    /// COM measurement confirmed: table cell line height uses floor(winDescent/UPM * ppem)
    /// instead of ceil, resulting in 1px smaller height for some font/size combinations.
    pub fn word_line_height_table_cell(&self, font_size: f32) -> f32 {
        let ppem = (font_size * 96.0 / 72.0).round();
        let (wa, wd) = self.word_box_parts();
        let font_ascent = pixel_round(wa, ppem);
        let font_descent = (wd * ppem).floor(); // floor for table cells
        let base = (font_ascent + font_descent) * 72.0 / 96.0;
        if self.is_cjk_83_64_font() {
            let raw = base * 83.0 / 64.0;
            (raw * 8.0).floor() / 8.0
        } else {
            base
        }
    }

    /// Returns true if this font uses the CJK line height multiplier 83/64.
    ///
    /// Determined by COM measurement: measuring line heights for each font
    /// and checking which ones match the 83/64 formula vs the Western formula.
    /// Result: CJK font families use 83/64 regardless of lineGap value.
    /// Western fonts (Century, Cambria) do NOT, even with lineGap=0.
    /// Meiryo uses 83/64 despite being a modern font.
    ///
    /// See tools/metrics/verify_exact_cjk.py for the measurement script.
    /// S1416: the MS / Yu faces whose JIS Greek, Cyrillic and multiply /
    /// divide glyphs are full-width (measured; Meiryo is proportional there).
    pub fn is_jis_fullwidth_face(&self) -> bool {
        matches!(
            self.family.as_str(),
            "MS Gothic" | "MS PGothic" | "MS Mincho" | "MS PMincho"
                | "Yu Gothic Regular" | "Yu Gothic Bold" | "Yu Mincho Regular" | "Yu Mincho Demibold"
        )
    }

    /// The face's own advance for `c` in em: the measured table first, then the
    /// font catalog's full cmap for the same family. A calibrated entry added
    /// for line metrics only (S1140/S1142: «UD デジタル 教科書体», «BIZ UD明朝»,
    /// the HG faces) holds ASCII widths alone, so a CJK lookup in it misses.
    pub fn own_width_em(&self, c: char) -> Option<f32> {
        if let Some(w) = self.char_widths.get(&c) {
            return Some(*w);
        }
        if crate::env_flag!("OXI_CATALOG_OWN_WIDTH_DISABLE") {
            return None;
        }
        catalog::resolve(&self.family, false, false)
            .and_then(|m| m.char_widths.get(&c).copied())
    }

    /// Kana advances narrower than the em (a proportional-kana face such as
    /// UD デジタル 教科書体 NK or the P-faces), read off ト / ル / あ.
    pub fn has_proportional_kana(&self) -> bool {
        ['\u{30C8}', '\u{30EB}', '\u{3042}'].iter().any(|&c| {
            self.char_widths.contains_key(&c) && self.char_width_em(c) < 0.95
        })
    }

    /// Printable ASCII set at half an em, as ＭＳ ゴシック / ＭＳ 明朝 / BIZ UDゴシック
    /// set it, read off i / W / m. False for a face whose Latin is proportional
    /// (游ゴシック, メイリオ, ＭＳ Ｐゴシック…), and for one not measured at all.
    /// A painter standing a face in for this one draws its Latin to match.
    pub fn has_half_width_latin(&self) -> bool {
        ['i', 'W', 'm'].iter().all(|&c| {
            self.char_widths.contains_key(&c) && (self.char_width_em(c) - 0.5).abs() < 0.01
        })
    }

    /// Whether this face sets `c` proportionally where the shipped Japanese
    /// stand-ins (OxiGothic / OxiMincho) set it at a fixed width: printable
    /// ASCII when the face's Latin is not half-width (`has_half_width_latin`),
    /// and a kana, CJK punctuation mark or full-width form when the face's kana
    /// are proportional and its measured advance for `c` is short of the em
    /// (ＭＳ Ｐゴシック's 「（」 and 「・」 are half an em, its あ 0.82). A painter
    /// standing a face in for this one draws such a character from the
    /// stand-in's proportional companion (OxiGothicP / OxiMinchoP).
    /// OXI_PROPORTIONAL_KANA_STAND_IN (2026-11-24, default ON, opt-out _DISABLE)
    /// gates the kana half.
    pub fn draws_proportional(&self, c: char) -> bool {
        match c {
            ' '..='~' => !self.has_half_width_latin(),
            '\u{3000}'..='\u{30FF}' | '\u{FF01}'..='\u{FF60}' => {
                !crate::env_flag!("OXI_PROPORTIONAL_KANA_STAND_IN_DISABLE")
                    && self.has_proportional_kana()
                    && self.char_widths.contains_key(&c)
                    && self.char_width_em(c) < 0.95
            }
            _ => false,
        }
    }

    pub fn is_cjk_83_64_font(&self) -> bool {
        if let Some(codepages) = self.codepage_range1 {
            // Japanese, simplified/traditional Chinese and Korean code pages.
            // Use font properties rather than a list of family names.
            return codepages & (0x1f << 17) != 0;
        }
        // S322 (2026-05-26) — env-gated EXCLUDE Yu Mincho/Yu Gothic from
        // the 83/64 list to test the hypothesis: Yu* fonts have natural
        // win_a+win_d/upm ≈ 1.287 (already tall enough), while MS Mincho/
        // MS Gothic have ratio 1.0 (need 83/64 multiplier to reach Word's
        // rendered line height). d1e8ac8 evidence: Yu Mincho 11pt should
        // be ~14.5pt (Word), not 18.5pt (current 83/64 Oxi). Yu Gothic's
        // historical 17.55pt @ 10.5pt validation may have been from a
        // different scenario or single-run-explicit-rFonts case.
        // Default OFF preserves baseline; OXI_S322_EXCLUDE_YU=1 to test.
        let exclude_yu = std::env::var("OXI_S322_EXCLUDE_YU")
            .map(|v| v != "0" && v != "false")
            .unwrap_or(false);
        // S580 (2026-06-15): HGPGothicM (the S579-synthesized proportional HG
        // Gothic = MS Gothic win metrics + GDI-table widths) MUST take the CJK
        // 83/64 line-height path. S579's synthesis cloned MS Gothic's
        // win_ascent/win_descent but the 83/64 decision here is by family NAME,
        // and "HGPGothicM" was not in the list → it silently fell to the Western
        // (em-based) path → 14pt line natural = 14.25pt instead of 18.16pt.
        // In kojin's type=lines linePitch=360 grid, the run of 14pt empty paras
        // (the trailing 様式 spacer) snapped to 1 cell (18pt) instead of Word's
        // 2 cells (36pt) — COM-confirmed gap=36.00 across wi=589..618. That
        // ~0.8-page under-count lost the closing-notes page (Oxi 21 vs Word 22).
        // Opt-out OXI_S580_DISABLE restores the (buggy) Western path.
        if is_soei_family(&self.family) {
            return true;
        }
        if self.family.as_str() == "HGPGothicM" {
            return !crate::env_flag!("OXI_S580_DISABLE");
        }
        // S612z (2026-06-20): Zen Old Mincho is NOT installed on the runner; Word
        // renders it at its OWN natural line height 19.5pt@12pt (1.625×, the embedded
        // subset's metrics with Yu Mincho glyphs), NOT the Western fallback 1.2× (~14.5pt)
        // Oxi defaulted to → Oxi packed ~5pt/line tighter → aiguideline_komon's body
        // crept 3 paras one page early (Phase-1 −1×3, the sole remaining cause after the
        // S597 pageBreakBefore fix). The synthesized "Zen Old Mincho" metric (font_metrics
        // .json, win_sum 1.2539 = 321/256) hits 19.5 via this 83/64 path (1.2539×83/64 =
        // 1.625) AND the UPM-256 fullwidth advance path. Only aiguideline_komon uses the
        // font corpus-wide (canary-safe). Render glyphs are the DWrite fallback (line
        // height/pagination is the Phase-1 fix; glyph fidelity is a separate font-install
        // task). Opt-out OXI_S612Z_DISABLE. See [[corpus_collection_wheel_a]].
        if self.family.as_str() == "Zen Old Mincho" {
            return !crate::env_flag!("OXI_S612Z_DISABLE");
        }
        if self.family.starts_with("Malgun Gothic") {
            return crate::env_flag!("OXI_MALGUN_METRICS");
        }
        // Runtime font metrics retain the requested family name, including
        // localized names. These faces use the same CJK single-line spacing
        // as the table-backed faces (Word paragraph measurements).
        if matches!(self.family.as_str(), "MingLiU" | "細明體"
            | "Microsoft YaHei" | "微软雅黑") {
            return true;
        }
        if matches!(self.family.as_str(), "Microsoft JhengHei Light" | "Microsoft JhengHei UI Light") {
            return true;
        }
        if self.family.starts_with("DengXian") {
            // S1496: default ON (was an opt-in left by a wip checkpoint).
            return !crate::env_flag!("OXI_DENGXIAN_METRICS_DISABLE");
        }
        let canonical_family = if crate::env_flag!("OXI_CJK_METRIC_ALIAS") {
            normalize_family_name(&self.family)
        } else {
            self.family.clone()
        };
        if exclude_yu {
            matches!(
                canonical_family.as_str(),
                "MS Gothic" | "MS PGothic" | "MS Mincho" | "MS PMincho" | "Meiryo"
            )
        } else {
            matches!(
                canonical_family.as_str(),
                "MS Gothic"
                    | "MS PGothic"
                    | "MS Mincho"
                    | "MS PMincho"
                    | "Yu Gothic Regular"
                    | "Yu Gothic Bold"
                    | "Yu Mincho Regular"
                    | "Yu Mincho Demibold"
                    | "Meiryo"
                    // S1139: Meiryo UI is its own face (descent 430 vs Meiryo's
                    // 901), and giving it a table entry took it OFF this
                    // name-keyed list -- it used to arrive here as "Meiryo".
                    // Word applies the same CJK multiplier to it: measured
                    // 1.65119em against the face's own 1.27002 x 83/64 =
                    // 1.64714, the same 0.3% residual Meiryo itself carries
                    // (1.95065 measured vs 1.94531). Calibrated in the same
                    // probe run by MS Mincho and MS Gothic, whose 1.0em natural
                    // comes back 1.29711 = 83/64 to within a quantum.
                    | "Meiryo UI"
                    | "PMingLiU"
                    | "Batang"
                    | "UD デジタル 教科書体 N-R"
                    | "UD デジタル 教科書体 NP-R"
                    | "UD デジタル 教科書体 NK-R"
                    | "UD デジタル 教科書体 N-B"
                    | "UD デジタル 教科書体 NP-B"
                    | "UD デジタル 教科書体 NK-B"
                    | "BIZ UDゴシック"
                    | "BIZ UDPゴシック"
                    | "BIZ UD明朝 Medium"
                    // S1373 (2026-09-13): the PROPORTIONAL Mincho was missing from
                    // this list while its Gothic sibling was in. Word PDF, 10.5pt
                    // single: BIZ UDP明朝 Medium / BIZ UD明朝 Medium / BIZ UDPゴシック
                    // all 13.649 = floor(2048 x 1.3)/2048 x 10.5 (the S1367 law);
                    // the engine laid forms__00830ac053a2c57a's 1111 runs at 1.0em.
                    | "BIZ UDP明朝 Medium"
                    | "BIZ UDPMincho Medium"
                    | "BIZ UDMincho Medium"
                    | "HG丸ｺﾞｼｯｸM-PRO"
                    | "HGP創英角ｺﾞｼｯｸUB"
                    | "HGPｺﾞｼｯｸE"
                    | "HGP行書体"
                    | "HGS明朝E"
                    | "HG創英角ﾎﾟｯﾌﾟ体"
                    | "HGP創英角ﾎﾟｯﾌﾟ体"
                    | "MS UI Gothic"
            )
        }
    }
}

#[derive(Clone, Deserialize)]
struct VerticalFontMetrics {
    units_per_em: u16,
    advances: HashMap<u32, u16>,
    /// OXI_VERT_PROP_FACES: a sparse table (only the advances that differ from the
    /// em) names the em here; a full table leaves it out.
    #[serde(default)]
    default_advance: Option<u16>,
}

/// Registry of font metrics for multiple font families.
/// Backed by real measurements extracted from Windows system fonts.
#[derive(Clone)]
pub struct FontMetricsRegistry {
    fonts: HashMap<String, FontMetrics>,
    synthetic_bold_fonts: HashMap<String, FontMetrics>,
    default_family: String,
    /// COM-measured line heights: font → size_str → grid_key → height_pt
    com_line_heights: HashMap<String, HashMap<String, HashMap<String, f32>>>,
    /// GDI-measured tmHeight/tmAscent/tmDescent: font → ppem → (height, ascent, descent) in pixels
    /// ceil(winAscent/upm*ppem) + ceil(winDescent/upm*ppem) ≠ tmHeight due to hinting.
    gdi_heights: HashMap<String, HashMap<u32, (u32, u32, u32)>>,
    /// Font/ppem pairs supplied by the independently measured supplement.
    /// These are safe to use for rules that require explicit measurement
    /// rather than a generated-table fallback.
    gdi_height_supplements: HashSet<(String, u32)>,
    /// COM-measured character widths in twips: font → size_key → codepoint → twips
    /// Higher precision than GDI pixel overrides. Used where the standard twips formula
    /// (round(advance*fontSize*20/UPM)) doesn't match Word's actual character placement.
    com_twips_widths: HashMap<String, HashMap<String, HashMap<u32, f32>>>,
    /// LM0 + lineRule=auto base line height: font → size_str → height_pt
    /// COM-confirmed Round 9 (2026-04-08, lm0_lineauto sweep). The single-spacing
    /// (line=240 twips) value used as the base for `word_line_height_no_grid` in
    /// LayoutMode=0 (no docGrid type). The downstream `* line_spacing_factor`
    /// multiplication and round-to-0.5pt logic handles 1.15× / 1.5× / etc.
    lm0_lineauto_base: HashMap<String, HashMap<String, f32>>,
    /// Latin kern pairs per family: "cpA,cpB" -> kern in font units
    /// (legacy kern table, ASCII + curly-quote scope; fontTools-extracted
    /// from the installed fonts, 2026-07-07).
    latin_kern: HashMap<String, HashMap<String, i32>>,
    vertical_metrics: HashMap<String, VerticalFontMetrics>,
}

/// Embedded families Word actually draws with: the face must carry the
/// characters the document sets in that family. An embedded Noto Sans Symbols
/// with no glyph for its bullets (●/▪) is not used -- Word falls back as if the
/// font were absent (administrative__002dcbed: bullets not in the embedded face).
pub(crate) fn usable_embedded_families(doc: &crate::ir::Document) -> std::collections::HashSet<String> {
    use crate::ir::Block;
    let mut used: std::collections::HashMap<String, Vec<char>> = Default::default();
    fn add(used: &mut std::collections::HashMap<String, Vec<char>>, style: &crate::ir::RunStyle, text: &str) {
        for fam in [&style.font_family, &style.font_family_cs, &style.font_family_east_asia].into_iter().flatten() {
            used.entry(fam.to_lowercase()).or_default().extend(text.chars().filter(|c| !c.is_whitespace()));
        }
    }
    fn walk(blocks: &[Block], used: &mut std::collections::HashMap<String, Vec<char>>) {
        for b in blocks {
            match b {
                Block::Paragraph(p) => {
                    for r in &p.runs { add(used, &r.style, &r.text); }
                    if let (Some(m), Some(ms)) = (&p.style.list_marker, &p.style.list_marker_style) { add(used, ms, m); }
                }
                Block::Table(t) => for row in &t.rows { for cell in &row.cells { walk(&cell.blocks, used); } },
                _ => {}
            }
        }
    }
    for page in &doc.pages { walk(&page.blocks, &mut used); }
    let mut out = std::collections::HashSet::new();
    for (family, info) in &doc.styles.font_table {
        let Some(face) = info.embedded_faces.iter().find(|f| !f.bold && !f.italic).or(info.embedded_faces.first()) else { continue };
        let Ok(font) = skrifa::FontRef::new(&face.data) else { continue };
        use skrifa::MetadataProvider;
        let cmap = font.charmap();
        let chars = used.get(&family.to_lowercase()).cloned().unwrap_or_default();
        let mut distinct = chars.clone();
        distinct.sort_unstable();
        distinct.dedup();
        let covered = distinct.iter().filter(|&&c| cmap.map(c).is_some()).count();
        // Most of what the document sets in the family must be in the face.
        if !distinct.is_empty() && covered * 10 >= distinct.len() * 9 {
            out.insert(family.to_lowercase());
        }
    }
    out
}

impl FontMetricsRegistry {
    /// Load the embedded font metrics data, cached globally after first call.
    /// S1119 (2026-08-14): the face Word actually draws `c` with, when the run
    /// font has no glyph for it. DERIVED from `_pb_symline_gen.py` (3 run fonts
    /// x 13 codepoints, 18pt symbol beside 10pt text) cross-referenced against
    /// the candidate faces' cmaps — one ordered chain explains all 39 arms:
    /// the run font itself -> Courier New -> Cambria Math -> Segoe UI Symbol.
    ///
    /// Word truth: Arial circled-one / diamond 21.094 = Cambria Math; Arial and
    /// Calibri ballot/check/star 24.000 = Segoe UI Symbol; Calibri black-square
    /// 20.438 = Courier New. The ORDER is pinned by exactly two arms — Calibri
    /// black-square (Courier New HAS it and wins over Cambria Math, which also
    /// has it) and Calibri diamond (Courier New lacks it, so Cambria Math wins).
    /// If a later measurement contradicts the chain, re-measure those two first.
    ///
    /// Returns None when the run font has the glyph, when coverage data is
    /// missing for either side, or when no candidate face covers the codepoint.
    pub fn symbol_fallback_face(&self, c: char, run: &FontMetrics) -> Option<FontMetricsRef<'_>> {
        if run.has_symbol_glyph(c) != Some(false) {
            return None;
        }
        for fam in ["Courier New", "Cambria Math", "Segoe UI Symbol"] {
            if let Some(m) = runtime::resolve_registered(fam, false, false).or_else(|| self.fonts.get(fam).map(FontMetricsRef::from)) {
                if m.has_symbol_glyph(c) == Some(true) {
                    return Some(m);
                }
            }
        }
        None
    }

    /// The shared registry plus the faces this document embeds (word/fonts/,
    /// unobfuscated). default ON, opt-out OXI_EMBEDDED_FONTS_DISABLE.
    pub(crate) fn for_document(doc: &crate::ir::Document) -> Self {
        let mut registry = Self::load();
        if crate::env_flag!("OXI_EMBEDDED_FONTS_DISABLE") {
            return registry;
        }
        let usable = usable_embedded_families(doc);
        for (family, info) in &doc.styles.font_table {
            if !usable.contains(&family.to_lowercase()) {
                continue;
            }
            // Only a face this machine cannot otherwise resolve: a known family
            // keeps its calibrated metrics (Zen Old Mincho, Noto Sans Symbols).
            if info.embedded_faces.is_empty() || registry.supports_family(family)
                || runtime::resolve(family, false, false).is_some()
            {
                continue;
            }
            for face in &info.embedded_faces {
                if let Ok(font) = skrifa::FontRef::new(&face.data) {
                    let name = match (face.bold, face.italic) {
                        (true, true) => format!("{family} Bold Italic"),
                        (true, false) => format!("{family} Bold"),
                        (false, true) => format!("{family} Italic"),
                        _ => family.clone(),
                    };
                    if let Some(metrics) = runtime::metrics_from(&font, &name) {
                        registry.fonts.insert(name, metrics);
                    }
                }
            }
        }
        registry
    }

    pub fn load() -> Self {
        use std::sync::OnceLock;
        static CACHED: OnceLock<FontMetricsRegistry> = OnceLock::new();
        CACHED.get_or_init(Self::load_inner).clone()
    }

    fn load_inner() -> Self {
        #[cfg(has_local_font_metrics)]
        let raw_json = include_str!("data/font_metrics_compact.json");
        #[cfg(not(has_local_font_metrics))]
        let raw_json = include_str!("data/fallback_metrics.json");
        let mut raw_list: Vec<RawFontMetrics> =
            serde_json::from_str(raw_json).expect("embedded font metrics should be valid JSON");

        if crate::env_flag!("OXI_LATIN_ITALIC_METRICS") {
            let italic_faces: Vec<RawFontMetrics> = serde_json::from_str(
                include_str!("data/latin_italic_metrics.json")
            ).expect("embedded italic metrics should be valid JSON");
            raw_list.extend(italic_faces);
        }

        // S1415 (2026-09-15, default ON, opt-out OXI_PGOTHIC_FACE_METRICS_DISABLE):
        // Word sets MS PGothic kana at the face's own hmtx advance (COM,
        // tests/fixtures/pgothic_px: の = 1.000em, に 0.941, り 0.746, て 0.902 at
        // every size 8..16pt; the same in GDI at 2048px), where the fallback set
        // them ~0.83em (MS UI Gothic). policies__0af65d45 (5): Word 56 chars on
        // line 1, Oxi 60 -> one paragraph too many on p2.
        if !crate::env_flag!("OXI_PGOTHIC_FACE_METRICS_DISABLE") {
            let widths: HashMap<u32, u16> = serde_json::from_str(
                include_str!("data/pgothic_face_widths.json")
            ).expect("embedded proportional Gothic widths should be valid JSON");
            if let Some(face) = raw_list.iter_mut().find(|face| face.family == "MS PGothic") {
                face.widths.extend(widths);
            }
        }

        // OXI_HGPGOTHICE_WIDTHS (2026-11-17): the HGPｺﾞｼｯｸE entry carried only its
        // 100 ASCII advances, so every kana was laid at a full em while the
        // renderers drew the face's proportional glyphs. Word's PDF of
        // ja/reference__0ae2d13d (22pt title in a 267.6pt text box): イ 17.6
        // ン 19.7 タ 17.5 ... = the face's hmtx exactly; 13 chars fit on one line
        // where the em-wide layout wrapped 方法. Table: gen_hgp_gothice_widths.py.
        if !crate::env_flag!("OXI_HGPGOTHICE_WIDTHS_DISABLE") {
            let widths: HashMap<u32, u16> = serde_json::from_str(
                include_str!("data/hgp_gothice_widths.json")
            ).expect("embedded HGPGothicE widths should be valid JSON");
            if let Some(face) = raw_list.iter_mut().find(|face| face.family == "HGPｺﾞｼｯｸE") {
                face.widths.extend(widths);
            }
        }

        if !crate::env_flag!("OXI_SOEI_FACE_METRICS_DISABLE") {
            let faces: Vec<RawFontMetrics> = serde_json::from_str(
                include_str!("data/soei_face_metrics.json")
            ).expect("embedded Soei face metrics should be valid JSON");
            raw_list.extend(faces);
        }

        if !crate::env_flag!("OXI_SOEI_POP_METRICS_DISABLE") {
            let faces: Vec<RawFontMetrics> = serde_json::from_str(
                include_str!("data/soei_pop_metrics.json")
            ).expect("embedded Soei Pop face metrics should be valid JSON");
            raw_list.extend(faces);
        }

        let presence_faces: Vec<RawFontMetrics> = serde_json::from_str(
            include_str!("data/soei_presence_metrics.json")
        ).expect("embedded Soei Presence face metrics should be valid JSON");
        raw_list.extend(presence_faces);

        let jhenghei_faces: Vec<RawFontMetrics> = serde_json::from_str(
            include_str!("data/jhenghei_light_metrics.json")
        ).expect("embedded JhengHei metrics should be valid JSON");
        raw_list.extend(jhenghei_faces);

        let meiryo_ui_faces: Vec<RawFontMetrics> = serde_json::from_str(
            include_str!("data/meiryo_ui_metrics.json")
        ).expect("embedded Meiryo UI metrics should be valid JSON");
        raw_list.extend(meiryo_ui_faces);

        let mut fonts = HashMap::new();

        // S786 (2026-07-11): the 'Symbol' registry entry (real symbol.ttf
        // metrics, win/hhea 2059/450 upm 2048 = 1.2251em) drives Symbol-marker
        // list line heights (nyserda bullets: Word 14.64 @12pt vs the old
        // default-metrics 13.8; Word PDF confirms EVERY Symbol-marker line
        // grows). Widths are EMPTY (S579 pattern) so advances keep the
        // existing path. Opt-out for A/B: OXI_SYMBOL_METRICS_DISABLE.
        let skip_symbol = crate::env_flag!("OXI_SYMBOL_METRICS_DISABLE");
        // S1119 (2026-08-14, opt-out OXI_SYMFB_METRICS_DISABLE): the two faces
        // Word's symbol FALLBACK chain lands on. Added as data (see
        // tools/metrics/add_symbol_fallback_metrics.py); this switch exists so a
        // pure-data change can still be A/B'd by the SSIM sentinel, the same way
        // OXI_SYMBOL_METRICS_DISABLE gates the S786 'Symbol' entry.
        // ★Both faces are ALSO named directly by document.xml (Segoe UI Symbol
        // 486 rFonts references, Cambria Math 478), so adding them changes those
        // runs' line heights whether or not the fallback rule is wired up yet.
        // ★Cambria Math only behaves because the extractor now emits
        // use_typo_metrics: its win box is 5.5801 em (math stretchy glyphs) and
        // the S950 max(hhea, win) rule would give a 100pt line at 18pt. The font
        // sets fsSelection bit 7 and its typo sum 1.1724 em is Word's measured
        // 1.1719, so the existing typo branch is correct once the flag is there.
        let skip_symfb = crate::env_flag!("OXI_SYMFB_METRICS_DISABLE");
        // S1138/S1139/S1140 (2026-08-15, opt-out OXI_S1140_METRICS_DISABLE): the
        // sweep of families the corpus names in a real run and this machine has
        // installed, but the table did not hold -- every one of them was being
        // measured as Calibri. Word agrees with each new entry to within 0.0003em
        // (_pb_linepitch_gen.py, 12 arms + Trebuchet + Meiryo UI). Same flag
        // shape as the two above so a data-only change is still A/B-able.
        let skip_s1140 = crate::env_flag!("OXI_S1140_METRICS_DISABLE");
        const S1140_FAMILIES: &[&str] = &[
            "Trebuchet MS", "Trebuchet MS Bold", "Meiryo UI", "Segoe UI Emoji",
            "Ink Free", "Franklin Gothic Book", "Wingdings", "Sylfaen",
            "Lucida Sans Unicode", "Jokerman", "Impact", "Eras Bold ITC",
            "Broadway", "Baskerville Old Face", "Arial Rounded MT Bold",
            "Lucida Calligraphy",
            // S1142: the .otf / cloud-font sweep (see add_twcen_metrics.py).
            "Montserrat", "Merriweather", "Nunito", "Roboto", "Source Sans Pro",
            "Avenir Next LT Pro", "PMingLiU", "Batang",
            "UD デジタル 教科書体 N-R", "UD デジタル 教科書体 NP-R", "UD デジタル 教科書体 NK-R", "UD デジタル 教科書体 N-B", "UD デジタル 教科書体 NP-B", "UD デジタル 教科書体 NK-B", "BIZ UDゴシック", "BIZ UDPゴシック", "BIZ UD明朝 Medium", "BIZ UDP明朝 Medium", "BIZ UDPMincho Medium", "BIZ UDMincho Medium",
            "HG丸ｺﾞｼｯｸM-PRO", "HGP創英角ｺﾞｼｯｸUB", "HGPｺﾞｼｯｸE", "HGP行書体", "HGS明朝E", "HG創英角ﾎﾟｯﾌﾟ体", "HGP創英角ﾎﾟｯﾌﾟ体", "MS UI Gothic",
        ];

        for raw in raw_list {
            if raw.family.starts_with("DengXian") && crate::env_flag!("OXI_DENGXIAN_METRICS_DISABLE") {
                continue;
            }
            if raw.family.starts_with("Malgun Gothic")
                && !crate::env_flag!("OXI_MALGUN_METRICS") {
                continue;
            }

            if skip_s1140 && S1140_FAMILIES.contains(&raw.family.as_str()) {
                continue;
            }
            if skip_symbol && raw.family == "Symbol" {
                continue;
            }
            if skip_symfb && matches!(raw.family.as_str(), "Segoe UI Symbol" | "Cambria Math") {
                continue;
            }
            let upm = raw.units_per_em as f32;
            let ascent = raw.ascender as f32 / upm;
            let descent = (-raw.descender) as f32 / upm; // descender is negative in fonts
            let line_gap = raw.line_gap.max(0) as f32 / upm;

            // OS/2 win metrics (fall back to hhea if not present)
            let win_ascent = if raw.win_ascent > 0 {
                raw.win_ascent as f32 / upm
            } else {
                ascent
            };
            let win_descent = if raw.win_descent > 0 {
                raw.win_descent as f32 / upm
            } else {
                descent
            };
            let typo_ascent = if raw.typo_ascender != 0 {
                raw.typo_ascender as f32 / upm
            } else {
                ascent
            };
            let typo_descent = (-raw.typo_descender).max(0) as f32 / upm;
            let typo_line_gap = raw.typo_line_gap.max(0) as f32 / upm;

            let mut char_widths = HashMap::new();
            for (&codepoint, &advance) in &raw.widths {
                if let Some(c) = char::from_u32(codepoint) {
                    char_widths.insert(c, advance as f32 / upm);
                }
            }

            let metrics = FontMetrics {
                synthetic_bold_advance: 0.0,
                average_width_em: raw.average_width.filter(|v| *v > 0).map(|v| v as f32 / upm),
                family: raw.family.clone(),
                units_per_em: raw.units_per_em,
                ascent,
                descent,
                line_gap,
                win_ascent,
                win_descent,
                typo_ascent,
                typo_descent,
                typo_line_gap,
                use_typo_metrics: raw.use_typo_metrics,
                codepage_range1: raw.codepage_range1
                    .or_else(|| catalog::codepage_range1(&raw.family))
                    .or_else(|| catalog::codepage_range1(&base_family_name(&raw.family))),
                sym_coverage: decode_hex(&raw.sym_coverage),
                char_widths,
            };

            // Store under exact name
            fonts.insert(raw.family.clone(), metrics.clone());

            // Also store under base family name (without "Bold", "Regular", etc.)
            // so lookup by "Calibri" finds "Calibri" even if only "Calibri Bold" was stored
            let base = base_family_name(&raw.family);
            // OXI_WEIGHT_FACE_NO_BASE_ALIAS (2026-11-13, default ON, opt-out _DISABLE):
            // a WEIGHT face ("Microsoft JhengHei Light") is not its family's regular
            // face (S1610), so it does not answer for the bare family name. The only
            // JhengHei table shipped is the Light one; registered under «Microsoft
            // JhengHei» it gave every Regular run Light advances -- blind-J
            // ja/reports__75ebb654's footnote (Kaiti TC -> charset-88 substitute
            // Microsoft JhengHei): «Reichheld» 43.88 against Word's 46.36 (msjh.ttc),
            // one character more per line («…推薦給朋友»). The installed Regular face is
            // read instead (微軟正黑體 already resolved there: 46.37).
            let weight_face = !crate::env_flag!("OXI_WEIGHT_FACE_NO_BASE_ALIAS_DISABLE")
                && [" Light", " Thin"]
                    .iter().any(|w| raw.family.ends_with(w));
            if base != raw.family && !weight_face {
                fonts.entry(base).or_insert(metrics);
            }
        }

        if !crate::env_flag!("OXI_SOEI_FACE_METRICS_DISABLE")
            || !crate::env_flag!("OXI_SOEI_POP_METRICS_DISABLE") {
            // Replace legacy alias entries as well as canonical entries: exact
            // name lookup otherwise returns the older, incomplete width table.
            let aliases: Vec<_> = fonts.keys().filter_map(|name| {
                let canonical = normalize_family_name(name);
                if is_soei_family(&canonical) {
                    fonts.get(&canonical).cloned().map(|metrics| (name.clone(), metrics))
                } else { None }
            }).collect();
            fonts.extend(aliases);
        }

        // S579 (2026-06-15): HGPｺﾞｼｯｸM (HG Proportional Gothic M) — synthesize a
        // proportional CJK FontMetrics from MS Gothic. The win_ascent/win_descent
        // are MS Gothic's, but the CJK 83/64 line-height path is gated by family
        // NAME in is_cjk_83_64_font — see S580 there, which adds "HGPGothicM" so
        // the line height actually uses 83/64 (without it the synthesized font
        // silently fell to the Western em-based path: 14pt → 14.25pt not 18.16pt).
        // The char_widths are CLEARED so all advances come from the "HGPGothicM" GDI
        // width table (gdi_width_overrides.json) or, for chars absent from it, the
        // UPM=256 fullwidth path (kanji = font_size). normalize_family_name maps
        // "HGPｺﾞｼｯｸM" → "HGPGothicM" and is_pgothic_family routes it through the GDI
        // table so its proportional kana/ASCII/punct widths win (S579). Opt-out
        // OXI_S579_DISABLE (mapping falls back to MS UI Gothic).
        if let Some(ms_gothic) = fonts.get("MS Gothic").cloned() {
            let hgp = FontMetrics {
                family: "HGPGothicM".to_string(),
                char_widths: HashMap::new(),
                ..ms_gothic
            };
            fonts.insert("HGPGothicM".to_string(), hgp);
        }

        // S990B (2026-07-23): Gill Sans Nova — synthesize LINE-ONLY vertical
        // metrics from the PDF-embedded font (educational__00252fa: upm 2048,
        // hhea 2054/-612 lineGap 0, win 2054/612, typo 1397/-471, fsSelection
        // USE_TYPO_METRICS off → natural_line_height_hhea = max(hhea_sum,
        // win_sum)/upm = 1.3017578em; Word WritingLines empty-mark line =
        // 20 × 1.3017578 × 1.1 = 28.6387pt, matching the PDF border pitch once
        // the between reservation [S990A] is added). Oxi fell back to Calibri
        // (1.2207em → 26.855) — 1.7837pt short/empty. KEEP Calibri's char_widths
        // (vertical-only evidence; the width axis is not measured, so the
        // visible wrapping stays on the existing fallback). Family-scoped: no
        // golden/JP/word_png doc references Gill Sans Nova (census) → byte-
        // identical by construction. Opt-out OXI_S990B_DISABLE.
        if !crate::env_flag!("OXI_S990B_DISABLE") {
            if let Some(calibri) = fonts.get("Calibri").cloned() {
                let gill = FontMetrics {
                    synthetic_bold_advance: 0.0,
                average_width_em: None,
                    family: "Gill Sans Nova".to_string(),
                    units_per_em: 2048,
                    ascent: 2054.0 / 2048.0,
                    descent: 612.0 / 2048.0,
                    line_gap: 0.0,
                    win_ascent: 2054.0 / 2048.0,
                    win_descent: 612.0 / 2048.0,
                    typo_ascent: 1397.0 / 2048.0,
                    typo_descent: 471.0 / 2048.0,
                    typo_line_gap: 0.0,
                    use_typo_metrics: false,
                    codepage_range1: catalog::codepage_range1("Gill Sans Nova"),
                    sym_coverage: Vec::new(),
                    char_widths: calibri.char_widths,
                };
                fonts.insert("Gill Sans Nova".to_string(), gill);
            }
        }

        // Load COM-measured line height table
        let com_line_heights: HashMap<String, HashMap<String, HashMap<String, f32>>> = {
            #[cfg(has_local_font_metrics)]
            {
                let lh_json = include_str!("data/com_line_height_table.json");
                serde_json::from_str(lh_json).unwrap_or_default()
            }
            #[cfg(not(has_local_font_metrics))]
            {
                HashMap::new()
            }
        };

        // Load GDI-measured tmHeight table
        let (gdi_heights, gdi_height_supplements): (
            HashMap<String, HashMap<u32, (u32, u32, u32)>>,
            HashSet<(String, u32)>,
        ) = {
            let ht_json = include_str!("data/gdi_height_table.json");
            let raw: HashMap<String, HashMap<String, serde_json::Value>> =
                serde_json::from_str(ht_json).unwrap_or_default();
            let mut result = HashMap::new();
            for (font, ppem_map) in raw {
                // Convert font name: underscores to spaces for matching
                let font_name = font.replace('_', " ");
                let mut ppem_result = HashMap::new();
                for (ppem_str, val) in ppem_map {
                    if let Ok(ppem) = ppem_str.parse::<u32>() {
                        if let Some(obj) = val.as_object() {
                            let h = obj.get("h").and_then(|v| v.as_u64()).unwrap_or(0) as u32;
                            let a = obj.get("a").and_then(|v| v.as_u64()).unwrap_or(0) as u32;
                            let d = obj.get("d").and_then(|v| v.as_u64()).unwrap_or(0) as u32;
                            ppem_result.insert(ppem, (h, a, d));
                        }
                    }
                }
                result.insert(font_name, ppem_result);
            }
            // Small independently measured additions can live in a readable
            // supplement instead of forcing edits to the generated, minified
            // primary table. Supplement entries intentionally win so a later
            // measurement can correct an existing generated value as well as
            // fill a missing font/ppem pair.
            let supplement_json = include_str!("data/gdi_height_supplement.json");
            let supplement: HashMap<String, HashMap<String, serde_json::Value>> =
                serde_json::from_str(supplement_json).unwrap_or_default();
            let mut supplement_keys = HashSet::new();
            for (font, ppem_map) in supplement {
                let font_name = font.replace('_', " ");
                let target = result.entry(font_name.clone()).or_insert_with(HashMap::new);
                for (ppem_str, val) in ppem_map {
                    if let (Ok(ppem), Some(obj)) = (ppem_str.parse::<u32>(), val.as_object()) {
                        let h = obj.get("h").and_then(|v| v.as_u64()).unwrap_or(0) as u32;
                        let a = obj.get("a").and_then(|v| v.as_u64()).unwrap_or(0) as u32;
                        let d = obj.get("d").and_then(|v| v.as_u64()).unwrap_or(0) as u32;
                        target.insert(ppem, (h, a, d));
                        supplement_keys.insert((font_name.clone(), ppem));
                    }
                }
            }
            (result, supplement_keys)
        };

        // Load COM-measured twips width overrides (higher precision than GDI pixel).
        // Format: font → size_key → {codepoint_str: twips_width}
        let com_twips_widths: HashMap<String, HashMap<String, HashMap<u32, f32>>> = {
            let tw_json = include_str!("data/com_tw_overrides.json");
            let raw: HashMap<String, HashMap<String, HashMap<String, f32>>> =
                serde_json::from_str(tw_json).unwrap_or_default();
            let mut result = HashMap::new();
            for (font, size_map) in raw {
                let mut font_result = HashMap::new();
                for (size_key, char_map) in size_map {
                    let mut char_result = HashMap::new();
                    for (cp_str, tw) in char_map {
                        if let Ok(cp) = cp_str.parse::<u32>() {
                            char_result.insert(cp, tw);
                        }
                    }
                    font_result.insert(size_key, char_result);
                }
                result.insert(font, font_result);
            }
            result
        };

        // Load LM0 + lineRule=auto base line heights (Round 9 sweep, 2026-04-08).
        let lm0_lineauto_base: HashMap<String, HashMap<String, f32>> = {
            let lm0_json = include_str!("data/lm0_lineauto.json");
            serde_json::from_str(lm0_json).unwrap_or_default()
        };

        // Latin kern pairs (KERNBREAK: Word breaks kern-active Latin text at
        // em + kern; db9ca derivation 2026-07-07).
        let mut latin_kern: HashMap<String, HashMap<String, i32>> = {
            let kern_json = include_str!("data/latin_kern_pairs.json");
            serde_json::from_str(kern_json).unwrap_or_default()
        };

        // OXI_MEIRYO_KERN (2026-10-30, default ON, opt-out _DISABLE): Meiryo's GPOS
        // kern pairs (`tools/metrics/_gen_meiryo_kern_pairs.py`). ja/reports__1dde6f31
        // «WHOQOL-BREF» (Meiryo Italic 11, w:kern 2): Word advances L 5.30 before the
        // hyphen = hmtx 6.13 + the L,hyphen pair -160/2048 em; without it the word
        // measured 83.4 in an 83.06pt cell and broke after the hyphen.
        if !crate::env_flag!("OXI_MEIRYO_KERN_DISABLE") {
            let meiryo_pairs: HashMap<String, HashMap<String, i32>> =
                serde_json::from_str(include_str!("data/meiryo_kern_pairs.json"))
                    .expect("valid bundled Meiryo kerning metrics");
            latin_kern.extend(meiryo_pairs);
        }

        // OXI_APTOS_KERN (2026-11-17): Aptos / Aptos Display / Aptos Narrow GPOS kern pairs
        // (`tools/metrics/_gen_aptos_kern_pairs.py`, from the Office cloud-font cache).
        // en/forms__006d1fbe (Aptos 12, w:kern 2): Word sets «have» v->e at 5.26pt, hmtx
        // 5.43 less the v,e pair -20/2048 em.
        if !crate::env_flag!("OXI_APTOS_KERN_DISABLE") {
            let aptos_pairs: HashMap<String, HashMap<String, i32>> =
                serde_json::from_str(include_str!("data/aptos_kern_pairs.json"))
                    .expect("valid bundled Aptos kerning metrics");
            latin_kern.extend(aptos_pairs);
        }

        if crate::env_flag!("OXI_YU_GOTHIC_KERN") {
            // GPOS kern-feature advances, in the same 2048-unit coordinates
            // as the corresponding font metrics. Used by layout and painting.
            let yu_pairs: HashMap<String, HashMap<String, i32>> =
                serde_json::from_str(include_str!("data/yu_gothic_kern_pairs.json"))
                    .expect("valid bundled Yu Gothic kerning metrics");
            latin_kern.extend(yu_pairs);
        }

        let vertical_metrics = if vertical_font_advance_on() {
            serde_json::from_str(include_str!("data/vertical_font_metrics.json"))
                .expect("valid bundled vertical font metrics")
        } else {
            HashMap::new()
        };

        // Populate calibrated entries and their aliases from the matching
        // catalog face; this also covers entries cloned from fallback metrics.
        for metrics in fonts.values_mut() {
            if let Some(average) = catalog::average_width_em(&metrics.family) {
                metrics.average_width_em = Some(average);
            }
        }
        // Calibrated regular metrics remain authoritative when the selected
        // East Asian family has no real bold face. Emboldening adds one design
        // unit per glyph; a native bold member retains its measured advances.
        let synthetic_bold_fonts = fonts.values().filter_map(|metrics| {
            catalog::synthetic_bold_eligible(&metrics.family).then(|| {
                let mut synthetic = metrics.clone();
                synthetic.synthetic_bold_advance = 1.0 / f32::from(metrics.units_per_em);
                (metrics.family.clone(), synthetic)
            })
        }).collect();
        Self {
            fonts,
            synthetic_bold_fonts,
            default_family: "Calibri".to_string(),
            com_line_heights,
            gdi_heights,
            gdi_height_supplements,
            com_twips_widths,
            lm0_lineauto_base,
            latin_kern,
            vertical_metrics,
        }
    }

    /// Look up the LM0 + lineRule=auto base line height for a font and size.
    /// Returns the COM-measured value at line=240 (single spacing) if present;
    /// the caller multiplies by `line_spacing_factor` and rounds to 0.5pt.
    /// Falls back to None for fonts/sizes not in the table.
    /// Kern adjustment (in em units) for the pair (a, b) in `family`'s
    /// legacy kern table; 0.0 when absent.
    /// Vertical advance after the font's vertical glyph substitution.
    pub fn vertical_advance_pt(&self, family: &str, ch: char, font_size: f32) -> Option<f32> {
        let table = self.vertical_metrics.get(family)?;
        // OXI_VERT_PROP_FACES (2026-11-21, default ON, opt-out _DISABLE): the proportional
        // faces beyond the four ＭＳ ones (HGP*, BIZ UDP*, UD Digi Kyokasho NK, the UI
        // faces) carry sparse tables built by tools/metrics/gen_vertical_font_metrics.py --
        // the vmtx advance after the 'vert' substitution. `_pb_vert_band_gen.py` (tbRl,
        // HGP創英角ﾎﾟｯﾌﾟ体 18): Word advances ぐ 17.28 (246), ら 16.92 (240), し 16.32 (232),
        // っ 9.72 (vert form 138); Oxi drew every kana at the em and fit one character
        // too many per column (ja/correspondence__1df021c1 «ぐら消費者物|価»).
        if table.default_advance.is_some() && crate::env_flag!("OXI_VERT_PROP_FACES_DISABLE") {
            return None;
        }
        let advance = match table.advances.get(&(ch as u32)) {
            Some(a) => a,
            // The sparse tables start at U+2000: a Latin or other narrow glyph keeps
            // its rotated horizontal advance, as before.
            None if (ch as u32) >= 0x2000 => table.default_advance.as_ref()?,
            None => return None,
        };
        (table.units_per_em > 0).then(|| *advance as f32 * font_size / table.units_per_em as f32)
    }

    pub fn latin_kern_em(&self, family: &str, upm: u16, a: char, b: char) -> f32 {
        self.latin_kern
            .get(family)
            .and_then(|m| m.get(&format!("{},{}", a as u32, b as u32)))
            .map(|&units| units as f32 / upm as f32)
            .unwrap_or(0.0)
    }

    pub fn lm0_lineauto_base(&self, family: &str, font_size: f32) -> Option<f32> {
        let normalized = normalize_family_name(family);
        let font_data = self
            .lm0_lineauto_base
            .get(family)
            .or_else(|| self.lm0_lineauto_base.get(&normalized))?;
        let key = format!("{:.1}", font_size);
        font_data.get(&key).copied()
    }

    /// Look up COM-measured line height for a font, size, and grid pitch.
    /// Returns None if not in the table (falls back to calculation).
    pub fn com_line_height(
        &self,
        family: &str,
        font_size: f32,
        grid_pitch: Option<f32>,
    ) -> Option<f32> {
        let normalized = normalize_family_name(family);
        let font_data = self
            .com_line_heights
            .get(family)
            .or_else(|| self.com_line_heights.get(&normalized))?;

        // Find exact or nearest size
        let size_key = format_size_key(font_size);
        let size_data = font_data.get(&size_key)?;

        // Determine grid key
        let grid_key = match grid_pitch {
            None => "no_grid".to_string(),
            Some(pitch) => {
                let pitch_twips = (pitch * 20.0).round() as i32;
                let key = format!("grid{}", pitch_twips);
                if size_data.contains_key(&key) {
                    key
                } else if size_data.contains_key("default_grid") && pitch_twips == 360 {
                    "default_grid".to_string()
                } else {
                    return None; // No matching grid pitch in table
                }
            }
        };

        size_data.get(&grid_key).copied()
    }

    /// Look up COM-measured line height for table cell (grid snap disabled).
    pub fn com_line_height_table_cell(&self, family: &str, font_size: f32) -> Option<f32> {
        let normalized = normalize_family_name(family);
        let font_data = self
            .com_line_heights
            .get(family)
            .or_else(|| self.com_line_heights.get(&normalized))?;
        let size_key = format_size_key(font_size);
        let size_data = font_data.get(&size_key)?;
        size_data
            .get("table_cell")
            .copied()
            .or_else(|| size_data.get("no_grid").copied())
    }

    /// S791 (2026-07-11): style-aware lookup — italic tries the
    /// "{family} Italic" variant first (width tables differ: TNR italic
    /// advances deviate up to ±227/2048 units ≈ 1.3pt @12pt on 44 of 99
    /// chars; measuring italic runs with Regular widths under-counted
    /// nyserda's italic guidance line 3.69pt/75ch → a wrong wrap). Falls
    /// back through the bold logic. Vertical metrics of TNR Italic equal
    /// Regular (1825/-443/87) so this is width-only where it applies.
    /// Opt-out for A/B: OXI_ITALIC_METRICS_DISABLE.
    /// Does the SHIPPED table carry this family (under any of its spellings)?
    /// Used to keep the S1171 runtime resolver strictly subordinate: a measured
    /// table always wins, and the disk is read only when the alternative is a
    /// fallback to some other face entirely.
    fn table_has_family(&self, family: &str) -> bool {
        self.fonts.contains_key(family)
            || self.fonts.contains_key(&normalize_family_name(family))
            || self.fonts.contains_key(&base_family_name(family))
    }

    /// Does Oxi hold GDI-measured advances for this family? Those are the
    /// calibrated basis the whole Latin pipeline is tuned against, so a face
    /// that has them must never be replaced by unhinted outline metrics.
    /// S1272 (2026-09-02, default ON, opt-out OXI_S1272_DISABLE): does the
    /// shipped table for this CJK family carry NO ideograph/kana advances?
    ///
    /// `runtime::resolve` (S1171) only runs when every table lookup MISSES, on
    /// the reasoning that a table entry means the face is covered. For a CJK
    /// family that is not true: the generated entries hold ~100 Latin widths and
    /// nothing else, so a PROPORTIONAL Japanese face silently falls back to the
    /// em for every kana and kanji it draws -- an entry that exists but cannot
    /// answer the question being asked.
    ///
    /// technical__898a80c889101e85 sets BIZ UDPGothic 18pt. Word fits 25
    /// characters on the line (advances 13.68 / 16.20 / 16.56 / 16.78 / 18.00);
    /// Oxi fitted 23 at a flat 18.00, wrapped two characters early on every
    /// line, and ran 15 pages against Word's 14. The face IS installed here --
    /// reading it gives the real advances, which is what S1171 exists to do.
    ///
    /// Scoped to CJK families with no GDI table: the Latin pipeline is
    /// calibrated against the GDI advances and must keep them (the S1171 note).
    fn cjk_table_lacks_cjk_widths(&self, family: &str) -> bool {
        if crate::env_flag!("OXI_S1272_DISABLE") {
            return false;
        }
        // `is_cjk_font_family` lists NORMALISED English names, so a face
        // named in Japanese ("BIZ UDPゴシック") is not in it. A family name
        // containing CJK characters is itself the strongest signal that the
        // face is Japanese.
        let is_cjk = is_cjk_font_family(family)
            || is_cjk_font_family(&normalize_family_name(family))
            || family.chars().any(|c| (c as u32) >= 0x3000);
        if !is_cjk || self.has_gdi_widths(family) {
            return false;
        }
        let Some(m) = self
            .fonts
            .get(family)
            .or_else(|| self.fonts.get(&normalize_family_name(family)))
        else {
            return false;
        };
        // Two kana and two ideographs: a table that answers for none of them
        // cannot lay out Japanese text.
        !['\u{3042}', '\u{30A2}', '\u{65E5}', '\u{672C}']
            .iter()
            .any(|c| m.char_widths.contains_key(c))
    }

    fn has_gdi_widths(&self, family: &str) -> bool {
        gdi_widths::has_family(family)
            || gdi_widths::has_family(&normalize_family_name(family))
            || gdi_widths::has_family(&base_family_name(family))
    }

    /// Does the shipped table carry the BOLD/ITALIC face itself, as opposed to
    /// only the roman it would otherwise be approximated by?
    fn table_has_styled_face(&self, family: &str, bold: bool, italic: bool) -> bool {
        if !bold && !italic {
            return self.table_has_family(family);
        }
        let normalized = normalize_family_name(family);
        let base = if normalized.ends_with(" Regular") {
            normalized[..normalized.len() - 8].to_string()
        } else {
            normalized
        };
        let suffix = match (bold, italic) {
            (true, true) => " Bold Italic",
            (true, false) => " Bold",
            (false, true) => " Italic",
            (false, false) => unreachable!(),
        };
        self.fonts.contains_key(&format!("{}{}", base, suffix))
    }

    /// Whether the resolved regular face lacks a real East Asian bold member.
    pub(crate) fn synthesizes_bold(&self, family: &str) -> bool {
        let regular = self.get(family);
        self.synthetic_bold_fonts.contains_key(&regular.family)
            || catalog::synthetic_bold_eligible(&regular.family)
    }

    fn simsun_metrics(&self) -> Option<std::sync::Arc<FontMetrics>> {
        static CELL: std::sync::OnceLock<Option<std::sync::Arc<FontMetrics>>> = std::sync::OnceLock::new();
        CELL.get_or_init(|| self.gb_face_metrics("MS Mincho")).clone()
    }

    /// OXI_SIMHEI_ALIAS: SimHei is SimSun's sans twin -- the same 220/36 upm-256
    /// box and the same 140 advances that differ from the MS table (measured from
    /// simhei.ttf / msgothic.ttc) -- so it takes MS Gothic with the same overrides.
    fn simhei_metrics(&self) -> Option<std::sync::Arc<FontMetrics>> {
        static CELL: std::sync::OnceLock<Option<std::sync::Arc<FontMetrics>>> = std::sync::OnceLock::new();
        CELL.get_or_init(|| self.gb_face_metrics("MS Gothic")).clone()
    }

    fn gb_face_metrics(&self, base: &str) -> Option<std::sync::Arc<FontMetrics>> {
        {
            let mut m = self.fonts.get(base)?.clone();
            for &(cp, w) in SIMSUN_WIDTH_OVERRIDES {
                if let Some(c) = char::from_u32(cp) {
                    m.char_widths.insert(c, w);
                }
            }
            Some(std::sync::Arc::new(m))
        }
    }

    fn get_regular_with_synthetic_bold(&self, family: &str, bold: bool) -> FontMetricsRef<'_> {
        let regular = self.get(family);
        if bold && !W97_REGULAR_SYNBOLD.with(|c| c.get()) {
            if let Some(synthetic) = self.synthetic_bold_fonts.get(&regular.family) {
                return (synthetic).into();
            }
            if let Some(synthetic) = catalog::resolve_synthetic_bold(&regular.family) {
                return (synthetic).into();
            }
        }
        regular
    }

    pub fn get_with_style(&self, family: &str, bold: bool, italic: bool) -> FontMetricsRef<'_> {
        if let Some(metrics) = runtime::resolve_registered(family, bold, italic) { return metrics; }
        // OXI_SIMHEI_ALIAS: the GB faces keep their aliased MS table for every
        // style (a styled lookup must not fall through to the installed file).
        if matches!(family, "黑体" | "SimHei") && !crate::env_flag!("OXI_SIMHEI_ALIAS_DISABLE") {
            return self.get_with_bold(family, bold);
        }
        if crate::env_flag!("OXI_YU_MINCHO_STYLE_FACE")
            && normalize_family_name(family) == "Yu Mincho Regular"
        {
            return (self.get_regular_with_synthetic_bold(family, bold)).into();
        }

        // A measured regular/bold face does not stand in for a missing italic
        // face. Prefer the catalog's exact style before weaker substitutions,
        // while keeping an existing calibrated entry for that exact style.
        if (bold || italic)
            && (!italic || !crate::env_flag!("OXI_ITALIC_METRICS_DISABLE"))
            && !self.table_has_styled_face(family, bold, italic)
        {
            if let Some(metrics) = catalog::resolve_styled(family, bold, italic) {
                return (metrics).into();
            }
        }

        if italic && !crate::env_flag!("OXI_ITALIC_METRICS_DISABLE") {
            let normalized = normalize_family_name(family);
            let base = if normalized.ends_with(" Regular") {
                normalized[..normalized.len() - 8].to_string()
            } else {
                normalized
            };
            if bold {
                if let Some(m) = self.fonts.get(&format!("{} Bold Italic", base)) {
                    return (m).into();
                }
            }
            if let Some(m) = self.fonts.get(&format!("{} Italic", base)) {
                return (m).into();
            }
        }
        // A legacy bold alias or disk resolver can substitute another family
        // when this family lacks a real bold member. Preserve its regular face
        // and synthesize the requested weight before that weaker substitution.
        if bold && catalog::synthetic_bold_eligible(family) {
            return (self.get_regular_with_synthetic_bold(family, true)).into();
        }
        // S1171: every styled lookup above has missed, so the next line would
        // hand an ITALIC (or bold) run the REGULAR face's advances. That is not
        // a small approximation -- for Gill Sans Nova the italic is ~6% narrower
        // than the roman, and educational__00252fa88ac64d0d measures Word's own
        // p3 line 1 at 499.64 in the italic against 532.67 in the roman, on a
        // 510.22 content width: the roman OVERFLOWS a line Word fits, so Oxi
        // breaks a word early, gains a line, and loses one at the page bottom.
        // The family IS in the shipped table; what is missing is the italic
        // FACE, so gate on the style being unavailable rather than the family
        // being unknown. Read the machine for that face before substituting.
        // ...but ONLY where Oxi holds no measurement of its own. The shipped
        // widths are GDI-measured: hinted, rounded to whole device pixels at a
        // given ppem. `skrifa` reads the UNHINTED outline advances, so mixing
        // the two swaps one calibrated basis for another that disagrees by up
        // to a pixel per glyph. MEASURED: reports__0018715b4769984f names only
        // Times New Roman and carries no italic run, yet S1171's first cut
        // resolved Calibri Italic / Bold Italic for it (the table has the
        // family but not those faces) and cost it 0.9560 -> 0.9341, one page
        // SHORT -- the unhinted italic is narrower than the hinted face Word
        // draws. Calibri's italic is nearly the roman's width, so substituting
        // the roman had been the better approximation all along.
        // Gill Sans Nova has no GDI data at all and an italic 6% narrower than
        // its roman, which is where reading the file wins.
        if (bold || italic)
            && !self.table_has_styled_face(family, bold, italic)
            && !self.has_gdi_widths(family)
        {
            if let Some(m) = catalog::resolve(family, bold, italic).map(FontMetricsRef::from)
                .or_else(|| runtime::resolve(family, bold, italic)) {
                return (m).into();
            }
        }
        self.get_with_bold(family, bold)
    }

    /// Get metrics for a font family, considering bold to look up Bold variant.
    /// When bold is true and a "{family} Bold" or "{family} Demibold" variant exists,
    /// return that variant's metrics; otherwise fall back to the regular variant.
    pub fn get_with_bold(&self, family: &str, bold: bool) -> FontMetricsRef<'_> {
        if let Some(metrics) = runtime::resolve_registered(family, bold, false) { return metrics; }
        if crate::env_flag!("OXI_YU_MINCHO_STYLE_FACE")
            && normalize_family_name(family) == "Yu Mincho Regular"
        {
            return (self.get_regular_with_synthetic_bold(family, bold)).into();
        }

        if bold && catalog::synthetic_bold_eligible(family) {
            return (self.get_regular_with_synthetic_bold(family, true)).into();
        }
        if bold {
            // Try Bold variant first
            let normalized = normalize_family_name(family);
            // Map "Yu Gothic Regular" → "Yu Gothic Bold"
            let bold_name = if normalized.ends_with(" Regular") {
                format!("{} Bold", &normalized[..normalized.len() - 8])
            } else if !normalized.contains("Bold") && !normalized.contains("Demibold") {
                format!("{} Bold", normalized)
            } else {
                normalized.clone()
            };
            if let Some(m) = self.fonts.get(&bold_name) {
                return (m).into();
            }
            // Try Demibold for Mincho fonts
            let demi_name = if normalized.ends_with(" Regular") {
                format!("{} Demibold", &normalized[..normalized.len() - 8])
            } else {
                format!("{} Demibold", normalized)
            };
            if let Some(m) = self.fonts.get(&demi_name) {
                return (m).into();
            }
        }
        self.get_regular_with_synthetic_bold(family, bold)
    }

    /// Get metrics for a font family. Falls back to default (Calibri) if not found.
    /// OXI_DWRITE_TABLE_ASCENT (2026-10-13): whether `get(family)` answers from
    /// the family's OWN table entry (its exact, normalized or base name) rather
    /// than a fallback face -- the renderer may then trust that entry's
    /// `baseline_ascent` over DirectWrite's.
    pub fn knows_family(&self, family: &str) -> bool {
        self.fonts.contains_key(family)
            || self.fonts.contains_key(&normalize_family_name(family))
            || self.fonts.contains_key(&base_family_name(family))
    }

    pub fn get(&self, family: &str) -> FontMetricsRef<'_> {
        if let Some(metrics) = runtime::resolve_registered(family, false, false) { return metrics; }
        // OXI_SIMSUN_WIDTHS (2026-11-10, default ON, opt-out _DISABLE): SimSun keeps
        // the MS Mincho table it is aliased to (S858) but with its own advances where
        // the two faces differ. zh dev reports__0075950e «1—7月份» (ascii and eastAsia
        // 宋体 12pt): Word draws the em dash 12.0 wide (simsun.ttc: 256/256), Oxi drew
        // MS Mincho's missing-glyph 0.5em and fitted a character more on every line
        // that carried one (`_pb_simsun_dash_gen.py`).
        if matches!(family, "宋体" | "新宋体" | "SimSun" | "NSimSun")
            && !crate::env_flag!("OXI_SIMSUN_WIDTHS_DISABLE")
        {
            if let Some(m) = self.simsun_metrics() {
                return m.into();
            }
        }
        // OXI_SIMHEI_ALIAS (2026-11-10, default ON, opt-out _DISABLE): 黑体 / SimHei
        // had no table entry and was read from simhei.ttf, whose hhea lineGap (36/256)
        // put the baseline 1.68pt (12pt) to 3.06pt (22pt) below Word's in a
        // grid-snapped line. zh dev creative__076f98c0's title, `_pb_simhei_grid_gen.py`
        // (12..22pt, line 240/360/480): Word centres the 83/64 box exactly as for
        // SimSun.
        if matches!(family, "黑体" | "SimHei")
            && !crate::env_flag!("OXI_SIMHEI_ALIAS_DISABLE")
        {
            if let Some(m) = self.simhei_metrics() {
                return m.into();
            }
        }
        // S1272: a CJK table entry with no CJK advances answers the wrong
        // question -- read the installed face instead of returning it.
        if self.cjk_table_lacks_cjk_widths(family) {
            if let Some(m) = catalog::resolve(family, false, false).map(FontMetricsRef::from)
                .or_else(|| runtime::resolve(family, false, false)) {
                return (m).into();
            }
            // OXI_UD_KYOKASHO_ALIAS_WIDTHS (2026-12-03, default ON, opt-out _DISABLE): an old
            // «UD デジタル 教科書体 NK-R» name that is no longer installed is drawn from the
            // renamed face (legacy_face_alias), and its advances come from there too. The
            // table entry holds only ASCII, so the NK face's narrow marks (。、 0.5 em,
            // 『』 0.65 em, （） 0.62 em) read a full em and were then squeezed; Word sets
            // them at their own width. devS crawl__23aa1e65 «定）。日常…»: Word 23.64 to 日,
            // Oxi 19.9 after squeezing, one character more on every line.
            if !crate::env_flag!("OXI_UD_KYOKASHO_ALIAS_WIDTHS_DISABLE") {
                if let Some((base, bold)) = legacy_face_alias(family) {
                    if let Some(m) = runtime::resolve(base, bold, false) {
                        return (m).into();
                    }
                }
            }
        }
        // Try exact match first
        if let Some(m) = self.fonts.get(family) {
            return (m).into();
        }
        // Try normalized name
        let normalized = normalize_family_name(family);
        if let Some(m) = self.fonts.get(&normalized) {
            return (m).into();
        }
        // Try base name
        let base = base_family_name(family);
        // S1610 (2026-09-29, default ON, opt-out OXI_S1610_DISABLE): a WEIGHT
        // name ("Roboto Light") is a different face, not its base family with a
        // style flag. Stripping the suffix handed Roboto Light runs the shipped
        // Roboto (Regular) table, 1.6% wider: EN policies__006d8118 wraps
        // "…comments on" onto a third line where Word's PDF (font Roboto Light)
        // fits it in 259.25pt -- the installed Light file's advances sum to
        // 259.16. When the exact face is installed, read it before the strip.
        if base != family
            && base != normalized
            && self.fonts.contains_key(&base)
            && !crate::env_flag!("OXI_S1610_DISABLE")
        {
            if let Some(m) = catalog::resolve(family, false, false).map(FontMetricsRef::from)
                .or_else(|| runtime::resolve(family, false, false))
            {
                return (m).into();
            }
        }
        if let Some(m) = self.fonts.get(&base) {
            return (m).into();
        }
        // S1070 (2026-08-05, opt-out OXI_S1070_DISABLE): an OOXML font name is
        // matched CASE-INSENSITIVELY by Word. technical__007b1621 writes
        // `<w:rFonts w:ascii="arial"/>` (lowercase) on every body run — its own
        // style declares "Arial", but the direct run property wins — so every
        // lookup above missed and the run silently took the Calibri fallback:
        // line pitch 12.207 + before 4.30 = 16.51 where Word renders Arial's
        // 11.499 + 4.30 = 15.80, ~0.7pt per line. Reached ONLY after the exact /
        // normalized / base lookups have all missed, i.e. when the alternative is
        // the default fallback, so a correctly-cased name never takes this path.
        if s1070_case_insensitive_font_lookup() {
            for cand in [family, normalized.as_str(), base.as_str()] {
                if let Some((_, m)) = self
                    .fonts
                    .iter()
                    .find(|(k, _)| k.as_str().eq_ignore_ascii_case(cand))
                {
                    return (m).into();
                }
            }
        }
        // S1171 (2026-08-19, opt-out OXI_S1171_DISABLE): every table lookup has
        // missed, so the next line decides between "the face Word actually
        // used" and "a face nobody asked for". Read the machine first: the
        // shipped tables cover what CI measured, not what is installed here,
        // and Office CLOUD fonts (educational__00252fa8's Gill Sans Nova) live
        // outside the system font directory entirely. S1146 below is the right
        // answer only for a name Word could NOT resolve either.
        if !self.has_gdi_widths(family) {
            if let Some(m) = catalog::resolve(family, false, false).map(FontMetricsRef::from)
                .or_else(|| runtime::resolve(family, false, false)) {
                return (m).into();
            }
        }
        // Word substitutes this unavailable traditional Chinese face with
        // YaHei, for both its localized and English names. Keep a real Kai
        // face when present (all table/runtime lookups above take precedence).
        if matches!(family, "標楷體" | "DFKai-SB") {
            if let Some(metrics) = self.fonts.get("Microsoft YaHei").map(FontMetricsRef::from)
                .or_else(|| runtime::resolve("Microsoft YaHei", false, false)) {
                return (metrics).into();
            }
        }
        // S1146 (2026-08-16, opt-out OXI_S1146_DISABLE): a font Word cannot
        // resolve does NOT fall back to the default body face -- it falls back by
        // the NAME'S SCRIPT. MEASURED in complete documents (the ukframework
        // body-swap slice; a minimal docx puts Word in a degraded mode and cannot
        // answer this), reading the face Word actually embeds:
        //   Latin-named, unresolvable -> Cambria 1.17291em
        //     (MS-Mincho, MS-Gothic, Kaiti TC, Voltage, ShinGo-Medium-Identity-H,
        //      Grammarsaurus, Frutiger 45 Light, "inherit", and an invented name)
        //   CJK-named,  unresolvable -> Yu Gothic 1.67300em
        //     (楷體-繁, ＤＦ特太ゴシック体, ヒラギノ角ゴ Pro W3, 平成明朝, ふい字,
        //      AR丸ゴシック体M, ＭＳ明朝, and the invented "Zzquartz 未知書体" --
        //      7/7 identical, so the discriminator is the name's script, not the
        //      face)
        // Oxi sent every one of them to Calibri (1.22070em): 0.05em too tall for
        // the Latin half and 0.45em too short for the CJK half. The corpus names
        // 57 such families across 50 documents.
        if !crate::env_flag!("OXI_S1146_DISABLE") {
            let cjk_named = family.chars().any(|c| {
                matches!(c as u32,
                    0x3040..=0x30FF | 0x3400..=0x4DBF | 0x4E00..=0x9FFF
                    | 0xF900..=0xFAFF | 0xFF00..=0xFFEF)
            });
            let want = if cjk_named { "Yu Gothic Regular" } else { "Cambria" };
            if let Some(m) = self.fonts.get(want) {
                return (m).into();
            }
        }
        // Fallback to default
        self.fonts.get(&self.default_family).unwrap_or_else(|| {
            self.fonts
                .values()
                .next()
                .expect("FontMetricsRegistry has no fonts loaded")
        }).into()
    }

    /// S1008: true when `family` resolves to a REAL registry entry (exact /
    /// normalized / base) rather than the default Calibri fallback. Used to
    /// decide whether a fontTable `w:altName` substitution should fire (source
    /// unsupported → alternate supported).
    pub fn supports_family(&self, family: &str) -> bool {
        if runtime::has_registered_family(family) { return true; }
        if self.fonts.contains_key(family)
            || self.fonts.contains_key(&normalize_family_name(family))
            || self.fonts.contains_key(&base_family_name(family))
            || catalog::resolve(family, false, false).is_some()
        {
            return true;
        }
        // S1070: mirror the case-insensitive fallback in `get` so a lowercase
        // name that DOES resolve is not reported as unsupported (S1008 uses this
        // to decide whether a fontTable altName substitution should fire).
        s1070_case_insensitive_font_lookup()
            && [
                family,
                &normalize_family_name(family),
                &base_family_name(family),
            ]
            .iter()
            .any(|cand| {
                self.fonts
                    .keys()
                    .any(|k| k.as_str().eq_ignore_ascii_case(cand))
            })
    }

    /// Get the default font metrics (Calibri).
    pub fn default_metrics(&self) -> FontMetricsRef<'_> {
        self.get(&self.default_family)
    }

    /// Get GDI-measured tmHeight for a font at a given ppem.
    /// Returns (height_px, ascent_px, descent_px) or None if not in table.
    pub fn gdi_height(&self, family: &str, ppem: u32) -> Option<(u32, u32, u32)> {
        let normalized = normalize_family_name(family);
        self.gdi_heights
            .get(family)
            .or_else(|| self.gdi_heights.get(&normalized))
            .and_then(|ppem_map| ppem_map.get(&ppem).copied())
    }

    /// Whether this font/size has an independently measured supplemental
    /// GDI height, rather than only a generated-table entry.
    pub fn has_gdi_height_supplement(&self, family: &str, ppem: u32) -> bool {
        let normalized = normalize_family_name(family);
        self.gdi_height_supplements
            .contains(&(family.to_string(), ppem))
            || self.gdi_height_supplements.contains(&(normalized, ppem))
    }

    /// Character width with GDI font fallback and hinting overrides.
    /// When a CJK character is rendered with a Latin font (e.g. Calibri),
    /// GDI substitutes MS UI Gothic. This method mimics that behavior.
    /// For Latin fonts, GDI hinting overrides are applied when available.
    pub fn char_width_pt_with_fallback(
        &self,
        c: char,
        font_size: f32,
        metrics: &FontMetrics,
    ) -> f32 {
        if is_soei_family(&metrics.family) {
            return metrics.char_width_pt(c, font_size);
        }

        // S1330: zero-width format characters advance nothing on every path.
        if is_nonspacing_kana_mark(c)
            && !crate::env_flag!("OXI_KANA_COMBINING_DISABLE")
        {
            return 0.0;
        }
        if is_zero_width_char(c) && !crate::env_flag!("OXI_S1330_DISABLE") {
            return 0.0;
        }
        if metrics.synthetic_bold_advance > 0.0 {
            // Resolve the original face so each path applies the synthetic
            // advance once, after its normal hinting/fallback calculation.
            let regular = self.get(&metrics.family);
            return self.char_width_pt_with_fallback(c, font_size, &regular)
                + metrics.synthetic_bold_advance * font_size;
        }
        // S888/S892: see char_width_pt_with_gdi_map — U+2011 = the hyphen
        // glyph, U+00A0 = the space advance.
        let c = if c == '\u{2011}'
            && !metrics.char_widths.contains_key(&c)
            && metrics.char_widths.contains_key(&'-')
        {
            '-'
        } else if c == '\u{00A0}'
            && s892_nbsp_as_space()
            && !metrics.char_widths.contains_key(&c)
            && metrics.char_widths.contains_key(&' ')
        {
            ' '
        } else {
            c
        };
        // OXI_DESIGN_WIDTH (2026-11-30, default ON, opt-out _DISABLE): every character advances by its
        // font's own design width; no 10tw rounding, no COM-measured table. `_pb_cwmode_gen.py`
        // (TNR / Arial / Century / Calibri / 游明朝 / ＭＳ Ｐ明朝, 10.5 / 11 / 12pt, compat 11 /
        // 14 / 15, 234 arms, single-character lines in 300pt): the 153 arms where design and
        // 10tw-rounded capacities differ all follow the design width, in every mode (ＭＳ Ｐゴシック too).
        if !crate::env_flag!("OXI_DESIGN_WIDTH_DISABLE") && metrics.char_widths.contains_key(&c) {
            return metrics.char_width_em(c) * font_size;
        }
        // UPM=256 CJK monospace fonts: fullwidth/halfwidth use fontSize directly.
        // EXCEPTION: MS PGothic / MS PMincho are proportional (see char_width_pt_with_gdi_map).
        let is_pgothic_family = metrics.family == "MS PGothic"
            || metrics.family == "MS PMincho"
            || metrics.family == "HGPGothicM"; // S579: proportional CJK, GDI-table widths

        // PGothic-specific override: COM-measured v4 widths (same-char
        // repetition, no autoSpaceDE contamination) take priority over
        // compact.json UPM=256 widths, which are systematically -1 to -2pt
        // too narrow vs Word's actual advance widths. Without this override,
        // d77a tbl8 カ paragraph (45 chars) fits in 1 line at Oxi 418pt
        // instead of wrapping to 2 lines matching Word's ~480pt.
        // COM-confirmed via measure_mspgothic_widths4.py (2026-04-24).
        if is_pgothic_family {
            let size_key = format_size_key(font_size);
            if let Some(size_map) = self
                .com_twips_widths
                .get(&metrics.family)
                .and_then(|fm| fm.get(&size_key))
            {
                if let Some(&tw) = size_map.get(&(c as u32)) {
                    return tw / 20.0;
                }
            }
        }

        if metrics.units_per_em == 256 && !is_pgothic_family {
            if is_fullwidth(c) {
                return font_size;
            }
            let advance_em = metrics.char_width_em(c);
            if is_halfwidth_katakana(c) || advance_em <= 0.51 {
                // S546 (2026-06-11): exactly fontSize/2 (see s546_exact_halfwidth).
                if s546_exact_halfwidth() {
                    return font_size / 2.0;
                }
                // Pre-S546 floor-to-10tw model (OXI_S546_DISABLE):
                let half_tw = (font_size * 20.0 / 2.0 / 10.0).floor() * 10.0;
                return half_tw / 20.0;
            }
        }

        // COM-confirmed (2026-04-14): Word rounds char widths to 10tw (0.5pt).
        if metrics.char_widths.contains_key(&c) {
            let advance_em = metrics.char_width_em(c);
            // S1202 (2026-08-23, opt-in `OXI_S1202`): a PROPORTIONAL CJK face is
            // not on the 10tw grid. The rounding above was confirmed on the
            // monospaced faces, where every advance is already a multiple of half
            // a point, so the rule could not be falsified there -- and it is wrong
            // here. Word's own advances for MS PMincho at 10.5pt, read glyph by
            // glyph out of a jc=left line in its PDF (`_pb_pmincho.advances`), are
            //   （5.164 ）5.207 「5.280 」5.280 ら7.899 る8.374 て9.483 で9.937
            //   か9.979 い10.064 保10.444 間10.560
            // -- no 0.5pt grid at all. The design widths track them to about
            // 0.06pt (て 9.475 vs 9.483), while the rounded ones are off by up to
            // 0.25: every half-em 約物 sits EXACTLY on the tie and always rounds
            // up, 5.25 -> 5.50, which is +0.244 on each mark and +2.35 on
            // tokyoshugyo's 40-character line.
            if crate::font::s1202_proportional_cjk_exact()
                && metrics.units_per_em == 256
                && (metrics.family == "MS PMincho"
                    || metrics.family == "MS PGothic"
                    || metrics.family == "HGPGothicM")
            {
                return advance_em * font_size;
            }
            // OXI_PROP_CJK_EXACT (2026-10-11, default ON, opt-out _DISABLE): the same
            // finding for outline (upm != 256) CJK faces whose kana are
            // proportional. ja/educational__21a3b151 (UD デジタル 教科書体 NK-R 9pt,
            // a 86.45pt cell): Word sets «ボールをコントロールし» on one line = the
            // hmtx sum 85.41; the 10tw-rounded widths sum to 86.6 and pushed «し»
            // (and one char per line after it) down a line. Word's PDF advances
            // follow hmtx (ト 5.87 vs 5.85; ボ ー ル を コ ン within 0.1-0.17).
            // Kana and ideographs only: punctuation widths stay with the 約物
            // compression machinery, which is calibrated on them (BIZ UDPGothic
            // 11pt «甲乙、「丙丁戊己庚辛» in a 91pt cell: exact 、「 let 辛 fit where
            // Word wraps -- tests/fixtures/cell_pair_boundaries).
            if !crate::env_flag!("OXI_PROP_CJK_EXACT_DISABLE")
                && (matches!(c, '\u{3041}'..='\u{30FA}' | '\u{30FC}'..='\u{30FF}'
                    | '\u{3400}'..='\u{4DBF}' | '\u{4E00}'..='\u{9FFF}')
                    || prop_cjk_punct_exact(c))
                && metrics.units_per_em != 256
                && metrics.is_cjk_83_64_font()
                && metrics.has_proportional_kana()
            {
                return advance_em * font_size;
            }
            // OXI_CJK_LATIN_EXACT (2026-10-30, default ON, opt-out _DISABLE): the
            // proportional Latin of an outline CJK face is not on the 10tw grid
            // either. ja/reports__1dde6f31's table cell: «P<0.001» in Meiryo 11
            // (w:spacing -10) advances 6.35 per digit in Word's PDF = hmtx 6.832 -
            // 0.5; rounded to 7.0 the word measured 44.5 and broke after «0.» in a
            // 43.3pt cell, where Word keeps it (`_pb_condensed_fit_gen.py`: fits
            // from 43.4 = the exact sum 43.28; the body breaker already used it).
            if !crate::env_flag!("OXI_CJK_LATIN_EXACT_DISABLE")
                && c.is_ascii_graphic()
                && metrics.units_per_em != 256
                && metrics.is_cjk_83_64_font()
            {
                return advance_em * font_size;
            }
            let width_tw = (advance_em * font_size * 20.0 / 10.0 + 0.5).floor() * 10.0;
            return width_tw / 20.0;
        }

        // S1592: the S1519 catalog step, which only the gdi-map path had. Cells
        // (and every other caller of this function) went straight to the pixel map.
        if !crate::env_flag!("OXI_S1592_DISABLE") {
            if let Some(w) = self.catalog_width_before_gdi(c, font_size, metrics) {
                return w;
            }
        }
        // OXI_RUNTIME_BEFORE_GDI on this path too (2026-12-08, opt-out
        // OXI_RUNTIME_BEFORE_GDI_CELLS_DISABLE): a Latin face whose measured table
        // lacks the glyph takes its design advance before the pixel map, as the body
        // line break (char_width_pt_with_gdi_map) already does. Arial's hinted «í» is
        // 3px at 16ppem, narrower than «i»: cells priced it 2.25pt at 12pt where the
        // body and the drawn glyph use 3.334, so Vietnamese cell text was fitted short.
        if !crate::env_flag!("OXI_RUNTIME_BEFORE_GDI_DISABLE")
            && !crate::env_flag!("OXI_RUNTIME_BEFORE_GDI_CELLS_DISABLE")
            && !metrics.char_widths.is_empty()
            && metrics.units_per_em != 256
            && !is_cjk_font_family(&metrics.family)
            && (!is_fullwidth(c) || latin_face_symbol(c))
        {
            if let Some(w) = self.runtime_width_fallback(c, font_size, metrics) {
                return w;
            }
        }
        // GDI hinting override: fallback for fonts not in compact.json
        let ppem = (font_size * 96.0 / 72.0).round() as u32;
        if let Some(char_widths) = gdi_widths::widths(&metrics.family, ppem) {
            if let Some(&width_px) = char_widths.get(&(c as u32)) {
                return width_px as f32 * 72.0 / 96.0;
            }
        }

        // If the font has this character's width measured, use it directly
        if metrics.char_widths.contains_key(&c) {
            return metrics.char_width_pt(c, font_size);
        }

        // OXI_LATIN_SYMBOL_WIDTH: a Latin face's own symbol advance before the CJK fallback
        if latin_face_symbol(c) && metrics.units_per_em != 256 && !is_cjk_font_family(&metrics.family) {
            if let Some(w) = self.runtime_width_fallback(c, font_size, metrics) {
                return w;
            }
        }
        // CJK character + Latin font → GDI fallback to MS UI Gothic
        if is_cjk_or_symbol(c) && !is_cjk_font_family(&metrics.family) {
            if let Some(fallback) = self
                .fonts
                .get("MS UI Gothic")
                .or_else(|| self.fonts.get("MS Gothic"))
            {
                return fallback.char_width_pt(c, font_size);
            }
        }

        if let Some(w) = self.runtime_width_fallback(c, font_size, metrics) {
            return w;
        }
        // Default: use the font's own heuristic
        metrics.char_width_pt(c, font_size)
    }

    /// OXI_RUNTIME_WIDTH_FALLBACK (2026-10-12, default ON, opt-out _DISABLE): a
    /// character the compact table / catalog / GDI map do not carry takes the
    /// installed face's own hmtx advance before the heuristic half-em.
    /// en/technical__0186a34e «Pītau» (Calibri 11): the catalog's Calibri record
    /// has no char_widths and the GDI map stops short of Latin Extended-A, so ī
    /// (U+012B) fell to 5.5pt where Calibri advances it 2.524 like i (Word's PDF:
    /// «Pītau» 22.93 = Oxi's «Pitau»); the +3pt wrapped «Administrator.» and
    /// shifted the rest of the page 13.4pt. é / ā were off by 0.5 / 3.0 the same way.
    fn runtime_width_fallback(&self, c: char, font_size: f32, metrics: &FontMetrics) -> Option<f32> {
        if crate::env_flag!("OXI_RUNTIME_WIDTH_FALLBACK_DISABLE") {
            return None;
        }
        let f = metrics.family.as_str();
        let (fam, bold, italic) = if let Some(b) = f.strip_suffix(" Bold Italic") { (b, true, true) }
            else if let Some(b) = f.strip_suffix(" Bold") { (b, true, false) }
            else if let Some(b) = f.strip_suffix(" Italic") { (b, false, true) }
            else { (f, false, false) };
        if let Some(rt) = crate::font::runtime::resolve(fam, bold, italic) {
            if let Some(&em) = rt.char_widths.get(&c) {
                return Some(em * font_size);
            }
        }
        // OXI_CATALOG_DESIGN_WIDTH (2026-12-08, default ON, opt-out _DISABLE): a host
        // with no installed face (WASM, Linux) asks the catalog copy of the same face, whose
        // advances are the Windows hmtx itself (Arial / Arial Bold: 48 of 48 Vietnamese letters
        // equal arial.ttf / arialbd.ttf). Arial's calibrated table stops at ASCII, so in the
        // browser every Vietnamese letter fell to the half-em guess: «Điều» measured 21.34pt for
        // 24.68pt of ink and the next word was drawn over the space. Installed hosts answer
        // above and are unchanged.
        if crate::env_flag!("OXI_CATALOG_DESIGN_WIDTH_DISABLE") {
            return None;
        }
        let cat = catalog::resolve(fam, bold, italic)?;
        let &em = cat.char_widths.get(&c)?;
        Some(em * font_size)
    }

    /// `FontMetrics::char_width_em`, except that a character the measured table
    /// lacks takes the face's own design advance (installed copy, then catalog)
    /// where `char_width_em` would guess half an em. This is the advance the glyph
    /// is drawn with, for code that tracks where drawn text really ends.
    ///
    /// OXI_TRACK_DESIGN_WIDTH (2026-12-08, default ON, opt-out _DISABLE):
    /// S672's true-width track placed every word after the guess, while the
    /// element it emitted had the design width; in the browser (no installed
    /// fonts, Arial's table ASCII only) «phi phí phi» drew «phí» 2.44pt short of
    /// the next word and «Số: 12 · Ngày» left a 1.84pt hole after «·».
    pub fn design_width_em(&self, c: char, metrics: &FontMetrics) -> f32 {
        let guessed = !metrics.char_widths.contains_key(&c)
            && !is_zero_width_char(c)
            && !is_nonspacing_kana_mark(c)
            && !matches!(c, '\u{2011}' | '\u{00A0}')
            && !is_fullwidth(c)
            && !is_halfwidth_katakana(c)
            && !(s1416_jis_fullwidth(c) && metrics.is_jis_fullwidth_face());
        if guessed && !crate::env_flag!("OXI_TRACK_DESIGN_WIDTH_DISABLE") {
            if let Some(em) = self.runtime_width_fallback(c, 1.0, metrics) {
                return em + metrics.synthetic_bold_advance;
            }
        }
        metrics.char_width_em(c)
    }

    /// Pre-resolve the GDI character width map for a given font family and font size.
    /// Returns the ppem-specific width map (codepoint → width_px), avoiding
    /// repeated HashMap lookups in per-character loops.
    pub fn get_gdi_char_widths(&self, family: &str, font_size: f32) -> Option<&HashMap<u32, u32>> {
        let ppem = (font_size * 96.0 / 72.0).round() as u32;
        gdi_widths::widths(family, ppem)
    }

    /// Character width using a pre-resolved GDI width map.
    /// This avoids the 2-level HashMap lookup per character that
    /// `char_width_pt_with_fallback` performs.
    /// S1519 (2026-09-23, opt-out OXI_CATALOG_BEFORE_GDI_DISABLE): a face with NO
    /// measured advances (HGPGothicM) asks the font catalog before the GDI pixel
    /// map. S1592 (2026-09-29, opt-out OXI_S1592_DISABLE): the catalog advance is
    /// used EXACTLY, not snapped to 10tw. Word's PDF of the faithful slice
    /// `_pb_propgrid_gen.py` (HGPGothicM 12pt, charSpace 0): the kana line spans
    /// 252.77 where the design widths sum to 252.80 and the 10tw-rounded ones to
    /// 254.50; katakana 247.61 vs 247.50 / 246.50.
    fn catalog_width_before_gdi(&self, c: char, font_size: f32, metrics: &FontMetrics) -> Option<f32> {
        if crate::env_flag!("OXI_CATALOG_BEFORE_GDI_DISABLE")
            || !metrics.char_widths.is_empty()
        {
            return None;
        }
        let cat = catalog::resolve(&metrics.family, false, false)?;
        let &advance_em = cat.char_widths.get(&c)?;
        let w = if !crate::env_flag!("OXI_S1592_DISABLE") {
            advance_em * font_size
        } else {
            (advance_em * font_size * 20.0 / 10.0 + 0.5).floor() * 10.0 / 20.0
        };
        if crate::env_flag!("OXI_DBG_CW") && (c as u32) == 0x3000 {
            eprintln!("[CW] catalog family={:?} em={:.6} fs={} -> {:.4}",
                metrics.family, advance_em, font_size, w);
        }
        Some(w)
    }

    pub fn char_width_pt_with_gdi_map(
        &self,
        c: char,
        font_size: f32,
        metrics: &FontMetrics,
        gdi_map: Option<&HashMap<u32, u32>>,
    ) -> f32 {
        if is_soei_family(&metrics.family) {
            return metrics.char_width_pt(c, font_size);
        }

        // S1330: zero-width format characters advance nothing on every path.
        if is_nonspacing_kana_mark(c)
            && !crate::env_flag!("OXI_KANA_COMBINING_DISABLE")
        {
            return 0.0;
        }
        if is_zero_width_char(c) && !crate::env_flag!("OXI_S1330_DISABLE") {
            return 0.0;
        }
        if metrics.synthetic_bold_advance > 0.0 {
            // Resolve the original face so each path applies the synthetic
            // advance once, after its normal hinting/fallback calculation.
            let regular = self.get(&metrics.family);
            return self.char_width_pt_with_gdi_map(c, font_size, &regular, gdi_map)
                + metrics.synthetic_bold_advance * font_size;
        }
        // S888: U+2011 NON-BREAKING HYPHEN (S747's noBreakHyphen mapping)
        // renders with the ordinary hyphen glyph in Word (same advance).
        // The metric tables lack U+2011 AND is_cjk_or_symbol covers
        // 0x2010..=0x2044, so it fell through to the MS-UI-Gothic CJK
        // fallback (6.0pt @TNR12 vs the real '-' 4.0) — legal__0001482d's
        // noBreakHyphen ISBN/Gazette lines wrapped one line early each.
        // S892: U+00A0 NO-BREAK SPACE likewise = the space advance.
        let c = if c == '\u{2011}'
            && !metrics.char_widths.contains_key(&c)
            && metrics.char_widths.contains_key(&'-')
        {
            '-'
        } else if c == '\u{00A0}'
            && s892_nbsp_as_space()
            && !metrics.char_widths.contains_key(&c)
            && metrics.char_widths.contains_key(&' ')
        {
            ' '
        } else {
            c
        };
        // OXI_DESIGN_WIDTH (2026-11-30, default ON, opt-out _DISABLE): every character advances by its
        // font's own design width; no 10tw rounding, no COM-measured table. `_pb_cwmode_gen.py`
        // (TNR / Arial / Century / Calibri / 游明朝 / ＭＳ Ｐ明朝, 10.5 / 11 / 12pt, compat 11 /
        // 14 / 15, 234 arms, single-character lines in 300pt): the 153 arms where design and
        // 10tw-rounded capacities differ all follow the design width, in every mode (ＭＳ Ｐゴシック too).
        if !crate::env_flag!("OXI_DESIGN_WIDTH_DISABLE") && metrics.char_widths.contains_key(&c) {
            return metrics.char_width_em(c) * font_size;
        }
        // UPM=256 CJK monospace fonts: fullwidth/halfwidth use fontSize directly,
        // NOT GDI table (GDI returns ceil_even which is wrong for Word layout).
        // EXCEPTION: MS PGothic / MS PMincho are proportional CJK fonts —
        // they share UPM=256 with MS Gothic/Mincho but use per-char GDI widths.
        // COM-confirmed (c7b9 P9 MS PGothic 10.5pt): 48-49 ch/line, not 43.
        let is_pgothic_family = metrics.family == "MS PGothic"
            || metrics.family == "MS PMincho"
            || metrics.family == "HGPGothicM"; // S579: proportional CJK, GDI-table widths
        if metrics.units_per_em == 256 && !is_pgothic_family {
            if is_fullwidth(c) {
                return font_size;
            }
            let advance_em = metrics.char_width_em(c);
            if is_halfwidth_katakana(c) || advance_em <= 0.51 {
                // S546 (2026-06-11): exactly fontSize/2 (see s546_exact_halfwidth).
                if s546_exact_halfwidth() {
                    return font_size / 2.0;
                }
                let half_tw = (font_size * 20.0 / 2.0 / 10.0).floor() * 10.0;
                return half_tw / 20.0;
            }
        }

        // COM-measured twips override: highest precision for line break accuracy.
        {
            let size_key = format_size_key(font_size);
            if let Some(size_map) = self
                .com_twips_widths
                .get(&metrics.family)
                .and_then(|fm| fm.get(&size_key))
            {
                if let Some(&tw) = size_map.get(&(c as u32)) {
                    return tw / 20.0;
                }
            }
        }

        // COM-measured twips override: highest precision, takes priority over formula.
        // Used where the standard twips formula doesn't match Word's actual placement.
        {
            let size_key = format_size_key(font_size);
            if let Some(size_map) = self
                .com_twips_widths
                .get(&metrics.family)
                .and_then(|fm| fm.get(&size_key))
            {
                if let Some(&tw) = size_map.get(&(c as u32)) {
                    return tw / 20.0;
                }
            }
        }

        // Word uses twips-based character width: MulDiv(advance, fontSize_tw, UPM)
        // COM-confirmed (2026-04-14, 13 font/size, 181 chars): Word rounds
        // char widths to 10tw (0.5pt). Verified: Cambria, TNR, Arial, Calibri,
        // Century, MS Mincho, MS Gothic at multiple sizes. 100% 10tw match.
        if metrics.char_widths.contains_key(&c) {
            let advance_em = metrics.char_width_em(c);
            // OXI_PROP_CJK_EXACT on this path too (it lived only in char_width_pt,
            // so the body line break -- which comes here with its gdi map -- kept
            // rounding): ja/educational__08709ff2 «…調べる方» (BIZ UDPGothic 18pt)
            // sums to 424.996 at hmtx on a 425.2 line and Word keeps 方; the
            // 10tw-rounded kana pushed it down. Word's PDF steps by hmtx (た 17.640,
            // し 15.293 -- `_pb_advance_round_gen.py`).
            if !crate::env_flag!("OXI_PROP_CJK_EXACT_DISABLE")
                && !crate::env_flag!("OXI_PROP_CJK_EXACT_GDI_DISABLE")
                && (matches!(c, '\u{3041}'..='\u{30FA}' | '\u{30FC}'..='\u{30FF}'
                    | '\u{3400}'..='\u{4DBF}' | '\u{4E00}'..='\u{9FFF}')
                    || prop_cjk_punct_exact(c))
                && ((metrics.units_per_em != 256
                    && metrics.is_cjk_83_64_font()
                    && metrics.has_proportional_kana())
                    // OXI_PMINCHO_EXACT (2026-10-20, default ON, opt-out _DISABLE): ＭＳ Ｐ明朝
                    // (upm 256, no COM table) too -- S1202's finding (Word's PDF steps by
                    // the design advance, て 9.483 vs 9.475) on the path the body line
                    // break takes. ja/policies__07543a6b p2 «…文書中にICHが»: the 10tw
                    // rounding put Oxi 0.86pt right of Word by «に» and pushed «が» down.
                    || (metrics.units_per_em == 256
                        && metrics.family == "MS PMincho"
                        && !crate::env_flag!("OXI_PMINCHO_EXACT_DISABLE")))
            {
                return advance_em * font_size;
            }
            if pmincho_punct_exact(c, metrics) {
                return advance_em * font_size;
            }
            let width_tw = (advance_em * font_size * 20.0 / 10.0 + 0.5).floor() * 10.0;
            if crate::env_flag!("OXI_DBG_CW") && (c as u32) == 0x3000 {
                eprintln!("[CW] {} family={:?} upm={} has_cw={} fs={} -> {:.4}",
                    "gdimap-charwidths", metrics.family, metrics.units_per_em,
                    metrics.char_widths.contains_key(&c), font_size, width_tw / 20.0);
            }
            return width_tw / 20.0;
        }

        // S1519 (2026-09-23, opt-out OXI_CATALOG_BEFORE_GDI_DISABLE): before
        // falling back to the GDI pixel map, ask the font catalog. The map is
        // documented just below as being 'for fonts without metric data', but
        // HGPGothicM reaches it WITH metric data available: its FontMetrics
        // carries no char_widths (the compact table has no such family and the
        // catalog is only consulted for bold/italic), so every glyph lands on
        // the pixel map. U+3000 there is 11px = 8.25pt at 12pt, where the
        // catalog and the installed HGRGM.TTC both say 170/256 = 7.969 and
        // Word's PDF spends 7.92. legal__0d0568b6 wrapped one line on that
        // 0.28pt x 3, which pushed its last paragraph onto a second page.
        // Scope: only a face with NO measured advances at all. Asking the
        // catalog for any glyph a face merely lacks is too wide -- Eras Bold
        // ITC has its own table and reaches the pixel map for a few glyphs
        // where GDI is the closer answer; using the catalog there cost
        // educational__00252fa8 a page (785 -> 784).
        if let Some(w) = self.catalog_width_before_gdi(c, font_size, metrics) {
            return w;
        }
        // OXI_RUNTIME_BEFORE_GDI (2026-10-27, default ON, opt-out _DISABLE): a Latin
        // face whose measured table simply lacks the glyph uses the installed
        // font's design advance, not the GDI pixel map. Word's PDF of
        // en/reports__00cede27 sets Arial 11pt «•» at 3.864 (design 3.851 at the
        // PDF's 11.04 size) and «'» at 2.42 (design 2.444); the 15ppem pixel map
        // gave 3.75 / 2.25, and the 0.1pt short bullet let «quarter» fit a line
        // Word wraps.
        if !crate::env_flag!("OXI_RUNTIME_BEFORE_GDI_DISABLE")
            && !metrics.char_widths.is_empty()
            && metrics.units_per_em != 256
            && !is_cjk_font_family(&metrics.family)
            && (!is_fullwidth(c) || latin_face_symbol(c))
        {
            if let Some(w) = self.runtime_width_fallback(c, font_size, metrics) {
                return w;
            }
        }
        // GDI hinting override via pre-resolved map (for fonts without metric data)
        if let Some(char_widths) = gdi_map {
            if let Some(&width_px) = char_widths.get(&(c as u32)) {
                if crate::env_flag!("OXI_DBG_CW") && (c as u32) == 0x3000 {
                    eprintln!("[CW] gdimap-PX family={:?} has_cw={} px={} fs={}",
                        metrics.family, metrics.char_widths.contains_key(&c), width_px, font_size);
                }
                return width_px as f32 * 72.0 / 96.0;
            }
        }

        // CJK character + Latin font → GDI fallback to MS UI Gothic
        if is_cjk_or_symbol(c) && !is_cjk_font_family(&metrics.family) {
            if let Some(fallback) = self
                .fonts
                .get("MS UI Gothic")
                .or_else(|| self.fonts.get("MS Gothic"))
            {
                return fallback.char_width_pt(c, font_size);
            }
        }

        if let Some(w) = self.runtime_width_fallback(c, font_size, metrics) {
            return w;
        }
        // Default: use the font's own heuristic
        metrics.char_width_pt(c, font_size)
    }
}

/// OXI_PROP_PUNCT_EXACT (2026-11-29, default ON, opt-out _DISABLE): the CJK punctuation and
/// fullwidth forms of a PROPORTIONAL outline CJK face step by hmtx too, like its kana.
/// `_pb_proppunct_gen.py` (Meiryo UI / BIZ UDPGothic, 10.5 / 14pt, compressPunctuation and
/// doNotCompress, 23 marks each between ideographs): every Word advance is the hmtx value
/// within the PDF's ±0.1 step (Meiryo UI 、 9.32 for 9.297; BIZ UDPGothic 「 5.28 for 5.25),
/// where the 10tw rounding gave 9.50 / 5.50. blind-B ja/creative__20f1ad3e: Word fits 34
/// characters on a 415.4pt line at the hmtx sum 415.10; five 、。 at +0.2 broke it one early.
fn prop_cjk_punct_exact(c: char) -> bool {
    matches!(c, '\u{3000}'..='\u{303F}' | '\u{FF01}'..='\u{FF60}' | '\u{30FB}')
        && !crate::env_flag!("OXI_PROP_PUNCT_EXACT_DISABLE")
}

/// Check if a character is CJK or a symbol that GDI renders with an East Asian font.
fn is_cjk_or_symbol(c: char) -> bool {
    let cp = c as u32;
    // S244 (2026-05-24): collapsed 5 redundant CJK subranges that were
    // already covered by 0x2E80..=0x9FFF (CJK symbols/Hiragana/Katakana/
    // Katakana phonetic/Enclosed CJK). Documentation comments preserved
    // on the master range below.
    matches!(cp,
        // 0x2E80..=0x9FFF: CJK radicals, kangxi, ideographs, symbols,
        // punctuation, Hiragana, Katakana, Katakana phonetic ext,
        // Enclosed CJK, CJK compatibility (master range)
        0x2E80..=0x9FFF |
        0xF900..=0xFAFF |    // CJK compatibility ideographs
        0xFE30..=0xFE4F |    // CJK compatibility forms
        0xFF00..=0xFFEF |    // Halfwidth and fullwidth forms
        0x20000..=0x2A6DF |  // CJK unified ideographs extension B
        0x2190..=0x21FF |    // Arrows
        0x2200..=0x22FF |    // Mathematical operators
        0x2500..=0x257F |    // Box drawing
        0x2580..=0x259F |    // Block elements
        0x25A0..=0x25FF |    // Geometric shapes
        0x2600..=0x26FF |    // Miscellaneous symbols
        0x2700..=0x27BF |    // Dingbats
        0x2010..=0x2044      // General punctuation subset
    )
}

/// Check if a font family is a CJK font (has native CJK glyphs).
// S1402 (2026-09-15, default ON, opt-out OXI_SOEI_FACE_METRICS_DISABLE /
// OXI_SOEI_POP_METRICS_DISABLE): the checkpoint's opt-in HG 創英角 tables
// promoted. MEASURED: creative__31731f9945d751d6's 19pt HGP創英角ｺﾞｼｯｸUB title,
// Word COM per-char advances vs the table (upm 256): 22 chars sum 370.5 vs
// 370.8, every char within the 0.75pt Info5 quantum (で 17.25/16.77, を
// 15.75/15.51, っ 15.0/14.47 ...). Without the table every char is a full em
// (19.0) -> 437 > the 425 measure -> the title wraps, 2 extra grid rows, +1
// page. The Pop table takes educational__12e79fcfe67f9074 to PASS the same way.
fn is_soei_family(family: &str) -> bool {
    matches!(family, "HGSoeiPresenceEB" | "HGPSoeiPresenceEB" | "HGSSoeiPresenceEB")
        || matches!(family, "HGSoeiKakugothicUB" | "HGPSoeiKakugothicUB" | "HGSSoeiKakugothicUB")
        && !crate::env_flag!("OXI_SOEI_FACE_METRICS_DISABLE")
        || matches!(family, "HGSoeiKakupoptai" | "HGPSoeiKakupoptai" | "HGSSoeiKakupoptai")
            && !crate::env_flag!("OXI_SOEI_POP_METRICS_DISABLE")
}

fn is_cjk_font_family(family: &str) -> bool {
    is_soei_family(family) || matches!(
        family,
        "MS Gothic"
            | "MS Mincho"
            | "MS PGothic"
            | "MS PMincho"
            | "MS UI Gothic"
            | "Yu Gothic"
            | "Yu Mincho"
            | "Meiryo"
            | "Noto Sans JP"
            | "Noto Serif JP"
            | "Noto Sans CJK JP"
            | "Noto Serif CJK JP"
            | "HGPGothicE"
            | "HGPMinchoE"
            | "HGGothicE"
            | "HGMinchoE"
            | "HGSGothicE"
            | "HGSMinchoE"
            | "HGPGothicM"
            | "HGPMinchoB"
            | "HGPSoeiKakugothicUB"
            | "HGSoeiKakugothicUB"
            | "HGMaruGothicMPRO"
            | "HGSMaruGothicMPRO"
    )
}

/// Fonts that are definitively Latin-only (no CJK glyph coverage). When such a
/// font is set as the EAST ASIAN font for CJK text, the font has no glyphs for
/// the CJK characters, so Word substitutes the OS-default CJK font via font
/// linking (MS Mincho on the gate baseline). This is DISTINCT from CJK-capable
/// Unicode fonts (e.g. "Arial Unicode MS") which DO carry CJK glyphs and are
/// used directly — those must NOT be substituted. S634, Word COM-confirmed:
/// ailitguide eastAsia=Cambria CJK body line = 16.5pt (MS Mincho 11pt no-grid),
/// where Oxi used Cambria's Latin 15.0pt.
pub(crate) fn is_latin_only_font(family: &str) -> bool {
    matches!(
        family,
        "Cambria"
            | "Cambria Math"
            | "Calibri"
            | "Calibri Light"
            | "Times New Roman"
            | "Arial"
            | "Georgia"
            | "Verdana"
            | "Tahoma"
            | "Century"
            | "Garamond"
            | "Book Antiqua"
            | "Courier New"
            | "Trebuchet MS"
            | "Palatino Linotype"
            | "Constantia"
            | "Candara"
            | "Corbel"
            | "Segoe UI"
            | "Century Gothic"
            | "Consolas"
    )
}

/// Strip weight/style suffixes to get the base family name.
fn base_family_name(name: &str) -> String {
    let suffixes = [
        " Bold",
        " Regular",
        " Demibold",
        " Light",
        " Medium",
        " Italic",
        " Oblique",
        " Thin",
        " Black",
        " Heavy",
    ];
    let mut result = name.to_string();
    for suffix in &suffixes {
        if let Some(stripped) = result.strip_suffix(suffix) {
            result = stripped.to_string();
        }
    }
    result
}

/// Format font size as JSON key (e.g. 10.5 → "10.5", 12.0 → "12.0")
fn format_size_key(size: f32) -> String {
    if size.fract() == 0.0 {
        format!("{:.0}", size) // "12" not "12.0"
    } else {
        format!("{}", size) // "10.5"
    }
}

/// Normalize common font family name aliases used in OOXML.
/// S811 (2026-07-13): fonts whose normalize_family_name substitution is
/// METRICALLY INCOMPATIBLE — the substitute's advances/line heights differ
/// enough that a document authored with the real font reflows completely.
/// Such a doc's saved lastRenderedPageBreak marks are systematically stale
/// (ukframework: Humnst777 Lt BT [Humanist 777, a Frutiger-class humanist
/// sans] -> Calibri). Metric CLONES (CG Times -> Times New Roman) and
/// same-metrics JP maps are NOT listed.
pub(crate) fn is_metric_incompatible_substitution(family: &str) -> bool {
    family.starts_with("Humnst777")
}

/// S844 (2026-07-14, opt-out OXI_S844_DISABLE): the family name to hand the
/// RENDERER for an uninstalled substituted Latin font. normalize_family_name
/// feeds only the METRICS side — the renderer received the raw docx name
/// ("Humnst777 BT") and DirectWrite's fallback drew a heavy condensed face
/// over Calibri-metric positions (uk_framework body: words visually fused,
/// «enteringinto anyundertakingto…», every text page ~0.68-0.73 SSIM).
/// Word substitutes these with Calibri / Times New Roman (PDF span fonts,
/// S796/S831 derivations). JP maps are NOT routed here (their render
/// calibration predates this and the JP names resolve natively).
/// OXI_VERT_FORMS (2026-11-01, default ON, opt-out _DISABLE): the glyph Word
/// draws for `ch` in upright vertical writing, where Unicode has a vertical
/// presentation form (the face's `vert` substitution): corner brackets turn,
/// parentheses open downward, 、。 move to the upper right. ja/creative__9132c5a8
/// (tbRl): Word draws «「» as ﹁ and «、» in the cell's upper right; Oxi drew
/// the horizontal forms.
pub fn vertical_presentation_form(ch: char) -> Option<char> {
    if std::env::var_os("OXI_VERT_FORMS_DISABLE").is_some() {
        return None;
    }
    Some(match ch {
        '\u{3001}' => '\u{FE11}', // 、
        '\u{3002}' => '\u{FE12}', // 。
        '\u{FF0C}' => '\u{FE10}', // ，
        '\u{FF1A}' => '\u{FE13}', // ：
        '\u{FF1B}' => '\u{FE14}', // ；
        '\u{FF01}' => '\u{FE15}', // ！
        '\u{FF1F}' => '\u{FE16}', // ？
        '\u{3016}' => '\u{FE17}', '\u{3017}' => '\u{FE18}',
        '\u{2026}' => '\u{FE19}', // …
        '\u{2025}' => '\u{FE30}', // ‥
        '\u{2014}' => '\u{FE31}', // —
        '\u{2013}' => '\u{FE32}', // –
        '\u{FF3F}' => '\u{FE33}', // ＿
        '\u{FF08}' => '\u{FE35}', '\u{FF09}' => '\u{FE36}', // （）
        '\u{FF5B}' => '\u{FE37}', '\u{FF5D}' => '\u{FE38}', // ｛｝
        '\u{3014}' => '\u{FE39}', '\u{3015}' => '\u{FE3A}', // 〔〕
        '\u{3010}' => '\u{FE3B}', '\u{3011}' => '\u{FE3C}', // 【】
        '\u{300A}' => '\u{FE3D}', '\u{300B}' => '\u{FE3E}', // 《》
        '\u{3008}' => '\u{FE3F}', '\u{3009}' => '\u{FE40}', // 〈〉
        '\u{300C}' => '\u{FE41}', '\u{300D}' => '\u{FE42}', // 「」
        '\u{300E}' => '\u{FE43}', '\u{300F}' => '\u{FE44}', // 『』
        '\u{FF3B}' => '\u{FE47}', '\u{FF3D}' => '\u{FE48}', // ［］
        _ => return None,
    })
}

/// OXI_VERT_FORMS: characters with no vertical presentation form that Word
/// turns a quarter clockwise in upright vertical writing (the long-vowel mark
/// and the wave dashes / tildes / hyphen-minus).
pub fn vertical_rotated_char(ch: char) -> bool {
    std::env::var_os("OXI_VERT_FORMS_DISABLE").is_none()
        && matches!(ch, '\u{30FC}' | '\u{301C}' | '\u{FF5E}' | '\u{FF0D}' | '\u{2212}' | '\u{2015}' | '\u{FF1D}')
}

/// OXI_VERT_LATIN_SIDEWAYS (2026-11-25, default ON, opt-out _DISABLE): Latin text
/// (ASCII and the Latin letters) in upright vertical writing lies on its side and
/// advances by its horizontal width -- also in a face whose vmtx gives the glyph a
/// whole em. `_pb_vert_latin_gen.py` (tbRl, «物(日記の紙)に…abc», Word PDF): «(» «a»
/// are drawn turned (text direction 0,1) and advance ＭＳ 明朝 10.5 5.3, 游明朝 4.6,
/// メイリオ 9 4.0, Arial 3.5, Times New Roman 12 4.0 = their horizontal widths; Oxi
/// gave the three faces with vertical tables a whole em (ja/educational__01535587:
/// «物(日記の紙)に» ran 10pt long).
pub fn vertical_sideways_char(ch: char) -> bool {
    (matches!(ch, '\u{21}'..='\u{7E}') || (ch.is_alphabetic() && matches!(ch, '\u{C0}'..='\u{24F}')))
        && !crate::env_flag!("OXI_VERT_LATIN_SIDEWAYS_DISABLE")
}

/// OXI_UD_KYOKASHO_ALIAS (2026-11-02, default ON, opt-out _DISABLE): Windows
/// renamed «UD デジタル 教科書体 N-R / N-B / NP-R / NP-B / NK-R / NK-B» to the
/// families «… N / NP / NK» with Regular and Bold faces. A document saved under
/// an old name finds no such family on a current machine and the renderers fell
/// back to a thin Gothic; Word draws the new family at the suffix's weight
/// (ja/administrative__0ba21b0c: 340 «NP-B» runs, Word's PDF glyphs are
/// UD Digi Kyokasho NP Bold). Returns the family to draw and whether the suffix
/// asks for bold, only when the old name is absent and the new one present.
pub fn legacy_face_alias(name: &str) -> Option<(&'static str, bool)> {
    if crate::env_flag!("OXI_UD_KYOKASHO_ALIAS_DISABLE") {
        return None;
    }
    let (base, bold) = match name {
        "UD デジタル 教科書体 N-R" => ("UD デジタル 教科書体 N", false),
        "UD デジタル 教科書体 N-B" => ("UD デジタル 教科書体 N", true),
        "UD デジタル 教科書体 NP-R" => ("UD デジタル 教科書体 NP", false),
        "UD デジタル 教科書体 NP-B" => ("UD デジタル 教科書体 NP", true),
        "UD デジタル 教科書体 NK-R" => ("UD デジタル 教科書体 NK", false),
        "UD デジタル 教科書体 NK-B" => ("UD デジタル 教科書体 NK", true),
        _ => return None,
    };
    (runtime::resolve(name, false, false).is_none() && runtime::resolve(base, bold, false).is_some())
        .then_some((base, bold))
}

pub fn render_family_name(name: &str) -> &str {
    if crate::env_flag!("OXI_S844_DISABLE") {
        return name;
    }
    if matches!(name, "標楷體" | "DFKai-SB")
        && runtime::resolve(name, false, false).is_none()
        && runtime::resolve("Microsoft YaHei", false, false).is_some()
    {
        "Microsoft YaHei"
    } else if name.starts_with("Humnst777") {
        "Calibri"
    } else if name == "CG Times" || name.starts_with("CG Times ") {
        "Times New Roman"
    } else if name == "Courier" && !crate::env_flag!("OXI_S1137_DISABLE") {
        // S1137 (2026-08-15): bare "Courier" is the legacy raster face; Word
        // draws it as Courier New. Measured, not assumed (_pb_linepitch_gen.py):
        // a 10pt "Courier" paragraph's Word line pitch is 11.3300 = Courier New's
        // 1.13281em, where Oxi's unknown-font fallback gave Calibri's 1.22070
        // (12.2070) -- 0.88pt per line. Unlike Helvetica/Times, "Courier" has no
        // FontSubstitutes registry key, so this is Word's own mapping. Corpus
        // reach today is zero: all 118 docs that name it do so only in latent
        // MacroText styles no paragraph applies. Correct, not load-bearing.
        "Courier New"
    } else if matches!(name, "Avenir Book" | "Avenir Next" | "Avenir")
        && !crate::env_flag!("OXI_S1132_DISABLE")
        && !crate::env_flag!("OXI_AVENIR_RENDER_DISABLE")
    {
        // S1132: the face the metrics already use (Word's Tw Cen MT).
        "Tw Cen MT"
    } else if name == "Times" && !crate::env_flag!("OXI_S1005_DISABLE") {
        // S1005: bare "Times" (PostScript) → Times New Roman (FontSubstitutes).
        "Times New Roman"
    } else if name == "宋体" || name == "新宋体" || name == "NSimSun" {
        // S858: draw real SimSun glyphs (installed) — the metrics alias to MS
        // Mincho, but the Chinese Han glyphs should render in SimSun. Latin
        // glyphs are identical width, so pagination is unaffected.
        "SimSun"
    } else if name == "Helvetica"
        || name.starts_with("Helvetica Neue")
        || name == "Helvetica LT Std"
    {
        // S846 (2026-07-14): Helvetica / Helvetica Neue are uninstalled on
        // Windows; Word substitutes them with Arial (the canonical
        // metric-compatible clone). The renderer was drawing them via a
        // DirectWrite fallback over Calibri-metric positions (Calibri space
        // 2.49pt vs Arial 3.05pt at 11pt → every word jammed together,
        // «Inthe secondpart of ourmini-series…»).
        "Arial"
    } else {
        name
    }
}

/// S1070: OOXML font-family names are case-insensitive (Word resolves
/// `w:ascii="arial"` to Arial). Opt-out `OXI_S1070_DISABLE` restores the
/// case-sensitive lookup. Cached — the lookup sits on a hot path.
fn s1070_case_insensitive_font_lookup() -> bool {
    static ON: std::sync::OnceLock<bool> = std::sync::OnceLock::new();
    *ON.get_or_init(|| !crate::env_flag!("OXI_S1070_DISABLE"))
}

pub(crate) fn normalize_family_name(name: &str) -> String {
    // Comma-separated font lists (e.g. "MS明朝,Times New Roman"): use the first font.
    // Word picks the first available font; we use the same approach.
    if let Some(first) = name.split(',').next() {
        if first != name {
            return normalize_family_name(first.trim());
        }
    }
    match name {
        "微軟正黑體 Light" => "Microsoft JhengHei Light".to_string(),
        "HG創英ﾌﾟﾚｾﾞﾝｽEB" => "HGSoeiPresenceEB".to_string(),
        "HGP創英ﾌﾟﾚｾﾞﾝｽEB" => "HGPSoeiPresenceEB".to_string(),
        "HGS創英ﾌﾟﾚｾﾞﾝｽEB" => "HGSSoeiPresenceEB".to_string(),
        "HG創英角ﾎﾟｯﾌﾟ体" if !crate::env_flag!("OXI_SOEI_POP_METRICS_DISABLE") => "HGSoeiKakupoptai".to_string(),
        "HGP創英角ﾎﾟｯﾌﾟ体" if !crate::env_flag!("OXI_SOEI_POP_METRICS_DISABLE") => "HGPSoeiKakupoptai".to_string(),
        "HGS創英角ﾎﾟｯﾌﾟ体" if !crate::env_flag!("OXI_SOEI_POP_METRICS_DISABLE") => "HGSSoeiKakupoptai".to_string(),
        "Yu Mincho" if crate::env_flag!("OXI_CJK_METRIC_ALIAS")
            || crate::env_flag!("OXI_YU_MINCHO_STYLE_FACE") => "Yu Mincho Regular".to_string(),
        "等线" if !crate::env_flag!("OXI_DENGXIAN_METRICS_DISABLE") => "DengXian".to_string(),
        "맑은 고딕" if crate::env_flag!("OXI_MALGUN_METRICS") => "Malgun Gothic".to_string(),
        "HG創英角ｺﾞｼｯｸUB" if !crate::env_flag!("OXI_SOEI_FACE_METRICS_DISABLE") => "HGSoeiKakugothicUB".to_string(),
        "HGP創英角ｺﾞｼｯｸUB" if !crate::env_flag!("OXI_SOEI_FACE_METRICS_DISABLE") => "HGPSoeiKakugothicUB".to_string(),
        "HGS創英角ｺﾞｼｯｸUB" if !crate::env_flag!("OXI_SOEI_FACE_METRICS_DISABLE") => "HGSSoeiKakugothicUB".to_string(),
        // S831 (2026-07-13): CG Times is the PCL metric CLONE of Times New
        // Roman; Windows FontSubstitutes resolves it to TNR and Word renders
        // TNR metrics. The comment on is_metric_incompatible_substitution
        // above CLAIMED this mapping but no map entry existed — the name fell
        // through to registry fallback = Calibri-class default_metrics (hhea
        // 1.2207: usnyserda's Normal-style runs rendered 14.65pt lines vs
        // Word's TNR 13.8 → +0.85/line wherever an rsid-split run lacked the
        // explicit TNR override → the p27 (a)/(b) warranty paras drifted +3.7
        // = the wp27-35 natural-flow cascade). Corpus scan: CG Times appears
        // in usnyserda ONLY → single-doc-scoped by construction.
        "CG Times" => "Times New Roman".to_string(),
        // S1005 (2026-07-25): bare "Times" is the PostScript/Mac Times face;
        // Windows FontSubstitutes resolves it to Times New Roman and Word
        // renders TNR metrics. Same class as CG Times (S831). Census: exact
        // "Times" (not "Times New Roman") appears in 0 golden / 0 real_en / 19
        // docx_corpus/en (incl. forms__002a6444) / 2 ja — no word_png doc → SSIM
        // byte-identical by construction. Gated OXI_S1005_DISABLE for A/B.
        "Times" if !crate::env_flag!("OXI_S1005_DISABLE") => "Times New Roman".to_string(),
        // S846 (2026-07-14): Helvetica family → Arial (metric-compatible clone,
        // uninstalled on Windows; Word substitutes Arial). Feeds the METRICS
        // side so layout uses Arial's wider space (3.05pt vs the Calibri
        // fallback 2.49pt at 11pt) — without it English body text set in
        // Helvetica rendered word-jammed. render_family_name maps the same
        // names for the DirectWrite draw.
        "Helvetica" | "Helvetica Neue" | "Helvetica LT Std" => "Arial".to_string(),
        "ＭＳ ゴシック" | "MS ゴシック" | "ＭＳ Gothic" | "MSゴシック" => {
            "MS Gothic".to_string()
        }
        "ＭＳ Ｐゴシック" | "MS Ｐゴシック" | "ＭＳ PGothic" | "MSＰゴシック" => {
            "MS PGothic".to_string()
        }
        // "MS Pゴシック" (half-width variant) → GDI resolves via system font.
        // Word uses 游ゴシック-equivalent metrics. Map to Yu Gothic Regular for
        // correct line height and proportional Latin widths.
        "MS Pゴシック" | "MS PGothic" => "Yu Gothic Regular".to_string(),
        "ＭＳ 明朝" | "MS 明朝" | "ＭＳ Mincho" => "MS Mincho".to_string(),
        // "MS明朝" (half-width, no space) maps to Yu Mincho Regular:
        // GDI resolves it to MS PGothic (proportional), and Word uses 游明朝-equivalent
        // line heights. Yu Mincho gives correct CJK 83/64 height and proportional Latin widths.
        "MS明朝" => "Yu Mincho Regular".to_string(),
        "ＭＳ Ｐ明朝" | "MS Ｐ明朝" | "ＭＳ PMincho" | "MSＰ明朝" => {
            "MS PMincho".to_string()
        }
        // S567 (2026-06-14): HG Gothic family, katakana-encoded names (e.g.
        // "HGSｺﾞｼｯｸM" = HGS Gothic M). The English forms (HGSGothicE etc.) are
        // already recognized in is_cjk_font_family, but the halfwidth-katakana
        // forms used in real docs were not — so an unrecognized HGSｺﾞｼｯｸM fell
        // through to the MS UI Gothic proportional fallback (kana ~9pt). COM
        // (_s567_charadv, harassmanual): Word renders HGSｺﾞｼｯｸM with EVERY CJK
        // char (kanji AND kana) at fullwidth advance = font_size (に=を=す=12.0pt
        // at 12pt), grid-independent (NOGRID identical). Map to MS Gothic so the
        // UPM=256 fullwidth path returns font_size. Opt-out OXI_S567_DISABLE.
        "HGSｺﾞｼｯｸM" | "HGSｺﾞｼｯｸE" | "HGｺﾞｼｯｸM" | "HGｺﾞｼｯｸE"
            if !crate::env_flag!("OXI_S567_DISABLE") =>
        {
            "MS Gothic".to_string()
        }
        // S579 (2026-06-15): HGPｺﾞｼｯｸM (HG *Proportional* Gothic M) gets its OWN
        // GDI width table (gen_hgp_gothic_widths.py, stored under "HGPGothicM" in
        // gdi_width_overrides.json). It is genuinely proportional — kana ~9.0pt,
        // ASCII ~6.75pt, 、。~6.75pt, kanji fullwidth 10.5pt @10.5 — so neither the
        // MS UI Gothic fallback (kana 8.25 too narrow → kojin over-packs, 0.9769)
        // nor MS PGothic (kana 9.75 too wide → S574 over-corrected 0.9538) fit. The
        // GDI facename "HGPｺﾞｼｯｸM" resolves the real font (the fullwidth name
        // "HGPゴシックM" falls back to MS PGothic). VERIFIED vs Word PDF render-truth
        // on kojin (kana/kanji/punct all match; Word adds ~0.2pt justify on top).
        // Mapped to the canonical "HGPGothicM" (is_cjk_font_family / is_pgothic_family).
        // Opt-out OXI_S579_DISABLE → falls back to MS UI Gothic.
        "HGPｺﾞｼｯｸM" if !crate::env_flag!("OXI_S579_DISABLE") => {
            "HGPGothicM".to_string()
        }
        "游ゴシック" | "Yu Gothic UI" | "游ゴシック Light" => {
            "Yu Gothic Regular".to_string()
        }
        "游ゴシック Medium" | "游ゴシック Bold" => "Yu Gothic Bold".to_string(),
        "游明朝" | "游明朝 Light" => "Yu Mincho Regular".to_string(),
        "游明朝 Demibold" | "游明朝 Bold" => "Yu Mincho Demibold".to_string(),
        "メイリオ" => "Meiryo".to_string(),
        // Arial Unicode MS: COM-confirmed (Round 20 correction, 2026-04-08)
        // Word substitutes to ＭＳ 明朝 in Japanese locale (NOT Arial), even
        // though the doc XML specifies Arial Unicode MS. Verified across
        // P1..P300 of 0e7af1ae8f21 — Font.Name reports ＭＳ 明朝 for every
        // run. Fallback path mismatch caused |dy|=26.24pt drift; aliasing
        // to MS Mincho aligns Oxi metrics with Word.
        // S1036 (2026-07-29, opt-out OXI_S1036_DISABLE): the substitution is
        // per-DOCUMENT, not per-character. Word probes (16-cell fontTable
        // matrix + 4 real docs): a CJK-body document renders AUM as MS Mincho
        // for EVERY character (mysignaiguide's ASCII "AI"/"SEO"/"HTML" lines
        // measure 1.491 = 1.15 x 83/64, not 1.742); a LATIN-body document
        // keeps AUM's own vertical identity (hhea 2728/-840/0 = 1.7421875)
        // and draws Calibri glyphs (policies__0021ede1's TOC "4": Word box
        // advance 15.75 = 9pt x 1.742). The fontTable shape (altName/charset)
        // is NOT a discriminator - all four shapes measured identically.
        "Arial Unicode MS" => "MS Mincho".to_string(),
        // S858 (2026-07-15): 宋体 / SimSun (Simplified-Chinese) is a upm-256 CJK
        // font, STRUCTURALLY IDENTICAL to MS Mincho for metrics — win 220/36
        // (line 83/64×fs), all Latin glyphs monospace half-em (128/256 = 5.5pt
        // @11pt). technical__002351b5's Normal style sets rFonts ascii="宋体"
        // (whole body); Word renders the English description in SimSun (COM:
        // Font.Name=SimSun, wi4 = 26 lines × 16.5pt pitch = 11×83/64×1.15), but
        // Oxi fell to the Calibri default (proportional ~4.5pt avg + smaller line
        // → 22 lines × 15.2pt = -102pt/para under-reserve). Alias to MS Mincho
        // (the Arial-Unicode-MS pattern): upm-256 half-Latin + is_cjk_83_64 line.
        // Corpus scan: SimSun = 3 EN docs, ZERO frozen/JP docs → byte-identical
        // by construction. render_family_name draws real SimSun glyphs.
        "宋体" | "新宋体" | "SimSun" | "NSimSun" => "MS Mincho".to_string(),
        // OXI_SIMHEI_ALIAS: see FontRegistry::get.
        "黑体" | "SimHei" if !crate::env_flag!("OXI_SIMHEI_ALIAS_DISABLE") => "MS Gothic".to_string(),
        // S796 (2026-07-12): Humnst777 Lt BT (Humanist 777 Light, a commercial
        // Bitstream font, not installed) — Word's PANOSE substitution renders it
        // as CALIBRI (uk_framework PDF span fonts: body Calibri 11.04, bold notes
        // Calibri-Bold). The unknown-font fallback already lands on Calibri
        // REGULAR metrics, but only an explicit map lets get_with_bold resolve
        // the "Calibri Bold" GDI width table — the bold template-note paragraphs
        // wrapped ~2%/word narrow (Word 7 lines vs Oxi 6, the natural-flow −1
        // over-pack driver). Opt-out OXI_S796_DISABLE.
        // S811 (2026-07-13): ALL Humnst777 variants — ukframework's body uses
        // theme-resolved "Humnst777 BT" (plus "Humnst777 Cn BT" and
        // "Humnst777-lt-bt-light"); only "Lt BT" was mapped, so the others
        // fell to the unknown-font fallback whose SPACE width (3.44 @11pt vs
        // Calibri 2.49) over-advanced every inter-word gap ~+4pt -> a 5-line
        // bullet wrapped to 6 (the framework wp15/16 +1x2). Word substitutes
        // them all with Calibri (PDF span font = Calibri, letter advances
        // match Calibri exactly).
        "Humnst777 Lt BT" | "Humnst777 BT" | "Humnst777 Cn BT" | "Humnst777-lt-bt-light"
            if !crate::env_flag!("OXI_S796_DISABLE") =>
        {
            "Calibri".to_string()
        }
        // S1132 (2026-08-15): Word substitutes the Mac-only Avenir family with
        // TW CEN MT — measured, not guessed (tools/metrics/_pb_fontsub_gen.py:
        // the PDF span font for an `Avenir Book` run is TwCenMT-Regular, and the
        // line pitch is 11.88 at 11pt = Tw Cen MT's 1.0889em natural, where the
        // Calibri fallback gives 13.44). The probe also shows the choice does
        // NOT depend on the docx's fontTable entry (same result with and
        // without), and the OS FontSubstitutes registry has no Avenir key, so
        // this is Word's own PANOSE-driven mapping (Avenir Book declares
        // 020B0503020203020204 = swiss/normal-sans/book — Tw Cen MT's shape).
        // creative__00d0925f sets its whole body in Avenir Book 11pt: Word fits
        // it on ONE page at 12.0 pitch, Oxi needed two at 13.0.
        "Avenir Book" | "Avenir Next" | "Avenir" if !crate::env_flag!("OXI_S1132_DISABLE") => {
            "Tw Cen MT".to_string()
        }
        // S1137: see render_family_name -- Word draws bare "Courier" as
        // Courier New, and the metrics have to follow the same face or the line
        // height stays Calibri's.
        "Courier" if !crate::env_flag!("OXI_S1137_DISABLE") => "Courier New".to_string(),
        // OSS metric-compatible fonts
        "Carlito" => "Carlito".to_string(),
        "Caladea" => "Caladea".to_string(),
        "Liberation Sans" => "Liberation Sans".to_string(),
        "Liberation Serif" => "Liberation Serif".to_string(),
        "Noto Sans JP" | "Noto Sans CJK JP" => "Noto Sans JP".to_string(),
        "Noto Serif JP" | "Noto Serif CJK JP" => "Noto Serif JP".to_string(),
        _ => postscript_family_name(name).unwrap_or_else(|| name.to_string()),
    }
}

/// OXI_PSNAME_FAMILY (2026-10-12, default ON, opt-out _DISABLE): a run whose
/// rFonts carries a PostScript name (text pasted from a PDF: «ArialMT»,
/// «TimesNewRomanPSMT», «Arial-BoldMT») takes the family's metrics. Word
/// resolves such names to the installed family and ignores the style suffix
/// (`_pb_psname_gen.py`, Word PDF span face / 12pt pitch: ArialMT, Arial-BoldMT,
/// Arial-ItalicMT, ArialNarrow, Helvetica-Bold → ArialMT 13.8; TimesNewRomanPSMT,
/// TimesNewRomanPS-BoldMT, TimesNewRoman → TimesNewRomanPSMT 13.8;
/// CourierNewPSMT → Courier New 13.63; Verdana-Bold → Verdana 14.58;
/// Calibri-Bold → Calibri 14.64). Oxi fell to the default metrics (14.07 pitch,
/// Calibri-class widths): blind-G correspondence__00a8fa6b's ArialMT signature
/// block drifted +0.85 per line. The name is split at lower→upper case
/// boundaries and must resolve to an installed face; «ArialNarrow» lands on
/// Arial when Arial Narrow is absent, as Word's did.
pub(crate) fn postscript_family_name(name: &str) -> Option<String> {
    static ON: std::sync::OnceLock<bool> = std::sync::OnceLock::new();
    if !*ON.get_or_init(|| !crate::env_flag!("OXI_PSNAME_FAMILY_DISABLE")) {
        return None;
    }
    if name.is_empty() || name.contains(' ') || !name.is_ascii() {
        return None;
    }
    let mut core = name;
    for suffix in ["PSMT", "MT", "PS"] {
        if let Some(c) = core.strip_suffix(suffix) {
            core = c;
            break;
        }
    }
    if let Some(dash) = core.find('-') {
        let style = &core[dash + 1..];
        let known = ["Bold", "Italic", "BoldItalic", "Regular", "Roman", "BoldMT", "ItalicMT", "BoldItalicMT", "Oblique", "BoldOblique"];
        if known.contains(&style) {
            core = &core[..dash];
        } else {
            return None;
        }
    }
    for suffix in ["PSMT", "MT", "PS"] {
        if let Some(c) = core.strip_suffix(suffix) {
            core = c;
            break;
        }
    }
    if core == name || core.is_empty() {
        // no PostScript decoration at all; nothing to resolve
        if !name.chars().any(|c| c.is_ascii_uppercase()) || name == core {
            // still try a camel-case family («TimesNewRoman»)
        }
    }
    // «TimesNewRoman» → «Times New Roman»: a space before an upper-case letter that follows a lower-case one
    let mut spaced = String::with_capacity(core.len() + 4);
    let mut prev_lower = false;
    for ch in core.chars() {
        if ch.is_ascii_uppercase() && prev_lower {
            spaced.push(' ');
        }
        prev_lower = ch.is_ascii_lowercase();
        spaced.push(ch);
    }
    if spaced == name {
        return None;
    }
    let fam = match spaced.as_str() {
        "Helvetica" => "Arial".to_string(),
        _ => spaced,
    };
    if crate::font::runtime::resolve(&fam, false, false).is_some() {
        return Some(fam);
    }
    // the family is not installed: an Arial-prefixed name (Arial Narrow absent) falls to Arial, as in Word
    if fam.starts_with("Arial ") {
        return Some("Arial".to_string());
    }
    None
}

/// Day 34 part 23 (2026-05-13): does the CJK font have an OpenType `hwid`
/// feature (halfwidth-glyph substitution for fullwidth yakumono)?
///
/// COM-verified rule: Word applies yakumono pair compression (close-side
/// followed by open-side, ×0.5) when EITHER:
///   - settings.xml `<w:characterSpacingControl val="compressPunctuation">`
///   - OR the CJK font supports halfwidth-glyph hwid substitution
///
/// e3c545 idx=29 (Meiryo 10.5pt, doNotCompress) measured via Word COM:
/// the 、 of 、「 pair rendered at 5.25pt (half) — exactly the pair-compression
/// behavior even though csControl=doNotCompress.
///
/// Conservative whitelist: only "Meiryo" (post-normalization). Other
/// hwid-capable fonts (Yu Gothic / Yu Mincho / BIZ UD) are NOT enabled by
/// this function yet because the post-normalization name "Yu Gothic Regular"
/// also covers "MS PGothic" via normalize_family_name's substitution path,
/// and MS PGothic does NOT have hwid in Word's rendering.
pub fn font_supports_hwid(family: &str) -> bool {
    matches!(family, "Meiryo")
}

/// Half-width katakana: U+FF65..U+FF9F (ｦ, ｧ, ｨ, ... ﾝ, ﾞ, ﾟ)
fn is_halfwidth_katakana(ch: char) -> bool {
    matches!(ch as u32, 0xFF65..=0xFF9F)
}

/// A character whose run must be SHAPED (not per-codepoint summed) to get its
/// width right: the Devanagari block, where virama conjuncts and reordered /
/// non-spacing matras make the sum diverge from the shaped advance by up to 2×.
/// Kept to Devanagari for now — the block the India corpus exercises and the one
/// derivation confirmed; sibling Indic/complex blocks can join once measured.
pub fn is_complex_script(c: char) -> bool {
    matches!(c as u32, 0x0900..=0x097F)
}

/// Japanese nonspacing voicing marks keep their ink and attach to the base.
/// The spacing counterparts U+309B/U+309C still occupy their ordinary cell.
pub fn is_nonspacing_kana_mark(c: char) -> bool {
    matches!(c, '\u{3099}' | '\u{309A}')
}

/// S1330: Unicode format characters that occupy no advance and leave no ink.
pub fn is_zero_width_char(c: char) -> bool {
    matches!(c, '\u{200B}' | '\u{200C}' | '\u{200D}' | '\u{2060}' | '\u{FEFF}')
}

/// S1416: JIS X 0208 rows 6/7 (Greek, Cyrillic) and the multiply / divide signs.
/// OXI_QUOTE_FONT_HINT (2026-11-12): and the curly quotes of row 1, which reach the
/// eastAsia face only under an eastAsia hint (`is_hinted_quote`).
pub fn s1416_jis_fullwidth(c: char) -> bool {
    matches!(
        c,
        '\u{0391}'..='\u{03A9}' | '\u{03B1}'..='\u{03C9}'
            | '\u{0401}' | '\u{0410}'..='\u{044F}' | '\u{0451}'
            | '\u{00D7}' | '\u{00F7}'
    ) || (is_curly_quote(c) && !crate::env_flag!("OXI_QUOTE_FONT_HINT_DISABLE"))
}

/// The curly quotes U+2018 / U+2019 / U+201C / U+201D.
pub fn is_curly_quote(c: char) -> bool {
    matches!(c, '\u{2018}' | '\u{2019}' | '\u{201C}' | '\u{201D}')
}

/// OXI_LATIN_SYMBOL_WIDTH (2026-11-19, default ON, opt-out _DISABLE): letterlike symbols,
/// arrows and mathematical operators (U+2100..U+22FF) set in a Latin face take that face's
/// own advance. `is_fullwidth` counts them full-width for the CJK faces, and a Latin face
/// whose measured table lacks them fell through to the MS UI Gothic em: en/reference__0029c1c1
/// «AHI ≥ 30/h» (Book Antiqua 12): Word steps ≥ 6.59, Oxi 12.0, and every such line broke
/// a word early.  Only when the installed face itself carries the glyph.
fn latin_face_symbol(c: char) -> bool {
    matches!(c as u32, 0x2100..=0x22FF) && !crate::env_flag!("OXI_LATIN_SYMBOL_WIDTH_DISABLE")
}

pub fn is_fullwidth(ch: char) -> bool {
    matches!(ch as u32,
        // Specific General Punctuation chars rendered as fullwidth in CJK fonts.
        // COM-confirmed (2026-04-07): not all 0x2010-0x205F are fullwidth.
        // Fullwidth: ‐ ‐ ' " † ‡ … ‰ ′ ″ ※ etc.
        // NOT fullwidth: — ' ' " " • ⁂ ⁄
        0x00D7 |  // × MULTIPLICATION SIGN — S408: COM-confirmed fullwidth
                  //   in MS Mincho/Gothic CJK fonts (10.5pt at 10.5pt font);
                  //   only matters when font_metrics_compact lacks the char
                  //   (CJK fonts don't list × in Latin-1 Supplement), so this
                  //   affects only CJK font lookup paths — Latin fonts use
                  //   their measured table value.
        0x2010 |  // ‐ HYPHEN
        0x2015 |  // ― HORIZONTAL BAR
        0x2018 |  // ' LEFT SINGLE QUOTATION MARK
        0x2020 |  // † DAGGER
        0x2021 |  // ‡ DOUBLE DAGGER
        0x2025 |  // ‥ TWO DOT LEADER
        0x2026 |  // … HORIZONTAL ELLIPSIS
        0x2030 |  // ‰ PER MILLE SIGN
        0x2032 |  // ′ PRIME
        0x2033 |  // ″ DOUBLE PRIME
        0x203B |  // ※ REFERENCE MARK
        0x2100..=0x214F |  // Letterlike Symbols (℃ ℉ etc.)
        0x2190..=0x21FF |  // Arrows (→ ← ↑ ↓ etc.)
        0x2200..=0x22FF |  // Mathematical Operators (∀ ∂ ∃ etc.)
        0x2300..=0x23FF |  // Miscellaneous Technical
        0x2460..=0x24FF |  // Enclosed Alphanumerics (① ② etc.)
        0x2500..=0x257F |  // Box Drawing
        0x2580..=0x259F |  // Block Elements
        0x25A0..=0x25FF |  // Geometric Shapes (□, ◎, ○, ● etc.)
        0x2600..=0x26FF |  // Miscellaneous Symbols
        0x2700..=0x27BF |  // Dingbats
        0x3000..=0x303F |  // CJK Symbols and Punctuation
        0x3040..=0x309F |  // Hiragana
        0x30A0..=0x30FF |  // Katakana (full-width)
        0x3400..=0x4DBF |  // CJK Unified Ideographs Extension A
        0x4E00..=0x9FFF |  // CJK Unified Ideographs
        0x3200..=0x32FF |  // Enclosed CJK Letters and Months (㊤ ㊥ etc.)
        0x3300..=0x33FF |  // CJK Compatibility (㎜ ㎝ ㎞ ㎡ etc.)
        0xF900..=0xFAFF |  // CJK Compatibility Ideographs
        0xFF01..=0xFF60 |  // Fullwidth Latin / symbols
        0xFFE0..=0xFFE6 |  // Fullwidth currency/symbols
        0x20000..=0x2A6DF  // CJK Unified Ideographs Extension B
    )
    // Roman numerals Ⅰ..ↂ: 1em in ＭＳ 明朝 / ＭＳ ゴシック and their P faces (hmtx
    // 256/256; the fractions ⅓.. before them are 0.5em). OXI_ROMAN_FULLWIDTH
    // (2026-11-22, default ON, opt-out _DISABLE): blind-A ja/reference__0a43e3b0
    // «シップⅠに加え» in ＭＳ 明朝 -- Word advances Ⅰ 10.44, Oxi set it at 5.25.
    || (matches!(ch as u32, 0x2160..=0x2182) && !crate::env_flag!("OXI_ROMAN_FULLWIDTH_DISABLE"))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn metadata_line_spacing_matches_word_controls() {
        #[derive(serde::Deserialize)]
        struct Case {
            name: String,
            size: f32,
            upm: u16,
            win: [f32; 2],
            typo: [f32; 3],
            codepage_range1: u32,
            use_typo_metrics: bool,
            word_pitch: f32,
        }
        let cases: Vec<Case> = serde_json::from_str(include_str!(concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../tests/fixtures/font_metadata_line_spacing.json"
        )))
        .unwrap();
        let registry = FontMetricsRegistry::load();
        for case in cases {
            let mut metrics = (*registry.get("Calibri")).clone();
            let upm = f32::from(case.upm);
            metrics.units_per_em = case.upm;
            metrics.win_ascent = case.win[0] / upm;
            metrics.win_descent = case.win[1] / upm;
            metrics.typo_ascent = case.typo[0] / upm;
            metrics.typo_descent = -case.typo[1] / upm;
            metrics.typo_line_gap = case.typo[2] / upm;
            metrics.codepage_range1 = Some(case.codepage_range1);
            metrics.use_typo_metrics = case.use_typo_metrics;
            let pitch = metrics.word_line_height_no_grid(case.size);
            assert!(
                (pitch - case.word_pitch).abs() <= 0.1201,
                "{}: expected Word {}, got {}",
                case.name, case.word_pitch, pitch
            );
        }
    }

    #[test]
    fn half_width_latin_is_read_off_the_measured_widths() {
        let reg = FontMetricsRegistry::load();
        for family in ["ＭＳ ゴシック", "MS Gothic", "ＭＳ 明朝", "MS Mincho", "BIZ UDゴシック"] {
            assert!(reg.get(family).has_half_width_latin(), "{family}");
        }
        for family in ["ＭＳ Ｐゴシック", "ＭＳ Ｐ明朝", "游ゴシック", "游明朝", "Yu Gothic", "メイリオ", "BIZ UDPゴシック", "Calibri"] {
            assert!(!reg.get(family).has_half_width_latin(), "{family}");
        }
    }

    /// The characters a stand-in draws from its proportional companion follow
    /// the measured widths: the Latin of a proportional-Latin face, and the
    /// narrow kana and punctuation of a proportional-kana face only.
    #[test]
    fn proportional_characters_are_read_off_the_measured_widths() {
        let reg = FontMetricsRegistry::load();
        let pgothic = reg.get("ＭＳ Ｐゴシック");
        for c in ['W', 'i', ' ', 'あ', 'ト', '（', '・', '、', 'Ｐ'] {
            assert!(pgothic.draws_proportional(c), "ＭＳ Ｐゴシック {c}");
        }
        for c in ['漢', '\u{A0}', 'α'] {
            assert!(!pgothic.draws_proportional(c), "ＭＳ Ｐゴシック {c}");
        }
        // ＭＳ Ｐ明朝 sets ー a full em: the main face draws it.
        assert!(!reg.get("ＭＳ Ｐ明朝").draws_proportional('ー'));
        assert!(reg.get("ＭＳ Ｐ明朝").draws_proportional('（'));
        // 游ゴシック's kana and punctuation are full-width, its Latin is not.
        let yu = reg.get("游ゴシック");
        assert!(yu.draws_proportional('W') && !yu.draws_proportional('あ') && !yu.draws_proportional('（'));
        let gothic = reg.get("ＭＳ ゴシック");
        assert!(['W', 'あ', '（'].iter().all(|&c| !gothic.draws_proportional(c)));
    }

    #[test]
    fn test_registry_loads() {
        let reg = FontMetricsRegistry::load();
        let calibri = reg.get("Calibri");
        assert_eq!(calibri.family, "Calibri");
        // Calibri space should be ~0.226em (463/2048)
        let space_w = calibri.char_width_em(' ');
        assert!(space_w > 0.2 && space_w < 0.3, "space width: {}", space_w);
    }

    #[test]
    #[ignore] // measurement probe: run with --ignored --nocapture on a machine with Nirmala UI
    fn probe_devanagari_metrics() {
        let reg = FontMetricsRegistry::load();
        let fam = "Nirmala UI";
        let m = reg.get(fam);
        eprintln!("[DEVA] '{}' resolved to family='{}' upm={}", fam, m.family, m.units_per_em);
        eprintln!(
            "[DEVA] ascent={:.4} descent={:.4} gap={:.4} win_a={:.4} win_d={:.4} typo_a={:.4} typo_d={:.4} use_typo={}",
            m.ascent, m.descent, m.line_gap, m.win_ascent, m.win_descent, m.typo_ascent, m.typo_descent, m.use_typo_metrics
        );
        let fs = 20.0f32;
        // hhea line box and win line box at 20pt, plus the CJK-style 83/64 box
        eprintln!(
            "[DEVA] @20pt hhea_box={:.3} win_box={:.3} typo_box={:.3}",
            (m.ascent + m.descent + m.line_gap) * fs,
            (m.win_ascent + m.win_descent) * fs,
            (m.typo_ascent + m.typo_descent + m.typo_line_gap) * fs
        );
        // Per-codepoint nominal advances (what layout sums).
        let cps: &[(char, &str)] = &[
            ('\u{0915}', "ka base"), ('\u{094D}', "virama"), ('\u{0937}', "ssa"),
            ('\u{093F}', "i-matra pre"), ('\u{093E}', "aa-matra post"), ('\u{0940}', "ii-matra"),
            ('\u{093C}', "nukta"), ('\u{0941}', "u-matra below"), ('\u{0942}', "uu below"),
            ('\u{0902}', "anusvara"), ('\u{0901}', "candrabindu"), ('\u{0930}', "ra"),
            ('\u{0924}', "ta"), ('\u{0930}', "ra2"), (' ', "space"), ('\u{0924}', "ta2"),
        ];
        let has = |c: char| m.char_widths.contains_key(&c);
        for (c, name) in cps {
            eprintln!(
                "[DEVA] U+{:04X} {:<14} in_table={} width_pt={:.4}",
                *c as u32, name, has(*c), reg.char_width_pt_with_fallback(*c, fs, &m)
            );
        }
        // Devanagari font line-box metrics (deriving Word's uniform ~1.685em).
        for f in ["Mangal", "Nirmala UI"] {
            let r = reg.get(f);
            eprintln!(
                "[DEVA-LH] {:<12} hhea={:.4} win={:.4} typo={:.4} (asc {:.4}/desc {:.4} win_a {:.4}/win_d {:.4})",
                f,
                r.ascent + r.descent + r.line_gap,
                r.win_ascent + r.win_descent,
                r.typo_ascent + r.typo_descent + r.typo_line_gap,
                r.ascent, r.descent, r.win_ascent, r.win_descent
            );
        }
        // Which faces do the REAL corpus fonts resolve to?
        for f in ["Akshar", "Mangal", "Arial Unicode MS", "Kokila", "Utsaah", "Aparajita"] {
            let r = reg.get(f);
            let ka = reg.char_width_pt_with_fallback('\u{0915}', fs, &r);
            eprintln!("[DEVA] cs-font {:<16} -> family='{}' upm={} ka_width={:.3} has_ka={}",
                f, r.family, r.units_per_em, ka, r.char_widths.contains_key(&'\u{0915}'));
        }
        // Whole-word Sigma of per-codepoint advances (Oxi layout width).
        let words = ["\u{0915}\u{094D}\u{0937}", "\u{0915}\u{093F}",
            "\u{0930}\u{093E}\u{0937}\u{094D}\u{091F}\u{094D}\u{0930}\u{0940}\u{092F}",
            "\u{092D}\u{093E}\u{0930}\u{0924}", "\u{0938}\u{0930}\u{0915}\u{093E}\u{0930}"];
        for w in words {
            let sum: f32 = w.chars().map(|c| reg.char_width_pt_with_fallback(c, fs, &m)).sum();
            eprintln!("[DEVA] word {:?} nchars={} oxi_sum_width_pt={:.3}", w, w.chars().count(), sum);
        }
    }

    #[test]
    #[ignore] // prototype: confirm rustybuzz cluster advances match Word truth
    fn probe_rustybuzz_devanagari() {
        // Find Nirmala UI Regular in the .ttc and shape the test words.
        let path = std::path::Path::new(r"C:\WINDOWS\Fonts\Nirmala.ttc");
        let data = std::fs::read(path).expect("Nirmala.ttc");
        let n = rustybuzz::ttf_parser::fonts_in_collection(&data).unwrap_or(1);
        eprintln!("[RB] faces in collection: {}", n);
        // pick the face whose family is exactly "Nirmala UI" (not Semilight)
        let mut face_idx = 0u32;
        for i in 0..n {
            if let Ok(f) = rustybuzz::ttf_parser::Face::parse(&data, i) {
                let name = f.names().into_iter().find(|nm| nm.name_id == 1)
                    .and_then(|nm| nm.to_string()).unwrap_or_default();
                eprintln!("[RB] face[{}] family={:?} upm={}", i, name, f.units_per_em());
                if name == "Nirmala UI" { face_idx = i; }
            }
        }
        let face = rustybuzz::Face::from_slice(&data, face_idx).expect("face");
        let upm = face.units_per_em() as f32;
        let fs = 20.0f32;
        let shape_w = |s: &str| -> f32 {
            let mut b = rustybuzz::UnicodeBuffer::new();
            b.push_str(s);
            let g = rustybuzz::shape(&face, &[], b);
            let adv: i32 = g.glyph_positions().iter().map(|p| p.x_advance).sum();
            adv as f32 / upm * fs
        };
        let cases: &[(&str, f32)] = &[
            ("\u{0915}\u{094D}\u{0937}", 14.25),                 // kSa conjunct
            ("\u{0915}\u{093F}", 22.5),                          // ki
            ("\u{0930}\u{093E}\u{0937}\u{094D}\u{091F}\u{094D}\u{0930}\u{0940}\u{092F}", 44.25), // rashtriya
            ("\u{092D}\u{093E}\u{0930}\u{0924}", 41.25),         // bharat
            ("\u{0938}\u{0930}\u{0915}\u{093E}\u{0930}", 56.25), // sarkaar
            ("\u{0915}\u{0915}\u{0915}\u{0915}", 69.0),          // 4x ka
        ];
        for (s, word_dx) in cases {
            let w = shape_w(s);
            eprintln!("[RB] {:?} rustybuzz={:.3}pt  word={:.3}pt  Δ={:+.3}", s, w, word_dx, w - word_dx);
        }
    }

    #[test]
    fn test_gdi_height_supplement_loads() {
        let reg = FontMetricsRegistry::load();
        assert_eq!(reg.gdi_height("Arial Narrow", 13), Some((16, 13, 3)));
        assert!(reg.has_gdi_height_supplement("Arial Narrow", 13));
        assert!(!reg.has_gdi_height_supplement("Arial", 13));
    }

    #[test]
    fn test_japanese_font_lookup() {
        let reg = FontMetricsRegistry::load();
        let yu = reg.get("Yu Gothic Regular");
        assert!(yu.family.contains("Yu Gothic"));
        // CJK char should be ~1.0em
        let kanji_w = yu.char_width_em('漢');
        assert!(kanji_w > 0.9 && kanji_w < 1.1, "kanji width: {}", kanji_w);
    }

    #[test]
    fn soei_presence_names_preserve_face_widths_and_line_height() {
        let registry = FontMetricsRegistry::load();
        for (localized, canonical, latin_advance) in [
            ("HG創英ﾌﾟﾚｾﾞﾝｽEB", "HGSoeiPresenceEB", 128.0),
            ("HGP創英ﾌﾟﾚｾﾞﾝｽEB", "HGPSoeiPresenceEB", 170.0),
            ("HGS創英ﾌﾟﾚｾﾞﾝｽEB", "HGSSoeiPresenceEB", 170.0),
        ] {
            for name in [localized, canonical] {
                let metrics = registry.get(name);
                assert_eq!(metrics.family, canonical);
                assert_eq!(metrics.units_per_em, 256);
                assert!((metrics.char_width_pt('A', 18.0) - latin_advance * 18.0 / 256.0).abs() < 0.001);
                // Word's 18pt single-spaced Presence lines advance 23.4pt.
                assert!((metrics.word_line_height(18.0, 150.0) - 23.4).abs() < 0.15);
            }
        }
    }

    #[test]
    fn jhenghei_light_names_retain_their_single_spacing() {
        let registry = FontMetricsRegistry::load();
        for (name, canonical, heights) in [
            ("Microsoft JhengHei Light", "Microsoft JhengHei Light", [15.75, 19.125, 24.375]),
            ("微軟正黑體 Light", "Microsoft JhengHei Light", [15.75, 19.125, 24.375]),
            ("Microsoft JhengHei UI Light", "Microsoft JhengHei UI Light", [15.0, 18.0, 23.25]),
        ] {
            let metrics = registry.get(name);
            assert_eq!(metrics.family, canonical);
            for (size, expected) in [9.0, 11.0, 14.0].into_iter().zip(heights) {
                let actual = metrics.word_line_height(size, 150.0);
                assert!((actual - expected).abs() < 0.4,
                    "{name} at {size}pt: expected about {expected}pt, got {actual}pt");
            }
        }
    }

    #[test]
    fn test_family_alias() {
        let reg = FontMetricsRegistry::load();
        let ms = reg.get("ＭＳ ゴシック");
        assert!(ms.family.contains("MS Gothic") || ms.family.contains("Calibri"));
    }

    #[test]
    fn test_fallback_by_name_script() {
        // S1146: a font Word cannot resolve falls back by the NAME'S SCRIPT, not
        // to the default body face. Measured in complete documents (see the
        // registry's fallback): Latin-named -> Cambria 1.17291em, CJK-named ->
        // Yu Gothic 1.67300em, both invariant across 8 and 7 real names plus an
        // invented one each.
        let reg = FontMetricsRegistry::load();
        assert_eq!(reg.get("NonexistentFont").family, "Cambria");
        assert_eq!(reg.get("MS-Mincho").family, "Cambria");
        assert_eq!(reg.get("Zzquartz 未知書体").family, "Yu Gothic Regular");
        assert_eq!(reg.get("ふい字").family, "Yu Gothic Regular");
    }

    #[test]
    fn test_word_line_height_vs_word_com() {
        // Word COM measured line gaps (single spacing, no grid).
        // Formula: max(word(run_font, size, 150), word(default_font, size, 150))
        // Expected: avg error < 0.5pt, all within 1.0pt.
        let reg = FontMetricsRegistry::load();
        let default_metrics = reg.default_metrics();
        const DPI: f32 = 150.0;

        // (font_family, font_size, word_com_gap)
        // CJK fonts use: (winAsc+winDes)/UPM × fontSize × 83/64
        // Western fonts use: font metrics formula
        let test_cases: Vec<(&str, f32, f32)> = vec![
            ("Calibri", 10.5, 13.45),
            ("Calibri", 11.0, 14.00),
            ("Calibri", 12.0, 15.55),
            ("Calibri", 14.0, 17.70),
            ("Arial", 10.5, 13.45),
            ("Arial", 14.0, 17.70),
            ("Times New Roman", 12.0, 15.55),
            // MS Gothic: winSum=1.0, 1.0 × fs × 83/64 = fs × 1.296875
            ("MS Gothic", 10.5, 13.62),
            ("MS Gothic", 14.0, 18.16),
            // MS Mincho: winSum=1.0, same formula
            ("MS Mincho", 10.5, 13.62),
            ("MS Mincho", 12.0, 15.56),
            ("MS Mincho", 24.0, 31.13),
            // Yu Gothic: winSum=1.287, 1.287 × fs × 83/64
            // 10.5: 1.287 × 10.5 × 1.296875 = 17.53 (COM: 351tw = 17.55pt)
            ("Yu Gothic Regular", 10.5, 17.55),
            ("Yu Gothic Regular", 11.0, 18.40),
            ("Yu Gothic Regular", 12.0, 20.05),
            ("Yu Gothic Regular", 14.0, 23.55),
        ];

        let mut total_err = 0.0_f32;
        let mut max_err = 0.0_f32;

        for (family, size, com_gap) in &test_cases {
            let m = reg.get(family);
            let run_h = m.word_line_height(*size, DPI);
            let def_h = default_metrics.word_line_height(*size, DPI);
            let predicted = run_h.max(def_h);
            let err = (predicted - com_gap).abs();
            total_err += err;
            max_err = max_err.max(err);
            assert!(
                err < 1.5,
                "{} {}pt: predicted={:.2}, COM={:.2}, err={:.2}",
                family,
                size,
                predicted,
                com_gap,
                err
            );
        }

        let avg_err = total_err / test_cases.len() as f32;
        assert!(avg_err < 0.5, "avg error {:.3}pt exceeds 0.5pt", avg_err);
    }
}

/// GDI hinting width overrides for UPM=256 fonts (MS Mincho/Gothic) at ppem=14.
/// At ppem=14, GDI applies hinting that changes hiragana/katakana glyph widths
/// from the nominal 14px to smaller values. This causes text wrapping differences.
/// Measured via GetTextExtentPoint32W on Windows with MS Mincho/Gothic at -14px.
#[allow(dead_code)]
fn gdi_kana_width_px_ppem14(c: char) -> Option<f32> {
    match c {
        'ぁ' => Some(10.0),
        'あ' => Some(13.0),
        'ぃ' => Some(11.0),
        'い' => Some(13.0),
        'ぅ' => Some(8.0),
        'う' => Some(10.0),
        'ぇ' => Some(11.0),
        'え' => Some(13.0),
        'ぉ' => Some(11.0),
        'お' => Some(13.0),
        'き' => Some(12.0),
        'ぎ' => Some(13.0),
        'く' => Some(8.0),
        'ぐ' => Some(11.0),
        'け' => Some(13.0),
        'こ' => Some(11.0),
        'ご' => Some(13.0),
        'さ' => Some(11.0),
        'ざ' => Some(12.0),
        'し' => Some(11.0),
        'じ' => Some(11.0),
        'す' => Some(13.0),
        'そ' => Some(13.0),
        'ぞ' => Some(13.0),
        'た' => Some(13.0),
        'だ' => Some(13.0),
        'ち' => Some(12.0),
        'ぢ' => Some(13.0),
        'っ' => Some(11.0),
        'つ' => Some(13.0),
        'づ' => Some(13.0),
        'て' => Some(13.0),
        'で' => Some(13.0),
        'と' => Some(11.0),
        'ど' => Some(12.0),
        'な' => Some(13.0),
        'に' => Some(13.0),
        'ひ' => Some(13.0),
        'び' => Some(13.0),
        'ぴ' => Some(13.0),
        'ま' => Some(12.0),
        'も' => Some(11.0),
        'ゃ' => Some(12.0),
        'ゅ' => Some(12.0),
        'ょ' => Some(10.0),
        'よ' => Some(12.0),
        'ら' => Some(11.0),
        'り' => Some(10.0),
        'る' => Some(12.0),
        'ろ' => Some(12.0),
        'ゎ' => Some(12.0),
        'を' => Some(12.0),
        'ん' => Some(13.0),
        'ゔ' => Some(12.0),
        'ゝ' => Some(10.0),
        'ゞ' => Some(10.0),
        'ァ' => Some(11.0),
        'ア' => Some(13.0),
        'ィ' => Some(9.0),
        'イ' => Some(12.0),
        'ゥ' => Some(11.0),
        'ウ' => Some(13.0),
        'ェ' => Some(10.0),
        'エ' => Some(13.0),
        'ォ' => Some(11.0),
        'オ' => Some(13.0),
        'カ' => Some(12.0),
        'ガ' => Some(13.0),
        'キ' => Some(13.0),
        'ク' => Some(11.0),
        'グ' => Some(13.0),
        'ケ' => Some(13.0),
        'ゲ' => Some(13.0),
        'コ' => Some(11.0),
        'ゴ' => Some(12.0),
        'シ' => Some(13.0),
        'ジ' => Some(13.0),
        'ス' => Some(13.0),
        'セ' => Some(13.0),
        'ソ' => Some(11.0),
        'ゾ' => Some(12.0),
        'タ' => Some(11.0),
        'ダ' => Some(13.0),
        'チ' => Some(13.0),
        'ヂ' => Some(13.0),
        'ッ' => Some(10.0),
        'ツ' => Some(12.0),
        'ヅ' => Some(13.0),
        'テ' => Some(12.0),
        'デ' => Some(13.0),
        'ト' => Some(9.0),
        'ド' => Some(10.0),
        'ナ' => Some(13.0),
        'ニ' => Some(13.0),
        'ヌ' => Some(12.0),
        'ネ' => Some(13.0),
        'ノ' => Some(10.0),
        'ヒ' => Some(11.0),
        'ビ' => Some(12.0),
        'ピ' => Some(12.0),
        'フ' => Some(11.0),
        'ブ' => Some(12.0),
        'プ' => Some(12.0),
        'ヘ' => Some(13.0),
        'ベ' => Some(13.0),
        'ペ' => Some(13.0),
        'ホ' => Some(13.0),
        'ボ' => Some(13.0),
        'ポ' => Some(13.0),
        'マ' => Some(13.0),
        'ミ' => Some(9.0),
        'メ' => Some(10.0),
        'モ' => Some(13.0),
        'ャ' => Some(11.0),
        'ュ' => Some(11.0),
        'ユ' => Some(13.0),
        'ョ' => Some(9.0),
        'ヨ' => Some(10.0),
        'ラ' => Some(11.0),
        'リ' => Some(10.0),
        'レ' => Some(12.0),
        'ロ' => Some(12.0),
        'ヮ' => Some(11.0),
        'ワ' => Some(13.0),
        'ヲ' => Some(11.0),
        'ン' => Some(12.0),
        'ヴ' => Some(13.0),
        'ヵ' => Some(10.0),
        'ヶ' => Some(11.0),
        'ヷ' => Some(13.0),
        'ヸ' => Some(13.0),
        'ヺ' => Some(13.0),
        '・' => Some(7.0),
        'ー' => Some(13.0),
        'ヽ' => Some(10.0),
        'ヾ' => Some(10.0),
        '゛' | '゜' => Some(7.0),
        _ => None,
    }
}

thread_local! {
    static W97_REGULAR_SYNBOLD: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

/// OXI_W97_SYNBOLD (2026-11-25, default ON, opt-out _DISABLE): under
/// `<w:useWord97LineBreakRules/>` Word lays a synthetic bold (a face without a
/// bold member, ＭＳ Ｐゴシック etc.) out at the REGULAR advances -- it does not
/// add the one-unit widening it adds otherwise. `_pb_synbold_flag_gen.py`: the
/// minimal body probe (36 kanji, bold, compat 11) breaks at 35 x 10.541 with no
/// compat flag and with each of 7cc63ebc's other 35 flags, at 35 x 10.5 with
/// this one alone; 7cc63ebc's body and cells break bold = regular.
/// Compat 11 / 12 / 14 (ＭＳ Ｐゴシック, ＭＳ 明朝, ＭＳ Ｐ明朝; jc left and both) all
/// break bold = regular; compat 15 ignores the flag (bold widened).
/// While alive (one document's layout), bold lookups return the regular table.
pub(crate) struct Word97SynBoldScope(bool);
impl Word97SynBoldScope {
    pub(crate) fn enter(on: bool) -> Self {
        let on = on && !crate::env_flag!("OXI_W97_SYNBOLD_DISABLE");
        Self(W97_REGULAR_SYNBOLD.with(|c| c.replace(on)))
    }
}
impl Drop for Word97SynBoldScope {
    fn drop(&mut self) {
        let prev = self.0;
        W97_REGULAR_SYNBOLD.with(|c| c.set(prev));
    }
}
