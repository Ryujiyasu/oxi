// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

/// Japanese line-breaking rules based on JIS X 4051
///
/// Kinsoku processing prevents certain characters from appearing at the
/// start or end of a line.

/// Characters prohibited at the start of a line (行頭禁則文字)
/// Word's default (Standard Microsoft) kinsoku — verified via COM (2026-04-08).
/// Word allows small kana ぁぃっゃゅょ etc, prolonged sound mark ー, and 〜
/// at line start despite strict JIS X 4051 prohibition. Only the chars
/// below are actually blocked by Word's default kinsoku.
const LINE_START_PROHIBITED: &[char] = &[
    // Closing brackets
    '）', '〕', '］', '｝', '〉', '》', '」', '』', '】', '〙', '〗',
    ')', ']', '}',
    // Punctuation that shouldn't start a line
    '、', '。', '，', '．', '：', '；', '？', '！',
    // Mid-dot
    '・',
    // Repetition marks
    'ヽ', 'ヾ', 'ゝ', 'ゞ',
    // Period/comma variants
    '‥', '…',
];

/// Characters prohibited at the end of a line (行末禁則文字)
/// Opening brackets
const LINE_END_PROHIBITED: &[char] = &[
    '（', '〔', '［', '｛', '〈', '《', '「', '『', '【', '〘', '〖',
    '(', '[', '{',
];

// OXI_KINSOKU_STANDARD (2026-10-23, default ON, opt-out _DISABLE): the rest of Word's
// default ("standard") kinsoku sets -- the tables above held only the full-width
// brackets and marks. `_pb_halfwidth_kinsoku_gen.py` (ＭＳ 明朝 10pt, 40-cell lines,
// the mark at the line end / the next line's start): Word moves the preceding «あ»
// with every one of ｣ ､ ｡ ･ ﾞ ﾟ 々 ％ ℃ ’ ” ! ? % , . and keeps ｢ ＄ ￥ ‘ “ off the line
// end -- the full lists Word's kinsoku dialog shows for 標準:
//   start  !%),.:;?]}¢°’”‰′″℃、。々〉》」』】〕゛゜ゝゞ・ヽヾ！％），．：；？］｝｡｣､･ﾞﾟ￠
//   end    $([\{£¥‘“〈《「『【〔＄（［｛｢￡￥
// ja/technical__898a80c8: Word wraps before «｢», Oxi left it at the line end.
// Only the East Asian members: the ASCII and Latin-1 / General Punctuation ones
// (! % , . ? ¢ ° ’ ” ‰ ′ ″ $ \ £ ¥ ‘ “) also sit inside English words, and adding them
// moved eight English documents' lines away from Word (the word path keeps them).
const LINE_START_PROHIBITED_STANDARD: &[char] = &[
    '\u{2103}', '\u{3005}', '\u{309B}', '\u{309C}', '\u{FF05}',
    '\u{FF61}', '\u{FF63}', '\u{FF64}', '\u{FF65}', '\u{FF9E}', '\u{FF9F}', '\u{FFE0}',
];
const LINE_END_PROHIBITED_STANDARD: &[char] = &[
    '\u{FF04}', '\u{FF62}', '\u{FFE1}', '\u{FFE5}',
];

// OXI_KINSOKU_OFF (2026-10-24, default ON, opt-out _DISABLE): a paragraph with
// <w:kinsoku w:val="0"/> breaks with no prohibition and no hanging at all.
// `_pb_halfwidth_kinsoku_gen.py` with PB_KINSOKU_OFF=1 (every paragraph kinsoku=0):
// Word leaves «「 ｢ （ ＄» at the line end and starts the next line with every one of
// «、 。 ） 」 ・ 々 ％ ｣ ､ ｡», none hanging past the margin -- at compat 15. At
// compat 14 (PB_COMPAT=14) the prohibition is gone just the same («・ 々 ％ ｣» start
// lines) but the marks that hang with kinsoku on still hang («、 。 ） 」 ､ ｡ ’ ” , .»).
// `_pb_kinsoku_off_squeeze_gen.py` (compressPunctuation, jc=both): compat 15 kinsoku=0
// wraps «」 ）» that kinsoku on hangs; compat 14 hangs them either way.
// ja/creative__285f61cb (compat 14, 171 paragraphs kinsoku=0): Word sets «々» at line
// starts, and wraps «「» rather than squeezing it in as a line-final character
// (the faithful slice keeps «い» off that line too).
// The layout entry points that know the paragraph style hold a KinsokuOffScope
// while they break that paragraph's lines.
thread_local! {
    // 0 = kinsoku on, 1 = off (legacy compat: hanging stays), 2 = off, no hanging
    static KINSOKU_OFF: std::cell::Cell<u8> = const { std::cell::Cell::new(0) };
}

/// While alive, the kinsoku predicates answer as the given paragraph's w:kinsoku says.
pub struct KinsokuOffScope(u8);

impl KinsokuOffScope {
    pub fn new(kinsoku: bool, modern_compat: bool) -> Self {
        let off = if kinsoku || crate::env_flag!("OXI_KINSOKU_OFF_DISABLE") {
            0
        } else if modern_compat {
            2
        } else {
            1
        };
        KinsokuOffScope(KINSOKU_OFF.with(|k| k.replace(off)))
    }
}

impl Drop for KinsokuOffScope {
    fn drop(&mut self) {
        KINSOKU_OFF.with(|k| k.set(self.0));
    }
}

/// The paragraph being broken has w:kinsoku val=0.
pub fn kinsoku_off() -> bool {
    KINSOKU_OFF.with(|k| k.get()) > 0
}

/// The paragraph being broken has w:kinsoku val=0 at compat 15: nothing hangs.
pub fn kinsoku_off_no_hang() -> bool {
    KINSOKU_OFF.with(|k| k.get()) == 2
}

fn kinsoku_standard_on() -> bool {
    use std::sync::OnceLock;
    static ON: OnceLock<bool> = OnceLock::new();
    *ON.get_or_init(|| !crate::env_flag!("OXI_KINSOKU_STANDARD_DISABLE"))
}

fn ellipsis_start_ok() -> bool {
    use std::sync::OnceLock;
    static ON: OnceLock<bool> = OnceLock::new();
    *ON.get_or_init(|| !crate::env_flag!("OXI_ELLIPSIS_START_OK_DISABLE"))
}

/// OXI_ELLIPSIS_START_OK: a run of «……» / «‥‥» is not split -- devQ ja/creative__7a208f92
/// «…なってきた。¶……» moves both dots to the next line in Word.
pub fn is_inseparable(prev: char, next: char) -> bool {
    ellipsis_start_ok() && !kinsoku_off() && matches!(prev, '…' | '‥') && prev == next
}

/// Check if a character is prohibited at the start of a line
pub fn is_line_start_prohibited(ch: char) -> bool {
    // OXI_ELLIPSIS_START_OK (2026-12-01, default ON, opt-out _DISABLE): «…» and «‥» may
    // start a line -- they are not in the 標準 start list (see LINE_START_PROHIBITED_STANDARD).
    // `_pb_oikomi_cap_gen.py` PB_TAIL=… (ＭＳ 明朝 10.5, 40 cells with four 、): Word keeps
    // the overflowing «…» only up to 5.25 (= a plain glyph) at no compat / 14 / 15, where a
    // prohibited glyph keeps 15.75; devQ ja/creative__7a208f92 sets «……» at a line start.
    if matches!(ch, '…' | '‥') && ellipsis_start_ok() {
        return false;
    }
    !kinsoku_off() && LINE_START_PROHIBITED.contains(&ch)
        || (!kinsoku_off() && kinsoku_standard_on() && LINE_START_PROHIBITED_STANDARD.contains(&ch))
}

/// Check if a character is prohibited at the end of a line
pub fn is_line_end_prohibited(ch: char) -> bool {
    !kinsoku_off() && LINE_END_PROHIBITED.contains(&ch)
        || (!kinsoku_off() && kinsoku_standard_on() && LINE_END_PROHIBITED_STANDARD.contains(&ch))
}

/// Characters that Word allows to "hang" past the right margin (burasagari).
/// COM-confirmed (2026-04-08): Word's HangingPunctuation=true (default) hangs
/// CJK closing brackets and CJK comma/period — but NOT colon/semicolon/?/!.
/// See memory/hangable_oikomi_rule.md.
const HANGABLE_PUNCT: &[char] = &[
    // CJK comma and period (and fullwidth)
    '、', '。', '，', '．',
    // CJK closing brackets
    '）', '〕', '］', '｝', '〉', '》', '」', '』', '】', '〙', '〗',
];

// OXI_HALFWIDTH_HANG (2026-10-24, default ON, opt-out _DISABLE): the half-width
// ideographic comma and full stop hang exactly where 、 and 。 do. `_pb_halfwidth
// _kinsoku_gen.py` (ＭＳ 明朝 10pt, 40 cells, «あ»×40 + mark): Word hangs «､» and «｡»
// at compat 14 (jc=left and jc=both) and at compat 15 jc=both -- the S1334 cases
// in which it hangs «、 。» -- where Oxi carried the «あ» before them down.
const HANGABLE_HALFWIDTH: &[char] = &['\u{FF61}', '\u{FF64}'];

pub(crate) fn halfwidth_hang_on() -> bool {
    use std::sync::OnceLock;
    static ON: OnceLock<bool> = OnceLock::new();
    *ON.get_or_init(|| !crate::env_flag!("OXI_HALFWIDTH_HANG_DISABLE"))
}

/// Check if a character is allowed to hang past the right margin
/// (burasagari / hanging punctuation).
pub fn is_hangable_punct(ch: char) -> bool {
    !kinsoku_off_no_hang()
        && (HANGABLE_PUNCT.contains(&ch) || (halfwidth_hang_on() && HANGABLE_HALFWIDTH.contains(&ch)))
}

/// CJK punctuation that can be compressed from full-width to half-width (50% compression).
/// These are full-width punctuation marks where Word compresses the whitespace built into
/// the glyph for justification purposes.
const CJK_COMPRESSIBLE_PUNCTUATION: &[char] = &[
    // Ideographic comma and period
    '、', '。',
    // Fullwidth comma and period
    '，', '．',
    // CJK brackets
    '「', '」', '『', '』', '（', '）', '〔', '〕', '［', '］', '｛', '｝',
    '〈', '〉', '《', '》', '【', '】', '〘', '〙', '〖', '〗',
    // Fullwidth forms
    '（', '）',
    // Colon, semicolon fullwidth
    '：', '；',
    // Fullwidth question/exclamation
    '？', '！',
];

/// Check if a CJK punctuation character can be compressed (50% width reduction)
pub fn is_cjk_compressible(ch: char) -> bool {
    CJK_COMPRESSIBLE_PUNCTUATION.contains(&ch)
}

// =====================================================================
// Yakumono compression (約物詰め) - COM-confirmed (2026-04-08)
// See memory/yakumono_compression_spec.md for full ruleset.
//
// Word applies these rules during normal layout (NOT just justify).
// Two adjacent CJK punctuation chars: ONE of them is compressed to 50%.
//   - Closing-side punct: compressed when NEXT char is a trigger
//   - Opening-side punct: compressed when PREV char is a trigger
//                         (and the prev char is not itself compressed)
// =====================================================================

/// Closing-side punctuation that compresses (50%) when followed by a trigger.
/// These have built-in right-side spacing in the glyph that gets removed.
const YAKUMONO_CLOSING: &[char] = &[
    '）', '」', '』', '〕', '】', '》', '〙', '〗', '｝', '］',
    '、', '。', '，', '．',
    // S547 (2026-06-12): 〉 confirmed in the full 26×26 pair sweep
    // (_s547_kern_pairs.py — every closer+comma class member halves before
    // any yakumono except ！？, kern-gated).
    '〉',
];

/// Opening-side punctuation that compresses (50%) when preceded by a trigger.
/// These have built-in left-side spacing that gets removed.
const YAKUMONO_OPENING: &[char] = &[
    '（', '「', '『', '〔', '【', '《', '〘', '〖', '｛', '［',
    // S547: 〈 confirmed (halves after opener/・：；, kern-gated).
    '〈',
];

/// Trigger chars: presence triggers compression of an adjacent closing/opening punct.
/// Includes all closing/opening punct PLUS special triggers (・：；) that are
/// triggers but NOT compressible themselves.
const YAKUMONO_TRIGGER: &[char] = &[
    // openers
    '（', '「', '『', '〔', '【', '《', '〘', '〖', '｛', '［', '〈',
    // closers
    '）', '」', '』', '〕', '】', '》', '〙', '〗', '｝', '］', '〉',
    // commas/periods
    '、', '。', '，', '．',
    // special triggers (themselves uncompressed): middle dot, colon, semicolon
    // (S547 26×26 sweep: trigger set = all yakumono EXCEPT ！？)
    '・', '：', '；',
];

/// Check if a char is a closing-side compressible punct.
pub fn is_yakumono_closing(ch: char) -> bool {
    YAKUMONO_CLOSING.contains(&ch)
}

/// Check if a char is an opening-side compressible punct.
pub fn is_yakumono_opening(ch: char) -> bool {
    YAKUMONO_OPENING.contains(&ch)
}

/// Check if a char triggers yakumono compression on adjacent puncts.
pub fn is_yakumono_trigger(ch: char) -> bool {
    YAKUMONO_TRIGGER.contains(&ch)
}

/// S473 (2026-06-01): a char that contributes break-time compression budget.
/// = commas/periods + closing brackets + opening brackets. Break-flip
/// measurement (repros/breakflip) showed Word compresses ALL of these at
/// break time (incl. opening （ which gave +2 chars/line), each up to a CAP
/// of ~3.25pt (fs×0.27), demand-driven. Used by the S473 break-budget model.
pub fn is_s473_compressible(ch: char) -> bool {
    YAKUMONO_CLOSING.contains(&ch) || YAKUMONO_OPENING.contains(&ch)
}

/// S1174: the aki a character carries that a LEGACY `compressPunctuation` cell can
/// take back, as a fraction of that character's own advance.
///
/// Derived by `tools/metrics/_cw_yaku_probe.py`: 421 cell widths a twip apart, seven
/// arms varying which 約物 the line holds, so the line's shortfall walks from one em
/// of slack to one em of overflow and the response is read off directly.
///
/// ```text
///   ）0.520em   、0.510em   。0.510em   （0.497em   　0.497em
/// ```
///
/// The line gives up EXACTLY what it is short by, never more (supplied - demand,
/// median +0.07pt over 421 widths, which is the device grid), and wraps when its
/// shortfall exceeds what it has; a line with no 約物 at all wraps the moment it is
/// short at all.
///
/// ★The pool is half an em FOR THE LINE, not half an em per 約物. Sweeping the count
/// (`_cw_yaku_n.py`: 12-character lines carrying 0, 1, 2, 3, 4, 6 and 8 closing
/// brackets) the line breaks at the same 0.495-0.500em of shortfall throughout. The
/// five-character arms that read as additive -- one em with two 約物 -- each ended
/// in one, and a line-FINAL 約物 adds its own half em by hanging. So this function
/// answers "does this character carry aki", and the caller spends at most half an em
/// of it for the line plus half an em for a line-final one.
///
/// Two settings gate the whole mechanism, and both are invisible unless declared:
/// `compatibilityMode <= 14` and `characterSpacingControl = compressPunctuation`.
/// At compatibilityMode 15 Word does not compress in a cell at all. Twelve of the
/// corpus's 369 documents qualify -- among them tokyoshugyo, parttime, ohnoitaku
/// and harassmanual, the documents the cell-wrap wall was named after.
///
/// An opening bracket's give lands on the PRECEDING character's advance, since its
/// aki sits to its left; that matters when reading a PDF, not here.
/// S1174 refined: 約物 fall into two capacity TYPES, measured five classes at a time
/// over 801 cell widths each (`tools/metrics/_cw_yaku_class.py`).
///
/// ```text
///   、。）・  n=1 and n=2 alike stop dead at 0.5em  -> one 0.5em for the LINE
///   （        n=1 stops at 0.5em, n=2 runs past 1.0 -> 0.5em EACH, additive
/// ```
///
/// And at the line end they behave oppositely: 、。） are taken 250/250 whatever the
/// shortfall (they hang), while （ ends a line 0/250 times — the line-end prohibition.
pub fn cell_yaku_type_b(ch: char) -> bool {
    YAKUMONO_OPENING.contains(&ch)
}

pub fn cell_yaku_type_a(ch: char) -> bool {
    cell_yaku_capacity(ch) > 0.0 && !cell_yaku_type_b(ch)
}

pub fn cell_yaku_capacity(ch: char) -> f32 {
    if is_s473_compressible(ch)
        || ch == '\u{3000}'
        || (ch == '・' && !crate::env_flag!("OXI_MIDDOT_DISABLE"))
    {
        0.5
    } else {
        0.0
    }
}

/// A middle dot can lend spacing to a cell line, but cannot hang past its edge.
pub fn cell_yaku_can_hang(ch: char) -> bool {
    cell_yaku_type_a(ch) && ch != '・'
}

/// S475 (2026-06-01) — break-time max yakumono compression capacity for char `c`
/// given its right neighbour `next`. MEASURED (workflow wtvi6fvix, Word per-char
/// COM): a punct immediately FOLLOWED by a bracket (the first of an adjacent pair)
/// collapses a full half-em (PAIR ≈ 6.0pt @ 12pt); any other compressible punct
/// trims lightly (SOLO ≈ 1.5pt, demand-variable 0–2.25 at render). The greedy
/// break accepts a char iff (Σ natural − Σ this capacity) ≤ avail. Returns pt,
/// scaled by fs/12. `pair_pt`/`solo_pt` are env-tunable (flat-K = pass equal).
pub fn s475_max_compress(c: char, next: Option<char>, pair_pt: f32, solo_pt: f32, open_pt: f32, fs: f32) -> f32 {
    s475_max_compress_pt(c, next, pair_pt, solo_pt, open_pt, solo_pt, solo_pt, fs)
}

/// Per-type variant (2026-06-27, demand-aware breaker): comma/period/closing-solo
/// get DISTINCT caps. Word PDF MEASURED (nedocontract): comma 、 ≈ 3.4 (demand),
/// period 。 ≈ 6.0 (half-em), closing-SOLO ）」 ≈ 0.84 (light) — Oxi previously
/// gave them all `solo_pt`, OVER-crediting closings (over-fit) and UNDER-crediting
/// periods. d77a's ）」（ CLUSTER closings are before BRACKETS → `pair_pt` (kept),
/// so a closing-SOLO cap is d77a-safe. The legacy `s475_max_compress` passes
/// solo_pt for all three = byte-identical.
#[allow(clippy::too_many_arguments)]
pub fn s475_max_compress_pt(c: char, next: Option<char>, pair_pt: f32, comma_pt: f32,
    open_pt: f32, period_pt: f32, close_solo_pt: f32, fs: f32) -> f32 {
    let scale = fs / 12.0;
    let solo_pt = comma_pt;
    let next_is_bracket = next.map_or(false, |n| {
        YAKUMONO_OPENING.contains(&n) || YAKUMONO_CLOSING.contains(&n)
    });
    // Per-type periods/commas (handled BEFORE the closing-bracket set, which also
    // contains 、。，．). Period uses period_pt; comma uses comma_pt (= solo_pt).
    if matches!(c, '。' | '．') {
        return period_pt * scale;
    }
    if matches!(c, '、' | '，') {
        return comma_pt * scale;
    }
    // True closing brackets: half-em (pair_pt) before another bracket (d77a
    // cluster), else the LIGHT closing-solo cap.
    if YAKUMONO_CLOSING.contains(&c) {
        return if next_is_bracket { pair_pt * scale } else { close_solo_pt * scale };
    }
    if YAKUMONO_OPENING.contains(&c) {
        return open_pt * scale;
    }
    if is_s473_compressible(c) || c == '・' {
        return solo_pt * scale;
    }
    0.0
}

#[allow(dead_code)]
fn s475_max_compress_legacy(c: char, next: Option<char>, pair_pt: f32, solo_pt: f32, open_pt: f32, fs: f32) -> f32 {
    let scale = fs / 12.0;
    let next_is_bracket = next.map_or(false, |n| {
        YAKUMONO_OPENING.contains(&n) || YAKUMONO_CLOSING.contains(&n)
    });
    // Adjacent-yakumono (pair) collapse at break. The FIRST char's break
    // capacity depends on its CLASS (S558 2026-06-13, split — was uniform):
    //  - a CLOSING bracket before any bracket collapses a full half-em
    //    (pair_pt ≈ 6.0pt @12). This matches the render pair-halving and is the
    //    d77a para9 fix: ）」（ cluster (）→6.0, 」→6.0) lets L3 pack 40 like
    //    Word (under PAIR=2.5 L3 broke at 39 → a cascade that the justified
    //    pack scaffold then fired on spuriously — see session557).
    //  - a comma/period before a bracket trims only LIGHTLY (solo_pt) — it does
    //    NOT collapse a half-em at break. 3a4f para294 L6 (…含まれます。）を…)
    //    must keep its natural break; a blanket pair_pt=6.0 over-packed the 。）
    //    39→41 and pushed a paragraph up a page (Phase-1 regression).
    if next_is_bracket {
        // NB: YAKUMONO_CLOSING also contains 、。，． — test the comma/period set
        // FIRST so periods/commas take the LIGHT trim, and only true closing
        // BRACKETS take the full half-em.
        if matches!(c, '、' | '。' | '，' | '．') {
            return solo_pt * scale;
        }
        if YAKUMONO_CLOSING.contains(&c) {
            return pair_pt * scale;
        }
    }
    // S639 (2026-06-21): OPENING brackets （「『〔【 compress LESS than closing/。、
    // at break — Word trims their LEFT aki only (~3.0pt @12), NOT the same as a
    // closing/。、 (~3.4 solo). Oxi credited opening = solo_pt → on 約物-DENSE lines
    // (the nedocontract preamble «（以下「…」» pattern: opening-bracket count ≫ avg)
    // the per-約物 cap OVER-credits total compression → over-fits 2-3 chars Word
    // WRAPS. open_pt (< solo_pt) is the caller-computed opening cap.
    if YAKUMONO_OPENING.contains(&c) {
        return open_pt * scale;
    }
    // solo light trim: any compressible punct/bracket + nakaguro.
    if is_s473_compressible(c) || c == '・' {
        return solo_pt * scale;
    }
    0.0
}

/// S1167 (2026-08-17) — a mark can only give back the aki it actually carries.
///
/// The S475 caps are stated for a FULLWIDTH mark, whose glyph fills the left
/// half em and whose right half is blank: that blank half is what Word takes
/// when it packs one more character onto the line. A PROPORTIONAL Japanese face
/// has already spent it — MS PGothic ships 、。 at 0.664em and （）「」 at 0.5em —
/// so there is nothing left to remove, and a cap written for the fullwidth case
/// credits the break with width the render can never give back. Word agrees:
/// in c7b923e5 (MS PGothic 10.5pt) its own PDF draws every 、 at 0.661em and
/// every bracket at 0.5em, i.e. ZERO compression, while nedocontract (MS Mincho
/// 12pt) draws 、 at 0.860em — compressed. Measured 2026-08-17, per-span, so the
/// face is the one Word actually rendered rather than the one the run names.
///
/// So the credit is for a mark that still carries its em: a mark the face
/// already ships narrower IS the compressed form, and Word takes nothing more
/// from it. MS PGothic's 、 has 0.164em left above the half em, and Word takes
/// none of it.
///
/// ★`em_pt` is the advance the SAME width source gives an IDEOGRAPH at this
/// size, not `font_size`. The two differ: the measured tables quantise, so MS
/// Mincho's 、 comes back as 7.900 at 8pt (0.987em) and 10.400 at 10.5pt
/// (0.990em). Testing those against the nominal size called two fullwidth
/// documents proportional and cost them their credit (459f05 -11, a47e6c -2);
/// against the face's own ideograph they compare equal, because the same
/// quantisation applies to both.
///
/// ★The comparison still needs a tolerance, because the em reference and the
/// mark do not always come from the same table after all: for MS Mincho the
/// measured map covers the kana and the marks (7.900 at 8pt) but NOT the
/// ideographs, which fall back to the nominal 8.000. That is a 1.3% step
/// between two things that are both a full em. A proportional face is nowhere
/// near it — MS PGothic's mark is 0.664em — so the test reads "clearly under
/// the em", swept via OXI_S1167_TOL.
///
/// The sweep (`_cb_tol_sweep.py`, every scoped document against its own Word
/// PDF) is a plateau: at 1.0 the quantisation misfires and costs 459f05 11
/// lines and a47e6c 2, while 0.95, 0.90 and 0.85 all give c7b923e5 its full
/// +37 and leave every other document untouched. 0.90 is the middle of that
/// plateau — the measured step is at 0.9875 above it and the proportional marks
/// are at 0.664 and 0.5 below it.
pub fn s475_aki_cap(cap: f32, natural_pt: f32, em_pt: f32) -> f32 {
    if crate::env_flag!("OXI_S1167_DISABLE") {
        return cap;
    }
    let tol: f32 = std::env::var("OXI_S1167_TOL")
        .ok()
        .and_then(|v| v.parse().ok())
        .unwrap_or(0.90);
    if natural_pt < em_pt * tol {
        return 0.0;
    }
    cap.min((natural_pt - em_pt * 0.5).max(0.0))
}

/// S492 (2026-06-03) — per-context MAX break compression (pt) for the paragraph-level
/// demand break optimizer (OXI_S492_OPT). MEASURED render table (s474_break2 / S492g):
/// closing punct + comma/period (YAKUMONO_CLOSING, incl. 、。，．) collapse up to a
/// half-em (≈6.0pt @12pt); opening brackets trim lightly (≈1.5pt). The DP fills each
/// line to ~avail using these as the max residual compression (validated 72% per-line
/// match vs Word on b837, vs 58% for any per-line greedy). Scaled by fs/12.
pub fn s492_max_compress(c: char, fs: f32) -> f32 {
    let scale = fs / 12.0;
    if YAKUMONO_CLOSING.contains(&c) {
        6.0 * scale
    } else if YAKUMONO_OPENING.contains(&c) {
        1.5 * scale
    } else {
        0.0
    }
}

/// Check if a character is CJK (Chinese, Japanese, Korean)
/// These characters can have line breaks between any two adjacent characters
/// (subject to kinsoku rules)
/// CJK ideograph or kana (NOT punctuation/symbols).
/// Used for autoSpaceDE: Word adds 2.5pt only between Latin and CJK ideographs/kana.
/// Punctuation like （、。は does NOT trigger auto-space.
pub fn is_cjk_ideograph_or_kana(ch: char) -> bool {
    // U+30FB is punctuation inside the Katakana block, not a kana letter.
    if ch == '・' && !crate::env_flag!("OXI_MIDDOT_DISABLE") {
        return false;
    }
    matches!(ch as u32,
        // CJK Unified Ideographs
        0x4E00..=0x9FFF |
        // CJK Unified Ideographs Extension A
        0x3400..=0x4DBF |
        // CJK Compatibility Ideographs
        0xF900..=0xFAFF |
        // Hiragana (excluding 0x3000-0x303F punctuation)
        0x3041..=0x309F |
        // Katakana
        0x30A1..=0x30FF |
        // Katakana Phonetic Extensions
        0x31F0..=0x31FF |
        // CJK Unified Ideographs Extension B
        0x20000..=0x2A6DF
    )
}

// OXI_HWKANA_AUTOSPACE (2026-10-25, default ON, opt-out _DISABLE): half-width katakana
// (U+FF66-FF9F) is the East Asian side of an autoSpaceDE / autoSpaceDN gap, exactly like
// a full-width kana. `_pb_hwkana_autospace_gen.py` (ＭＳ 明朝 10pt, «あ×10 + ｱ/カ/x + abc»,
// gap read from the PDF glyph origins): ｱ→a 0.260em, カ→a 0.255em, x→a 0.006em with the
// default autoSpaceDE, all under 0.01em with autoSpaceDE=0, compat 14 and 15 alike; Oxi
// put 0 after ｱ (is_cjk_ideograph_or_kana stops at the Katakana block). The confound
// behind the withdrawn compat-14 Latin half-cell adjacency reading («、ｱ+abc» wrapped
// because of this gap, not because the 、 was two characters back).
pub fn is_autospace_east_asian(ch: char) -> bool {
    use std::sync::OnceLock;
    static ON: OnceLock<bool> = OnceLock::new();
    is_cjk_ideograph_or_kana(ch)
        || (*ON.get_or_init(|| !crate::env_flag!("OXI_HWKANA_AUTOSPACE_DISABLE"))
            && matches!(ch as u32, 0xFF66..=0xFF9F))
}

pub fn is_cjk(ch: char) -> bool {
    matches!(ch as u32,
        // CJK Unified Ideographs
        0x4E00..=0x9FFF |
        // CJK Unified Ideographs Extension A
        0x3400..=0x4DBF |
        // CJK Compatibility Ideographs
        0xF900..=0xFAFF |
        // Hiragana
        0x3040..=0x309F |
        // Katakana
        0x30A0..=0x30FF |
        // Katakana Phonetic Extensions
        0x31F0..=0x31FF |
        // CJK Symbols and Punctuation
        0x3000..=0x303F |
        // Enclosed Alphanumerics (①, ②, …, ⑳, ⒈, ⒉, …)
        0x2460..=0x24FF |
        // Enclosed CJK Letters and Months (㊀, ㈱, etc.)
        0x3200..=0x32FF |
        // CJK Compatibility (㎡, ㎞, ㎏, etc.)
        0x3300..=0x33FF |
        // Halfwidth and Fullwidth Forms
        0xFF00..=0xFFEF |
        // General Punctuation (※, †, ‡, etc.) — Word uses East Asian font
        0x2010..=0x2044 |
        // Geometric Shapes (□, ○, ◎, ●, △, ▲, etc.)
        0x25A0..=0x25FF |
        // Miscellaneous Symbols (☆, ★, ♪, etc.)
        0x2600..=0x26FF |
        // Dingbats (✓, ✕, etc.)
        0x2700..=0x27BF |
        // Box Drawing (─, │, ┌, etc.)
        0x2500..=0x257F |
        // Block Elements (▀, ▄, █, etc.)
        0x2580..=0x259F |
        // Arrows (←, ↑, →, ↓, etc.)
        0x2190..=0x21FF |
        // Mathematical Operators (×, ÷, ±, etc.)
        0x2200..=0x22FF |
        // Latin-1 math symbols Word renders with East Asian font
        0x00D7 | // × multiplication sign
        0x00F7 | // ÷ division sign
        // CJK Unified Ideographs Extension B
        0x20000..=0x2A6DF
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn middle_dot_cell_spacing_does_not_enable_hanging_or_pair_halving() {
        assert_eq!(cell_yaku_capacity('・'), 0.5);
        assert!(cell_yaku_type_a('・'));
        assert!(!cell_yaku_can_hang('・'));
        assert!(!is_yakumono_closing('・'));
        assert!(!is_hangable_punct('・'));
        assert!(!is_cjk_ideograph_or_kana('・'));
        assert!(is_cjk('・'));
        assert!(is_cjk_ideograph_or_kana('カ'));
        assert!(cell_yaku_can_hang('、'));
        assert!(cell_yaku_can_hang('）'));
    }

    #[test]
    fn test_line_start_prohibited() {
        // Closing brackets and CJK punctuation that can't start a line
        // (Word default + JIS X 4051 agree on these).
        assert!(is_line_start_prohibited('。'));
        assert!(is_line_start_prohibited('、'));
        assert!(is_line_start_prohibited('）'));
        // R81 (2026-04-29): small kana are NOT prohibited under Word's
        // default Microsoft kinsoku, even though JIS X 4051 strict
        // prohibits them. The implementation matches Word's COM-confirmed
        // behaviour (see LINE_START_PROHIBITED doc, 2026-04-08); the test
        // formerly asserted strict JIS X 4051 (`is_line_start_prohibited('っ')`)
        // and has failed since `っ` was removed from the implementation
        // list in that 2026-04-08 ship. Pin the Word-default invariant
        // here so a future revert to JIS-strict can't pass silently.
        assert!(
            !is_line_start_prohibited('っ'),
            "small tsu must NOT be line-start-prohibited under Word default kinsoku"
        );
        assert!(
            !is_line_start_prohibited('ゃ'),
            "small ya must NOT be line-start-prohibited under Word default kinsoku"
        );
        // Non-prohibited "normal" characters.
        assert!(!is_line_start_prohibited('あ'));
        assert!(!is_line_start_prohibited('A'));
    }

    #[test]
    fn test_line_end_prohibited() {
        assert!(is_line_end_prohibited('（'));
        assert!(is_line_end_prohibited('「'));
        assert!(!is_line_end_prohibited('あ'));
        assert!(!is_line_end_prohibited('。'));
    }

    #[test]
    fn test_is_cjk() {
        assert!(is_cjk('漢'));
        assert!(is_cjk('あ'));
        assert!(is_cjk('ア'));
        assert!(is_cjk('、'));
        assert!(is_cjk('。'));
        assert!(!is_cjk('A'));
        assert!(!is_cjk('1'));
        assert!(!is_cjk(' '));
    }
}
