"""Cross-join Word per-paragraph page index with Oxi per-page paragraph
records, compute the Phase 1 pagination gate for each baseline doc.

Phase 1 gate (2026-04-28 redesigned methodology):
- Per doc, match each Word paragraph to an Oxi paragraph by text prefix
  (anchored to the same expected page, falling back to nearby pages if
  the cascade has shifted text across boundary).
- For each matched pair, page_delta = oxi_page - word_page.
- Per-doc pass = all matched paragraphs have page_delta == 0.
- Per-doc continuous score = fraction of matched paragraphs with delta=0.
- Aggregate: pass_rate (binary) and mean_score (continuous).

The continuous score is the diagnostic signal — pass/fail is the gate.

Output: pipeline_data/pagination_diff/<doc_id>.json (per-doc detail)
        pipeline_data/pagination_diff/_summary.json (cross-doc gate state)

Run from repo root:
    python tools/metrics/pagination_diff.py            # all docs with both inputs
    python tools/metrics/pagination_diff.py 2ea81a
"""
from __future__ import annotations

import json
import os
import re
import sys
from collections import Counter

REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
WORD_DIR = os.path.join(REPO_ROOT, "pipeline_data", "pagination_word")
OXI_DIR = os.path.join(REPO_ROOT, "pipeline_data", "pagination_oxi")
OUT_DIR = os.path.join(REPO_ROOT, "pipeline_data", "pagination_diff")

# Min text length to consider a paragraph matchable. Empty / whitespace-only
# paragraphs are unmatchable by text prefix and are excluded from the gate
# (they affect Y but the gate is page-membership, not Y).
MIN_MATCH_LEN = 2

# Page search window when text doesn't match on the expected page —
# allows for cascade-shifted text. Wider = more lenient matching but
# more chance of false matches across structurally similar paragraphs.
PAGE_SEARCH_RADIUS = 3

# S724 (2026-07-03): minimum fraction of matchable Word paragraphs that must
# find an Oxi match for the matched-only score to count. Below this, most of
# the doc is invisible to the matcher (content dropped / dump text mangled)
# and a "PASS" would be a lie — see probevert (13/60 rendered, scored 1.0).
MIN_MATCH_RATE = 0.5


def normalize_text(s: str) -> str:
    if not s:
        return ""
    # Oxi's dump carries the rendered text (w:caps / w:smallCaps applied);
    # Word Range.Text keeps the source case. Compare case-insensitively.
    s = s.lower()
    # 2026-11-30: an undefined-bookmark field draws Word's error text in the page,
    # but Range.Text (the Word truth) leaves the field result out. Oxi's dump
    # carries the drawn text, so its record starts with the error string and
    # the prefix match fell through to a same-named paragraph pages away
    # (ja/reference__0b6f3b32 p8 «重度心身障害者手当» etc., 13e1b7fc).
    s = s.replace("エラー! ブックマークが定義されていません。", "").replace("error! bookmark not defined.", "")
    s = s.replace("　", " ")
    # Word Range.Text control-char placeholders vs Oxi's parsed text (S747):
    #    = SOFT HYPHEN (U+00AD) placeholder — Oxi strips SHY (invisible)
    #    = <w:noBreakHyphen/> placeholder — Oxi parses it as U+2011
    # Normalize both sides to the same form so these paragraphs actually
    # match (they silently fell out of the gate before).
    s = s.replace("", "").replace("­", "")
    s = s.replace("", "‑")
    # S798: ToC leader dots (Oxi renders the w:leader fill as literal '....'
    # runs; Word Range.Text has a tab) — collapse 4+ dots to a space so a ToC
    # entry matches its Oxi line at radius 0 instead of crossing onto the
    # same-prefix BODY heading pages away (ukframework's phantom +/-2/3).
    # 4+ keeps a literal English ellipsis '...' intact; both sides normalize
    # through the same function so match behavior elsewhere is unchanged.
    s = re.sub(r"\.{4,}", " ", s)
    # S1377 (2026-09-13): a `<w:sym>` character. Word Range.Text returns "("
    # (chr 40) for every symbol-font character; Oxi's dump carries the PUA
    # code (U+F0xx). forms__00447890: 15 of 22 matchable paragraphs open with
    # a Wingdings 3 check box and fell out of the matcher (match_rate 0.32,
    # low_match FAIL at score 1.0). Both sides through the same map.
    s = re.sub(r"[\uf000-\uf0ff]", "(", s)
    # S823: strip ToC TAIL decorations entirely so a ToC entry and its BODY
    # heading normalize to the SAME text and the page-radius tie-break pairs
    # each with its own page (ukframework 'Introduction and background':
    # Word ToC = heading + '\t6', Oxi ToC = heading + '...' [a SHORT leader
    # under the 4-dot collapse] — the min-length prefix compare failed on
    # the differing tails at radius 0 and CROSSED onto the p10 heading, the
    # recorded ±2 artifact pair). Word side: tab + page number tail; Oxi
    # side: 2+ leader dots + optional page number tail. Trailing-only, both
    # sides through the same function.
    s = re.sub(r"\t+\s*\d+\s*$", "", s)
    s = re.sub(r"\.{2,}\s*\d*\s*$", "", s)
    # ★C0 control characters are Word placeholders, not text (2026-08-15):
    # Range.Text returns \x01 for an inline shape/embedded object anchor and
    # \x15 for a note reference. reference__000f9f89's three "non-empty"
    # paragraphs are literally '\x01\x15' and '\x01\x15\t\x01\x15\t\x01\x15' —
    # image anchors — so the matcher had nothing real to pair, scored the doc
    # 0.0 and called it a FAIL although Oxi's 2 pages equal Word's. Oxi's dump
    # carries no placeholder for an anchor, so the two sides can never agree on
    # these; dropping them makes such a doc TEXTLESS, which the page-count rule
    # below then judges. Keeps \t (a real separator) and the S747 placeholders
    # handled above.
    # ★NOT the break characters \x0c (page) and \x0e (column): a paragraph whose
    # Word text STARTS with one has its Information(6) reported at the BREAK —
    # still on the old page — while its glyphs render on the next, so Word and
    # Oxi disagree by construction (reports__00156ad9's «\x0eTable S2 Primer
    # sequences…» caption: Word p2 y=468.75, Oxi p3). Stripping them made that
    # paragraph matchable and manufactured a +1. Keeping them leaves it
    # unmatchable, which is what it is. Same R30 family as the collapsed-start
    # fix.
    s = re.sub(r"[\x00-\x08\x0b\x0f-\x1f]", "", s)
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def load_word(doc_id: str) -> dict | None:
    path = os.path.join(WORD_DIR, f"{doc_id}.json")
    if not os.path.exists(path):
        return None
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def load_oxi(doc_id: str) -> dict | None:
    path = os.path.join(OXI_DIR, f"{doc_id}.json")
    if not os.path.exists(path):
        return None
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def diff_doc(doc_id: str, word: dict, oxi: dict) -> dict:
    # Build (page → list of (text_norm, record)) for Oxi
    oxi_by_page: dict[int, list[tuple[str, dict]]] = {}
    for page_str, recs in oxi["pages"].items():
        page = int(page_str)
        for r in recs:
            t = normalize_text(r["text"])
            if len(t) < MIN_MATCH_LEN:
                continue
            oxi_by_page.setdefault(page, []).append((t, r))

    # Per-record use counter. Oxi records may concatenate text from
    # multiple cell-paragraphs that Word reports as separate paragraphs
    # (e.g. a 4-cell table row "千円|千円|千円|千円" becomes one Oxi entry
    # "千円千円千円千円"). For each match attempt, the record's capacity is
    # max(1, count(prefix in record_text)). This allows the matcher to map
    # multiple Word paragraphs to the same Oxi entry when the entry literally
    # contains that many repetitions of the matched prefix — closing the
    # R7.32 cell_paragraph_index gap for docs where Oxi joins per-cell text.
    #
    # S400 (2026-05-28) CORRECTION to S399: bare text-prefix matching CAN
    # cause spurious deltas on repetitive-text tables in principle, but
    # ed025's specific Phase 1 -1 delta is NOT a matcher artifact — it
    # is a REAL Oxi layout difference. Per-page (y,x)-unique × × × counts
    # for ed025: pages 5/6/9/10/15 match Word exactly; page 13 Word=28
    # Oxi=29 (+1), page 14 Word=39 Oxi=38 (-1) → 1 cell that Word places
    # on page 14 is on Oxi page 13. The matcher correctly identifies
    # this. A column-aware tie-break (x distance + in_table cohort) was
    # tested in S400 and produced no corpus change; reverted to keep
    # this tool simple. Engine-side fix for ed025's misplaced cell
    # remains an open per-doc target.
    #
    # S401 (2026-05-28) FULL LOCALIZATION of the ed025 bug for future
    # engine work. The misplaced × × × cell is in Word's cell 3
    # (x=364.0) of the form table T16 (4-cell row, trHeight=1920 min):
    #   - Word last cell-3 paragraph on page 13: pi=1403 y=741.5 "× × ×"
    #   - Word first cell-3 paragraph on page 14: pi=1404 y=59.0 "× × ×"
    #   - Oxi last cell-3 paragraph on page 13:  y=739.5 "× × ×"
    #     (this should be Word's pi=1404 — Oxi pushed it onto page 13)
    # Mechanism: Oxi's cell-3 cursor on page 13 is ~2pt HIGHER (less down
    # the page) than Word's at the boundary, so the next paragraph at
    # y=739.5+18=757.5 fits in Oxi but Word's at y=741.5+18=759.5 doesn't
    # fit under the same page-bottom limit. The ~2pt cursor gap is the
    # accumulated effect across 17 cell-3 paragraphs of empty-paragraph
    # treatment differences (Word renders cell-3 page 13 = 34 total paras
    # incl. 17 empty; Oxi GDI dump only has 19 unique-y paras at cell_col=2
    # page 13 → Oxi compresses or skips many empty cell paragraphs).
    # Engine fix candidates: (1) match Word's per-empty-paragraph 18pt
    # advance in table cells, (2) tighten cell-content page-bottom check.
    # Phase 1 gain if fixed: 53/55 → 54/55.
    used: dict[tuple[int, int], int] = {}

    matches: list[dict] = []
    word_paras = word.get("paragraphs", [])
    for wp in word_paras:
        # The placeholder has to be found BEFORE normalize_text, which
        # strips control characters (that is why an earlier attempt looking
        # for it in the normalized string found nothing).
        _raw = wp["text"] or ""
        _ruby = _raw.find("")
        wt = normalize_text(_raw[:_ruby] if _ruby > 0 else _raw)
        # 2026-09-04: a paragraph that STARTS with the placeholder has no
        # prefix to salvage, but it does have a SUFFIX -- Word reads
        # "プログラム" where Oxi carries "就労プログラム". Prefix-matching the
        # remainder paired correspondence__04a3e3e1's row-10 cell paragraph
        # with "プログラム日程の変更について" two pages on (a manufactured +1,
        # the doc's only remaining miss). Such a paragraph matches by suffix.
        _suffix = _ruby == 0
        # 2026-09-02: Word's Range.Text collapses a RUBY BASE to a single
        # , so the Word side reads "男もすなるというものを" where Oxi
        # carries the base itself ("男もすなる日記というものを"). Prefix equality
        # then fails on the first differing character and the paragraph drops
        # out of the gate entirely -- educational__015355870669f8d3 reported
        # match_rate 0.806 with 20 unmatched paragraphs, 19 of them in ruby
        # paragraphs, and NONE of it was an Oxi defect.
        #
        # Cut the comparison at the placeholder: what precedes it is real text
        # on both sides. A paragraph that STARTS with the placeholder keeps its
        # old behaviour (the base is the first thing Oxi draws, so there is no
        # common prefix to salvage).
        if len(wt) < MIN_MATCH_LEN:
            continue
        wpage = wp.get("page")
        if wpage is None:
            continue

        best = None
        best_dist = None
        # Search expected page first, then expand outward
        for radius in range(0, PAGE_SEARCH_RADIUS + 1):
            for sign in ((0,) if radius == 0 else (-1, +1)):
                cand_page = wpage + sign * radius
                if cand_page < 1:
                    continue
                cand_recs = oxi_by_page.get(cand_page, [])
                for idx, (ot, _orec) in enumerate(cand_recs):
                    # Match: prefix-equality up to the shorter of the two,
                    # min length MIN_MATCH_LEN.
                    n = min(len(wt), len(ot))
                    if n < MIN_MATCH_LEN:
                        continue
                    if _suffix:
                        if not ot.endswith(wt):
                            continue
                    elif wt[:n] != ot[:n]:
                        continue
                    # Capacity: how many times the matched prefix appears
                    # in the Oxi record's text (≥1 by construction).
                    capacity = max(1, ot.count(wt[:n]))
                    if used.get((cand_page, idx), 0) >= capacity:
                        continue
                    # Distance metric for tie-breaking: pick exact-page
                    # match over nearby-page match.
                    dist = (radius, -n)
                    if best is None or dist < best_dist:
                        best = (cand_page, idx)
                        best_dist = dist
            if best is not None and radius == 0:
                # Same-page match found; don't search further pages.
                break

        if best is None:
            matches.append({
                "word_i": wp["i"],
                "word_page": wpage,
                "oxi_page": None,
                "page_delta": None,
                "text": wt[:30],
                "matched": False,
            })
            continue
        used[best] = used.get(best, 0) + 1
        opage, oidx = best
        matches.append({
            "word_i": wp["i"],
            "word_page": wpage,
            "oxi_page": opage,
            "page_delta": opage - wpage,
            "text": wt[:30],
            "matched": True,
        })

    matched = [m for m in matches if m["matched"]]
    unmatched = [m for m in matches if not m["matched"]]
    n_matched = len(matched)
    n_zero = sum(1 for m in matched if m["page_delta"] == 0)
    n_pos = sum(1 for m in matched if m["page_delta"] is not None and m["page_delta"] > 0)
    n_neg = sum(1 for m in matched if m["page_delta"] is not None and m["page_delta"] < 0)
    delta_hist = Counter(m["page_delta"] for m in matched if m["page_delta"] is not None)

    score = (n_zero / n_matched) if n_matched else 0.0
    # Binary pass: every matched paragraph on its expected page.
    # Unmatched paragraphs are NOT failures (text may legitimately differ
    # due to font substitution / encoding) but they reduce confidence;
    # surface in the summary.
    pass_binary = (n_matched > 0) and (n_zero == n_matched)
    # ★TEXTLESS documents (2026-08-15): a doc whose Word truth carries no
    # matchable paragraph at all — an image-only flyer, a pure-textbox poster —
    # had nothing to match, scored 0.0 and was counted a FAIL even when Oxi's
    # page count equalled Word's. Five frozen EN docs sit in that state
    # (creative__00feb732 / creative__010300e3 / creative__005a52f8 /
    # administrative__000727a4 / technical__002481dd: Word 1p or 2p with 0
    # non-empty paragraphs, Oxi identical). With no text the only observable IS
    # the page count, so judge on that: pages equal ⇒ PASS with score 1.0. This
    # is a MEASUREMENT correction — no renderer behaviour changes — and it is
    # deliberately narrow (zero matchable paragraphs, not "few").
    textless = not word_paras or all(
        len(normalize_text(str(p.get("text") or ""))) < MIN_MATCH_LEN for p in word_paras
    )
    if textless and n_matched == 0:
        pcd0 = (oxi.get("n_pages") or 0) - (word.get("n_pages") or 0)
        pass_binary = pcd0 == 0
        score = 1.0 if pass_binary else 0.0

    # S724 gate hardening (2026-07-03): the matched-only score has a BLIND
    # SPOT — breakage that makes paragraphs UNMATCHABLE (content truncation,
    # mangled dump text) removes them from scoring entirely, so a doc that
    # DROPS most of its content can read as a perfect PASS (probevert:
    # vertical section truncated to 1 page / 13-of-60 paragraphs rendered,
    # scored PASS 1.0 off the single matched paragraph). Two structural red
    # flags now force FAIL:
    #   (a) match_rate < MIN_MATCH_RATE on a doc with ≥3 matchable paras —
    #       most of the doc is invisible to the matcher, so the matched-only
    #       score is unrepresentative. (albalunaSS, the one legit low-match
    #       corpus doc, is fixed by the S724 vertical reading-order sort in
    #       measure_pagination_oxi.py, keeping the 87-doc corpus clean.)
    #   (b) |page_count_delta| ≥ 2 — a whole-page-level divergence the
    #       matched deltas may not represent. (±1 stays allowed: Word's
    #       n_pages is paragraph-derived and undercounts a trailing
    #       paragraph-less form page — kyotei is word=4/oxi=5 yet correct.)
    n_matchable = n_matched + len(unmatched)
    match_rate = (n_matched / n_matchable) if n_matchable else 1.0
    pcd = (oxi.get("n_pages") or 0) - (word.get("n_pages") or 0)
    low_match = n_matchable >= 3 and match_rate < MIN_MATCH_RATE
    big_pcd = abs(pcd) >= 2
    if low_match or big_pcd:
        pass_binary = False

    # 2026-09-02: BLANK pages. The gate scores only where matched paragraphs
    # LAND, so a page with nothing on it is invisible to it -- and if the page
    # COUNT is unchanged it is invisible to pcd too. S1270 shipped through every
    # gate green (dev 96/96, dev SSIM byte-identical, JP mean +0.0026, this
    # doc's score 0.5543 -> 0.8098) while inserting TWO blank sheets into
    # legal__02f84965dccfe4db; it had to be reverted (6d5a611e) after the fact.
    # Count them here so the next such change is caught before it lands.
    #
    # Word's own blanks are counted the same way and reported alongside: a
    # document may legitimately contain one (an explicit break landing on a
    # section boundary), so the number to watch is oxi_blank - word_blank.
    def _blank_pages(n_pages, pages_by_str):
        seen = set()
        for k, recs in (pages_by_str or {}).items():
            if recs:
                seen.add(int(k))
        return [p for p in range(1, (n_pages or 0) + 1) if p not in seen]

    oxi_blank = _blank_pages(oxi.get("n_pages"), oxi.get("pages"))
    # The two sides must be counted the SAME way. `aggregate_dump` keeps only
    # TEXT elements, so a Word page holding nothing but empty paragraphs has to
    # count as blank too -- otherwise every such page reads as "Word had content
    # here, Oxi went blank".
    #
    # educational__015355870669f8d3 is the specimen: Word's pages 9-11 carry 18
    # paragraphs each and not one of them has text. Counting records instead of
    # text reported blank_page_delta=+2 for a document where Oxi actually emits
    # FEWER blank pages than Word (2 against 3).
    word_pages_by_str: dict[str, list] = {}
    for wp in word_paras:
        pg = wp.get("page")
        if pg is not None and (wp.get("text") or "").strip():
            word_pages_by_str.setdefault(str(pg), []).append(wp)
    word_blank = _blank_pages(word.get("n_pages"), word_pages_by_str)

    return {
        "doc_id": doc_id,
        "word_filename": word.get("filename"),
        "word_n_pages": word.get("n_pages"),
        "oxi_n_pages": oxi.get("n_pages"),
        "page_count_delta": pcd,
        "oxi_blank_pages": oxi_blank,
        "word_blank_pages": word_blank,
        "blank_page_delta": len(oxi_blank) - len(word_blank),
        "n_word_paras": len(word_paras),
        "n_matched": n_matched,
        "n_unmatched": len(unmatched),
        "match_rate": round(match_rate, 4),
        "low_match_fail": low_match,
        "page_count_fail": big_pcd,
        "n_page_zero": n_zero,
        "n_page_positive": n_pos,
        "n_page_negative": n_neg,
        "score": round(score, 4),
        "pass": pass_binary,
        "delta_histogram": dict(sorted(delta_hist.items())),
        "matches": matches,
    }


def main() -> int:
    os.makedirs(OUT_DIR, exist_ok=True)

    prefix = sys.argv[1] if len(sys.argv) > 1 else None
    word_files = sorted(f for f in os.listdir(WORD_DIR) if f.endswith(".json") and not f.startswith("_"))
    doc_ids = [os.path.splitext(f)[0] for f in word_files]
    if prefix:
        doc_ids = [d for d in doc_ids if d.startswith(prefix)]
    if not doc_ids:
        print(f"no docs matched (WORD_DIR={WORD_DIR}, prefix={prefix})", file=sys.stderr)
        return 2

    summary = []
    skipped = []
    for doc_id in doc_ids:
        word = load_word(doc_id)
        oxi = load_oxi(doc_id)
        if word is None or oxi is None:
            skipped.append({"doc_id": doc_id, "has_word": word is not None, "has_oxi": oxi is not None})
            continue
        result = diff_doc(doc_id, word, oxi)
        out_path = os.path.join(OUT_DIR, f"{doc_id}.json")
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
        marker = "PASS" if result["pass"] else "FAIL"
        flags = ""
        if result.get("low_match_fail"):
            flags += f" LOW_MATCH(rate={result['match_rate']})"
        if result.get("page_count_fail"):
            flags += f" PAGE_COUNT(delta={result['page_count_delta']})"
        if result.get("blank_page_delta", 0) > 0:
            flags += f" BLANK_PAGES({result['oxi_blank_pages']} vs word {result['word_blank_pages']})"
        print(f"  [{marker}] {doc_id}: score={result['score']} matched={result['n_matched']}/{result['n_matched']+result['n_unmatched']} delta_hist={result['delta_histogram']}{flags}")
        summary.append({
            "doc_id": doc_id,
            "pass": result["pass"],
            "score": result["score"],
            "n_matched": result["n_matched"],
            "n_unmatched": result["n_unmatched"],
            "match_rate": result["match_rate"],
            "low_match_fail": result["low_match_fail"],
            "page_count_fail": result["page_count_fail"],
            "page_count_delta": result["page_count_delta"],
            "blank_page_delta": result.get("blank_page_delta", 0),
            "delta_histogram": result["delta_histogram"],
        })

    n_pass = sum(1 for s in summary if s["pass"])
    n_total = len(summary)
    pass_rate = (n_pass / n_total) if n_total else 0.0
    mean_score = (sum(s["score"] for s in summary) / n_total) if n_total else 0.0
    n_blank_docs = sum(1 for s in summary if s.get("blank_page_delta", 0) > 0)
    n_blank_pages = sum(max(0, s.get("blank_page_delta", 0)) for s in summary)
    summary_obj = {
        "n_total": n_total,
        "n_pass": n_pass,
        "n_blank_docs": n_blank_docs,
        "n_blank_pages": n_blank_pages,
        "n_fail": n_total - n_pass,
        "pass_rate": round(pass_rate, 4),
        "mean_score": round(mean_score, 4),
        "n_skipped": len(skipped),
        "docs": summary,
        "skipped": skipped,
    }
    summary_path = os.path.join(OUT_DIR, "_summary.json")
    with open(summary_path, "w", encoding="utf-8") as f:
        json.dump(summary_obj, f, ensure_ascii=False, indent=2)
    print(f"\nsummary -> {summary_path}")
    print(f"  PHASE 1 GATE: pass_rate={pass_rate:.2%} ({n_pass}/{n_total}), mean_score={mean_score:.4f}")
    # A blank sheet is invisible to pass_rate and to pcd (the page COUNT can be
    # unchanged), so it gets its own line -- S1270 shipped through every gate
    # green while inserting two of them, and was reverted after the fact.
    print(f"  BLANK PAGES: {n_blank_pages} extra over Word, in {n_blank_docs} doc(s)"
          + ("  <-- must be 0" if n_blank_pages else ""))
    if skipped:
        print(f"  skipped {len(skipped)} docs (missing Word or Oxi input)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
