# 3a4f 7-session arc — investigation summary (S192 close)

**Session 192, 2026-05-22** — closing the 3a4f deep-dive arc.
No layout change. Baseline preserved.

## Session-by-session

| session | hypothesis tested | result |
|---------|-------------------|--------|
| S186 | 3a4f structure + 23 drift events | characterized, k=126 picked |
| S187 | sz=28 (14pt) bold MS Mincho TOC line over-allocation | hypothesized |
| S188 | minimal repro (CT_A-F) tests S187 | FALSIFIED — 14pt line is position-redistribution, no cumulative drift |
| S189 | CT_G/H with numPr-styled heading-3 | NEW bug found (numPr empty h=0) — but WRONG direction for 3a4f |
| S190 | paragraph-by-paragraph diff of 3a4f pg 8 | located pi=132 as origin (h=36 vs Word 26.5 = +9.5pt over) |
| S191 | parser probe — style_id detection | pi=132 has style_id=None despite OOXML pStyle="3" → **selective parser failure** |
| S192 | further parser/style investigation | mystery persists: ppr_rpr_fs=14.0 source unclear; pi=132 text='' for both Word/Oxi but h differs |

## What we know for certain

1. **3a4f represents 50.8% of total IoU debt** (S185 accounting).
2. **The drift origin is pi=132** — a body paragraph at pg 8 y=586
   that Word reports as `text=''` and Oxi also renders as empty.
3. **Oxi allocates h=36 for it** while Word allocates ~26.5pt.
4. The 9.5pt over-allocation × 5+ chapter transitions propagates
   to +16pt cumulative drift, pushing 第59条 off pg 8.
5. Oxi's IR has `ppr_rpr_fs=Some(14.0)` for this paragraph but the
   immediate OOXML pPr doesn't define sz=28. Source of 14.0 is
   suspected style cascade but exact path is unclear.
6. The bug is **localized to a specific paragraph class** —
   "empty body paragraph with bookmark elements between TOC entries".
   Other 3a4f paragraphs work correctly.

## What we don't know

1. The exact code path in Oxi that yields h=36 for this paragraph.
2. Whether the 14pt comes from a linked character style, basedOn
   chain, or something else.
3. Why pi=132 has style_id=None while other heading-3 paragraphs
   correctly detect style_id="3".
4. Whether fixing this would generalize to other docs or only 3a4f.

## Honest assessment

7 sessions of progressively-narrowing investigation. Each session
delivered new information but no fix isolation. The bug is
mechanistically clear (h=36 vs 26.5) but the Oxi code path
remains hidden behind a parser/style cascade web that single-probe
sessions haven't unwound.

Per S179-184 lessons, attempting a fix without isolating the
code path is high regression risk.

## Strategic options for S193+

**Option A — continue 3a4f**: deep dive into Oxi's parse_paragraph
and style cascade code; likely 3+ more sessions to isolate the
ppr_rpr_fs=14.0 source. Risk: another 3+ no-ship sessions.

**Option B — pivot to e3c545 (10% debt)**: BODY_NEG_DRIFT class,
n=449 paras with med_dy=-0.75 clean signal. Smaller potential gain
but possibly easier to isolate.

**Option C — pivot to matcher improvements (19% debt unblock)**:
ed025/d4d126/a1d6 have LOW_CONF matcher artifacts. Improving
matcher precision could reveal true per-paragraph drift in those
docs.

**Option D — accept investigation arc**: 14 sessions since S178
ship. Diagnostic infra is comprehensive. Document final state with
all findings, conclude that the remaining ~5% IoU debt is in
hard-to-isolate per-doc bug classes.

## Recommended

**Option D (accept) or Option B (pivot to e3c545)**.

Option A has shown diminishing returns. 3a4f's 50% debt remains
attractive but the bug class is genuinely difficult — combination
of parser + style cascade + multi-paragraph propagation that's
not surfacing in minimal repros.

If Option D, the project's state at S178 ship + diagnostic infra
suite is a reasonable conclusion. Future work can pick up where
diagnostic infra leaves off.

If Option B, e3c545's smaller debt + cleaner signal may be more
tractable.

## What S192 ships

- This closure doc
- No code change. Baseline preserved.

## Cumulative status

- S178 ship +0.0053 (commit fe1fabc)
- S179-192 no-ship-layout (14 consecutive)
- 3a4f investigation: 7 sessions, multiple sub-hypotheses tested,
  bug class progressively narrowed but Oxi code path unisolated
- Diagnostic infra: positional matcher (S177) + RBM matrix
  (S181/183) + doc-feature taxonomy (S182) + IoU debt accounting
  (S185) + chapter-title repro (S188/189) + 3a4f paragraph
  attribution (S190) + parser probe (S191)
- Baseline: mean IoU 0.9400, Phase 1 53/55, pass 15/55 since fe1fabc
