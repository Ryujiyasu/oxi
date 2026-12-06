# -*- coding: utf-8 -*-
"""Put the 2026-12-06 head-to-head final (blind-N EN 49 / blind-M JA 100, six engines) at the top of
the docx accuracy section of docs/index.html and docs/ja/index.html, and turn the blind-J sections
below it into the earlier measurement they now are.

What changes:
  - a new h3 + prose + bar chart per language, inserted before the blind-J English h3;
  - the blind-J h3 headings say "earlier measurement (2026-11-03, eleven engines)" and their
    "The current set is" wording becomes past tense;
  - the stat tiles and the FAQ answer (JSON-LD and the visible copy) carry the final's numbers.
The blind-J bar charts and scatters stay as they are (their documents and engines differ).

  python tools/metrics/update_site_final_n.py           # write both pages
  python tools/metrics/update_site_final_n.py --check   # report only
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parents[2]
SCORES = Path("E:/oxi-scratch/competitors/final_scores.json")
PAGES = {"en": REPO / "docs/index.html", "ja": REPO / "docs/ja/index.html"}
DATE = "2026-12-06"
WORD = "16.0.20625.20174"
OXI_VER = "0.9.4"
NAMES = {  # key in final_scores.json -> (display name, version)
    "oxi": ("Oxi", OXI_VER), "f-office": ("F-Office", "0.4.2"), "wordcraft": ("WordCraft", "0.20.1"),
    "ooxml": ("ChristopherVR/ooxml", "2.12.0"), "docxide": ("docxide-pdf", "0.23.0"),
    "wordinweb": ("wordinweb", "854d57b8"),
}
# per-document head-to-head, |delta| > 0.005 (FROZEN_BLIND_N.md "Result")
H2H = {"en": (2, 46), "ja": (31, 59)}


def columns(scores: dict, lang: str) -> list[dict]:
    out = []
    for key, (name, ver) in NAMES.items():
        s = scores[key]["summary"][lang]
        out.append({"key": key, "name": name, "ver": ver, "common": s["common_converted"],
                    "pen": s["penalized_all"], "pages": s["page_match"], "n": s["converted"], "total": s["n"]})
    out.sort(key=lambda c: -c["common"])
    return out


def bar_rows(cols: list[dict], lang: str) -> str:
    rows = []
    for c in cols:
        if lang == "en":
            sub = f"penalized {c['pen']:.3f} · page count matches Word on {c['pages']}/{c['total']}" + (f" · v{c['ver']}" if c["key"] != "oxi" else f" · {c['ver']}")
        else:
            sub = f"penalized {c['pen']:.3f} · ページ数一致 {c['pages']}/{c['total']}" + (f" · v{c['ver']}" if c["key"] != "oxi" else f" · {c['ver']}")
        label = f"<strong>{c['name']}</strong>" if c["key"] == "oxi" else c["name"]
        val = f"<strong>{c['common']:.3f}</strong>" if c["key"] == "oxi" else f"{c['common']:.3f}"
        fill = ' oxi' if c["key"] == "oxi" else ''
        rows.append(
            f'          <div class="brow">\n'
            f'            <div class="blabel">{label}<span>{sub}</span></div>\n'
            f'            <div class="btrack"><div class="bfill{fill}" style="width:{c["common"]*100:.1f}%"></div></div>\n'
            f'            <div class="bval">{val}</div>\n'
            f'          </div>')
    return "\n".join(rows)


def figure(title: str, rows: str, caption: str) -> str:
    return (f'      <figure class="chart-card">\n        <h4>{title}</h4>\n        <div class="barchart">\n{rows}\n        </div>\n'
            f'        <figcaption class="fnote">{caption}</figcaption>\n      </figure>\n')


def texts(lang: str, en: list[dict], ja: list[dict]) -> dict[str, str]:
    e = {c["key"]: c for c in en}; j = {c["key"]: c for c in ja}
    ox_en_rank = [c["key"] for c in en].index("oxi") + 1
    if lang == "en":
        h3 = f"Head-to-head final — {DATE}, six engines, 149 never-seen documents"
        intro = (f'<p>The newest measurement is a head-to-head final. Eleven open-source engines were first run on a spent blind set; the five best '
                 f'(F-Office, WordCraft, ChristopherVR/ooxml, docxide-pdf, wordinweb) met Oxi on two sets frozen before any of them was opened: '
                 f'<strong>blind-N</strong>, 49 English documents drawn from the public docx-corpus by the usual SHA-256 rule (one of the 50 was dropped because Word itself failed to export it), '
                 f'and <strong>blind-M</strong>, 100 Japanese documents from Common Crawl (<code>pipeline_data/FROZEN_BLIND_N.md</code>, <code>FROZEN_BLIND_M.md</code>). '
                 f'Every engine produced a PDF from its own command line, Oxi included, and every engine converted every document. '
                 f'Ground truth is Microsoft Word (Microsoft 365 {WORD}) at 150 DPI, one fresh Word process per document.</p>\n'
                 f'      <p><strong>English: F-Office leads clearly at {e["f-office"]["common"]:.3f}</strong> (penalized {e["f-office"]["pen"]:.3f}, page count {e["f-office"]["pages"]}/49); '
                 f'Oxi is {ox_en_rank}th at {e["oxi"]["common"]:.3f} (penalized {e["oxi"]["pen"]:.3f}, {e["oxi"]["pages"]}/49), and F-Office is closer to Word on {H2H["en"][1]} of the 49 documents against Oxi’s {H2H["en"][0]}. '
                 f'Most of Oxi’s English loss is one class of defect — a one-page document drawn on two pages. '
                 f'<strong>Japanese: Oxi and F-Office are level on common pages</strong> ({j["oxi"]["common"]:.3f} and {j["f-office"]["common"]:.3f}); '
                 f'Oxi is ahead once added or dropped pages count (penalized {j["oxi"]["pen"]:.3f} against {j["f-office"]["pen"]:.3f}) because it matches Word’s page count on {j["oxi"]["pages"]} of 100 against {j["f-office"]["pages"]}, the most of any engine. '
                 f'Document by document F-Office is closer to Word on {H2H["ja"][1]} and Oxi on {H2H["ja"][0]}.</p>\n')
        cap = ('Bars: mean SSIM on the pages an engine has in common with Word; the line under each name gives the penalized mean (every page added or dropped scores 0), '
               'the page-count matches and the version measured. Both sets were scored once; after the numbers were written they became development documents.')
        return {"h3": h3, "intro": intro,
                "fig_en": figure(f"English — blind-N, 49 never-seen documents, mean SSIM vs Word ({DATE})", bar_rows(en, "en"), cap),
                "fig_ja": figure(f"Japanese — blind-M, 100 never-seen documents, mean SSIM vs Word ({DATE})", bar_rows(ja, "en"), cap),
                "faq": (f'Oxi\'s layout is measured against Microsoft Word page by page with pixel-level SSIM, on frozen blind sets of never-seen documents that are never used as fix targets. '
                        f'In the head-to-head final of {DATE} (six open-source engines, Word {WORD} as ground truth) Oxi scored {e["oxi"]["common"]:.3f} on 49 English documents, behind F-Office ({e["f-office"]["common"]:.3f}), '
                        f'and on 100 Japanese documents was level with F-Office on common pages ({j["oxi"]["common"]:.3f}) and ahead once added or dropped pages count ({j["oxi"]["pen"]:.3f}), matching Word\'s page count on {j["oxi"]["pages"]} of 100. Engine rankings do not transfer between languages, which is why a blind set is kept per language.'),
                "tile_ja": f'{int(j["oxi"]["common"] * 100) / 100:.2f}', "tile_en": f'{int(e["oxi"]["common"] * 100) / 100:.2f}'}
    h3 = f"決勝 — {DATE}、6 エンジン、初見の 149 文書"
    intro = (f'<p>最新の測定は決勝方式です。オープンソースの 11 エンジンを使用済みのブラインドセットで予選にかけ、上位 5 つ'
             f'（F-Office、WordCraft、ChristopherVR/ooxml、docxide-pdf、wordinweb）と Oxi を、どのエンジンも開く前に凍結した 2 つのセットで比べました。'
             f'<strong>blind-N</strong> は公開 docx-corpus から従来どおり SHA-256 順で選んだ英語 49 文書（50 文書のうち 1 本は Word 自身が書き出せず除外）、'
             f'<strong>blind-M</strong> は Common Crawl から集めた日本語 100 文書です（<code>pipeline_data/FROZEN_BLIND_N.md</code>、<code>FROZEN_BLIND_M.md</code>）。'
             f'Oxi を含むすべてのエンジンが自前のコマンドラインから PDF を書き出し、全エンジンが全文書を変換しました。'
             f'真値は Microsoft Word（Microsoft 365 {WORD}）、150 DPI、文書ごとに新しい Word プロセスで出力。</p>\n'
             f'      <p><strong>英語は F-Office がはっきり首位（{e["f-office"]["common"]:.3f}）</strong>で（penalized {e["f-office"]["pen"]:.3f}、ページ数一致 {e["f-office"]["pages"]}/49）、'
             f'Oxi は {ox_en_rank} 位の {e["oxi"]["common"]:.3f}（penalized {e["oxi"]["pen"]:.3f}、{e["oxi"]["pages"]}/49）。文書ごとでも F-Office が 49 文書中 {H2H["en"][1]}、Oxi が {H2H["en"][0]} 文書で Word に近く、'
             f'Oxi の英語の負けの多くは「1 ページの文書を 2 ページに描く」という 1 種類の不具合です。'
             f'<strong>日本語は共通ページでは Oxi と F-Office が互角</strong>（{j["oxi"]["common"]:.3f} と {j["f-office"]["common"]:.3f}）。'
             f'増えた・欠けたページを 0 点で数えると Oxi が上で（penalized {j["oxi"]["pen"]:.3f} と {j["f-office"]["pen"]:.3f}）、これはページ数一致が最多の {j["oxi"]["pages"]}/100（F-Office は {j["f-office"]["pages"]}/100）だからです。'
             f'文書ごとでは F-Office が {H2H["ja"][1]}、Oxi が {H2H["ja"][0]} 文書で Word に近い結果でした。</p>\n')
    cap = ('棒: Word と共通のページでの平均 SSIM。名前の下の行は penalized 平均（増えた・欠けたページを 0 点で数える）、ページ数一致、測定した版です。'
           '2 つのセットとも採点は一度だけで、数値を記録した時点で開発用の文書に移しました。')
    return {"h3": h3, "intro": intro,
            "fig_en": figure(f"英語 — blind-N、初見の 49 文書、Word との平均 SSIM（{DATE}）", bar_rows(en, "ja"), cap),
            "fig_ja": figure(f"日本語 — blind-M、初見の 100 文書、Word との平均 SSIM（{DATE}）", bar_rows(ja, "ja"), cap),
            "faq": (f'修正のターゲットには使わない初見文書だけの凍結ブラインドセットで、Word とピクセル単位の SSIM を測定しています。'
                    f'{DATE} の決勝（オープンソース 6 エンジン、真値は Word {WORD}）で、Oxi は英語 49 文書で {e["oxi"]["common"]:.3f} と F-Office（{e["f-office"]["common"]:.3f}）に及ばず、'
                    f'日本語 100 文書では共通ページで F-Office と互角（{j["oxi"]["common"]:.3f}）、増減ページを 0 点で数えると首位（{j["oxi"]["pen"]:.3f}）、ページ数一致も 100 文書中 {j["oxi"]["pages"]} でした。エンジンの順位は言語によって入れ替わるため、言語ごとにブラインドセットを持っています。'),
            "tile_ja": f'{int(j["oxi"]["common"] * 100) / 100:.2f}', "tile_en": f'{int(e["oxi"]["common"] * 100) / 100:.2f}'}


def rewrite(lang: str, html: str, en: list[dict], ja: list[dict]) -> tuple[str, list[str]]:
    t = texts(lang, en, ja); notes = []
    if "Head-to-head final" in html or "決勝 — " in html:
        notes.append("  already has the final section; skipped insert")
    else:
        anchor = '      <h3>English blind set — 50 never-seen documents</h3>' if lang == "en" else '      <h3>英語ブラインドセット — 初見の 50 文書</h3>'
        assert html.count(anchor) == 1, anchor
        block = f'      <h3>{t["h3"]}</h3>\n      {t["intro"]}{t["fig_en"]}{t["fig_ja"]}'
        html = html.replace(anchor, block + anchor)
        notes.append("  inserted final section")
    if lang == "en":
        html = html.replace('<h3>English blind set — 50 never-seen documents</h3>', '<h3>Earlier measurement — English blind-J50 (2026-11-03, eleven engines)</h3>')
        html = html.replace('<h3>Japanese blind set — 50 never-seen documents</h3>', '<h3>Earlier measurement — Japanese blind-J50 (2026-11-03, eleven engines)</h3>')
        html = html.replace('The current set is <strong>blind-J50</strong>', 'That set was <strong>blind-J50</strong>')
        html = html.replace('The current set is <strong>jaBlind-J50</strong>', 'That set was <strong>jaBlind-J50</strong>')
        html = re.sub(r'"text": "Oxi\'s layout is measured against Microsoft Word page by page[^"]*"', lambda m: '"text": "' + t["faq"].replace('"', '\\"') + '"', html, count=1)
        html = re.sub(r'<p>Oxi&rsquo;s layout is measured against Microsoft Word page by page.*?</p>', lambda m: '<p>' + t["faq"].replace("Oxi's", "Oxi&rsquo;s").replace("Word's", "Word&rsquo;s") + ' See the <a href="#accuracy">accuracy section</a> for the comparison charts and methodology.</p>', html, count=1, flags=re.S)
        html = re.sub(r'<div class="num">0\.\d\d</div><div class="lbl">SSIM vs Word — Japanese blind<br>benchmark \([^)]*\)</div>', f'<div class="num">{t["tile_ja"]}</div><div class="lbl">SSIM vs Word — Japanese blind<br>benchmark (100 never-seen docs)</div>', html)
        html = re.sub(r'<div class="num">0\.\d\d</div><div class="lbl">SSIM vs Word — English blind<br>benchmark \([^)]*\)</div>', f'<div class="num">{t["tile_en"]}</div><div class="lbl">SSIM vs Word — English blind<br>benchmark (49 never-seen docs)</div>', html)
    else:
        html = html.replace('<h3>英語ブラインドセット — 初見の 50 文書</h3>', '<h3>過去の測定 — 英語 blind-J50（2026-11-03、11 エンジン）</h3>')
        html = html.replace('<h3>日本語ブラインドセット — 初見の 50 文書</h3>', '<h3>過去の測定 — 日本語 blind-J50（2026-11-03、11 エンジン）</h3>')
        html = html.replace('現行セットは <strong>blind-J50</strong>', '当時のセットは <strong>blind-J50</strong>')
        html = html.replace('現行セットは <strong>jaBlind-J50</strong>', '当時のセットは <strong>jaBlind-J50</strong>')
        html = re.sub(r'"text": "修正のターゲットには使わない初見文書だけの凍結ブラインド[^"]*"', lambda m: '"text": "' + t["faq"] + '"', html, count=1)
        html = re.sub(r'<p>修正のターゲットには使わない初見文書だけの凍結ブラインド.*?</p>', lambda m: '<p>' + t["faq"] + ' 比較チャートと方法は<a href="#accuracy">精度の節</a>を参照。</p>', html, count=1, flags=re.S)
        html = re.sub(r'<div class="num">0\.\d\d</div>(<div class="lbl">Word との SSIM — 日本語ブラインド<br>)[^<]*', lambda m: f'<div class="num">{t["tile_ja"]}</div>' + m.group(1) + 'ベンチマーク（初見 100 文書）', html)
        html = re.sub(r'<div class="num">0\.\d\d</div>(<div class="lbl">Word との SSIM — 英語ブラインド<br>)[^<]*', lambda m: f'<div class="num">{t["tile_en"]}</div>' + m.group(1) + 'ベンチマーク（初見 49 文書）', html)
    return html, notes


def main() -> None:
    check = "--check" in sys.argv
    scores = json.loads(SCORES.read_text(encoding="utf-8"))
    en, ja = columns(scores, "en"), columns(scores, "ja")
    for l, cs in (("en", en), ("ja", ja)):
        print(l, [(c["name"], c["common"], c["pen"], c["pages"]) for c in cs])
    for lang, page in PAGES.items():
        html = page.read_text(encoding="utf-8")
        new, notes = rewrite(lang, html, en, ja)
        print(f"--- {page.relative_to(REPO)}"); [print(n) for n in notes]
        print("  changed" if new != html else "  unchanged")
        if not check and new != html:
            page.write_text(new, encoding="utf-8"); print("  written")


if __name__ == "__main__":
    main()
