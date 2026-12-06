// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

// What the site's editor pages say about themselves, in English and Japanese:
// the head (title, description), and an "About" panel with the features and
// answers to common questions. The panel's text is written into the page, so
// search engines and AI answers can read it without running the editor; a
// button in the title bar opens it. The same answers go into FAQPage data.
//
// Keep every claim true of the published editor. Numbers that change (the
// benchmark scores) stay on the front page, which this links to.

const VSCODE = 'https://marketplace.visualstudio.com/items?itemName=oxidocs.oxi-office-viewer';
const PYPI = 'https://pypi.org/project/oxidocs/';
const SOURCE = 'https://github.com/Ryujiyasu/oxi';

const PRIVACY = {
  en: ['Is my file uploaded?', 'No. The file is read and drawn by WebAssembly inside this browser tab; it is never sent to a server. The site counts visits and anonymous actions (for example, that a file was opened) with Google Analytics; file names and contents are never sent.'],
  ja: ['ファイルはアップロードされますか？', 'いいえ。ファイルはこのブラウザのタブの中で WebAssembly が読み込んで描くだけで、サーバーには送られません。サイトは Google アナリティクスで訪問数と匿名の操作（「ファイルが開かれた」など）を数えますが、ファイル名や中身は送りません。'],
};
const FREE = {
  en: ['Is it free? Do I need an account?', 'It is free and needs no account or installation. Oxidocs is open source: the engine is MPL-2.0.'],
  ja: ['無料ですか？ 登録は必要ですか？', '無料で、登録もインストールも要りません。Oxidocs はオープンソースで、エンジンは MPL-2.0 です。'],
};
const ELSEWHERE = {
  en: ['Can I use it outside the browser?', `Yes. The same engine is in the <a href="${VSCODE}">VS Code extension</a>, and <code>pip install <a href="${PYPI}">oxidocs</a></code> converts Office files to PDF from Python without LibreOffice.`],
  ja: ['ブラウザの外でも使えますか？', `はい。同じエンジンが <a href="${VSCODE}">VS Code 拡張機能</a>に入っています。Python では <code>pip install <a href="${PYPI}">oxidocs</a></code> で、LibreOffice なしに Office ファイルを PDF にできます。`],
};

export const ABOUT = {
  docs: {
    en: {
      title: 'Oxidocs — Free Online Word (.docx) Viewer &amp; Editor in Your Browser',
      short: 'Oxidocs — Free Online Word (.docx) Viewer &amp; Editor',
      description: 'Open, view and edit Word .docx files directly in your browser with Word-faithful layout. Free, open-source, Rust + WebAssembly — no upload, no account, nothing leaves your device.',
      heading: 'Open and edit Word documents in your browser',
      intro: 'Oxidocs opens .docx files with the same page layout as Microsoft Word — line breaks, page breaks, tables and Japanese typesetting — and lets you edit and save them, all inside the browser.',
      features: [
        'View .docx with Word-faithful pages, measured against Microsoft Word on blind benchmarks (<a href="./index.html">see the scores</a>)',
        'Edit text and formatting, tables, headers and footers, footnotes, comments and tracked changes',
        'Mail merge from CSV or Excel data',
        'Save as .docx or export to PDF',
        'Japanese typesetting: line-break rules (kinsoku), vertical writing and ruby',
      ],
      faq: [
        PRIVACY.en, FREE.en,
        ['Which files can it open?', 'Word documents in the .docx format. Older .doc files need to be saved as .docx first.'],
        ['Will the document look the same as in Word?', 'That is the goal, and it is measured: Oxidocs is scored against Microsoft Word\'s own rendering on documents it has never seen, and the results are published as they are on the front page.'],
        ELSEWHERE.en,
      ],
    },
    ja: {
      title: 'Oxidocs — Word（.docx）をブラウザで無料で開く・編集する（インストール不要・アップロードなし）',
      short: 'Oxidocs — Word（.docx）をブラウザで無料で開く・編集する',
      description: 'Word ファイル（.docx）を、Word と同じレイアウトのままブラウザで開いて編集・保存できます。無料・登録不要・インストール不要。ファイルはサーバーに送られません。オープンソース（Rust + WebAssembly）。',
      heading: 'Word 文書をブラウザで開いて編集する',
      intro: 'Oxidocs は、.docx ファイルを Microsoft Word と同じページ割り（改行・改ページ・表・日本語の組版）で開き、そのまま編集して保存できます。すべてブラウザの中で動きます。',
      features: [
        'Word と同じページで表示。初見の文書で Microsoft Word と照合して測っています（<a href="./ja/">結果を見る</a>）',
        '文字と書式、表、ヘッダー・フッター、脚注、コメント、変更履歴の編集',
        'CSV や Excel のデータで差し込み印刷',
        '.docx で保存、PDF に書き出し',
        '日本語の組版：禁則処理、縦書き、ルビ',
      ],
      faq: [
        PRIVACY.ja, FREE.ja,
        ['どのファイルを開けますか？', '.docx 形式の Word 文書です。古い .doc 形式は、先に .docx で保存し直してください。'],
        ['Word と同じ見た目になりますか？', 'それを目標に、数字で測っています。初めて見る文書を Microsoft Word 自身の表示と照合し、結果をトップページにそのまま公開しています。'],
        ELSEWHERE.ja,
      ],
    },
  },
  sheets: {
    en: {
      title: 'Oxicells — Free Online Excel (.xlsx) Viewer &amp; Editor in Your Browser',
      short: 'Oxicells — Free Online Excel (.xlsx) Viewer &amp; Editor',
      description: 'Open, edit, recalculate and save Excel .xlsx / .xlsm files directly in your browser, VBA macros included. Free, open-source, Rust + WebAssembly — no upload, no account, nothing leaves your device.',
      heading: 'Open and edit Excel workbooks in your browser',
      intro: 'Oxicells opens .xlsx and .xlsm workbooks, recalculates their formulas and runs their VBA macros, and saves them back — without Excel and without a server.',
      features: [
        'View and edit cells, formatting, borders, merged cells and frozen panes',
        'Formulas recalculate as you edit; copy and paste moves their references',
        'Run VBA macros in .xlsm workbooks, no Excel needed',
        'Pivot tables and charts',
        'Save as .xlsx / .xlsm or export to PDF with the sheets\' page setup',
      ],
      faq: [
        PRIVACY.en, FREE.en,
        ['Which files can it open?', 'Excel workbooks in the .xlsx and .xlsm formats.'],
        ['Do macros run?', 'Yes. VBA macros in .xlsm workbooks run in the browser with Oxi\'s own VBA engine. Not every Excel object is supported yet.'],
        ELSEWHERE.en,
      ],
    },
    ja: {
      title: 'Oxicells — Excel（.xlsx）をブラウザで無料で開く・編集する（マクロ対応・インストール不要）',
      short: 'Oxicells — Excel（.xlsx）をブラウザで無料で開く・編集する',
      description: 'Excel ファイル（.xlsx / .xlsm）をブラウザで開いて編集・再計算・保存できます。VBA マクロも動きます。無料・登録不要・インストール不要。ファイルはサーバーに送られません。オープンソース（Rust + WebAssembly）。',
      heading: 'Excel ブックをブラウザで開いて編集する',
      intro: 'Oxicells は、.xlsx と .xlsm のブックを開き、数式を再計算し、VBA マクロを動かして、そのまま保存できます。Excel もサーバーも要りません。',
      features: [
        'セルの値と書式、罫線、セルの結合、ウィンドウ枠の固定の編集',
        '編集すると数式が再計算され、コピーと貼り付けでは参照も移動',
        '.xlsm の VBA マクロを Excel なしで実行',
        'ピボットテーブルとグラフ',
        '.xlsx / .xlsm で保存、シートの印刷設定どおりに PDF へ書き出し',
      ],
      faq: [
        PRIVACY.ja, FREE.ja,
        ['どのファイルを開けますか？', '.xlsx と .xlsm 形式の Excel ブックです。'],
        ['マクロは動きますか？', 'はい。.xlsm の VBA マクロが、Oxi 独自の VBA エンジンでブラウザの中で動きます。Excel のオブジェクトにはまだ対応していないものもあります。'],
        ELSEWHERE.ja,
      ],
    },
  },
  slides: {
    en: {
      title: 'Oxislides — Free Online PowerPoint (.pptx) Viewer &amp; Editor in Your Browser',
      short: 'Oxislides — Free Online PowerPoint (.pptx) Viewer &amp; Editor',
      description: 'Open, edit and present PowerPoint .pptx files directly in your browser. Free, open-source, Rust + WebAssembly — no upload, no account, nothing leaves your device.',
      heading: 'Open, edit and present PowerPoint decks in your browser',
      intro: 'Oxislides opens .pptx decks, lets you edit and present them, and saves them back as .pptx — all inside the browser.',
      features: [
        'View slides with their themes, pictures, shapes and embedded fonts',
        'Edit text, add, copy and delete slides, insert text boxes and pictures',
        'Change the deck\'s theme colours and fonts, and set slide transitions',
        'Present full screen, with a presenter view (notes, next slide, timer)',
        'Save as .pptx or export to PDF',
      ],
      faq: [
        PRIVACY.en, FREE.en,
        ['Which files can it open?', 'PowerPoint decks in the .pptx format.'],
        ELSEWHERE.en,
      ],
    },
    ja: {
      title: 'Oxislides — PowerPoint（.pptx）をブラウザで無料で開く・編集・発表（インストール不要）',
      short: 'Oxislides — PowerPoint（.pptx）をブラウザで無料で開く・編集する',
      description: 'PowerPoint ファイル（.pptx）をブラウザで開いて編集・発表・保存できます。無料・登録不要・インストール不要。ファイルはサーバーに送られません。オープンソース（Rust + WebAssembly）。',
      heading: 'PowerPoint をブラウザで開いて編集・発表する',
      intro: 'Oxislides は、.pptx のスライドを開いて編集・発表し、そのまま .pptx で保存できます。すべてブラウザの中で動きます。',
      features: [
        'テーマ、画像、図形、埋め込みフォントを含めてスライドを表示',
        '文字の編集、スライドの追加・複製・削除、テキストボックスと画像の挿入',
        'テーマの配色とフォントの変更、画面切り替えの設定',
        '全画面での発表と、発表者ビュー（ノート・次のスライド・タイマー）',
        '.pptx で保存、PDF に書き出し',
      ],
      faq: [
        PRIVACY.ja, FREE.ja,
        ['どのファイルを開けますか？', '.pptx 形式の PowerPoint ファイルです。'],
        ELSEWHERE.ja,
      ],
    },
  },
};

const OTHER = {
  en: { docs: ['docs.html', 'Word'], sheets: ['sheets.html', 'Excel'], slides: ['slides.html', 'PowerPoint'], home: ['index.html', 'Oxidocs home'], source: 'Source code', about: 'About', close: 'Close', more: 'Also in your browser' },
  ja: { docs: ['docs.ja.html', 'Word'], sheets: ['sheets.ja.html', 'Excel'], slides: ['slides.ja.html', 'PowerPoint'], home: ['ja/', 'Oxidocs トップ'], source: 'ソースコード', about: 'このツールについて', close: '閉じる', more: 'ほかの形式もブラウザで' },
};

/** The page file of an editor in a language. */
export function pageOf(app, lang) {
  return OTHER[lang][app][0];
}

/** The label of the button that opens the panel. */
export function aboutLabel(lang) {
  return OTHER[lang].about;
}

const strip = (html) => html.replace(/<[^>]+>/g, '');

/** schema.org data: the application and its questions and answers. */
export function jsonLd(app, lang, url) {
  const a = ABOUT[app][lang];
  const data = [
    {
      '@context': 'https://schema.org', '@type': 'WebApplication',
      name: strip(a.short).split(' — ')[0], url, description: a.description,
      applicationCategory: 'BusinessApplication', operatingSystem: 'Any (web browser)',
      offers: { '@type': 'Offer', price: '0', priceCurrency: 'USD' },
      inLanguage: lang,
    },
    {
      '@context': 'https://schema.org', '@type': 'FAQPage', inLanguage: lang,
      mainEntity: a.faq.map(([q, ans]) => ({
        '@type': 'Question', name: q, acceptedAnswer: { '@type': 'Answer', text: strip(ans) },
      })),
    },
  ];
  return `<script type="application/ld+json">${JSON.stringify(data).replace(/</g, '\\u003c')}</script>`;
}

/** The panel, closed until its button is pressed. */
export function aboutPanel(app, lang) {
  const a = ABOUT[app][lang];
  const o = OTHER[lang];
  const others = ['docs', 'sheets', 'slides'].filter((x) => x !== app)
    .map((x) => `<a href="./${o[x][0]}">${o[x][1]}</a>`).join(' · ');
  return `
<dialog id="siteAbout" class="site-about" lang="${lang}" aria-labelledby="siteAboutTitle">
<article>
<h1 id="siteAboutTitle">${a.heading}</h1>
<p>${a.intro}</p>
<ul>
${a.features.map((f) => `<li>${f}</li>`).join('\n')}
</ul>
<h2>${lang === 'ja' ? 'よくある質問' : 'Questions'}</h2>
<dl>
${a.faq.map(([q, ans]) => `<dt>${q}</dt><dd>${ans}</dd>`).join('\n')}
</dl>
<p class="site-about-links">${o.more}: ${others} · <a href="./${o.home[0]}">${o.home[1]}</a> · <a href="${SOURCE}" target="_blank" rel="noopener">${o.source}</a></p>
<form method="dialog"><button>${o.close}</button></form>
</article>
</dialog>
<style>
.site-about{margin:auto;max-width:640px;width:calc(100% - 32px);max-height:calc(100% - 48px);padding:0;border:0;border-radius:8px;box-shadow:0 12px 40px rgba(0,0,0,.35);color:#222;font:14px/1.6 'Segoe UI',-apple-system,BlinkMacSystemFont,'Hiragino Sans','Yu Gothic UI',sans-serif}
.site-about::backdrop{background:rgba(0,0,0,.35)}
.site-about article{padding:20px 24px}
.site-about h1{font-size:20px;margin:0 0 8px}
.site-about h2{font-size:16px;margin:16px 0 6px}
.site-about ul{margin:8px 0;padding-left:20px}
.site-about dt{font-weight:600;margin-top:8px}
.site-about dd{margin:2px 0 0}
.site-about a{color:#185ABD}
.site-about code{font-size:13px}
.site-about .site-about-links{margin-top:14px;font-size:13px}
.site-about form{text-align:right;margin:12px 0 0}
.site-about form button{font:inherit;padding:5px 16px;border:1px solid #bbb;border-radius:4px;background:#f4f4f4;cursor:pointer}
</style>
<script>
document.querySelectorAll('[data-site-about]').forEach(function (b) {
  b.addEventListener('click', function (e) { e.preventDefault(); document.getElementById('siteAbout').showModal(); });
});
</script>
`;
}
