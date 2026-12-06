// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

// The site's three editors are the pages the VS Code extension opens, so the
// demo looks and works as the extension does and the two cannot drift:
//
//   docs.html   docs.ja.html   <- web/docs.html        (Word)
//   sheets.html sheets.ja.html <- web/xlsx-demo.html   (Excel)
//   slides.html slides.ja.html <- web/index.html       (PowerPoint, opened on showcase.pptx)
//
// This writes each, in English and in Japanese, into the assembled site with
// what only the site needs: its title, description, social card, canonical
// URL with the other-language twin, schema.org data and icon; an About panel
// with the features and common questions (editor-about.mjs), written into the
// page so search engines can read it; the visit counter (analytics.js); and
// the way back to the front page and to the source. The Japanese pages open
// the editor in Japanese. The colours are the extension's, Microsoft's per
// application.
//
// docs/sheets.html and docs/slides.html are no longer published. The first
// still holds the pivot table, Solver, chart and add-in panes that have not
// moved into web/xlsx-demo.html yet; the second is the desktop app's
// PowerPoint page (crates/oxi-desktop/assemble-dist.mjs).
//
//   node tools/site/editor-pages.mjs <site dir>   (public/ in site.yml)

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { ABOUT, aboutLabel, aboutPanel, jsonLd, pageOf } from './editor-about.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const out = process.argv[2];
if (!out) throw new Error('usage: node tools/site/editor-pages.mjs <site dir>');

const SITE = 'https://oxi-dd65f4.gitlab.io';
const SOURCE = 'https://github.com/Ryujiyasu/oxi';

/** The head every editor page gets on the site, in `lang` (en or ja): title,
 *  description, social card, canonical URL with its other-language twin,
 *  schema.org data and the visit counter. The Japanese page also opens the
 *  editor in Japanese, whatever the browser's language. */
function siteHead(app, lang) {
  const a = ABOUT[app][lang];
  const page = pageOf(app, lang);
  const url = `${SITE}/${page}`;
  const alt = (l) => `${SITE}/${pageOf(app, l)}`;
  const uiLang = lang === 'ja'
    ? "\n<script>try { localStorage.setItem('oxi-lang', 'ja'); } catch (e) { /* private window */ }</script>"
    : '';
  return `<title>${a.title}</title>
<meta name="description" content="${a.description}">
<meta property="og:type" content="website">
<meta property="og:title" content="${a.short}">
<meta property="og:description" content="${a.description}">
<meta property="og:image" content="${SITE}/oxi-logo.png">
<meta property="og:url" content="${url}">
<meta property="og:site_name" content="Oxidocs">
<meta property="og:locale" content="${lang === 'ja' ? 'ja_JP' : 'en_US'}">
<meta name="twitter:card" content="summary_large_image">
<link rel="canonical" href="${url}">
<link rel="alternate" hreflang="en" href="${alt('en')}">
<link rel="alternate" hreflang="ja" href="${alt('ja')}">
<link rel="alternate" hreflang="x-default" href="${alt('en')}">
${jsonLd(app, lang, url)}${uiLang}
<script src="./analytics.js" defer></script>`;
}

/** Reads web/<source>, for exact replacements that fail loudly when the page moves on. */
function editor(source, page) {
  let html = fs.readFileSync(path.join(root, 'web', source), 'utf8');
  return {
    map(fn) { html = fn(html); },
    swap(what, from, to) {
      if (!html.includes(from)) {
        throw new Error(`web/${source}: ${what} not found; update tools/site/editor-pages.mjs`);
      }
      html = html.replace(from, to);
    },
    done() {
      // Every module the page loads must be there.
      for (const m of html.matchAll(/(?:from|import)\s*\(?\s*['"]\.\/([\w.-]+\.js)['"]/g)) {
        if (!fs.existsSync(path.join(out, m[1]))) {
          throw new Error(`${page} loads ./${m[1]}, which the site does not have`);
        }
      }
      fs.writeFileSync(path.join(out, page), html);
      console.log(`${page} <- web/${source} (+ site head and links): ${html.length} bytes`);
    },
  };
}

const HOME = { en: './index.html', ja: './ja/' };

/** The About panel, written in before the end of the body (the last
 *  </body>: scripts earlier in the page write little documents of their own). */
function withAbout(p, app, lang) {
  if (lang !== 'en') p.swap('the <html> tag', '<html lang="en">', `<html lang="${lang}">`);
  p.map((html) => {
    const at = html.lastIndexOf('</body>');
    if (at < 0) throw new Error(`${pageOf(app, lang)}: no </body>`);
    return html.slice(0, at) + aboutPanel(app, lang) + html.slice(at);
  });
}

// --- Word -------------------------------------------------------------------
for (const lang of ['en', 'ja']) {
  const p = editor('docs.html', pageOf('docs', lang));
  // web/docs.html loads the site's shared modules as '../docs/name.js'. The
  // site serves docs/ at its root, so those become './name.js'.
  p.map((html) => html.replace(/(['"])\.\.\/docs\//g, '$1./'));
  p.swap('the <title>', '<title>Oxidocs</title>', siteHead('docs', lang)
    + '\n<link rel="icon" type="image/x-icon" href="./favicon.ico">');
  // After the page's own styles, so these win.
  p.swap('the end of the page styles', '</style>', `</style>
<style>
.tb a.logo{color:inherit;text-decoration:none}
.tb a.logo:hover{opacity:.8}
.tb .ra a.src{color:rgba(255,255,255,.9);text-decoration:none;padding:3px 7px;border-radius:3px;font-size:12px}
.tb .ra a.src:hover{background:rgba(255,255,255,.18)}
</style>`);
  p.swap('the logo', '<span class="logo">Oxidocs</span>',
    `<a class="logo" href="${HOME[lang]}" title="Oxidocs">Oxidocs</a>`);
  p.swap('the title bar buttons', '<button id="btnPdf">PDF</button>',
    `<button id="btnPdf">PDF</button>
    <a class="src" href="#about" data-site-about>${aboutLabel(lang)}</a>
    <a class="src" href="${SOURCE}" target="_blank" rel="noopener" data-i18n="source">Source</a>`);
  withAbout(p, 'docs', lang);
  p.done();
}

// --- Excel ------------------------------------------------------------------
for (const lang of ['en', 'ja']) {
  const p = editor('xlsx-demo.html', pageOf('sheets', lang));
  p.swap('the <title>', '<title>Oxi — Spreadsheet Demo</title>', siteHead('sheets', lang));
  p.swap('the end of the page styles', '</style>', `</style>
<style>
header a.src{color:inherit;text-decoration:none;opacity:.85;font-size:13px;padding:5px 8px;border-radius:4px}
header a.src:hover{opacity:1;background:rgba(255,255,255,.18)}
</style>`);
  p.swap('the language buttons', '<span class="langs">',
    `<a class="src" href="#about" data-site-about>${aboutLabel(lang)}</a>
  <a class="src" href="${SOURCE}" target="_blank" rel="noopener">Source</a>\n  <span class="langs">`);
  withAbout(p, 'sheets', lang);
  p.done();
}

// --- PowerPoint -------------------------------------------------------------
for (const lang of ['en', 'ja']) {
  const p = editor('index.html', pageOf('slides', lang));
  p.swap('the <title>', '<title>Oxi - Document Viewer &amp; Editor</title>', siteHead('slides', lang));
  // This page takes its language from the browser alone.
  if (lang === 'ja') {
    p.swap('the starting language', "let currentLang = (navigator.language || '').startsWith('ja') ? 'ja' : 'en';",
      "let currentLang = 'ja';");
  }
  // The page is the extension's viewer, which opens any format behind a drop
  // zone. Here it is the PowerPoint editor: a deck is open straight away, as
  // in VS Code, and another .pptx comes in through File › Open or by dropping
  // it anywhere on the page.
  p.swap('the end of the page styles', '</style>', `</style>
<style>
body.oxi-site-slides #dropZone,
body.oxi-site-slides #sampleButtons,
body.oxi-site-slides .side-door,
body.oxi-site-slides #toolbar,
body.oxi-site-slides #landingHeader { display: none !important; }
.title-bar a.home{color:inherit;text-decoration:none;font-weight:600;font-size:13px;margin-right:10px}
.title-bar a.home:hover{opacity:.85}
.title-bar a.src{color:inherit;text-decoration:none;opacity:.9;font-size:12px;padding:3px 7px;border-radius:3px}
.title-bar a.src:hover{background:rgba(255,255,255,.18)}
</style>`);
  p.swap('<body>', '<body>', '<body class="oxi-site-slides">');
  p.swap('the quick access toolbar', '<div class="qat">',
    `<div class="qat">\n        <a class="home" href="${HOME[lang]}" title="Oxidocs">Oxislides</a>`);
  p.swap('the title bar buttons', '<div class="title-right">',
    `<div class="title-right">
        <a class="src" href="#about" data-site-about>${aboutLabel(lang)}</a>
        <a class="src" href="${SOURCE}" target="_blank" rel="noopener">Source</a>`);
  p.swap('the file input', 'accept=".docx,.xlsx,.xlsm,.pptx,.pdf"', 'accept=".pptx"');
  p.swap('the end of the start-up',
    "document.querySelectorAll('#sampleButtons button').forEach(b => { b.disabled = false; });",
    "document.querySelectorAll('#sampleButtons button').forEach(b => { b.disabled = false; });\n        loadSample('showcase.pptx');");
  p.swap('the module exports', '// Expose module functions to global scope', `// The site: a .pptx dropped anywhere on the page opens.
document.addEventListener('dragover', (e) => e.preventDefault());
document.addEventListener('drop', (e) => {
    e.preventDefault();
    const file = e.dataTransfer && e.dataTransfer.files[0];
    if (file && /\\.pptx$/i.test(file.name)) handleFile(file);
});

// Expose module functions to global scope`);
  withAbout(p, 'slides', lang);
  p.done();
}
