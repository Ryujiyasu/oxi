// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

// The site's three editors are the pages the VS Code extension opens, so the
// demo looks and works as the extension does and the two cannot drift:
//
//   docs.html   <- web/docs.html        (Word)
//   sheets.html <- web/xlsx-demo.html   (Excel)
//   slides.html <- web/index.html       (PowerPoint, opened on showcase.pptx)
//
// This writes each into the assembled site with what only the site needs: its
// title, description, social card, canonical URL and icon; the visit counter
// (analytics.js); and the way back to the front page and to the source. The
// colours are the extension's, Microsoft's per application.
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

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const out = process.argv[2];
if (!out) throw new Error('usage: node tools/site/editor-pages.mjs <site dir>');

const SITE = 'https://oxi-dd65f4.gitlab.io';
const SOURCE = 'https://github.com/Ryujiyasu/oxi';

/** The head every editor page gets on the site. */
function siteHead({ page, title, short, description }) {
  return `<title>${title}</title>
<meta name="description" content="${description}">
<meta property="og:type" content="website">
<meta property="og:title" content="${short}">
<meta property="og:description" content="${description}">
<meta property="og:image" content="${SITE}/oxi-logo.png">
<meta property="og:url" content="${SITE}/${page}">
<meta property="og:site_name" content="Oxidocs">
<meta name="twitter:card" content="summary_large_image">
<link rel="canonical" href="${SITE}/${page}">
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

// --- Word -------------------------------------------------------------------
{
  const p = editor('docs.html', 'docs.html');
  // web/docs.html loads the site's shared modules as '../docs/name.js'. The
  // site serves docs/ at its root, so those become './name.js'.
  p.map((html) => html.replace(/(['"])\.\.\/docs\//g, '$1./'));
  p.swap('the <title>', '<title>Oxidocs</title>', siteHead({
    page: 'docs.html',
    title: 'Oxidocs — Free Online Word (.docx) Viewer &amp; Editor in Your Browser',
    short: 'Oxidocs — Free Online Word (.docx) Viewer &amp; Editor',
    description: 'Open, view and edit Word .docx files directly in your browser with Word-faithful layout. Free, open-source, Rust + WebAssembly — no upload, no account, nothing leaves your device.',
  }) + '\n<link rel="icon" type="image/x-icon" href="./favicon.ico">');
  // After the page's own styles, so these win.
  p.swap('the end of the page styles', '</style>', `</style>
<style>
.tb a.logo{color:inherit;text-decoration:none}
.tb a.logo:hover{opacity:.8}
.tb .ra a.src{color:rgba(255,255,255,.9);text-decoration:none;padding:3px 7px;border-radius:3px;font-size:12px}
.tb .ra a.src:hover{background:rgba(255,255,255,.18)}
</style>`);
  p.swap('the logo', '<span class="logo">Oxidocs</span>',
    '<a class="logo" href="./index.html" title="Oxidocs">Oxidocs</a>');
  p.swap('the title bar buttons', '<button id="btnPdf">PDF</button>',
    `<button id="btnPdf">PDF</button>\n    <a class="src" href="${SOURCE}" target="_blank" rel="noopener" data-i18n="source">Source</a>`);
  p.done();
}

// --- Excel ------------------------------------------------------------------
{
  const p = editor('xlsx-demo.html', 'sheets.html');
  p.swap('the <title>', '<title>Oxi — Spreadsheet Demo</title>', siteHead({
    page: 'sheets.html',
    title: 'Oxicells — Free Online Excel (.xlsx) Viewer &amp; Editor in Your Browser',
    short: 'Oxicells — Free Online Excel (.xlsx) Viewer &amp; Editor',
    description: 'Open, edit, recalculate and save Excel .xlsx / .xlsm files directly in your browser, VBA macros included. Free, open-source, Rust + WebAssembly — no upload, no account, nothing leaves your device.',
  }));
  p.swap('the end of the page styles', '</style>', `</style>
<style>
header a.src{color:inherit;text-decoration:none;opacity:.85;font-size:13px;padding:5px 8px;border-radius:4px}
header a.src:hover{opacity:1;background:rgba(255,255,255,.18)}
</style>`);
  p.swap('the language buttons', '<span class="langs">',
    `<a class="src" href="${SOURCE}" target="_blank" rel="noopener">Source</a>\n  <span class="langs">`);
  p.done();
}

// --- PowerPoint -------------------------------------------------------------
{
  const p = editor('index.html', 'slides.html');
  p.swap('the <title>', '<title>Oxi - Document Viewer &amp; Editor</title>', siteHead({
    page: 'slides.html',
    title: 'Oxislides — Free Online PowerPoint (.pptx) Viewer &amp; Editor in Your Browser',
    short: 'Oxislides — Free Online PowerPoint (.pptx) Viewer &amp; Editor',
    description: 'Open, edit and present PowerPoint .pptx files directly in your browser. Free, open-source, Rust + WebAssembly — no upload, no account, nothing leaves your device.',
  }));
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
    '<div class="qat">\n        <a class="home" href="./index.html" title="Oxidocs">Oxislides</a>');
  p.swap('the title bar buttons', '<div class="title-right">',
    `<div class="title-right">\n        <a class="src" href="${SOURCE}" target="_blank" rel="noopener">Source</a>`);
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
  p.done();
}
