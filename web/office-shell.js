// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

// The frame the Word, Excel and PowerPoint editors share: the title bar
// (.tb), the ribbon (.rtabs tabs over a .rib panel of .rg groups of .rb
// buttons), the font boxes, the colour buttons, the status bar (.sb) and one
// set of icons (<svg><use href="#i-..."/></svg>). The Word editor's look is
// the pattern; each page loads this first, in <head>, and gives only its
// own colour after it:
//
//   :root { --accent: #C43E1C; --accent-h: ...; --accent-l: ...; }
//
// It is a script rather than a stylesheet because the pages travel as they
// are -- into the VS Code extension (editors/vscode/scripts/sync-web.js copies
// the .js files a page names), the site and the desktop app -- and a script
// tag is the one reference all of them follow.

(function () {
  'use strict';
  const CSS = `
:root {
  --accent: #185ABD;
  --accent-h: #1048A0;
  --accent-l: #E6EEF9;
  --rib: #F3F3F3;
  --rib-b: #D6D6D6;
  --txt: #333;
  --bg: #E8E8E8;
  --shad: 0 1px 4px rgba(0,0,0,.18);
  --hover: #E0E0E0;
  --grp: #D0D0D0;
  --act: #D0D8E8;
  --act-b: #9DB2D6;
}
/* Title bar */
.tb{display:flex;align-items:center;height:32px;background:var(--accent);color:#fff;padding:0 12px;font-size:12px;user-select:none;flex-shrink:0}
.tb .logo{font-weight:700;margin-right:10px;letter-spacing:.5px}
.tb .qat{display:flex;gap:2px;margin-right:14px}
.tb .qat button svg,.tb .ra button svg{width:16px;height:16px;vertical-align:middle}
.tb .qat button,.tb .ra button{background:none;border:none;color:rgba(255,255,255,.9);cursor:pointer;padding:3px 7px;border-radius:3px;font-size:13px}
.tb .qat button:hover,.tb .ra button:hover{background:rgba(255,255,255,.18)}
.tb .dn{flex:1;text-align:center;opacity:.95;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
/* The name gives way first: on a phone the buttons beside it kept their room
   and the name broke into one character per line down the bar, and so did the
   buttons' own labels. */
.tb .ra{display:flex;align-items:center;gap:4px;flex-shrink:0}
.tb .ra>*{white-space:nowrap}
.tb .ra select{background:rgba(255,255,255,.15);color:#fff;border:1px solid rgba(255,255,255,.3);border-radius:3px;font-size:11px;padding:1px 4px;cursor:pointer}
.tb .ra select option{color:#333;background:#fff}
/* The site makes the name a link home and adds links beside the buttons. */
.tb a.logo{color:inherit;text-decoration:none}
.tb a.logo:hover{opacity:.8}
.tb .ra a.src{color:rgba(255,255,255,.9);text-decoration:none;padding:3px 7px;border-radius:3px;font-size:12px}
.tb .ra a.src:hover{background:rgba(255,255,255,.18)}

/* Ribbon tabs */
.rtabs{display:flex;align-items:flex-end;background:var(--accent);padding:0 8px;flex-shrink:0;height:26px;position:relative}
.rtabs button{background:none;border:none;color:#fff;font:inherit;font-size:13px;padding:5px 14px;cursor:pointer;border-radius:4px 4px 0 0}
.rtabs button:hover{color:#fff;background:rgba(255,255,255,.1)}
.rtabs button.active{background:var(--rib);color:var(--txt);font-weight:500}
.rtabs button.ftab{font-weight:600}
.rtabs button.ctx{display:none;color:#FFE58F}
.rtabs button.ctx.on{display:block}
.rtabs button.ctx.active{color:var(--txt)}
/* File menu (Word-style dropdown) */
.fmenu{display:none;position:absolute;top:26px;left:8px;z-index:300;background:#fff;border:1px solid #ccc;border-radius:0 0 6px 6px;box-shadow:0 6px 24px rgba(0,0,0,.25);min-width:250px;padding:6px;flex-direction:column}
.fmenu.show{display:flex}
.fmenu .fm-item{display:flex;align-items:center;gap:10px;background:none;border:none;font:inherit;font-size:13px;color:var(--txt);padding:8px 12px;border-radius:4px;cursor:pointer;text-align:left;width:100%}
.fmenu .fm-item:hover{background:var(--accent-l);color:var(--txt)}
.fmenu .fm-item.dis{opacity:.4;pointer-events:none}
.fmenu .fm-item .fi{width:20px;text-align:center;font-size:14px;flex-shrink:0}
.fm-sep{height:1px;background:#E4E4E4;margin:4px 8px}
/* Ribbon panel */
.rib{background:var(--rib);border-bottom:1px solid var(--rib-b);padding:4px 10px 5px;display:flex;gap:2px;align-items:stretch;flex-shrink:0;min-height:82px}
.rg{display:flex;flex-direction:column;border-right:1px solid var(--grp);padding:0 8px}
.rg:last-child{border-right:none}
.rg-l{font-size:9px;color:#888;text-align:center;margin-top:auto;padding-top:2px;user-select:none}
.rr{display:flex;gap:1px;align-items:center}
.rc{display:flex;flex-direction:column;gap:1px}

/* Buttons */
.rb{background:none;border:1px solid transparent;cursor:pointer;padding:3px 5px;border-radius:3px;color:var(--txt);display:inline-flex;align-items:center;justify-content:center;min-width:24px;min-height:24px;font:inherit;font-size:13px;line-height:1}
.rb:hover{background:var(--hover);border-color:#C0C0C0}
.rb.active{background:var(--act);border-color:var(--act-b)}
.rb svg{width:16px;height:16px;pointer-events:none}
.rb.lg{padding:4px 10px;font-size:12px;gap:4px}
.rb.big{flex-direction:column;gap:3px;padding:5px 10px;font-size:11px;height:100%;min-height:52px}
.rb.big svg{width:20px;height:20px}
.rb.sm{justify-content:flex-start;gap:5px;font-size:11px;padding:2px 6px}
.rb.sm svg{width:13px;height:13px}
.font-sel,.size-sel{font:inherit;font-size:12px;padding:1px 4px;border:1px solid #C0C0C0;border-radius:2px;height:24px;background:#fff;cursor:pointer;color:#333}
.font-sel{width:130px}
.size-sel{width:46px;text-align:center}
/* Color */
.cb{position:relative;display:inline-flex;flex-direction:column;align-items:center;background:none;border:1px solid transparent;cursor:pointer;padding:2px 5px;border-radius:3px;font-size:14px;min-width:28px;min-height:24px;font-weight:700;color:var(--txt)}
.cb:hover{background:var(--hover);border-color:#C0C0C0}
.cb .bar{height:3px;width:16px;border-radius:1px}
.cpop{display:none;position:absolute;top:100%;left:0;z-index:200;background:#fff;border:1px solid #ccc;border-radius:4px;padding:8px;box-shadow:0 4px 12px rgba(0,0,0,.2);gap:2px;flex-wrap:wrap;width:160px}
.cpop.show{display:flex}
.cpop .sw{width:16px;height:16px;border:1px solid #ddd;border-radius:2px;cursor:pointer;padding:0}
.cpop .sw:hover{border-color:#333;transform:scale(1.15)}
/* Status bar */
.sb{display:flex;align-items:center;height:22px;background:var(--accent);color:#fff;padding:0 14px;font-size:11px;flex-shrink:0;gap:16px}
.sb .sep{opacity:.3}
.sb>span{white-space:nowrap}
.sb #statusText{min-width:0;overflow:hidden;text-overflow:ellipsis}
.sb .zg{margin-left:auto;display:flex;align-items:center;gap:6px}
.sb input[type="range"]{width:90px;accent-color:#fff;height:4px}
.sb .zg .rb{color:#fff;min-width:auto;min-height:auto;padding:0 4px;font-size:10px}
@media(max-width:768px){
  .tb{height:44px;padding:0 8px}
  .tb .qat{margin-right:6px}
  .tb .qat button,.tb .ra button{padding:6px 6px;font-size:14px}
  .tb .logo{font-size:14px}
  .sb{height:28px;font-size:12px}
}
`;

  const ICONS = `<svg id="oxi-shell-icons" style="display:none" xmlns="http://www.w3.org/2000/svg">
  <symbol id="i-save" viewBox="0 0 16 16"><path fill="currentColor" d="M2 2a1 1 0 0 1 1-1h8.5L14 3.5V13a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1V2zm3 0v3h5V2H5zm3 7a2 2 0 1 0 0 4 2 2 0 0 0 0-4z"/></symbol>
  <symbol id="i-undo" viewBox="0 0 16 16"><path fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" d="M4 7h6a3 3 0 0 1 0 6H9M4 7l3-3M4 7l3 3"/></symbol>
  <symbol id="i-redo" viewBox="0 0 16 16"><path fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" d="M12 7H6a3 3 0 0 0 0 6h1M12 7l-3-3M12 7l-3 3"/></symbol>
  <symbol id="i-b" viewBox="0 0 16 16"><path fill="currentColor" d="M5 2.5h3.8c1.7 0 2.9 1 2.9 2.5 0 1-.6 1.8-1.5 2.1 1.1.3 1.8 1.3 1.8 2.4 0 1.7-1.3 2.8-3.2 2.8H5V2.5zm2 4h1.5c.7 0 1.1-.4 1.1-1s-.4-1-1.1-1H7v2zm0 2v2.5h1.8c.8 0 1.3-.5 1.3-1.2 0-.8-.5-1.3-1.3-1.3H7z"/></symbol>
  <symbol id="i-i" viewBox="0 0 16 16"><path fill="currentColor" d="M6 2h6v1.5h-2.2L7.2 12.5H9.5V14H4v-1.5h2.1l2.6-9H6V2z"/></symbol>
  <symbol id="i-u" viewBox="0 0 16 16"><path fill="currentColor" d="M4 2v5.5a4 4 0 0 0 8 0V2h-1.5v5.5a2.5 2.5 0 0 1-5 0V2H4zM3 13h10v1.5H3V13z"/></symbol>
  <symbol id="i-s" viewBox="0 0 16 16"><path fill="currentColor" d="M5.5 3C6.2 2.4 7 2 8.2 2c1.8 0 3 1 3 2.5 0 .7-.3 1.3-.7 1.7H9c.4-.3.7-.7.7-1.2 0-.7-.6-1.2-1.5-1.2-.7 0-1.3.3-1.7.7L5.5 3zM3 7.5h10V9H3V7.5zm7 2.5c-.3.4-.8.7-1.5.8-.8.1-1.3-.1-1.7-.4l-1 1.3c.6.5 1.4.8 2.5.8 1.5 0 2.7-.8 3-2h-1.3z"/></symbol>
  <symbol id="i-al" viewBox="0 0 16 16"><path fill="currentColor" d="M2 3h12v1.5H2V3zm0 3h8v1.5H2V6zm0 3h10v1.5H2V9zm0 3h6v1.5H2V12z"/></symbol>
  <symbol id="i-ac" viewBox="0 0 16 16"><path fill="currentColor" d="M2 3h12v1.5H2V3zm3 3h6v1.5H5V6zm1 3h4v1.5H6V9zm-1 3h6v1.5H5V12z"/></symbol>
  <symbol id="i-ar" viewBox="0 0 16 16"><path fill="currentColor" d="M2 3h12v1.5H2V3zm6 3h6v1.5H8V6zm4 3h-6v1.5h8V9zM10 12h4v1.5H8V12z"/></symbol>
  <symbol id="i-aj" viewBox="0 0 16 16"><path fill="currentColor" d="M2 3h12v1.5H2V3zm0 3h12v1.5H2V6zm0 3h12v1.5H2V9zm0 3h12v1.5H2V12z"/></symbol>
  <symbol id="i-ls" viewBox="0 0 16 16"><path fill="currentColor" d="M6 3h8v1.5H6V3zm0 4h8v1.5H6V7zm0 4h8v1.5H6V11zM3.5 4l-2 2.5h1.5v3H1.5L3.5 12l2-2.5H4v-3h1.5L3.5 4z"/></symbol>
  <symbol id="i-row-above" viewBox="0 0 16 16"><rect x="2" y="8" width="12" height="6" fill="none" stroke="currentColor" stroke-width="1.2"/><line x1="6" y1="8" x2="6" y2="14" stroke="currentColor"/><line x1="10" y1="8" x2="10" y2="14" stroke="currentColor"/><path d="M8 1v5M5.5 3.5h5" stroke="currentColor" stroke-width="1.4"/></symbol>
  <symbol id="i-row-below" viewBox="0 0 16 16"><rect x="2" y="2" width="12" height="6" fill="none" stroke="currentColor" stroke-width="1.2"/><line x1="6" y1="2" x2="6" y2="8" stroke="currentColor"/><line x1="10" y1="2" x2="10" y2="8" stroke="currentColor"/><path d="M8 10v5M5.5 12.5h5" stroke="currentColor" stroke-width="1.4"/></symbol>
  <symbol id="i-col-left" viewBox="0 0 16 16"><rect x="8" y="2" width="6" height="12" fill="none" stroke="currentColor" stroke-width="1.2"/><line x1="8" y1="6" x2="14" y2="6" stroke="currentColor"/><line x1="8" y1="10" x2="14" y2="10" stroke="currentColor"/><path d="M1 8h5M3.5 5.5v5" stroke="currentColor" stroke-width="1.4"/></symbol>
  <symbol id="i-col-right" viewBox="0 0 16 16"><rect x="2" y="2" width="6" height="12" fill="none" stroke="currentColor" stroke-width="1.2"/><line x1="2" y1="6" x2="8" y2="6" stroke="currentColor"/><line x1="2" y1="10" x2="8" y2="10" stroke="currentColor"/><path d="M10 8h5M12.5 5.5v5" stroke="currentColor" stroke-width="1.4"/></symbol>
  <symbol id="i-del-row" viewBox="0 0 16 16"><rect x="2" y="5" width="12" height="6" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M5 3l6 10M11 3L5 13" stroke="#C42B1C" stroke-width="1.4"/></symbol>
  <symbol id="i-del-col" viewBox="0 0 16 16"><rect x="5" y="2" width="6" height="12" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M3 5l10 6M13 5L3 11" stroke="#C42B1C" stroke-width="1.4"/></symbol>
  <symbol id="i-del-tbl" viewBox="0 0 16 16"><rect x="2" y="2" width="12" height="12" rx="1" fill="none" stroke="currentColor" stroke-width="1.2"/><line x1="2" y1="8" x2="14" y2="8" stroke="currentColor"/><line x1="8" y1="2" x2="8" y2="14" stroke="currentColor"/><path d="M4 4l8 8M12 4l-8 8" stroke="#C42B1C" stroke-width="1.4"/></symbol>
  <symbol id="i-merge-cells" viewBox="0 0 16 16"><rect x="2" y="3" width="12" height="10" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M4 8h3M5.5 6.5L7 8 5.5 9.5M12 8H9M10.5 6.5L9 8l1.5 1.5" stroke="currentColor" stroke-width="1.1" fill="none"/></symbol>
  <symbol id="i-track" viewBox="0 0 16 16"><path d="M3 12.5l1-3.5 7-7 2.5 2.5-7 7z" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M2 14.5h12" stroke="#C42B1C" stroke-width="1.4"/></symbol>
  <symbol id="i-accept" viewBox="0 0 16 16"><rect x="2" y="3" width="12" height="10" rx="1" fill="none" stroke="currentColor" stroke-width="1.1"/><path d="M5 8.2l2 2 4-4.4" fill="none" stroke="#1E7B34" stroke-width="1.6"/></symbol>
  <symbol id="i-reject" viewBox="0 0 16 16"><rect x="2" y="3" width="12" height="10" rx="1" fill="none" stroke="currentColor" stroke-width="1.1"/><path d="M5.5 5.5l5 5M10.5 5.5l-5 5" stroke="#C42B1C" stroke-width="1.6"/></symbol>
  <symbol id="i-prev" viewBox="0 0 16 16"><path d="M10 3L5 8l5 5" fill="none" stroke="currentColor" stroke-width="1.6"/></symbol>
  <symbol id="i-next" viewBox="0 0 16 16"><path d="M6 3l5 5-5 5" fill="none" stroke="currentColor" stroke-width="1.6"/></symbol>
  <symbol id="i-sup" viewBox="0 0 16 16"><text x="1" y="14" font-size="12" font-family="Arial" fill="currentColor">x</text><text x="9" y="8" font-size="7" font-family="Arial" fill="currentColor">2</text></symbol>
  <symbol id="i-sub" viewBox="0 0 16 16"><text x="1" y="11" font-size="12" font-family="Arial" fill="currentColor">x</text><text x="9" y="15" font-size="7" font-family="Arial" fill="currentColor">2</text></symbol>
  <symbol id="i-clearfmt" viewBox="0 0 16 16"><text x="1" y="12" font-size="12" font-weight="bold" font-family="Arial" fill="currentColor">A</text><path d="M9.5 13.5l3-4.5 2.5 1.7-3 4.5H10z" fill="#E8A0C8" stroke="currentColor" stroke-width=".8"/></symbol>
  <symbol id="i-tbl" viewBox="0 0 16 16"><rect x="2" y="2" width="12" height="12" rx="1" fill="none" stroke="currentColor" stroke-width="1.3"/><line x1="2" y1="6" x2="14" y2="6" stroke="currentColor"/><line x1="2" y1="10" x2="14" y2="10" stroke="currentColor"/><line x1="6" y1="2" x2="6" y2="14" stroke="currentColor"/><line x1="10" y1="2" x2="10" y2="14" stroke="currentColor"/></symbol>
  <symbol id="i-link" viewBox="0 0 16 16"><path d="M6.5 9.5l3-3M7 4.5l1.2-1.2a2.6 2.6 0 0 1 3.7 3.7L10.7 8.2M9 11.5l-1.2 1.2a2.6 2.6 0 0 1-3.7-3.7L5.3 7.8" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round"/></symbol>
  <symbol id="i-fn" viewBox="0 0 16 16"><path d="M2 4h8M2 7h8M2 10h5" stroke="currentColor" stroke-width="1.2" fill="none"/><path d="M2.5 13.5h4" stroke="currentColor" stroke-width="1"/><text x="10.5" y="7" font-size="7" font-family="sans-serif" fill="currentColor">1</text></symbol>
  <symbol id="i-cm" viewBox="0 0 16 16"><path d="M2.5 3h11v7.5H7l-3 2.5v-2.5H2.5z" fill="none" stroke="currentColor" stroke-width="1.2" stroke-linejoin="round"/></symbol>
  <symbol id="i-hdr" viewBox="0 0 16 16"><rect x="2.5" y="1.5" width="11" height="13" rx="1" fill="none" stroke="currentColor" stroke-width="1.1"/><path d="M4.5 4h7" stroke="currentColor" stroke-width="1.6"/><path d="M4.5 7.5h7M4.5 10h5" stroke="currentColor" stroke-width=".8" opacity=".6"/></symbol>
  <symbol id="i-ftr" viewBox="0 0 16 16"><rect x="2.5" y="1.5" width="11" height="13" rx="1" fill="none" stroke="currentColor" stroke-width="1.1"/><path d="M4.5 4.5h7M4.5 7h5" stroke="currentColor" stroke-width=".8" opacity=".6"/><path d="M4.5 12h7" stroke="currentColor" stroke-width="1.6"/></symbol>
  <symbol id="i-merge" viewBox="0 0 16 16"><path fill="currentColor" d="M2 4h5v1H2zm0 3h5v1H2zm0 3h5v1H2z"/><path fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" d="M10 5l3 3-3 3"/></symbol>
  <symbol id="i-fld" viewBox="0 0 16 16"><rect x="1.5" y="4" width="13" height="8" rx="1.5" fill="none" stroke="currentColor" stroke-width="1.1"/><text x="8" y="10.4" text-anchor="middle" font-size="6" font-family="sans-serif" fill="currentColor">{ }</text></symbol>
  <symbol id="i-img" viewBox="0 0 16 16"><rect x="1.5" y="2.5" width="13" height="11" rx="1" fill="none" stroke="currentColor" stroke-width="1.2"/><circle cx="5" cy="6" r="1.5" fill="currentColor"/><path d="M1.5 11l3-3 2 2 3-4 5 5z" fill="currentColor" opacity=".4"/></symbol>
  <symbol id="i-color" viewBox="0 0 16 16"><path fill="currentColor" d="M8 1L3 11h2l1-2.5h4L11 11h2L8 1zm-1.2 6L8 4l1.2 3H6.8z"/></symbol>
  <symbol id="i-ul" viewBox="0 0 16 16"><circle cx="3" cy="4" r="1.3" fill="currentColor"/><circle cx="3" cy="8" r="1.3" fill="currentColor"/><circle cx="3" cy="12" r="1.3" fill="currentColor"/><path fill="currentColor" d="M6 3h8v1.5H6V3zm0 4h8v1.5H6V7zm0 4h8v1.5H6V11z"/></symbol>
  <symbol id="i-ol" viewBox="0 0 16 16"><text x="1" y="5" fill="currentColor" font-size="5" font-weight="700">1.</text><text x="1" y="9" fill="currentColor" font-size="5" font-weight="700">2.</text><text x="1" y="13" fill="currentColor" font-size="5" font-weight="700">3.</text><path fill="currentColor" d="M6 3h8v1.5H6V3zm0 4h8v1.5H6V7zm0 4h8v1.5H6V11z"/></symbol>
  <symbol id="i-indent" viewBox="0 0 16 16"><path fill="currentColor" d="M6 3h8v1.5H6zm0 4h8v1.5H6zm0 4h8v1.5H6z"/><path fill="currentColor" d="M2 5l3 3-3 3z"/></symbol>
  <symbol id="i-outdent" viewBox="0 0 16 16"><path fill="currentColor" d="M6 3h8v1.5H6zm0 4h8v1.5H6zm0 4h8v1.5H6z"/><path fill="currentColor" d="M5 5l-3 3 3 3z"/></symbol>
  <symbol id="i-paste" viewBox="0 0 16 16"><path fill="currentColor" d="M6 1h4a1 1 0 0 1 1 1h2a1 1 0 0 1 1 1v3h-1.5V4.5h-1.7A1 1 0 0 1 10 5H6a1 1 0 0 1-.8-.5H3.5V14h3v1.5H3a1 1 0 0 1-1-1V3a1 1 0 0 1 1-1h2a1 1 0 0 1 1-1zm0 1.5v1h4v-1H6z"/><rect x="8" y="7" width="6.5" height="8" rx="1" fill="none" stroke="currentColor" stroke-width="1.3"/></symbol>
  <symbol id="i-cut" viewBox="0 0 16 16"><path fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" d="M12.5 2.5 6.2 10.4M3.5 2.5l6.3 7.9"/><circle cx="4.6" cy="12" r="1.9" fill="none" stroke="currentColor" stroke-width="1.3"/><circle cx="11.4" cy="12" r="1.9" fill="none" stroke="currentColor" stroke-width="1.3"/></symbol>
  <symbol id="i-copy" viewBox="0 0 16 16"><rect x="2" y="2" width="9" height="11" rx="1" fill="none" stroke="currentColor" stroke-width="1.3"/><path fill="none" stroke="currentColor" stroke-width="1.3" d="M5.5 15H13a1 1 0 0 0 1-1V5.5"/></symbol>
  <symbol id="i-find" viewBox="0 0 16 16"><circle cx="6.5" cy="6.5" r="4.2" fill="none" stroke="currentColor" stroke-width="1.5"/><path d="M9.6 9.6L14 14" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></symbol>
  <symbol id="i-slide-new" viewBox="0 0 16 16"><rect x="1" y="2" width="11" height="8" rx=".8" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M12.5 9.5v5.5M9.75 12.25h5.5" stroke="currentColor" stroke-width="1.5"/></symbol>
  <symbol id="i-slide-dup" viewBox="0 0 16 16"><rect x="4" y="5" width="10.5" height="8" rx=".8" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M1.5 10.5V3.2a.8.8 0 0 1 .8-.8h9.2" fill="none" stroke="currentColor" stroke-width="1.2"/></symbol>
  <symbol id="i-trash" viewBox="0 0 16 16"><path d="M2.5 4h11M6.2 4V2.3h3.6V4M4 4l.7 10h6.6l.7-10" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linejoin="round"/><path d="M6.8 6.5v5M9.2 6.5v5" stroke="currentColor"/></symbol>
  <symbol id="i-fill" viewBox="0 0 16 16"><path d="M6.5 1.8l5.6 5.6-4.9 4.9a1 1 0 0 1-1.4 0L1.6 8.1a1 1 0 0 1 0-1.4z" fill="none" stroke="currentColor" stroke-width="1.2" stroke-linejoin="round"/><path d="M2 7.6h10" stroke="currentColor"/><path d="M13.6 9.4s1.3 1.6 1.3 2.4a1.3 1.3 0 0 1-2.6 0c0-.8 1.3-2.4 1.3-2.4z" fill="currentColor"/></symbol>
  <symbol id="i-nofill" viewBox="0 0 16 16"><rect x="2.5" y="2.5" width="11" height="11" rx="1" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M3 13L13 3" stroke="#C42B1C" stroke-width="1.4"/></symbol>
  <symbol id="i-textbox" viewBox="0 0 16 16"><rect x="1.5" y="2.5" width="13" height="11" rx="1" fill="none" stroke="currentColor" stroke-width="1.1" stroke-dasharray="2 1.2"/><path d="M5 5.5h6M8 5.5v6" stroke="currentColor" stroke-width="1.5"/></symbol>
  <symbol id="i-theme" viewBox="0 0 16 16"><rect x="1.5" y="2.5" width="13" height="11" rx="1" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M3.5 5.2h7" stroke="currentColor" stroke-width="1.4"/><rect x="3.5" y="8.5" width="3" height="3" fill="#C43E1C"/><rect x="6.5" y="8.5" width="3" height="3" fill="#185ABD"/><rect x="9.5" y="8.5" width="3" height="3" fill="#107C41"/></symbol>
  <symbol id="i-variant" viewBox="0 0 16 16"><circle cx="5.5" cy="6" r="3.3" fill="#E39A8A"/><circle cx="10.5" cy="6" r="3.3" fill="#8FB0E6" opacity=".9"/><circle cx="8" cy="10.5" r="3.3" fill="#8DCB9F" opacity=".9"/></symbol>
  <symbol id="i-play" viewBox="0 0 16 16"><path d="M4 2.5v11l9-5.5z" fill="currentColor"/></symbol>
  <symbol id="i-play-cur" viewBox="0 0 16 16"><rect x="1.5" y="3" width="13" height="10" rx="1" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M6.5 5.5v5l4-2.5z" fill="currentColor"/></symbol>
  <symbol id="i-presenter" viewBox="0 0 16 16"><rect x="1.5" y="2" width="13" height="9" rx="1" fill="none" stroke="currentColor" stroke-width="1.2"/><rect x="3.5" y="4" width="5" height="5" fill="currentColor" opacity=".35"/><path d="M8 11v3M5 14.5h6" stroke="currentColor" stroke-width="1.3"/></symbol>
  <symbol id="i-sort" viewBox="0 0 16 16"><path d="M4.5 2v11M2 10.5l2.5 2.5 2.5-2.5" fill="none" stroke="currentColor" stroke-width="1.3"/><text x="8.5" y="7" font-size="6.5" font-family="Arial" font-weight="700" fill="currentColor">A</text><text x="8.5" y="14.5" font-size="6.5" font-family="Arial" font-weight="700" fill="currentColor">Z</text></symbol>
  <symbol id="i-filter" viewBox="0 0 16 16"><path d="M2 2.5h12L9.4 8v5l-2.8 1.5V8z" fill="none" stroke="currentColor" stroke-width="1.2" stroke-linejoin="round"/></symbol>
  <symbol id="i-borders" viewBox="0 0 16 16"><rect x="2" y="2" width="12" height="12" fill="none" stroke="currentColor" stroke-width="1" stroke-dasharray="1.5 1"/><path d="M2 8h12M8 2v12" stroke="currentColor" stroke-width=".8" stroke-dasharray="1.5 1"/><path d="M1.5 14h13" stroke="currentColor" stroke-width="1.8"/></symbol>
  <symbol id="i-wrap" viewBox="0 0 16 16"><path d="M2 3.5h12M2 7.5h9a2.2 2.2 0 0 1 0 4.4H8M2 11.9h3" fill="none" stroke="currentColor" stroke-width="1.3"/><path d="M9.6 10.2l-1.8 1.7 1.8 1.7" fill="none" stroke="currentColor" stroke-width="1.3"/></symbol>
  <symbol id="i-chart" viewBox="0 0 16 16"><path d="M1.5 14.2h13" stroke="currentColor" stroke-width="1.2"/><rect x="3" y="8" width="2.6" height="5.6" fill="currentColor"/><rect x="6.8" y="3.5" width="2.6" height="10.1" fill="currentColor" opacity=".7"/><rect x="10.6" y="6" width="2.6" height="7.6" fill="currentColor" opacity=".45"/></symbol>
  <symbol id="i-fx" viewBox="0 0 16 16"><text x="1.5" y="12.5" font-size="11" font-style="italic" font-family="Georgia,serif" fill="currentColor">fx</text></symbol>
  <symbol id="i-sum" viewBox="0 0 16 16"><path d="M12.5 2.5h-9l5 5.5-5 5.5h9" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"/></symbol>
  <symbol id="i-grid" viewBox="0 0 16 16"><path d="M1.5 5.5h13M1.5 10.5h13M5.5 1.5v13M10.5 1.5v13" stroke="currentColor" stroke-width="1" stroke-dasharray="1.5 1"/></symbol>
  <symbol id="i-macro" viewBox="0 0 16 16"><rect x="1.5" y="2.5" width="13" height="11" rx="1" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M5 6l-2 2 2 2M11 6l2 2-2 2M9 5l-2 6" fill="none" stroke="currentColor" stroke-width="1.2" stroke-linecap="round"/></symbol>
  <symbol id="i-num" viewBox="0 0 16 16"><text x="8" y="12" text-anchor="middle" font-size="10" font-family="Arial" font-weight="700" fill="currentColor">%</text></symbol>
  <symbol id="i-comma" viewBox="0 0 16 16"><text x="8" y="12" text-anchor="middle" font-size="11" font-family="Arial" font-weight="700" fill="currentColor">,</text></symbol>
  <symbol id="i-dec-up" viewBox="0 0 16 16"><text x="1" y="8" font-size="6.5" font-family="Arial" fill="currentColor">.0</text><text x="5" y="14.5" font-size="6.5" font-family="Arial" fill="currentColor">.00</text><path d="M2.5 11l2-1.5v3z" fill="currentColor"/></symbol>
  <symbol id="i-dec-down" viewBox="0 0 16 16"><text x="1" y="8" font-size="6.5" font-family="Arial" fill="currentColor">.00</text><text x="5" y="14.5" font-size="6.5" font-family="Arial" fill="currentColor">.0</text><path d="M4.5 11l-2-1.5v3z" fill="currentColor"/></symbol>
  <symbol id="i-zoom-in" viewBox="0 0 16 16"><circle cx="6.5" cy="6.5" r="4.2" fill="none" stroke="currentColor" stroke-width="1.4"/><path d="M9.6 9.6L14 14" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/><path d="M4.5 6.5h4M6.5 4.5v4" stroke="currentColor" stroke-width="1.2"/></symbol>
  <symbol id="i-zoom-out" viewBox="0 0 16 16"><circle cx="6.5" cy="6.5" r="4.2" fill="none" stroke="currentColor" stroke-width="1.4"/><path d="M9.6 9.6L14 14" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/><path d="M4.5 6.5h4" stroke="currentColor" stroke-width="1.2"/></symbol>
  <symbol id="i-margins" viewBox="0 0 16 16"><rect x="2.5" y="1.5" width="11" height="13" rx=".8" fill="none" stroke="currentColor" stroke-width="1.2"/><rect x="4.5" y="3.5" width="7" height="9" fill="none" stroke="currentColor" stroke-width=".8" stroke-dasharray="1.2 .8"/></symbol>
  <symbol id="i-orient" viewBox="0 0 16 16"><rect x="1.5" y="4.5" width="9" height="10" rx=".8" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M7 1.5h5.5a2 2 0 0 1 2 2V8" fill="none" stroke="currentColor" stroke-width="1.1"/><path d="M13 6.5l1.5 1.8 1.5-1.8" fill="none" stroke="currentColor" stroke-width="1.1"/></symbol>
  <symbol id="i-size" viewBox="0 0 16 16"><rect x="3" y="1.5" width="10" height="13" rx=".8" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M5.5 11.5l5-5M8.5 6.5h2v2M7.5 11.5h-2v-2" fill="none" stroke="currentColor" stroke-width="1.1"/></symbol>
  <symbol id="i-read" viewBox="0 0 16 16"><path d="M8 3.5C6.5 2.5 4 2.3 1.5 2.8v10c2.5-.5 5 -.3 6.5.7 1.5-1 4-1.2 6.5-.7v-10C12 2.3 9.5 2.5 8 3.5zM8 3.5v10" fill="none" stroke="currentColor" stroke-width="1.2" stroke-linejoin="round"/></symbol>
  <symbol id="i-print-layout" viewBox="0 0 16 16"><rect x="3" y="1.5" width="10" height="13" rx=".8" fill="none" stroke="currentColor" stroke-width="1.2"/><path d="M5 4.5h6M5 7h6M5 9.5h4" stroke="currentColor"/></symbol>
  <symbol id="i-signature" viewBox="0 0 16 16"><path d="M2 12c2-1 2.5-5 4.2-5s.3 4.2 2 4.2 1.8-2.4 3.2-2.4 1 1.7 2.6 1.7" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round"/><path d="M1.5 14.5h13" stroke="currentColor"/></symbol>
  <symbol id="i-stamp" viewBox="0 0 16 16"><circle cx="8" cy="8" r="6" fill="none" stroke="#C42B1C" stroke-width="1.4"/><text x="8" y="10.6" text-anchor="middle" font-size="7" fill="#C42B1C" font-family="sans-serif">印</text></symbol>
</svg>`;

  // Loaded from <head>: the rules go in where this script stands, so the
  // page's own <style> after it still has the last word.
  const style = document.createElement('style');
  style.id = 'oxi-shell-css';
  style.textContent = CSS;
  document.head.appendChild(style);

  function addIcons() {
    if (!document.getElementById('oxi-shell-icons')) {
      document.body.insertAdjacentHTML('afterbegin', ICONS);
    }
  }
  if (document.body) addIcons();
  else document.addEventListener('DOMContentLoaded', addIcons);

  /** The markup for icon `id` of the shared set, e.g. icon('i-b'). */
  function icon(id) {
    return '<svg><use href="#' + id + '"/></svg>';
  }
  window.OxiShell = { icon };
})();
