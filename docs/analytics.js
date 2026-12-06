// Oxi site analytics — Google Analytics 4 (gtag.js)
// Shared by all pages via <script src="analytics.js" defer>.
// Equivalent to the official gtag snippet for the ID below.
//
// On the site's editor pages it also counts what visitors do, so that a visit
// can be told from a use. Only the kind of action and a file's extension are
// sent: never a file name, its size or anything from inside it. The editors
// themselves (web/*.html, which the VS Code extension also ships) carry no
// analytics; these listeners watch them from outside.
//
//   file_open   a file chosen or dropped     file_type: docx | xlsx | ...
//                                             method: pick | drop
//   open_sample the built-in sample opened
//   first_edit  the first typing into a page, cell or slide
//   export_pdf  a PDF export started
//   save_file   a save or download started
//   print       print started
(function () {
  var GA_ID = 'G-87LWCWJ65R';
  if (!GA_ID || navigator.doNotTrack === '1') return;
  var s = document.createElement('script');
  s.async = true;
  s.src = 'https://www.googletagmanager.com/gtag/js?id=' + GA_ID;
  document.head.appendChild(s);
  window.dataLayer = window.dataLayer || [];
  function gtag() { window.dataLayer.push(arguments); }
  window.gtag = gtag;
  gtag('js', new Date());
  gtag('config', GA_ID);

  // Buttons of docs.html (Word), sheets.html (Excel) and slides.html
  // (PowerPoint), by id, and the event each one counts as.
  var ACTIONS = {
    btnPdf: 'export_pdf', fmExport: 'export_pdf', pdf: 'export_pdf',
    bsExportPdf: 'export_pdf', bsExportThisPdf: 'export_pdf',
    btnSave: 'save_file', fmSave: 'save_file', save: 'save_file',
    qatSave: 'save_file', btnDownload: 'save_file',
    fmPrint: 'print',
    reset: 'open_sample',
  };

  function extensions(files) {
    var seen = {};
    for (var i = 0; i < files.length; i++) {
      var m = /\.([a-z0-9]{1,5})$/i.exec(files[i].name || '');
      seen[m ? m[1].toLowerCase() : 'other'] = true;
    }
    return Object.keys(seen);
  }

  function opened(files, method) {
    if (!files || !files.length) return;
    var types = extensions(files);
    for (var i = 0; i < types.length; i++) {
      gtag('event', 'file_open', { file_type: types[i], method: method });
    }
  }

  document.addEventListener('change', function (e) {
    var t = e.target;
    if (t && t.type === 'file') opened(t.files, 'pick');
  }, true);

  document.addEventListener('drop', function (e) {
    if (e.dataTransfer) opened(e.dataTransfer.files, 'drop');
  }, true);

  document.addEventListener('click', function (e) {
    var b = e.target && e.target.closest ? e.target.closest('button[id]') : null;
    if (b && !b.disabled && Object.prototype.hasOwnProperty.call(ACTIONS, b.id)) {
      gtag('event', ACTIONS[b.id]);
    }
  }, true);

  // The first edit of a page view: typing into a page, a cell or a slide.
  // Word takes keys in an unnamed textarea, Excel in #entry and #formula,
  // PowerPoint in editable runs. Dialog fields, find, zoom and the like do
  // not count.
  function editor(t) {
    return t.isContentEditable || t.id === 'entry' || t.id === 'formula' ||
      (t.tagName === 'TEXTAREA' && !t.id);
  }
  var edited = false;
  function edit(e) {
    var t = e.target;
    if (edited || !t || !editor(t)) return;
    edited = true;
    gtag('event', 'first_edit');
  }
  document.addEventListener('input', edit, true);
  document.addEventListener('compositionend', edit, true);
  // Word handles typing on keydown and cancels it, so no input event follows:
  // count a character, Backspace, Delete or Enter in its textarea.
  document.addEventListener('keydown', function (e) {
    var t = e.target;
    if (!t || t.tagName !== 'TEXTAREA' || t.id || e.ctrlKey || e.metaKey || e.altKey) return;
    if ((e.key && e.key.length === 1) || e.key === 'Backspace' || e.key === 'Delete' || e.key === 'Enter') edit(e);
  }, true);
})();
