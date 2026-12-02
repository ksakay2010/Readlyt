/* js/viewers.js: client-side renderers. File bytes never leave the browser. */

const VIEWERS = (() => {
  // ---- Tunables ----
  const PDFJS_WORKER_URL = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  const TEXT_MAX_LINES = 20000;   // safety cap for very large .txt files
  const SHEET_PAGE = 500;         // data rows added per "show more" press
  const MAX_CANVAS_PX = 4096;     // cap per PDF page canvas dimension (memory safety)

  // ---- Signatures & messages ----
  const OLE_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]; // legacy Office / encrypted OOXML
  const ZIP_MAGIC = [0x50, 0x4b, 0x03, 0x04];                           // .docx / .xlsx are zip packages

  const LEGACY_DOC = 'Legacy Word files (.doc, Word 97–2003) can\'t be displayed in this tester build. Open the file in Word or Google Docs, choose Save As → .docx, then upload that copy.';
  const LEGACY_XLS = 'Legacy Excel files (.xls, Excel 97–2003) can\'t be displayed in this tester build. Save a copy as .xlsx in Excel or Google Sheets, then upload that copy.';
  const ENCRYPTED_DOCX = 'This Word file is password-protected or encrypted, so it can\'t be opened here. Remove the password in Word, save the file again, then retry. (If it\'s an old .doc renamed to .docx, see the legacy note above.)';
  const ENCRYPTED_XLSX = 'This workbook is password-protected or encrypted, so it can\'t be opened here. Remove the password in Excel or Google Sheets, save again, then retry.';
  const ENCRYPTED_PDF = 'This PDF is password-protected. Remove the password with a PDF app on your computer, then try again.';
  const CORRUPT_DOCX = 'This Word file appears to be corrupted or renamed from another format, so it could not be read.';
  const CORRUPT_XLSX = 'This spreadsheet appears to be corrupted or renamed from another format, so it could not be read.';
  const CORRUPT_PDF = 'This PDF appears to be corrupted or incomplete and could not be opened.';

  class ViewerError extends Error {}

  const KIND = new Map(Object.entries({
    pdf: 'pdf', docx: 'docx', doc: 'doc', xlsx: 'xlsx', xlsm: 'xlsx',
    xls: 'xls', csv: 'csv', txt: 'txt',
  }));

  function kindOf(name) {
    if (!name.includes('.')) return null;
    return KIND.get(name.split('.').pop().toLowerCase()) ?? null;
  }

  const matchesMagic = (buf, magic) => {
    const b = new Uint8Array(buf, 0, Math.min(magic.length, buf.byteLength));
    return b.length === magic.length && magic.every((v, i) => b[i] === v);
  };
  const isOLE = buf => matchesMagic(buf, OLE_MAGIC);
  const isZip = buf => matchesMagic(buf, ZIP_MAGIC);

  function requireLib(globalName, label) {
    if (!window[globalName]) {
      throw new ViewerError(`${label} didn't load. Check your internet connection, then refresh the page.`);
    }
  }

  /** BOM-aware decoding: UTF-8 → UTF-16 → fallback to Windows-1252. */
  function decodeText(buf) {
    const b = new Uint8Array(buf);
    if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) return new TextDecoder('utf-8').decode(b.subarray(3));
    if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le').decode(b.subarray(2));
    if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(b.subarray(2));
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(b);
    } catch {
      return new TextDecoder('windows-1252').decode(b);
    }
  }

  function looksBinary(buf) {
    const b = new Uint8Array(buf, 0, Math.min(buf.byteLength, 4096));
    if ((b[0] === 0xff && b[1] === 0xfe) || (b[0] === 0xfe && b[1] === 0xff)) return false;
    return b.includes(0);
  }

  /** Strip anything executable from mammoth's HTML and keep only safe links. */
  function sanitize(root) {
    root.querySelectorAll('script, iframe, object, embed, style, link, meta').forEach(n => n.remove());
    root.querySelectorAll('*').forEach(el => {
      for (const attr of [...el.attributes]) if (/^on/i.test(attr.name)) el.removeAttribute(attr.name);
    });
    root.querySelectorAll('a[href]').forEach(a => {
      const href = a.getAttribute('href') || '';
      if (/^https?:|^mailto:/i.test(href)) {
        a.target = '_blank';
        a.rel = 'noopener noreferrer';
      } else if (!href.startsWith('#')) {
        a.removeAttribute('href');
      }
    });
  }

  const tb = (label, onclick, opts = {}) => h('button', {
    class: 'tb-btn' + (opts.on ? ' on' : ''),
    type: 'button',
    title: opts.aria || label,
    'aria-label': opts.aria || label,
    'aria-pressed': opts.toggle ? String(!!opts.on) : null,
    onclick,
  }, label);

  const setOn = (btn, on) => {
    btn.classList.toggle('on', !!on);
    btn.setAttribute('aria-pressed', String(!!on));
  };

  // ============================================================
  // Dispatcher
  // ============================================================
  /** Renders into `host`, adds controls to `toolbar`. Returns { destroy? } or undefined. */
  async function render(kind, buf, host, toolbar) {
    switch (kind) {
      case 'pdf':  return renderPdf(buf, host, toolbar);
      case 'docx': return renderDocx(buf, host, toolbar);
      case 'xlsx': return renderSheets(buf, host, toolbar, false);
      case 'csv':  return renderSheets(buf, host, toolbar, true);
      case 'txt':  return renderText(buf, host, toolbar);
      case 'doc':  throw new ViewerError(LEGACY_DOC);
      case 'xls':  throw new ViewerError(LEGACY_XLS);
      default:     throw new ViewerError('This file type isn\'t supported.');
    }
  }

  // ============================================================
  // PDF (PDF.js): lazy canvases, page nav, zoom buttons, pinch-zoom
  // ============================================================
  async function renderPdf(buf, host, toolbar) {
    requireLib('pdfjsLib', 'The PDF engine');
    pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER_URL;

    let doc;
    try {
      doc = await pdfjsLib.getDocument({ data: new Uint8Array(buf.slice(0)) }).promise;
    } catch (e) {
      if (e?.name === 'PasswordException' || /password/i.test(e?.message ?? '')) throw new ViewerError(ENCRYPTED_PDF);
      throw new ViewerError(CORRUPT_PDF);
    }
    if (!doc.numPages) throw new ViewerError('This PDF has no pages.');

    host.classList.add('pdf-host');
    const state = { zoom: 1, cur: 1, destroyed: false };

    // Build a placeholder per page, sized by its real aspect ratio so scrolling doesn't jump.
    const pages = [];
    for (let n = 1; n <= doc.numPages; n++) {
      const page = await doc.getPage(n);
      const vp = page.getViewport({ scale: 1 });
      const slot = h('div', { class: 'pdf-slot', dataset: { n } });
      slot.style.aspectRatio = `${vp.width} / ${vp.height}`;
      pages.push({ n, page, vp, slot, rendered: false, task: null, token: null });
    }

    const stack = h('div', { class: 'pdf-stack' }, pages.map(p => p.slot));
    host.append(stack);

    // ---- Toolbar ----
    const pageIn = h('input', {
      class: 'tb-page', type: 'number', inputmode: 'numeric', min: 1, max: doc.numPages,
      value: 1, 'aria-label': 'Page number', onchange: e => goTo(parseInt(e.target.value, 10)),
    });
    const pageOf = h('span', { class: 'tb-muted', text: `of ${doc.numPages}` });
    const zoomLbl = h('span', { class: 'tb-muted', text: '100%' });
    toolbar.append(
      tb('‹ Prev', () => goTo(state.cur - 1), { aria: 'Previous page' }),
      pageIn, pageOf,
      tb('Next ›', () => goTo(state.cur + 1), { aria: 'Next page' }),
      h('span', { class: 'tb-sep' }),
      tb('−', () => setZoom(state.zoom - 0.25), { aria: 'Zoom out' }),
      zoomLbl,
      tb('+', () => setZoom(state.zoom + 0.25), { aria: 'Zoom in' }),
      tb('Fit', () => setZoom(1), { aria: 'Fit width' }),
    );

    // ---- Rendering ----
    const dpr = () => Math.min(window.devicePixelRatio || 1, 2);

    async function renderPage(p) {
      if (state.destroyed || p.rendered) return;
      p.rendered = true;
      const token = (p.token = {});
      let scale = (stack.clientWidth / p.vp.width) * dpr();
      scale = Math.min(scale, MAX_CANVAS_PX / Math.max(p.vp.width, p.vp.height));
      const vp = p.page.getViewport({ scale });
      const canvas = h('canvas', { class: 'pdf-canvas' });
      canvas.width = Math.floor(vp.width);
      canvas.height = Math.floor(vp.height);
      p.slot.replaceChildren(canvas);
      p.task = p.page.render({ canvasContext: canvas.getContext('2d', { alpha: false }), viewport: vp });
      try {
        await p.task.promise;
      } catch {
        if (p.token === token) { p.rendered = false; p.slot.replaceChildren(); }
      } finally {
        if (p.token === token) p.task = null;
      }
    }

    function unrender(p) {
      p.token = null;
      try { p.task?.cancel(); } catch { /* already finished */ }
      p.task = null;
      if (p.rendered) { p.slot.replaceChildren(); p.rendered = false; }
    }

    const io = new IntersectionObserver(entries => {
      for (const en of entries) {
        const p = pages[Number(en.target.dataset.n) - 1];
        if (en.isIntersecting) {
          renderPage(p);
        } else if (en.rootBounds) {
          const r = en.rootBounds, b = en.boundingClientRect;
          if (b.bottom < r.top - r.height || b.top > r.bottom + r.height) unrender(p);
        }
      }
    }, { root: host, rootMargin: '300px 0px' });

    function relayout() {
      if (state.destroyed) return;
      stack.style.width = Math.round(Math.max(160, host.clientWidth - 24) * state.zoom) + 'px';
      zoomLbl.textContent = Math.round(state.zoom * 100) + '%';
      for (const p of pages) {
        unrender(p);
        io.unobserve(p.slot);
        io.observe(p.slot);
      }
    }

    const ro = new ResizeObserver(() => relayout());
    ro.observe(host);
    for (const p of pages) io.observe(p.slot);

    // ---- Navigation & zoom ----
    function goTo(n, smooth = true) {
      const idx = Math.min(pages.length, Math.max(1, n || 1));
      const target = pages[idx - 1];
      const top = target.slot.getBoundingClientRect().top - host.getBoundingClientRect().top + host.scrollTop - 12;
      host.scrollTo({ top: Math.max(0, top), behavior: smooth ? 'smooth' : 'auto' });
    }

    let zoomRaf = 0;
    function setZoom(z, { live = false } = {}) {
      const anchor = state.cur;
      state.zoom = Math.min(4, Math.max(0.5, z));
      const apply = () => { relayout(); goTo(anchor, false); };
      if (live) {
        cancelAnimationFrame(zoomRaf);
        zoomRaf = requestAnimationFrame(apply);
      } else {
        apply();
      }
    }

    let scrollRaf = 0;
    const onScroll = () => {
      cancelAnimationFrame(scrollRaf);
      scrollRaf = requestAnimationFrame(() => {
        const mid = host.getBoundingClientRect().top + host.clientHeight * 0.3;
        let cur = 1;
        for (const p of pages) {
          if (p.slot.getBoundingClientRect().top <= mid) cur = p.n;
          else break;
        }
        if (cur !== state.cur) {
          state.cur = cur;
          pageIn.value = cur;
        }
      });
    };
    host.addEventListener('scroll', onScroll, { passive: true });

    // ---- Pinch-zoom (two fingers only; one finger keeps normal scrolling) ----
    const dist = t => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
    let pinch = null;
    const onTouchStart = e => {
      if (e.touches.length === 2) pinch = { d: Math.max(1, dist(e.touches)), z: state.zoom };
    };
    const onTouchMove = e => {
      if (!pinch || e.touches.length !== 2) return;
      e.preventDefault();
      setZoom(pinch.z * dist(e.touches) / pinch.d, { live: true });
    };
    const onTouchEnd = e => { if (e.touches.length < 2) pinch = null; };
    host.addEventListener('touchstart', onTouchStart, { passive: true });
    host.addEventListener('touchmove', onTouchMove, { passive: false });
    host.addEventListener('touchend', onTouchEnd, { passive: true });
    host.addEventListener('touchcancel', onTouchEnd, { passive: true });

    return {
      destroy() {
        state.destroyed = true;
        io.disconnect();
        ro.disconnect();
        pages.forEach(unrender);
        try { doc.destroy(); } catch { /* ignore */ }
      },
    };
  }

  // ============================================================
  // Word (Mammoth.js → sanitized HTML, read-only)
  // ============================================================
  async function renderDocx(buf, host, toolbar) {
    if (isOLE(buf)) throw new ViewerError(ENCRYPTED_DOCX);
    if (!isZip(buf)) throw new ViewerError(CORRUPT_DOCX);
    requireLib('mammoth', 'The Word engine');

    let result;
    try {
      result = await mammoth.convertToHtml({ arrayBuffer: buf.slice(0) });
    } catch {
      throw new ViewerError(CORRUPT_DOCX);
    }

    const tpl = document.createElement('template');
    tpl.innerHTML = result.value;
    sanitize(tpl.content);

    const article = h('article', { class: 'docx-page' },
      h('p', { class: 'note', text: 'Simplified reading layout: page breaks, headers and footers are not shown.' }),
      tpl.content);
    if (!article.textContent.trim() && !article.querySelector('img, table')) {
      article.append(h('p', { class: 'note', text: 'This document has no readable content.' }));
    }
    host.append(article);

    // Font-size control
    let size = loadPrefs('dv_docx', { size: 16 }).size;
    const lbl = h('span', { class: 'tb-muted' });
    const apply = () => {
      article.style.setProperty('--fs', size + 'px');
      lbl.textContent = size + 'px';
      savePrefs('dv_docx', { size });
    };
    toolbar.append(
      tb('A−', () => { size = Math.max(12, size - 1); apply(); }, { aria: 'Smaller text' }),
      lbl,
      tb('A+', () => { size = Math.min(28, size + 1); apply(); }, { aria: 'Larger text' }),
    );
    apply();
    return {};
  }

  // ============================================================
  // Excel & CSV (SheetJS → tabs + sticky-header grid)
  // ============================================================
  function parseWorkbook(buf, isCsv) {
    try {
      if (isCsv) return XLSX.read(decodeText(buf), { type: 'string' });
      if (isOLE(buf)) throw new ViewerError(ENCRYPTED_XLSX);
      if (!isZip(buf)) throw new ViewerError(CORRUPT_XLSX);
      return XLSX.read(new Uint8Array(buf), { type: 'array', cellDates: true });
    } catch (e) {
      if (e instanceof ViewerError) throw e;
      if (/password|encrypt/i.test(String(e?.message))) throw new ViewerError(ENCRYPTED_XLSX);
      throw new ViewerError(CORRUPT_XLSX);
    }
  }

  function gridRow(cells, cols, isHead, rowNum) {
    const tr = document.createElement('tr');
    const rn = document.createElement('th');
    rn.className = 'rn';
    rn.textContent = rowNum;
    tr.append(rn);
    for (let c = 0; c < cols; c++) {
      const cell = document.createElement(isHead ? 'th' : 'td');
      cell.textContent = cells[c] ?? '';
      tr.append(cell);
    }
    return tr;
  }

  async function renderSheets(buf, host, toolbar, isCsv) {
    requireLib('XLSX', 'The spreadsheet engine');
    const wb = parseWorkbook(buf, isCsv);
    const sheets = wb.SheetNames.map(name => ({
      name,
      rows: XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '', raw: false, blankrows: true }),
    }));
    if (!sheets.length) throw new ViewerError('This workbook has no sheets.');

    const tabsEl = h('div', { class: 'tabs', role: 'tablist' });
    const info = h('span', { class: 'tb-muted' });
    const wrap = h('div', { class: 'sheet-wrap' });
    toolbar.append(tabsEl, info);
    host.append(wrap);

    let active = 0;
    let shown = SHEET_PAGE;

    function draw() {
      tabsEl.replaceChildren(...sheets.map((s, i) => h('button', {
        class: 'tab' + (i === active ? ' on' : ''),
        role: 'tab',
        'aria-selected': i === active,
        title: s.name,
        onclick: () => { active = i; shown = SHEET_PAGE; draw(); },
      }, s.name)));

      const sheet = sheets[active];
      const cols = sheet.rows.reduce((m, r) => Math.max(m, r.length), 0);
      info.textContent = `${sheet.rows.length.toLocaleString()} rows · ${cols} cols`;

      if (!sheet.rows.length) {
        wrap.replaceChildren(h('p', { class: 'note', text: 'This sheet is empty.' }));
        return;
      }

      const [head, ...rest] = sheet.rows;   // first row is the sticky header
      const tbody = document.createElement('tbody');
      rest.slice(0, shown).forEach((r, i) => tbody.append(gridRow(r, cols, false, i + 2)));

      const table = h('table', { class: 'grid' },
        h('thead', null, gridRow(head, cols, true, 1)),
        tbody);

      const remaining = rest.length - shown;
      wrap.replaceChildren(
        table,
        remaining > 0
          ? h('div', { class: 'more' }, h('button', {
              class: 'btn ghost', type: 'button',
              onclick: () => { shown += SHEET_PAGE; draw(); },
            }, `Show ${Math.min(SHEET_PAGE, remaining).toLocaleString()} more rows (${remaining.toLocaleString()} left)`))
          : null,
      );
    }
    draw();
    return {};
  }

  // ============================================================
  // Text (UTF-8 / BOM detection, font size, mono, wrap, line numbers)
  // ============================================================
  async function renderText(buf, host, toolbar) {
    if (looksBinary(buf)) {
      throw new ViewerError('This .txt file contains binary data, so it can\'t be shown as text. It may have been renamed from another format.');
    }

    const all = decodeText(buf).split(/\r\n|\r|\n/);
    const truncated = all.length > TEXT_MAX_LINES;
    const lines = truncated ? all.slice(0, TEXT_MAX_LINES) : all;
    const prefs = loadPrefs('dv_txt', { size: 15, mono: true, wrap: true, nums: true });

    const doc = h('div', { class: 'txt' }, lines.map(l => h('div', { class: 'ln', text: l || ' ' })));
    if (truncated) {
      host.append(h('p', {
        class: 'note',
        text: `Showing the first ${TEXT_MAX_LINES.toLocaleString()} of ${all.length.toLocaleString()} lines.`,
      }));
    }
    host.append(doc);

    const lbl = h('span', { class: 'tb-muted' });
    const bMono = tb('Mono', () => { prefs.mono = !prefs.mono; apply(); }, { toggle: true, on: prefs.mono, aria: 'Monospace font' });
    const bWrap = tb('Wrap', () => { prefs.wrap = !prefs.wrap; apply(); }, { toggle: true, on: prefs.wrap, aria: 'Word wrap' });
    const bNums = tb('# Lines', () => { prefs.nums = !prefs.nums; apply(); }, { toggle: true, on: prefs.nums, aria: 'Line numbers' });

    toolbar.append(
      tb('A−', () => { prefs.size = Math.max(11, prefs.size - 1); apply(); }, { aria: 'Smaller text' }),
      lbl,
      tb('A+', () => { prefs.size = Math.min(28, prefs.size + 1); apply(); }, { aria: 'Larger text' }),
      bMono, bWrap, bNums,
    );

    function apply() {
      doc.style.setProperty('--fs', prefs.size + 'px');
      doc.classList.toggle('mono', prefs.mono);
      doc.classList.toggle('wrap', prefs.wrap);
      doc.classList.toggle('nums', prefs.nums);
      setOn(bMono, prefs.mono);
      setOn(bWrap, prefs.wrap);
      setOn(bNums, prefs.nums);
      lbl.textContent = prefs.size + 'px';
      savePrefs('dv_txt', prefs);
    }
    apply();
    return {};
  }

  return { kindOf, render, ViewerError };
})();
