/* MICAH Office v3.0 - Shared Generators, Create Hub & 5-Ribbon Word Studio */
(function () {
  'use strict';

  const App = window.MicahApp;
  if (!App) return;

  const MIME = {
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    pdf: 'application/pdf',
    csv: 'text/csv',
    txt: 'text/plain',
    png: 'image/png'
  };

  function cleanBaseName(name, fallback) {
    return String(name || fallback || 'MICAH_Document').trim().replace(/\.[^.]+$/, '') || 'MICAH_Document';
  }

  function xmlEsc(s) {
    return String(s || '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
  }

  async function buildDocxBytes(paragraphs) {
    if (!window.JSZip) throw new Error('JSZip engine not loaded');
    const NS = 'http://schemas.openxmlformats.org';
    const zip = new JSZip();
    const list = paragraphs && paragraphs.length ? paragraphs : [{ text: '' }];
    const pXml = list.map((item) => {
      const obj = typeof item === 'string' ? { text: item } : item;
      const sz = obj.heading === 1 ? 36 : obj.heading === 2 ? 28 : 22;
      const bold = obj.bold || obj.heading ? '<w:b/>' : '';
      return `<w:p><w:r><w:rPr>${bold}<w:sz w:val="${sz}"/><w:rFonts w:ascii="Noto Sans Ethiopic" w:hAnsi="Noto Sans Ethiopic" w:cs="Noto Sans Ethiopic"/></w:rPr><w:t xml:space="preserve">${xmlEsc(obj.text)}</w:t></w:r></w:p>`;
    }).join('');

    zip.file('[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="${NS}/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `</Types>`
    );
    zip.folder('_rels').file('.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="${NS}/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="${NS}/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
      `</Relationships>`
    );
    zip.folder('word').folder('_rels').file('document.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS}/package/2006/relationships"></Relationships>`
    );
    zip.folder('word').file('document.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="${NS}/wordprocessingml/2006/main"><w:body>${pXml}` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`
    );
    return await zip.generateAsync({ type: 'uint8array' });
  }

  function extractParagraphsFromHtml(container) {
    const out = [];
    const blocks = container.querySelectorAll('h1,h2,h3,p,div,li,tr');
    if (!blocks.length) {
      return (container.innerText || '').split(/\n+/).map((t) => ({ text: t.trim() })).filter((x) => x.text);
    }
    blocks.forEach((el) => {
      if (el.tagName === 'DIV' && el.querySelector('p,div,h1,h2,h3,table')) return;
      const text = (el.innerText || '').trim();
      if (!text) return;
      const tag = el.tagName;
      out.push({
        text: tag === 'LI' ? '• ' + text : text,
        heading: tag === 'H1' ? 1 : tag === 'H2' || tag === 'H3' ? 2 : 0,
        bold: !!el.querySelector('b,strong')
      });
    });
    return out;
  }

  function wrapCanvasText(ctx, text, maxW) {
    const words = String(text || '').split(/\s+/);
    const lines = [];
    let cur = '';
    for (let i = 0; i < words.length; i++) {
      const test = cur ? cur + ' ' + words[i] : words[i];
      if (ctx.measureText(test).width > maxW && cur) { lines.push(cur); cur = words[i]; }
      else cur = test;
    }
    if (cur) lines.push(cur);
    return lines.length ? lines : [''];
  }

  async function buildPdfFromParagraphs(title, paragraphs, opts) {
    if (!window.PDFLib) throw new Error('PDF-Lib engine not loaded');
    const o = opts || {};
    const landscape = o.orientation === 'landscape';
    const isLetter = o.pageSize === 'Letter';
    let pw = isLetter ? 612 : 595.28, ph = isLetter ? 792 : 841.89;
    if (landscape) { const t = pw; pw = ph; ph = t; }
    const W = Math.round(pw * 2.08), H = Math.round(ph * 2.08);
    const M = o.margins === 'narrow' ? 58 : o.margins === 'wide' ? 140 : 96;
    const maxW = W - M * 2;
    const pdfDoc = await PDFLib.PDFDocument.create();
    let cv, ctx;
    const pages = [];

    const startPage = () => {
      cv = document.createElement('canvas'); cv.width = W; cv.height = H;
      ctx = cv.getContext('2d');
      ctx.fillStyle = '#FFFFFF'; ctx.fillRect(0, 0, W, H);
      return M + 24;
    };
    let y = startPage();
    const items = paragraphs && paragraphs.length ? paragraphs : [{ text: title || 'Empty Document' }];

    for (let i = 0; i < items.length; i++) {
      const obj = typeof items[i] === 'string' ? { text: items[i] } : items[i];
      if (obj.text === '--- PAGE BREAK ---') { pages.push(cv); y = startPage(); continue; }
      const fSize = obj.heading === 1 ? 42 : obj.heading === 2 ? 33 : 26;
      const lineH = Math.round(fSize * (parseFloat(o.lineSpace) || 1.48));
      const weight = obj.bold || obj.heading ? '700' : '400';
      ctx.font = `${weight} ${fSize}px NotoEthiopic, sans-serif`;
      ctx.fillStyle = obj.heading ? '#06142B' : '#111827';
      for (const rl of String(obj.text || '').split('\n')) {
        for (const line of wrapCanvasText(ctx, rl, maxW)) {
          if (y + lineH > H - M) {
            pages.push(cv); y = startPage();
            ctx.font = `${weight} ${fSize}px NotoEthiopic, sans-serif`;
            ctx.fillStyle = obj.heading ? '#06142B' : '#111827';
          }
          ctx.fillText(line, M, y);
          y += lineH;
        }
      }
      y += Math.round(fSize * 0.4);
    }
    pages.push(cv);

    for (const c of pages) {
      const jpg = await pdfDoc.embedJpg(App.base64ToUint8(c.toDataURL('image/jpeg', 0.9).split(',')[1]));
      const p = pdfDoc.addPage([pw, ph]);
      p.drawImage(jpg, { x: 0, y: 0, width: pw, height: ph });
    }
    return await pdfDoc.save();
  }

  function loadImgAsync(src) {
    return new Promise((resolve) => {
      const img = new Image();
      img.onload = () => resolve(img);
      img.onerror = () => resolve(null);
      img.src = src;
    });
  }

  async function buildPdfFromSlides(slides, themeKey, opts) {
    if (!window.PDFLib) throw new Error('PDF-Lib engine not loaded');
    const o = opts || {};
    const themes = {
      navy: { bg: '#06142B', title: '#96FF00', body: '#F5FAFF', accent: '#00C8F0' },
      white: { bg: '#FFFFFF', title: '#06142B', body: '#1E293B', accent: '#168BFF' },
      blue: { bg: '#0B5ED7', title: '#FFFFFF', body: '#E2F1FF', accent: '#96FF00' },
      dark: { bg: '#111827', title: '#00C8F0', body: '#F3F4F6', accent: '#168BFF' }
    };
    const tc = themes[themeKey] || themes.navy;
    const is43 = o.ratio === '4:3';
    const W = 1600, H = is43 ? 1200 : 900;
    const pw = 841.89, ph = is43 ? 631.42 : 473.56;
    const pdfDoc = await PDFLib.PDFDocument.create();

    for (let i = 0; i < slides.length; i++) {
      const s = slides[i];
      const cv = document.createElement('canvas'); cv.width = W; cv.height = H;
      const ctx = cv.getContext('2d');
      ctx.fillStyle = tc.bg; ctx.fillRect(0, 0, W, H);
      ctx.fillStyle = tc.accent; ctx.fillRect(0, 0, 22, H);

      ctx.font = '800 54px NotoEthiopic, sans-serif';
      ctx.fillStyle = tc.title;
      ctx.textAlign = o.align === 'center' ? 'center' : 'left';
      const xPos = o.align === 'center' ? W / 2 : 90;
      let y = 135;
      wrapCanvasText(ctx, s.title || `Slide ${i + 1}`, W - 180).slice(0, 2).forEach((l) => { ctx.fillText(l, xPos, y); y += 68; });

      y += 24;
      const bodyMaxW = s.image ? 820 : W - 180;
      ctx.font = '400 34px NotoEthiopic, sans-serif';
      ctx.fillStyle = tc.body;
      for (const bp of String(s.body || '').split('\n')) {
        for (const l of wrapCanvasText(ctx, bp, bodyMaxW)) {
          if (y > H - 90) break;
          ctx.fillText(l, xPos, y);
          y += 50;
        }
      }
      ctx.textAlign = 'left';

      if (s.image) {
        const img = await loadImgAsync(s.image);
        if (img) {
          const sc = Math.min(560 / img.width, 520 / img.height);
          const dw = img.width * sc, dh = img.height * sc;
          ctx.drawImage(img, W - 70 - dw, 210, dw, dh);
        }
      }

      ctx.font = '600 22px NotoEthiopic, sans-serif';
      ctx.fillStyle = tc.accent;
      if (o.footerText) ctx.fillText(o.footerText, 90, H - 36);
      if (o.showNum !== false) ctx.fillText(`Slide ${i + 1} / ${slides.length}`, W - 210, H - 36);

      const jpg = await pdfDoc.embedJpg(App.base64ToUint8(cv.toDataURL('image/jpeg', 0.9).split(',')[1]));
      const page = pdfDoc.addPage([pw, ph]);
      page.drawImage(jpg, { x: 0, y: 0, width: pw, height: ph });
    }
    return await pdfDoc.save();
  }

  App.Utils = {
    MIME, cleanBaseName, buildDocxBytes, extractParagraphsFromHtml,
    buildPdfFromParagraphs, buildPdfFromSlides, loadImgAsync
  };
  /* -------- CREATE HUB (4 Glowing Cards -> Blank Launcher) -------- */
  let pendingCreateType = 'word';

  function initCreateHub() {
    const meta = {
      word: { title: 'DOCX — Create New', label: 'Blank Document' },
      ppt: { title: 'SLIDES — Create New', label: 'Blank Presentation' },
      excel: { title: 'EXCEL — Create New', label: 'Blank Spreadsheet' }
    };

    document.querySelectorAll('[data-create-pick]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const kind = btn.dataset.createPick;
        document.querySelectorAll('[data-create-pick]').forEach((c) => c.classList.remove('selected-pick'));
        btn.classList.add('selected-pick');

        if (kind === 'scan') {
          App.$('blankLauncherPanel').classList.add('hidden');
          App.$('scanChoiceModal').classList.remove('hidden');
          return;
        }
        pendingCreateType = kind;
        App.$('blankLauncherTitle').textContent = meta[kind].title;
        App.$('blankCardLabel').textContent = meta[kind].label;
        App.$('blankLauncherPanel').classList.remove('hidden');
      });
    });

    App.$('btnHideBlankLauncher').addEventListener('click', () => {
      App.$('blankLauncherPanel').classList.add('hidden');
      document.querySelectorAll('[data-create-pick]').forEach((c) => c.classList.remove('selected-pick'));
    });

    App.$('btnLaunchBlank').addEventListener('click', () => {
      App.$('blankLauncherPanel').classList.add('hidden');
      if (pendingCreateType === 'word') {
        App.loadIntoWordEditor('New_Document', '<p></p>');
      } else if (pendingCreateType === 'excel') {
        App.loadIntoExcelEditor('New_Sheet', { Sheet1: Array.from({ length: 8 }, () => ['', '', '', '', '']) });
      } else if (pendingCreateType === 'ppt') {
        App.loadIntoPptEditor('New_Presentation', [{ title: '', body: '', image: null, notes: '' }]);
      }
    });
  }

  /* ==================== WORD STUDIO (ALL 5 RIBBONS) ==================== */
  let wordReadOnly = false;
  let wordFootCount = 0;

  function updateWordStats() {
    const txt = (App.$('wordCanvas').innerText || '').trim();
    const w = txt ? txt.split(/\s+/).length : 0;
    App.$('wordStats').textContent = `${w}w`;
  }

  function getWordLayoutOpts() {
    return {
      pageSize: App.$('wordPageSize').value,
      margins: App.$('wordMargins').value,
      orientation: App.$('wordOrientation').value,
      lineSpace: App.$('wordLineSpace').value
    };
  }

  async function exportWordFormat(nameBase, fmt, shareMode) {
    const canvas = App.$('wordCanvas');
    const base = cleanBaseName(nameBase, 'New_Document');
    App.showLoading('Generating ' + fmt.toUpperCase() + '...');
    try {
      let bytes, mime, fileName;
      if (fmt === 'pdf') {
        bytes = await buildPdfFromParagraphs(base, extractParagraphsFromHtml(canvas), getWordLayoutOpts());
        mime = MIME.pdf; fileName = base + '.pdf';
      } else if (fmt === 'txt') {
        bytes = new TextEncoder().encode(canvas.innerText || '');
        mime = MIME.txt; fileName = base + '.txt';
      } else {
        bytes = await buildDocxBytes(extractParagraphsFromHtml(canvas));
        mime = MIME.docx; fileName = base + '.docx';
      }
      if (shareMode) App.shareBinaryFile(fileName, mime, bytes);
      else App.saveBinaryFile(fileName, mime, bytes);
    } catch (e) { App.toast('❌ ' + e.message); }
    finally { App.hideLoading(); }
  }

  App.loadIntoWordEditor = (baseName, html) => {
    App.$('wordTitle').value = cleanBaseName(baseName, 'New_Document');
    App.$('wordCanvas').innerHTML = html || '<p></p>';
    wordReadOnly = false;
    App.$('wordCanvas').contentEditable = 'true';
    App.$('btnWordLock').textContent = '🔓 Read-Only';
    updateWordStats();
    App.switchEditor('word');
  };

  function initWordEditor() {
    const canvas = App.$('wordCanvas');
    canvas.addEventListener('input', updateWordStats);
    updateWordStats();

    // Home Ribbon
    document.querySelectorAll('#word-home .tb-btn[data-cmd]').forEach((btn) => {
      btn.addEventListener('click', () => { canvas.focus(); document.execCommand(btn.dataset.cmd, false, null); });
    });
    App.$('wordFontSize').addEventListener('change', (e) => { canvas.focus(); document.execCommand('fontSize', false, e.target.value); });
    App.$('btnWordH1').addEventListener('click', () => { canvas.focus(); document.execCommand('formatBlock', false, 'H1'); });
    App.$('btnWordH2').addEventListener('click', () => { canvas.focus(); document.execCommand('formatBlock', false, 'H2'); });
    App.$('wordColorPicker').addEventListener('input', (e) => { canvas.focus(); document.execCommand('foreColor', false, e.target.value); });
    App.$('wordBgPicker').addEventListener('input', (e) => { canvas.focus(); document.execCommand('hiliteColor', false, e.target.value); });

    // Insert Ribbon
    App.$('btnWordTable').addEventListener('click', () => {
      canvas.focus();
      document.execCommand('insertHTML', false, '<table><tr><th>Col 1</th><th>Col 2</th><th>Col 3</th></tr><tr><td></td><td></td><td></td></tr></table><p></p>');
    });
    App.$('btnWordInsertImg').addEventListener('click', () => { App.$('inputWordImage').value = ''; App.$('inputWordImage').click(); });
    App.$('inputWordImage').addEventListener('change', (e) => {
      const f = e.target.files && e.target.files[0]; if (!f) return;
      const fr = new FileReader();
      fr.onload = () => { canvas.focus(); document.execCommand('insertHTML', false, `<p><img src="${fr.result}" alt="Image"/></p>`); };
      fr.readAsDataURL(f);
    });
    App.$('btnWordSign').addEventListener('click', () => App.$('signModal').classList.remove('hidden'));
    App.$('btnWordHr').addEventListener('click', () => { canvas.focus(); document.execCommand('insertHTML', false, '<hr/><p></p>'); });
    App.$('btnWordDate').addEventListener('click', () => { canvas.focus(); document.execCommand('insertText', false, new Date().toLocaleDateString()); });
    App.$('btnWordPageBreak').addEventListener('click', () => {
      canvas.focus();
      document.execCommand('insertHTML', false, '<p style="text-align:center;color:#94A3B8;font-size:12px;">--- PAGE BREAK ---</p><p></p>');
    });

    // Page Layout Ribbon
    App.$('btnWordPaperMode').addEventListener('click', () => {
      const isPaper = canvas.classList.toggle('paper-mode');
      canvas.classList.toggle('dark-mode', !isPaper);
      App.$('btnWordPaperMode').textContent = isPaper ? '☀️ Paper' : '🌙 Dark';
    });
    App.$('wordMargins').addEventListener('change', (e) => {
      const m = e.target.value;
      canvas.style.padding = m === 'narrow' ? '10px' : m === 'wide' ? '30px' : '18px';
      App.toast('Margins: ' + m);
    });
    App.$('wordLineSpace').addEventListener('change', (e) => { canvas.style.lineHeight = e.target.value; });
    App.$('wordPageSize').addEventListener('change', (e) => App.toast('Page Size: ' + e.target.value));
    App.$('wordOrientation').addEventListener('change', (e) => App.toast('Orientation: ' + e.target.value));

    // Reference Ribbon
    App.$('btnWordToc').addEventListener('click', () => {
      const hs = Array.from(canvas.querySelectorAll('h1,h2,h3')).map((h) => h.innerText.trim()).filter(Boolean);
      const listHtml = hs.length
        ? hs.map((t, i) => `<div>${i + 1}. ${App.escapeHtml(t)}</div>`).join('')
        : '<div>1. Section Heading (Add H1 / H2 first)</div>';
      canvas.innerHTML = `<div class="word-toc-box"><b>Table of Contents</b>${listHtml}</div>` + canvas.innerHTML;
      updateWordStats(); App.toast('📑 Table of Contents inserted');
    });
    App.$('btnWordFootnote').addEventListener('click', () => {
      wordFootCount++;
      canvas.focus();
      document.execCommand('insertHTML', false, `<sup>[${wordFootCount}]</sup>`);
      canvas.innerHTML += `<p style="font-size:12px;color:#64748B;">[${wordFootCount}] Footnote text here...</p>`;
    });
    App.$('btnWordCitation').addEventListener('click', () => {
      canvas.focus();
      document.execCommand('insertText', false, ' (Author, ' + new Date().getFullYear() + ') ');
    });
    App.$('btnWordBookmark').addEventListener('click', () => {
      canvas.focus();
      document.execCommand('insertHTML', false, '<span style="background:#BAE6FD;color:#06142B;padding:0 4px;border-radius:4px;">🔖 Bookmark</span> ');
    });

    // Review Ribbon
    App.$('btnWordFindReplace').addEventListener('click', () => {
      App.openFindReplaceModal((find, rep) => {
        const re = new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
        const matches = (canvas.innerText || '').match(re);
        if (!matches) return App.toast('No matches found');
        canvas.innerHTML = canvas.innerHTML.replace(re, App.escapeHtml(rep));
        updateWordStats(); App.toast(`Replaced ${matches.length} occurrence(s)`);
      });
    });
    App.$('btnWordCountInfo').addEventListener('click', () => {
      const txt = (canvas.innerText || '').trim();
      const words = txt ? txt.split(/\s+/).length : 0;
      const chars = txt.length;
      const paras = txt ? txt.split(/\n+/).filter(Boolean).length : 0;
      App.toast(`📊 ${words} words • ${chars} chars • ${paras} paragraphs`);
    });
    App.$('btnWordComment').addEventListener('click', () => {
      canvas.focus();
      document.execCommand('insertHTML', false, '<div class="word-note-box">💬 Review Note: Write comment here...</div><p></p>');
    });
    App.$('btnWordLock').addEventListener('click', () => {
      wordReadOnly = !wordReadOnly;
      canvas.contentEditable = wordReadOnly ? 'false' : 'true';
      App.$('btnWordLock').textContent = wordReadOnly ? '🔒 Locked' : '🔓 Read-Only';
      App.toast(wordReadOnly ? '🔒 Document locked (Read-Only)' : '🔓 Editing unlocked');
    });

    // Save / Save As / Export / Share
    App.$('btnWordSave').addEventListener('click', () => exportWordFormat(App.$('wordTitle').value, 'docx', false));
    App.$('btnWordSaveAs').addEventListener('click', () => {
      App.openSaveAsModal({
        defaultName: App.$('wordTitle').value,
        formats: [
          { value: 'docx', label: 'Word Document (.docx)' },
          { value: 'pdf', label: 'PDF Document (.pdf)' },
          { value: 'txt', label: 'Plain Text (.txt)' }
        ],
        onConfirm: (name, fmt) => { App.$('wordTitle').value = name; exportWordFormat(name, fmt, false); }
      });
    });
    App.$('btnWordExport').addEventListener('click', () => {
      const n = App.$('wordTitle').value;
      App.openExportModal('📤 Export Word Document', [
        { label: 'Export PDF (.pdf)', icon: 'PDF', badgeCls: 'badge-pdf', onClick: () => exportWordFormat(n, 'pdf', false) },
        { label: 'Export Word (.docx)', icon: 'W', badgeCls: 'badge-word', onClick: () => exportWordFormat(n, 'docx', false) },
        { label: 'Export Text (.txt)', icon: 'T', badgeCls: 'badge-txt', onClick: () => exportWordFormat(n, 'txt', false) },
        { label: 'Print Document', icon: '🖨️', badgeCls: 'badge-excel', onClick: () => App.printHtmlToPdf(n, canvas.innerHTML) }
      ]);
    });
    App.$('btnWordShare').addEventListener('click', () => exportWordFormat(App.$('wordTitle').value, 'docx', true));
  }
  /* ==================== EXCEL STUDIO (ALL 5 RIBBONS) ==================== */
  let excelSheets = [{ name: 'Sheet1', rows: Array.from({ length: 8 }, () => ['', '', '', '', '']), styles: {} }];
  let activeSheetIdx = 0, selR = 0, selC = 0, excelProtected = false, excelGridOn = true;

  function curSheet() { return excelSheets[activeSheetIdx]; }
  function curRows() { return curSheet().rows; }
  function cellKey(r, c) { return `${r}_${c}`; }

  function colLabel(idx) {
    let s = '', n = idx + 1;
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  function parseCellRef(ref) {
    const m = /^([A-Z]+)(\d+)$/i.exec(ref.trim()); if (!m) return null;
    let c = 0; const l = m[1].toUpperCase();
    for (let i = 0; i < l.length; i++) c = c * 26 + (l.charCodeAt(i) - 64);
    return { r: parseInt(m[2], 10) - 1, c: c - 1 };
  }

  function evalExcelCell(rows, r, c, depth) {
    if ((depth || 0) > 8) return '#ERR';
    const raw = (rows[r] && rows[r][c] !== undefined) ? String(rows[r][c]) : '';
    if (!raw.startsWith('=')) return raw;
    try {
      let expr = raw.slice(1).trim().toUpperCase();
      expr = expr.replace(/(SUM|AVERAGE|AVG|COUNT|MIN|MAX)\(([A-Z]+\d+):([A-Z]+\d+)\)/g, (_, fn, a, b) => {
        const p1 = parseCellRef(a), p2 = parseCellRef(b); if (!p1 || !p2) return '0';
        const vals = [];
        for (let rr = Math.min(p1.r, p2.r); rr <= Math.max(p1.r, p2.r); rr++) {
          for (let cc = Math.min(p1.c, p2.c); cc <= Math.max(p1.c, p2.c); cc++) {
            const v = parseFloat(evalExcelCell(rows, rr, cc, (depth || 0) + 1));
            if (!isNaN(v)) vals.push(v);
          }
        }
        if (fn === 'COUNT') return String(vals.length);
        if (!vals.length) return '0';
        const sum = vals.reduce((acc, x) => acc + x, 0);
        if (fn === 'SUM') return String(sum);
        if (fn === 'AVERAGE' || fn === 'AVG') return String(+(sum / vals.length).toFixed(2));
        if (fn === 'MIN') return String(Math.min.apply(null, vals));
        if (fn === 'MAX') return String(Math.max.apply(null, vals));
        return '0';
      });
      expr = expr.replace(/\b([A-Z]+\d+)\b/g, (ref) => {
        const p = parseCellRef(ref); if (!p) return '0';
        const v = parseFloat(evalExcelCell(rows, p.r, p.c, (depth || 0) + 1));
        return isNaN(v) ? '0' : String(v);
      });
      if (!/^[0-9+\-*/().\s]+$/.test(expr)) return '#ERR';
      const val = Function('"use strict"; return (' + expr + ');')();
      return Number.isFinite(val) ? String(Math.round(val * 100) / 100) : '#ERR';
    } catch (e) { return '#ERR'; }
  }

  function renderExcelGrid() {
    const tabWrap = App.$('excelSheetTabs'); tabWrap.innerHTML = '';
    excelSheets.forEach((sh, i) => {
      const b = document.createElement('button');
      b.className = 'mini-sheet-btn' + (i === activeSheetIdx ? ' active' : '');
      b.textContent = sh.name;
      b.addEventListener('click', () => { activeSheetIdx = i; selR = 0; selC = 0; renderExcelGrid(); });
      tabWrap.appendChild(b);
    });

    const sh = curSheet(), rows = sh.rows, styles = sh.styles || {};
    const colCount = Math.max(5, ...rows.map((r) => r.length));
    rows.forEach((r) => { while (r.length < colCount) r.push(''); });

    let html = '<thead><tr><th>#</th>';
    for (let c = 0; c < colCount; c++) html += `<th>${colLabel(c)}</th>`;
    html += '</tr></thead><tbody>';
    for (let r = 0; r < rows.length; r++) {
      html += `<tr><td class="row-num">${r + 1}</td>`;
      for (let c = 0; c < colCount; c++) {
        const st = styles[cellKey(r, c)] || {};
        const css = `${st.bold ? 'font-weight:800;' : ''}${st.align ? 'text-align:' + st.align + ';' : ''}${st.bg ? 'background:' + st.bg + ';' : ''}`;
        const active = r === selR && c === selC ? ' selected-cell' : '';
        html += `<td class="${active}" style="${css}" data-r="${r}" data-c="${c}" contenteditable="${excelProtected ? 'false' : 'true'}">${App.escapeHtml(evalExcelCell(rows, r, c, 0))}</td>`;
      }
      html += '</tr>';
    }
    html += '</tbody>';
    const tbl = App.$('excelTable');
    tbl.classList.toggle('no-grid', !excelGridOn);
    tbl.innerHTML = html;

    App.$('excelActiveCell').textContent = colLabel(selC) + (selR + 1);
    App.$('excelFormulaInput').value = rows[selR] ? (rows[selR][selC] || '') : '';
    App.$('excelLockBadge').textContent = excelProtected ? '🔒 Locked' : 'Editable';

    tbl.querySelectorAll('td[data-r]').forEach((td) => {
      td.addEventListener('focus', () => {
        selR = parseInt(td.dataset.r, 10); selC = parseInt(td.dataset.c, 10);
        tbl.querySelectorAll('td.selected-cell').forEach((x) => x.classList.remove('selected-cell'));
        td.classList.add('selected-cell');
        const raw = rows[selR][selC] || '';
        if (raw.startsWith('=') && !excelProtected) td.textContent = raw;
        App.$('excelActiveCell').textContent = colLabel(selC) + (selR + 1);
        App.$('excelFormulaInput').value = raw;
      });
      td.addEventListener('blur', () => {
        if (excelProtected) return;
        const r = parseInt(td.dataset.r, 10), c = parseInt(td.dataset.c, 10);
        rows[r][c] = td.textContent.trim();
        renderExcelGrid();
      });
    });
  }

  function makeWorkbookBytes() {
    const wb = XLSX.utils.book_new();
    excelSheets.forEach((sh) => {
      const m = sh.rows.map((row, r) => row.map((_, c) => {
        const v = evalExcelCell(sh.rows, r, c, 0);
        return v !== '' && !isNaN(Number(v)) ? Number(v) : v;
      }));
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(m), sh.name.slice(0, 30));
    });
    return new Uint8Array(XLSX.write(wb, { bookType: 'xlsx', type: 'array' }));
  }

  async function exportExcelFormat(nameBase, fmt, shareMode) {
    const base = cleanBaseName(nameBase, 'New_Sheet');
    App.showLoading('Generating ' + fmt.toUpperCase() + '...');
    try {
      let bytes, mime, fileName;
      if (fmt === 'csv') {
        const rows = curRows();
        const csv = rows.map((row, r) => row.map((_, c) => `"${String(evalExcelCell(rows, r, c, 0)).replace(/"/g, '""')}"`).join(',')).join('\n');
        bytes = new TextEncoder().encode('\uFEFF' + csv); mime = MIME.csv; fileName = base + '.csv';
      } else if (fmt === 'pdf') {
        const rows = curRows();
        const paras = [{ text: base, heading: 1 }];
        rows.forEach((row, r) => {
          const line = row.map((_, c) => evalExcelCell(rows, r, c, 0)).filter(Boolean).join('   |   ');
          if (line) paras.push({ text: line, bold: r === 0 });
        });
        bytes = await buildPdfFromParagraphs(base, paras, { orientation: App.$('excelOrient').value });
        mime = MIME.pdf; fileName = base + '.pdf';
      } else {
        bytes = makeWorkbookBytes(); mime = MIME.xlsx; fileName = base + '.xlsx';
      }
      if (shareMode) App.shareBinaryFile(fileName, mime, bytes);
      else App.saveBinaryFile(fileName, mime, bytes);
    } catch (e) { App.toast('❌ ' + e.message); }
    finally { App.hideLoading(); }
  }

  App.loadIntoExcelEditor = (baseName, sheetsObj) => {
    const names = Object.keys(sheetsObj || {});
    excelSheets = (names.length ? names : ['Sheet1']).map((n) => ({
      name: n,
      rows: (sheetsObj[n] && sheetsObj[n].length)
        ? sheetsObj[n].map((r) => r.map((v) => String(v == null ? '' : v)))
        : Array.from({ length: 8 }, () => ['', '', '', '', '']),
      styles: {}
    }));
    activeSheetIdx = 0; selR = 0; selC = 0; excelProtected = false;
    App.$('excelTitle').value = cleanBaseName(baseName, 'New_Sheet');
    renderExcelGrid();
    App.switchEditor('excel');
  };

  function initExcelEditor() {
    renderExcelGrid();
    const setCellStyle = (patch) => {
      if (excelProtected) return App.toast('Sheet is protected');
      const k = cellKey(selR, selC);
      curSheet().styles[k] = Object.assign({}, curSheet().styles[k] || {}, patch);
      renderExcelGrid();
    };
    const applyFormula = () => {
      if (excelProtected) return App.toast('Sheet is protected');
      if (!curRows()[selR]) return;
      curRows()[selR][selC] = App.$('excelFormulaInput').value;
      renderExcelGrid();
    };
    App.$('btnExcelRecalc').addEventListener('click', applyFormula);
    App.$('excelFormulaInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') applyFormula(); });

    // Home Ribbon
    App.$('btnExcelBold').addEventListener('click', () => { const cur = curSheet().styles[cellKey(selR, selC)] || {}; setCellStyle({ bold: !cur.bold }); });
    App.$('btnExcelAlignL').addEventListener('click', () => setCellStyle({ align: 'left' }));
    App.$('btnExcelAlignC').addEventListener('click', () => setCellStyle({ align: 'center' }));
    App.$('btnExcelAlignR').addEventListener('click', () => setCellStyle({ align: 'right' }));
    App.$('excelCellBg').addEventListener('input', (e) => setCellStyle({ bg: e.target.value }));
    App.$('btnExcelClearCell').addEventListener('click', () => { if (excelProtected) return; curRows()[selR][selC] = ''; delete curSheet().styles[cellKey(selR, selC)]; renderExcelGrid(); });
    App.$('btnExcelAddRow').addEventListener('click', () => { curRows().push(new Array(curRows()[0].length).fill('')); renderExcelGrid(); });
    App.$('btnExcelAddCol').addEventListener('click', () => { curRows().forEach((r) => r.push('')); renderExcelGrid(); });
    App.$('btnExcelDelRow').addEventListener('click', () => { if (curRows().length <= 2) return App.toast('Min 2 rows'); curRows().pop(); selR = Math.min(selR, curRows().length - 1); renderExcelGrid(); });

    // Insert Ribbon
    App.$('btnExcelAddSheet').addEventListener('click', () => {
      excelSheets.push({ name: `Sheet${excelSheets.length + 1}`, rows: Array.from({ length: 8 }, () => ['', '', '', '', '']), styles: {} });
      activeSheetIdx = excelSheets.length - 1; selR = 0; selC = 0; renderExcelGrid();
    });
    App.$('btnExcelInsRowAbove').addEventListener('click', () => { curRows().splice(selR, 0, new Array(curRows()[0].length).fill('')); renderExcelGrid(); });
    App.$('btnExcelInsDate').addEventListener('click', () => { if (excelProtected) return; curRows()[selR][selC] = new Date().toLocaleDateString(); renderExcelGrid(); });
    App.$('btnExcelSummary').addEventListener('click', () => {
      const col = colLabel(selC), last = curRows().length;
      const newRow = new Array(curRows()[0].length).fill('');
      newRow[0] = 'Total'; newRow[selC] = `=SUM(${col}1:${col}${last})`;
      curRows().push(newRow); renderExcelGrid(); App.toast('📊 Summary row added');
    });

    // Page Layout Ribbon
    App.$('btnExcelGridToggle').addEventListener('click', () => {
      excelGridOn = !excelGridOn;
      App.$('btnExcelGridToggle').textContent = excelGridOn ? '⊞ Gridlines: ON' : '⊞ Gridlines: OFF';
      renderExcelGrid();
    });
    App.$('btnExcelHeaderStyle').addEventListener('click', () => {
      for (let c = 0; c < curRows()[0].length; c++) curSheet().styles[cellKey(0, c)] = { bold: true, bg: '#DBEAFE', align: 'center' };
      renderExcelGrid(); App.toast('🎨 Header styled');
    });

    // Reference Ribbon (Formulas)
    const insertFx = (fn) => {
      if (excelProtected) return App.toast('Sheet is protected');
      const col = colLabel(selC), endR = Math.max(1, selR);
      curRows()[selR][selC] = `=${fn}(${col}1:${col}${endR})`;
      renderExcelGrid();
    };
    App.$('btnFxSum').addEventListener('click', () => insertFx('SUM'));
    App.$('btnFxAvg').addEventListener('click', () => insertFx('AVERAGE'));
    App.$('btnFxCount').addEventListener('click', () => insertFx('COUNT'));
    App.$('btnFxMin').addEventListener('click', () => insertFx('MIN'));
    App.$('btnFxMax').addEventListener('click', () => insertFx('MAX'));

    // Review Ribbon
    App.$('btnExcelFindReplace').addEventListener('click', () => {
      App.openFindReplaceModal((find, rep) => {
        let cnt = 0; const re = new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
        curRows().forEach((row) => {
          for (let c = 0; c < row.length; c++) {
            if (re.test(String(row[c]))) { row[c] = String(row[c]).replace(re, rep); cnt++; }
          }
        });
        renderExcelGrid(); App.toast(`Replaced in ${cnt} cell(s)`);
      });
    });
    App.$('btnExcelStats').addEventListener('click', () => {
      let filled = 0, fx = 0;
      curRows().forEach((r) => r.forEach((v) => { if (String(v).trim()) { filled++; if (String(v).startsWith('=')) fx++; } }));
      App.toast(`📊 ${excelSheets.length} sheet(s) • ${curRows().length} rows • ${filled} cells (${fx} formulas)`);
    });
    App.$('btnExcelProtect').addEventListener('click', () => {
      excelProtected = !excelProtected;
      App.$('btnExcelProtect').textContent = excelProtected ? '🔒 Protected' : '🔓 Protect Sheet';
      renderExcelGrid();
    });

    // Action Bar
    App.$('btnExcelSave').addEventListener('click', () => exportExcelFormat(App.$('excelTitle').value, 'xlsx', false));
    App.$('btnExcelSaveAs').addEventListener('click', () => {
      App.openSaveAsModal({
        defaultName: App.$('excelTitle').value,
        formats: [{ value: 'xlsx', label: 'Excel (.xlsx)' }, { value: 'csv', label: 'CSV (.csv)' }, { value: 'pdf', label: 'PDF (.pdf)' }],
        onConfirm: (name, fmt) => { App.$('excelTitle').value = name; exportExcelFormat(name, fmt, false); }
      });
    });
    App.$('btnExcelExport').addEventListener('click', () => {
      const n = App.$('excelTitle').value;
      App.openExportModal('📤 Export Spreadsheet', [
        { label: 'Export Excel (.xlsx)', icon: 'X', badgeCls: 'badge-excel', onClick: () => exportExcelFormat(n, 'xlsx', false) },
        { label: 'Export CSV (.csv)', icon: 'CSV', badgeCls: 'badge-word', onClick: () => exportExcelFormat(n, 'csv', false) },
        { label: 'Export PDF (.pdf)', icon: 'PDF', badgeCls: 'badge-pdf', onClick: () => exportExcelFormat(n, 'pdf', false) },
        { label: 'Print Sheet', icon: '🖨️', badgeCls: 'badge-txt', onClick: () => {
          const rows = curRows();
          const h = `<h2>${App.escapeHtml(n)}</h2><table>` + rows.map((r, i) => '<tr>' + r.map((_, c) => i === 0 ? `<th>${App.escapeHtml(evalExcelCell(rows, i, c, 0))}</th>` : `<td>${App.escapeHtml(evalExcelCell(rows, i, c, 0))}</td>`).join('') + '</tr>').join('') + '</table>';
          App.printHtmlToPdf(n, h);
        } }
      ]);
    });
    App.$('btnExcelShare').addEventListener('click', () => exportExcelFormat(App.$('excelTitle').value, 'xlsx', true));
  }
  /* ==================== SLIDES STUDIO (ALL 5 RIBBONS) ==================== */
  let pptSlides = [{ title: '', body: '', image: null, notes: '' }];
  let pptIdx = 0, ssIdx = 0, pptFooterText = 'MICAH Office', pptShowNum = true;

  const PPT_THEMES = {
    navy: { bg: '06142B', title: '96FF00', text: 'F5FAFF' },
    white: { bg: 'FFFFFF', title: '06142B', text: '1E293B' },
    blue: { bg: '0B5ED7', title: 'FFFFFF', text: 'E2F1FF' },
    dark: { bg: '111827', title: '00C8F0', text: 'F3F4F6' }
  };

  function renderPptUI() {
    const s = pptSlides[pptIdx] || pptSlides[0];
    const theme = App.$('pptTheme').value || 'navy';
    const align = App.$('pptAlign').value || 'left';
    const is43 = App.$('pptRatio').value === '4:3';

    const card = App.$('pptPreviewCard');
    card.className = `ppt-preview theme-${theme}${is43 ? ' ratio-43' : ''}`;
    card.style.textAlign = align;
    App.$('pptPreviewTitle').textContent = s.title || '(Click below to add title)';
    App.$('pptPreviewBody').textContent = s.body || '';
    App.$('pptPreviewFooter').textContent = pptFooterText;
    App.$('pptPreviewNum').textContent = pptShowNum ? `Slide ${pptIdx + 1} / ${pptSlides.length}` : '';

    const imgEl = App.$('pptPreviewImg');
    if (s.image) { imgEl.src = s.image; imgEl.classList.remove('hidden'); App.$('btnPptClearImg').classList.remove('hidden'); }
    else { imgEl.classList.add('hidden'); App.$('btnPptClearImg').classList.add('hidden'); }

    App.$('pptSlideTitle').value = s.title || '';
    App.$('pptSlideBody').value = s.body || '';
    App.$('pptSlideNotes').value = s.notes || '';

    const strip = App.$('pptSlideStrip'); strip.innerHTML = '';
    pptSlides.forEach((_, i) => {
      const b = document.createElement('button');
      b.className = 'slide-pill' + (i === pptIdx ? ' active' : '');
      b.textContent = `S${i + 1}`;
      b.addEventListener('click', () => { pptIdx = i; renderPptUI(); });
      strip.appendChild(b);
    });
  }

  async function makePptxBytes() {
    if (!window.PptxGenJS) throw new Error('PPTX engine not loaded');
    const pptx = new PptxGenJS();
    pptx.layout = App.$('pptRatio').value === '4:3' ? 'LAYOUT_4x3' : 'LAYOUT_16x9';
    const tc = PPT_THEMES[App.$('pptTheme').value] || PPT_THEMES.navy;
    const align = App.$('pptAlign').value || 'left';
    pptSlides.forEach((s, i) => {
      const slide = pptx.addSlide();
      slide.background = { color: tc.bg };
      slide.addText(s.title || `Slide ${i + 1}`, { x: 0.6, y: 0.5, w: 8.8, h: 0.9, fontSize: 28, bold: true, color: tc.title, align });
      slide.addText(s.body || '', { x: 0.6, y: 1.6, w: s.image ? 5.2 : 8.8, h: 3.4, fontSize: 17, color: tc.text, valign: 'top', align });
      if (s.image) slide.addImage({ data: s.image, x: 6.0, y: 1.6, w: 3.4, h: 3.2 });
      if (pptFooterText) slide.addText(pptFooterText, { x: 0.6, y: 5.15, w: 5.0, h: 0.3, fontSize: 10, color: tc.text });
      if (pptShowNum) slide.addText(`${i + 1}/${pptSlides.length}`, { x: 7.4, y: 5.15, w: 2.0, h: 0.3, fontSize: 10, color: tc.text, align: 'right' });
      if (s.notes && slide.addNotes) slide.addNotes(s.notes);
    });
    return App.base64ToUint8(await pptx.write({ outputType: 'base64' }));
  }

  async function exportPptFormat(nameBase, fmt, shareMode) {
    const base = cleanBaseName(nameBase, 'New_Presentation');
    App.showLoading('Generating ' + fmt.toUpperCase() + '...');
    try {
      const opts = { ratio: App.$('pptRatio').value, align: App.$('pptAlign').value, footerText: pptFooterText, showNum: pptShowNum };
      const bytes = fmt === 'pdf' ? await buildPdfFromSlides(pptSlides, App.$('pptTheme').value, opts) : await makePptxBytes();
      const mime = fmt === 'pdf' ? MIME.pdf : MIME.pptx;
      const fileName = base + '.' + fmt;
      if (shareMode) App.shareBinaryFile(fileName, mime, bytes);
      else App.saveBinaryFile(fileName, mime, bytes);
    } catch (e) { App.toast('❌ ' + e.message); }
    finally { App.hideLoading(); }
  }

  function renderSlideshowFrame() {
    const s = pptSlides[ssIdx] || pptSlides[0];
    const stage = App.$('slideshowStage');
    stage.className = 'slideshow-stage ppt-preview theme-' + (App.$('pptTheme').value || 'navy');
    stage.style.borderRadius = '0'; stage.style.border = 'none';
    App.$('ssTitle').textContent = s.title || '';
    App.$('ssBody').textContent = s.body || '';
    const img = App.$('ssImg');
    if (s.image) { img.src = s.image; img.classList.remove('hidden'); } else img.classList.add('hidden');
    App.$('ssCounter').textContent = `${ssIdx + 1} / ${pptSlides.length}`;
  }

  App.loadIntoPptEditor = (baseName, slidesArr) => {
    pptSlides = (slidesArr && slidesArr.length) ? slidesArr.map((s) => Object.assign({ title: '', body: '', image: null, notes: '' }, s)) : [{ title: '', body: '', image: null, notes: '' }];
    pptIdx = 0;
    App.$('pptTitle').value = cleanBaseName(baseName, 'New_Presentation');
    renderPptUI();
    App.switchEditor('ppt');
  };

  function initPptEditor() {
    renderPptUI();
    App.$('pptSlideTitle').addEventListener('input', (e) => { pptSlides[pptIdx].title = e.target.value; App.$('pptPreviewTitle').textContent = e.target.value || '(Untitled)'; });
    App.$('pptSlideBody').addEventListener('input', (e) => { pptSlides[pptIdx].body = e.target.value; App.$('pptPreviewBody').textContent = e.target.value; });
    App.$('pptSlideNotes').addEventListener('input', (e) => { pptSlides[pptIdx].notes = e.target.value; });

    // Home Ribbon
    App.$('btnPptAddSlide').addEventListener('click', () => { pptSlides.push({ title: '', body: '', image: null, notes: '' }); pptIdx = pptSlides.length - 1; renderPptUI(); });
    App.$('btnPptDupSlide').addEventListener('click', () => { pptSlides.splice(pptIdx + 1, 0, Object.assign({}, pptSlides[pptIdx])); pptIdx++; renderPptUI(); });
    App.$('btnPptMoveLeft').addEventListener('click', () => { if (pptIdx <= 0) return; const t = pptSlides[pptIdx]; pptSlides[pptIdx] = pptSlides[pptIdx - 1]; pptSlides[pptIdx - 1] = t; pptIdx--; renderPptUI(); });
    App.$('btnPptMoveRight').addEventListener('click', () => { if (pptIdx >= pptSlides.length - 1) return; const t = pptSlides[pptIdx]; pptSlides[pptIdx] = pptSlides[pptIdx + 1]; pptSlides[pptIdx + 1] = t; pptIdx++; renderPptUI(); });
    App.$('btnPptBullet').addEventListener('click', () => { const cur = pptSlides[pptIdx].body || ''; pptSlides[pptIdx].body = (cur ? cur + '\n' : '') + '• '; renderPptUI(); App.$('pptSlideBody').focus(); });
    App.$('btnPptDelSlide').addEventListener('click', () => { if (pptSlides.length <= 1) return App.toast('At least 1 slide required'); pptSlides.splice(pptIdx, 1); pptIdx = Math.max(0, pptIdx - 1); renderPptUI(); });

    // Insert Ribbon
    App.$('btnPptAttachImg').addEventListener('click', () => { App.$('inputPptImage').value = ''; App.$('inputPptImage').click(); });
    App.$('inputPptImage').addEventListener('change', (e) => {
      const f = e.target.files && e.target.files[0]; if (!f) return;
      const fr = new FileReader(); fr.onload = () => { pptSlides[pptIdx].image = fr.result; renderPptUI(); }; fr.readAsDataURL(f);
    });
    App.$('btnPptClearImg').addEventListener('click', () => { pptSlides[pptIdx].image = null; renderPptUI(); });
    App.$('btnPptInsDate').addEventListener('click', () => { pptSlides[pptIdx].body = (pptSlides[pptIdx].body ? pptSlides[pptIdx].body + '\n' : '') + '📅 ' + new Date().toLocaleDateString(); renderPptUI(); });
    App.$('btnPptInsBox').addEventListener('click', () => { pptSlides[pptIdx].body = (pptSlides[pptIdx].body ? pptSlides[pptIdx].body + '\n' : '') + '【 Key Highlight 】'; renderPptUI(); });

    // Page Layout Ribbon
    App.$('pptTheme').addEventListener('change', renderPptUI);
    App.$('pptAlign').addEventListener('change', renderPptUI);
    App.$('pptRatio').addEventListener('change', renderPptUI);

    // Reference Ribbon
    App.$('btnPptAgenda').addEventListener('click', () => {
      const items = pptSlides.map((s, i) => `${i + 1}. ${s.title || 'Slide ' + (i + 1)}`).join('\n');
      pptSlides.splice(0, 0, { title: 'Agenda / Overview', body: items, image: null, notes: '' });
      pptIdx = 0; renderPptUI(); App.toast('📑 Agenda slide added');
    });
    App.$('btnPptFooter').addEventListener('click', () => {
      pptFooterText = pptFooterText ? '' : (App.$('pptTitle').value || 'MICAH Office');
      renderPptUI(); App.toast(pptFooterText ? 'Footer enabled' : 'Footer hidden');
    });
    App.$('btnPptNumToggle').addEventListener('click', () => {
      pptShowNum = !pptShowNum;
      App.$('btnPptNumToggle').textContent = pptShowNum ? '# Numbers: ON' : '# Numbers: OFF';
      renderPptUI();
    });

    // Review Ribbon
    App.$('btnPptFindReplace').addEventListener('click', () => {
      App.openFindReplaceModal((find, rep) => {
        let cnt = 0; const re = new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
        pptSlides.forEach((s) => {
          if (re.test(s.title)) { s.title = s.title.replace(re, rep); cnt++; }
          if (re.test(s.body)) { s.body = s.body.replace(re, rep); cnt++; }
        });
        renderPptUI(); App.toast(`Replaced in ${cnt} field(s)`);
      });
    });
    App.$('btnPptNotesToggle').addEventListener('click', () => App.$('pptSlideNotes').classList.toggle('hidden'));
    App.$('btnPptStats').addEventListener('click', () => {
      const words = pptSlides.map((s) => s.title + ' ' + s.body).join(' ').trim().split(/\s+/).filter(Boolean).length;
      App.toast(`📊 ${pptSlides.length} slide(s) • ${words} words`);
    });

    // Slideshow & Action Bar
    App.$('btnPptPlay').addEventListener('click', () => { ssIdx = pptIdx; renderSlideshowFrame(); App.$('slideshowModal').classList.remove('hidden'); });
    App.$('btnSsExit').addEventListener('click', () => App.$('slideshowModal').classList.add('hidden'));
    App.$('btnSsPrev').addEventListener('click', () => { ssIdx = Math.max(0, ssIdx - 1); renderSlideshowFrame(); });
    App.$('btnSsNext').addEventListener('click', () => { ssIdx = Math.min(pptSlides.length - 1, ssIdx + 1); renderSlideshowFrame(); });

    App.$('btnPptSave').addEventListener('click', () => exportPptFormat(App.$('pptTitle').value, 'pptx', false));
    App.$('btnPptSaveAs').addEventListener('click', () => {
      App.openSaveAsModal({
        defaultName: App.$('pptTitle').value,
        formats: [{ value: 'pptx', label: 'PowerPoint (.pptx)' }, { value: 'pdf', label: 'PDF Slides (.pdf)' }],
        onConfirm: (name, fmt) => { App.$('pptTitle').value = name; exportPptFormat(name, fmt, false); }
      });
    });
    App.$('btnPptExport').addEventListener('click', () => {
      const n = App.$('pptTitle').value;
      App.openExportModal('📤 Export Presentation', [
        { label: 'Export PDF (.pdf)', icon: 'PDF', badgeCls: 'badge-pdf', onClick: () => exportPptFormat(n, 'pdf', false) },
        { label: 'Export PPTX (.pptx)', icon: 'P', badgeCls: 'badge-ppt', onClick: () => exportPptFormat(n, 'pptx', false) }
      ]);
    });
    App.$('btnPptShare').addEventListener('click', () => exportPptFormat(App.$('pptTitle').value, 'pptx', true));
  }

  document.addEventListener('DOMContentLoaded', () => {
    initCreateHub();
    initWordEditor();
    initExcelEditor();
    initPptEditor();
  });
})();
