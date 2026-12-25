/* MICAH Office v2.0 - WPS Create Studios, Direct Offline Converters & Reader Actions */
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

  /* -------- Offline DOCX Generator (JSZip OOXML) -------- */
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
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="${NS}/package/2006/relationships"></Relationships>`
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

  /* -------- Direct Offline PDF Generators -------- */
  function wrapCanvasText(ctx, text, maxW) {
    const words = String(text || '').split(/\s+/);
    const lines = [];
    let cur = '';
    for (let i = 0; i < words.length; i++) {
      const test = cur ? cur + ' ' + words[i] : words[i];
      if (ctx.measureText(test).width > maxW && cur) {
        lines.push(cur);
        cur = words[i];
      } else cur = test;
    }
    if (cur) lines.push(cur);
    return lines.length ? lines : [''];
  }

  async function buildPdfFromParagraphs(title, paragraphs) {
    if (!window.PDFLib) throw new Error('PDF-Lib engine not loaded');
    const pdfDoc = await PDFLib.PDFDocument.create();
    const W = 1240, H = 1754, M = 96, maxW = W - M * 2;
    let cv, ctx;
    const pages = [];

    const startPage = () => {
      cv = document.createElement('canvas');
      cv.width = W; cv.height = H;
      ctx = cv.getContext('2d');
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, W, H);
      ctx.fillStyle = '#111827';
      return M + 20;
    };

    let y = startPage();
    const items = paragraphs && paragraphs.length ? paragraphs : [{ text: title || 'Empty Document' }];

    for (let i = 0; i < items.length; i++) {
      const obj = typeof items[i] === 'string' ? { text: items[i] } : items[i];
      const fSize = obj.heading === 1 ? 42 : obj.heading === 2 ? 33 : 26;
      const lineH = Math.round(fSize * 1.48);
      const weight = obj.bold || obj.heading ? '700' : '400';
      ctx.font = `${weight} ${fSize}px NotoEthiopic, sans-serif`;
      ctx.fillStyle = obj.heading ? '#06142B' : '#111827';

      for (const rl of String(obj.text || '').split('\n')) {
        for (const line of wrapCanvasText(ctx, rl, maxW)) {
          if (y + lineH > H - M) {
            pages.push(cv);
            y = startPage();
            ctx.font = `${weight} ${fSize}px NotoEthiopic, sans-serif`;
            ctx.fillStyle = obj.heading ? '#06142B' : '#111827';
          }
          ctx.fillText(line, M, y);
          y += lineH;
        }
      }
      y += Math.round(fSize * 0.45);
    }
    pages.push(cv);

    for (const c of pages) {
      const jpg = await pdfDoc.embedJpg(App.base64ToUint8(c.toDataURL('image/jpeg', 0.9).split(',')[1]));
      const p = pdfDoc.addPage([595.28, 841.89]);
      p.drawImage(jpg, { x: 0, y: 0, width: 595.28, height: 841.89 });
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

  async function buildPdfFromSlides(slides, themeKey) {
    if (!window.PDFLib) throw new Error('PDF-Lib engine not loaded');
    const themes = {
      navy: { bg: '#06142B', title: '#96FF00', body: '#F5FAFF', accent: '#00C8F0' },
      white: { bg: '#FFFFFF', title: '#06142B', body: '#1E293B', accent: '#168BFF' },
      blue: { bg: '#0B5ED7', title: '#FFFFFF', body: '#E2F1FF', accent: '#96FF00' },
      dark: { bg: '#111827', title: '#00C8F0', body: '#F3F4F6', accent: '#168BFF' }
    };
    const tc = themes[themeKey] || themes.navy;
    const pdfDoc = await PDFLib.PDFDocument.create();
    const W = 1600, H = 900;

    for (let i = 0; i < slides.length; i++) {
      const s = slides[i];
      const cv = document.createElement('canvas');
      cv.width = W; cv.height = H;
      const ctx = cv.getContext('2d');
      ctx.fillStyle = tc.bg; ctx.fillRect(0, 0, W, H);
      ctx.fillStyle = tc.accent; ctx.fillRect(0, 0, 22, H);

      ctx.font = '800 54px NotoEthiopic, sans-serif';
      ctx.fillStyle = tc.title;
      let y = 130;
      wrapCanvasText(ctx, s.title || `Slide ${i + 1}`, W - 180).slice(0, 2).forEach((l) => { ctx.fillText(l, 90, y); y += 68; });

      y += 24;
      const bodyMaxW = s.image ? 820 : W - 180;
      ctx.font = '400 34px NotoEthiopic, sans-serif';
      ctx.fillStyle = tc.body;
      for (const bp of String(s.body || '').split('\n')) {
        for (const l of wrapCanvasText(ctx, bp, bodyMaxW)) {
          if (y > H - 90) break;
          ctx.fillText(l, 90, y);
          y += 50;
        }
      }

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
      ctx.fillText(`MICAH Office  •  Slide ${i + 1} / ${slides.length}`, W - 360, H - 36);

      const jpg = await pdfDoc.embedJpg(App.base64ToUint8(cv.toDataURL('image/jpeg', 0.9).split(',')[1]));
      const page = pdfDoc.addPage([841.89, 473.56]);
      page.drawImage(jpg, { x: 0, y: 0, width: 841.89, height: 473.56 });
    }
    return await pdfDoc.save();
  }

  /* -------- WORD STUDIO & WPS TEMPLATES -------- */
  const WORD_TEMPLATES = {
    blank: '<p></p>',
    letter:
      '<p style="text-align:right;">Date: _______________</p>' +
      '<h2>To: ____________________</h2>' +
      '<h3>Subject: Application Letter</h3>' +
      '<p>Dear Hiring Manager,<br/>I am writing to express my strong interest in applying for the position at your organization.</p>' +
      '<p>Sincerely,<br/><b>Full Name:</b> ____________________<br/><b>Phone:</b> ____________________</p>',
    cv:
      '<h1>FULL NAME</h1>' +
      '<p>Addis Ababa, Ethiopia • +251 9XX XXX XXX • email@example.com</p>' +
      '<h2>Education</h2><p><b>B.Sc. Degree</b> — University Name (2022 – 2026)</p>' +
      '<h2>Skills</h2><ul><li>Data Analysis (SPSS, CSPro, Excel)</li><li>Reporting &amp; Presentations</li></ul>',
    cover:
      '<div style="text-align:center;"><h1>UNIVERSITY NAME</h1><h2>Department of _______________</h2>' +
      '<p><br/><b>Course Title:</b> _______________________</p>' +
      '<p><b>Assignment Title:</b> _______________________</p>' +
      '<p><br/><b>Prepared By:</b> _______________________<br/><b>ID No:</b> _______________________</p>' +
      '<p><b>Submitted To:</b> _______________________<br/><b>Date:</b> _______________________</p></div>'
  };

  function updateWordStats() {
    const txt = (App.$('wordCanvas').innerText || '').trim();
    App.$('wordStats').textContent = `${txt ? txt.split(/\s+/).length : 0} words`;
  }

  async function exportWordFormat(nameBase, fmt, shareMode) {
    const canvas = App.$('wordCanvas');
    const base = cleanBaseName(nameBase, 'New_Document');
    App.showLoading('Generating ' + fmt.toUpperCase() + '...');
    try {
      let bytes, mime, fileName;
      if (fmt === 'pdf') {
        bytes = await buildPdfFromParagraphs(base, extractParagraphsFromHtml(canvas));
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

  function initWordEditor() {
    const canvas = App.$('wordCanvas');
    canvas.addEventListener('input', updateWordStats);
    updateWordStats();

    document.querySelectorAll('#editor-word .tb-btn[data-cmd]').forEach((btn) => {
      btn.addEventListener('click', () => { canvas.focus(); document.execCommand(btn.dataset.cmd, false, null); });
    });
    App.$('wordFontSize').addEventListener('change', (e) => { canvas.focus(); document.execCommand('fontSize', false, e.target.value); });
    App.$('btnWordH1').addEventListener('click', () => { canvas.focus(); document.execCommand('formatBlock', false, 'H1'); });
    App.$('btnWordH2').addEventListener('click', () => { canvas.focus(); document.execCommand('formatBlock', false, 'H2'); });
    App.$('wordColorPicker').addEventListener('input', (e) => { canvas.focus(); document.execCommand('foreColor', false, e.target.value); });
    App.$('wordBgPicker').addEventListener('input', (e) => { canvas.focus(); document.execCommand('hiliteColor', false, e.target.value); });
    App.$('btnWordTable').addEventListener('click', () => {
      canvas.focus();
      document.execCommand('insertHTML', false, '<table><tr><th>Col 1</th><th>Col 2</th><th>Col 3</th></tr><tr><td>Data 1</td><td>Data 2</td><td>Data 3</td></tr></table><p></p>');
    });
    App.$('btnWordInsertImg').addEventListener('click', () => { App.$('inputWordImage').value = ''; App.$('inputWordImage').click(); });
    App.$('inputWordImage').addEventListener('change', (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      const fr = new FileReader();
      fr.onload = () => { canvas.focus(); document.execCommand('insertHTML', false, `<p><img src="${fr.result}" alt="Image"/></p>`); };
      fr.readAsDataURL(f);
    });
    App.$('btnWordSign').addEventListener('click', () => App.$('signModal').classList.remove('hidden'));
    App.$('btnWordPaperMode').addEventListener('click', () => {
      const isPaper = canvas.classList.toggle('paper-mode');
      canvas.classList.toggle('dark-mode', !isPaper);
      App.$('btnWordPaperMode').textContent = isPaper ? '☀️ Paper' : '🌙 Dark';
    });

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
  /* -------- MULTI-SHEET EXCEL STUDIO -------- */
  let excelSheets = [
    {
      name: 'Sheet1',
      rows: [
        ['No.', 'Item', 'Qty', 'Price', 'Total'],
        ['1', 'Notebook', '5', '120', '=C2*D2'],
        ['2', 'Pen Pack', '10', '35', '=C3*D3'],
        ['', 'Grand Total', '', '', '=SUM(E2:E3)'],
        ['', '', '', '', '']
      ]
    }
  ];
  let activeSheetIdx = 0, selR = 0, selC = 0;

  function currentRows() { return excelSheets[activeSheetIdx].rows; }

  function colLabel(idx) {
    let s = '', n = idx + 1;
    while (n > 0) {
      const m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function parseCellRef(ref) {
    const m = /^([A-Z]+)(\d+)$/i.exec(ref.trim());
    if (!m) return null;
    let c = 0;
    const letters = m[1].toUpperCase();
    for (let i = 0; i < letters.length; i++) c = c * 26 + (letters.charCodeAt(i) - 64);
    return { r: parseInt(m[2], 10) - 1, c: c - 1 };
  }

  function evalExcelCell(rows, r, c, depth) {
    if ((depth || 0) > 8) return '#ERR';
    const raw = (rows[r] && rows[r][c] !== undefined) ? String(rows[r][c]) : '';
    if (!raw.startsWith('=')) return raw;
    try {
      let expr = raw.slice(1).trim().toUpperCase();
      expr = expr.replace(/(SUM|AVERAGE|AVG|COUNT|MIN|MAX)\(([A-Z]+\d+):([A-Z]+\d+)\)/g, (_, fn, a, b) => {
        const p1 = parseCellRef(a), p2 = parseCellRef(b);
        if (!p1 || !p2) return '0';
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
        const p = parseCellRef(ref);
        if (!p) return '0';
        const v = parseFloat(evalExcelCell(rows, p.r, p.c, (depth || 0) + 1));
        return isNaN(v) ? '0' : String(v);
      });
      if (!/^[0-9+\-*/().\s]+$/.test(expr)) return '#ERR';
      const val = Function('"use strict"; return (' + expr + ');')();
      return Number.isFinite(val) ? String(Math.round(val * 100) / 100) : '#ERR';
    } catch (e) { return '#ERR'; }
  }

  function renderExcelGrid() {
    const tabWrap = App.$('excelSheetTabs');
    tabWrap.innerHTML = '';
    excelSheets.forEach((sh, i) => {
      const b = document.createElement('button');
      b.className = 'mini-sheet-btn' + (i === activeSheetIdx ? ' active' : '');
      b.textContent = sh.name;
      b.addEventListener('click', () => { activeSheetIdx = i; selR = 0; selC = 0; renderExcelGrid(); });
      tabWrap.appendChild(b);
    });

    const rows = currentRows();
    const colCount = Math.max(5, ...rows.map((r) => r.length));
    rows.forEach((r) => { while (r.length < colCount) r.push(''); });

    let html = '<thead><tr><th>#</th>';
    for (let c = 0; c < colCount; c++) html += `<th>${colLabel(c)}</th>`;
    html += '</tr></thead><tbody>';
    for (let r = 0; r < rows.length; r++) {
      html += `<tr><td class="row-num">${r + 1}</td>`;
      for (let c = 0; c < colCount; c++) {
        const active = r === selR && c === selC ? ' selected-cell' : '';
        html += `<td class="${active}" data-r="${r}" data-c="${c}" contenteditable="true">${App.escapeHtml(evalExcelCell(rows, r, c, 0))}</td>`;
      }
      html += '</tr>';
    }
    html += '</tbody>';
    const tbl = App.$('excelTable');
    tbl.innerHTML = html;

    App.$('excelActiveCell').textContent = colLabel(selC) + (selR + 1);
    App.$('excelFormulaInput').value = rows[selR] ? (rows[selR][selC] || '') : '';

    tbl.querySelectorAll('td[data-r]').forEach((td) => {
      td.addEventListener('focus', () => {
        selR = parseInt(td.dataset.r, 10);
        selC = parseInt(td.dataset.c, 10);
        tbl.querySelectorAll('td.selected-cell').forEach((x) => x.classList.remove('selected-cell'));
        td.classList.add('selected-cell');
        const raw = rows[selR][selC] || '';
        if (raw.startsWith('=')) td.textContent = raw;
        App.$('excelActiveCell').textContent = colLabel(selC) + (selR + 1);
        App.$('excelFormulaInput').value = raw;
      });
      td.addEventListener('blur', () => {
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
    const base = cleanBaseName(nameBase, 'MICAH_Sheet');
    App.showLoading('Generating ' + fmt.toUpperCase() + '...');
    try {
      let bytes, mime, fileName;
      if (fmt === 'csv') {
        const rows = currentRows();
        const csv = rows.map((row, r) => row.map((_, c) => `"${String(evalExcelCell(rows, r, c, 0)).replace(/"/g, '""')}"`).join(',')).join('\n');
        bytes = new TextEncoder().encode('\uFEFF' + csv);
        mime = MIME.csv; fileName = base + '.csv';
      } else if (fmt === 'pdf') {
        const rows = currentRows();
        const paras = [{ text: base, heading: 1 }];
        rows.forEach((row, r) => {
          const line = row.map((_, c) => evalExcelCell(rows, r, c, 0)).filter(Boolean).join('   |   ');
          if (line) paras.push({ text: line, bold: r === 0 });
        });
        bytes = await buildPdfFromParagraphs(base, paras);
        mime = MIME.pdf; fileName = base + '.pdf';
      } else {
        bytes = makeWorkbookBytes();
        mime = MIME.xlsx; fileName = base + '.xlsx';
      }
      if (shareMode) App.shareBinaryFile(fileName, mime, bytes);
      else App.saveBinaryFile(fileName, mime, bytes);
    } catch (e) { App.toast('❌ ' + e.message); }
    finally { App.hideLoading(); }
  }

  function initExcelEditor() {
    renderExcelGrid();
    const applyFormula = () => {
      const rows = currentRows();
      if (!rows[selR]) return;
      rows[selR][selC] = App.$('excelFormulaInput').value;
      renderExcelGrid();
    };
    App.$('btnExcelRecalc').addEventListener('click', applyFormula);
    App.$('excelFormulaInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') applyFormula(); });
    const insertQuickFx = (fn) => {
      const col = colLabel(selC), endR = Math.max(2, selR);
      currentRows()[selR][selC] = `=${fn}(${col}2:${col}${endR})`;
      renderExcelGrid();
    };
    App.$('btnFxSum').addEventListener('click', () => insertQuickFx('SUM'));
    App.$('btnFxAvg').addEventListener('click', () => insertQuickFx('AVERAGE'));
    App.$('btnExcelAddSheet').addEventListener('click', () => {
      excelSheets.push({ name: `Sheet${excelSheets.length + 1}`, rows: Array.from({ length: 6 }, () => ['', '', '', '', '']) });
      activeSheetIdx = excelSheets.length - 1; selR = 0; selC = 0; renderExcelGrid();
    });
    App.$('btnExcelAddRow').addEventListener('click', () => { currentRows().push(new Array(currentRows()[0].length).fill('')); renderExcelGrid(); });
    App.$('btnExcelAddCol').addEventListener('click', () => { currentRows().forEach((r) => r.push('')); renderExcelGrid(); });
    App.$('btnExcelDelRow').addEventListener('click', () => {
      if (currentRows().length <= 2) return App.toast('Minimum 2 rows required');
      currentRows().pop(); selR = Math.min(selR, currentRows().length - 1); renderExcelGrid();
    });
    App.$('btnExcelSave').addEventListener('click', () => exportExcelFormat(App.$('excelTitle').value, 'xlsx', false));
    App.$('btnExcelSaveAs').addEventListener('click', () => {
      App.openSaveAsModal({
        defaultName: App.$('excelTitle').value,
        formats: [
          { value: 'xlsx', label: 'Excel Workbook (.xlsx)' },
          { value: 'csv', label: 'CSV Spreadsheet (.csv)' },
          { value: 'pdf', label: 'PDF Document (.pdf)' }
        ],
        onConfirm: (name, fmt) => { App.$('excelTitle').value = name; exportExcelFormat(name, fmt, false); }
      });
    });
    App.$('btnExcelExport').addEventListener('click', () => {
      const n = App.$('excelTitle').value;
      App.openExportModal('📤 Export Excel Sheet', [
        { label: 'Export Excel (.xlsx)', icon: 'X', badgeCls: 'badge-excel', onClick: () => exportExcelFormat(n, 'xlsx', false) },
        { label: 'Export CSV (.csv)', icon: 'CSV', badgeCls: 'badge-word', onClick: () => exportExcelFormat(n, 'csv', false) },
        { label: 'Export PDF (.pdf)', icon: 'PDF', badgeCls: 'badge-pdf', onClick: () => exportExcelFormat(n, 'pdf', false) },
        { label: 'Print Sheet', icon: '🖨️', badgeCls: 'badge-txt', onClick: () => {
          const rows = currentRows();
          const h = `<h2>${App.escapeHtml(n)}</h2><table>` + rows.map((r, i) => '<tr>' + r.map((_, c) => i === 0 ? `<th>${App.escapeHtml(evalExcelCell(rows, i, c, 0))}</th>` : `<td>${App.escapeHtml(evalExcelCell(rows, i, c, 0))}</td>`).join('') + '</tr>').join('') + '</table>';
          App.printHtmlToPdf(n, h);
        } }
      ]);
    });
    App.$('btnExcelShare').addEventListener('click', () => exportExcelFormat(App.$('excelTitle').value, 'xlsx', true));
  }
  /* -------- POWERPOINT STUDIO, CREATE HUB & E-SIGNATURE -------- */
  let pptSlides = [
    { title: 'MICAH Office Presentation', body: '• Modern 16:9 Slide Deck\n• 100% Offline PPTX & Direct PDF Export', image: null },
    { title: 'Key Highlights', body: '• Fast, clean design\n• Full English & Amharic support', image: null }
  ];
  let pptIdx = 0, ssIdx = 0;

  const PPT_THEMES = {
    navy: { bg: '06142B', title: '96FF00', text: 'F5FAFF' },
    white: { bg: 'FFFFFF', title: '06142B', text: '1E293B' },
    blue: { bg: '0B5ED7', title: 'FFFFFF', text: 'E2F1FF' },
    dark: { bg: '111827', title: '00C8F0', text: 'F3F4F6' }
  };

  function renderPptUI() {
    const s = pptSlides[pptIdx] || pptSlides[0];
    const theme = App.$('pptTheme').value || 'navy';
    App.$('pptPreviewCard').className = 'ppt-preview theme-' + theme;
    App.$('pptPreviewTitle').textContent = s.title || '(Untitled)';
    App.$('pptPreviewBody').textContent = s.body || '';
    App.$('pptPreviewNum').textContent = `Slide ${pptIdx + 1} / ${pptSlides.length}`;

    const imgEl = App.$('pptPreviewImg');
    if (s.image) { imgEl.src = s.image; imgEl.classList.remove('hidden'); App.$('btnPptClearImg').classList.remove('hidden'); }
    else { imgEl.classList.add('hidden'); App.$('btnPptClearImg').classList.add('hidden'); }

    App.$('pptSlideTitle').value = s.title;
    App.$('pptSlideBody').value = s.body;

    const strip = App.$('pptSlideStrip');
    strip.innerHTML = '';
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
    pptx.layout = 'LAYOUT_16x9';
    const tc = PPT_THEMES[App.$('pptTheme').value] || PPT_THEMES.navy;
    pptSlides.forEach((s, i) => {
      const slide = pptx.addSlide();
      slide.background = { color: tc.bg };
      slide.addText(s.title || `Slide ${i + 1}`, { x: 0.6, y: 0.5, w: 8.8, h: 0.9, fontSize: 28, bold: true, color: tc.title });
      slide.addText(s.body || '', { x: 0.6, y: 1.6, w: s.image ? 5.2 : 8.8, h: 3.4, fontSize: 17, color: tc.text, valign: 'top' });
      if (s.image) slide.addImage({ data: s.image, x: 6.0, y: 1.6, w: 3.4, h: 3.2 });
      slide.addText(`MICAH Office • ${i + 1}/${pptSlides.length}`, { x: 0.6, y: 5.15, w: 8.8, h: 0.3, fontSize: 10, color: tc.text, align: 'right' });
    });
    return App.base64ToUint8(await pptx.write({ outputType: 'base64' }));
  }

  async function exportPptFormat(nameBase, fmt, shareMode) {
    const base = cleanBaseName(nameBase, 'MICAH_Slides');
    App.showLoading('Generating ' + fmt.toUpperCase() + '...');
    try {
      const bytes = fmt === 'pdf' ? await buildPdfFromSlides(pptSlides, App.$('pptTheme').value) : await makePptxBytes();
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
    if (s.image) { img.src = s.image; img.classList.remove('hidden'); }
    else img.classList.add('hidden');
    App.$('ssCounter').textContent = `${ssIdx + 1} / ${pptSlides.length}`;
  }

  function initPptEditor() {
    renderPptUI();
    App.$('pptTheme').addEventListener('change', renderPptUI);
    App.$('pptSlideTitle').addEventListener('input', (e) => { pptSlides[pptIdx].title = e.target.value; App.$('pptPreviewTitle').textContent = e.target.value || '(Untitled)'; });
    App.$('pptSlideBody').addEventListener('input', (e) => { pptSlides[pptIdx].body = e.target.value; App.$('pptPreviewBody').textContent = e.target.value; });
    App.$('btnPptAddSlide').addEventListener('click', () => { pptSlides.push({ title: `Slide ${pptSlides.length + 1}`, body: '• New bullet point', image: null }); pptIdx = pptSlides.length - 1; renderPptUI(); });
    App.$('btnPptDupSlide').addEventListener('click', () => { pptSlides.splice(pptIdx + 1, 0, Object.assign({}, pptSlides[pptIdx])); pptIdx++; renderPptUI(); });
    App.$('btnPptDelSlide').addEventListener('click', () => { if (pptSlides.length <= 1) return App.toast('At least 1 slide required'); pptSlides.splice(pptIdx, 1); pptIdx = Math.max(0, pptIdx - 1); renderPptUI(); });
    App.$('btnPptAttachImg').addEventListener('click', () => { App.$('inputPptImage').value = ''; App.$('inputPptImage').click(); });
    App.$('inputPptImage').addEventListener('change', (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      const fr = new FileReader();
      fr.onload = () => { pptSlides[pptIdx].image = fr.result; renderPptUI(); };
      fr.readAsDataURL(f);
    });
    App.$('btnPptClearImg').addEventListener('click', () => { pptSlides[pptIdx].image = null; renderPptUI(); });

    App.$('btnPptPlay').addEventListener('click', () => { ssIdx = pptIdx; renderSlideshowFrame(); App.$('slideshowModal').classList.remove('hidden'); });
    App.$('btnSsExit').addEventListener('click', () => App.$('slideshowModal').classList.add('hidden'));
    App.$('btnSsPrev').addEventListener('click', () => { ssIdx = Math.max(0, ssIdx - 1); renderSlideshowFrame(); });
    App.$('btnSsNext').addEventListener('click', () => { ssIdx = Math.min(pptSlides.length - 1, ssIdx + 1); renderSlideshowFrame(); });

    App.$('btnPptSave').addEventListener('click', () => exportPptFormat(App.$('pptTitle').value, 'pptx', false));
    App.$('btnPptSaveAs').addEventListener('click', () => {
      App.openSaveAsModal({
        defaultName: App.$('pptTitle').value,
        formats: [{ value: 'pptx', label: 'PowerPoint Deck (.pptx)' }, { value: 'pdf', label: 'PDF Slides (.pdf)' }],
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

  function initCreateHub() {
    document.querySelectorAll('[data-launch]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const [kind, tpl] = btn.dataset.launch.split(':');
        if (kind === 'tool' && tpl === 'img') {
          App.switchTab('tools'); App.$('inputImgToPdf').value = ''; App.$('inputImgToPdf').click(); return;
        }
        if (kind === 'word') {
          App.$('wordTitle').value = tpl === 'blank' ? 'New_Document' : `MICAH_${tpl.toUpperCase()}`;
          App.$('wordCanvas').innerHTML = WORD_TEMPLATES[tpl] || '<p></p>';
          updateWordStats(); App.switchEditor('word');
        } else if (kind === 'excel') {
          let rows = Array.from({ length: 6 }, () => ['', '', '', '', '']);
          if (tpl === 'budget') {
            rows = [
              ['Category', 'Planned (ETB)', 'Spent (ETB)', 'Balance'],
              ['Food', '4500', '3900', '=B2-C2'],
              ['Transport', '1200', '1050', '=B3-C3'],
              ['Internet', '800', '800', '=B4-C4'],
              ['Total', '=SUM(B2:B4)', '=SUM(C2:C4)', '=SUM(D2:D4)']
            ];
          } else if (tpl === 'attendance') {
            rows = [
              ['No.', 'Full Name', 'Mon', 'Tue', 'Wed', 'Total'],
              ['1', 'Abebe Kebede', '1', '1', '1', '=SUM(C2:E2)'],
              ['2', 'Sara Tadesse', '1', '0', '1', '=SUM(C3:E3)']
            ];
          }
          excelSheets = [{ name: 'Sheet1', rows }];
          activeSheetIdx = 0; selR = 0; selC = 0;
          App.$('excelTitle').value = tpl === 'blank' ? 'MICAH_Sheet' : `MICAH_${tpl}`;
          renderExcelGrid(); App.switchEditor('excel');
        } else if (kind === 'ppt') {
          pptSlides = tpl === 'business' ? [
            { title: 'Project Overview', body: '• Objectives & Scope\n• Key Milestones\n• Expected Impact', image: null },
            { title: 'Problem & Opportunity', body: '• Current challenges\n• Market needs & gaps', image: null },
            { title: 'Proposed Solution', body: '• Core features\n• Timeline & execution plan', image: null },
            { title: 'Thank You!', body: '• Questions & Discussion\n• Contact: MICAH Office', image: null }
          ] : [{ title: 'New Presentation', body: '• Add your main points here', image: null }];
          pptIdx = 0; App.$('pptTitle').value = tpl === 'business' ? 'Project_Deck' : 'MICAH_Slides';
          renderPptUI(); App.switchEditor('ppt');
        }
      });
    });
  }

  function initSignatureModal() {
    const c = App.$('signCanvas');
    const ctx = c.getContext('2d');
    ctx.lineWidth = 2.6; ctx.lineCap = 'round'; ctx.strokeStyle = '#06142B';
    let drawing = false, hasInk = false;
    const pos = (ev) => {
      const r = c.getBoundingClientRect();
      const pt = ev.touches ? ev.touches[0] : ev;
      return { x: (pt.clientX - r.left) * (c.width / r.width), y: (pt.clientY - r.top) * (c.height / r.height) };
    };
    const start = (ev) => { ev.preventDefault(); drawing = true; hasInk = true; const p = pos(ev); ctx.beginPath(); ctx.moveTo(p.x, p.y); };
    const move = (ev) => { if (!drawing) return; ev.preventDefault(); const p = pos(ev); ctx.lineTo(p.x, p.y); ctx.stroke(); };
    const end = () => { drawing = false; };
    c.addEventListener('mousedown', start); c.addEventListener('mousemove', move); window.addEventListener('mouseup', end);
    c.addEventListener('touchstart', start, { passive: false }); c.addEventListener('touchmove', move, { passive: false }); c.addEventListener('touchend', end);

    App.$('btnSignClear').addEventListener('click', () => { ctx.clearRect(0, 0, c.width, c.height); hasInk = false; });
    App.$('btnSignClose').addEventListener('click', () => App.$('signModal').classList.add('hidden'));
    App.$('btnSignSavePng').addEventListener('click', () => {
      if (!hasInk) return App.toast('Please draw your signature first');
      App.saveBinaryFile('MICAH_Signature.png', MIME.png, App.base64ToUint8(c.toDataURL('image/png').split(',')[1]));
      App.$('signModal').classList.add('hidden');
    });
    App.$('btnSignInsertWord').addEventListener('click', () => {
      if (!hasInk) return App.toast('Please draw your signature first');
      App.$('signModal').classList.add('hidden'); App.switchEditor('word');
      App.$('wordCanvas').innerHTML += `<p><img src="${c.toDataURL('image/png')}" alt="Signature" style="max-width:170px;"/></p>`;
      App.toast('✅ Signature inserted into Word');
    });
  }
  /* -------- OFFLINE CONVERTERS & WORKING READER BRIDGE -------- */
  let pendingSplitBytes = null, pendingSplitTotal = 0, pendingSplitName = 'document';

  function showToolStatus(title, msg, fileName, mime, bytes) {
    App.$('toolStatusTitle').textContent = title;
    App.$('toolStatusMsg').textContent = msg;
    const acts = App.$('toolResultActions');
    acts.innerHTML = '';
    if (bytes) {
      const btnOpen = document.createElement('button');
      btnOpen.className = 'btn-blue small-btn'; btnOpen.textContent = '👁️ Open';
      btnOpen.addEventListener('click', () => App.openFileFromArrayBuffer(fileName, bytes.buffer, true));
      const btnShare = document.createElement('button');
      btnShare.className = 'btn-lime small-btn'; btnShare.textContent = '↗ Share';
      btnShare.addEventListener('click', () => App.shareBinaryFile(fileName, mime, bytes));
      acts.append(btnOpen, btnShare);
    }
    App.$('toolStatusBox').classList.remove('hidden');
  }

  async function convertPdfBytesToDocx(fileName, bytes) {
    if (!window.pdfjsLib) throw new Error('PDF engine not loaded');
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'libs/pdf.worker.min.js';
    const pdf = await pdfjsLib.getDocument({ data: bytes.slice() }).promise;
    const paras = [];
    for (let p = 1; p <= pdf.numPages; p++) {
      const page = await pdf.getPage(p);
      const tc = await page.getTextContent();
      const line = tc.items.map((it) => it.str).join(' ').replace(/\s+/g, ' ').trim();
      if (line) paras.push({ text: line });
    }
    if (!paras.length) paras.push({ text: 'Note: This PDF contains scanned images with no selectable text.' });
    const outName = cleanBaseName(fileName, 'Converted') + '.docx';
    const docxBytes = await buildDocxBytes(paras);
    const res = App.saveBinaryFile(outName, MIME.docx, docxBytes);
    showToolStatus('✅ Converted PDF to Word', res.path || outName, outName, MIME.docx, docxBytes);
  }

  async function convertDocxBufferToPdf(fileName, arrayBuffer) {
    if (!window.mammoth) throw new Error('DOCX engine not loaded');
    const resHtml = await mammoth.convertToHtml({ arrayBuffer });
    const tmp = document.createElement('div');
    tmp.innerHTML = resHtml.value || '<p>(Empty Document)</p>';
    const outName = cleanBaseName(fileName, 'Converted') + '.pdf';
    const pdfBytes = await buildPdfFromParagraphs(outName, extractParagraphsFromHtml(tmp));
    const res = App.saveBinaryFile(outName, MIME.pdf, pdfBytes);
    showToolStatus('✅ Converted Word to PDF', res.path || outName, outName, MIME.pdf, pdfBytes);
  }

  async function convertPptxBufferToPdf(fileName, arrayBuffer) {
    if (!window.JSZip) throw new Error('PPTX engine not loaded');
    const zip = await JSZip.loadAsync(arrayBuffer);
    const slidePaths = Object.keys(zip.files)
      .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
      .sort((a, b) => parseInt(a.match(/\d+/)[0], 10) - parseInt(b.match(/\d+/)[0], 10));
    if (!slidePaths.length) throw new Error('No slides found in PPTX file');
    const parser = new DOMParser(), slides = [];
    for (let i = 0; i < slidePaths.length; i++) {
      const doc = parser.parseFromString(await zip.files[slidePaths[i]].async('string'), 'application/xml');
      const paras = Array.from(doc.getElementsByTagNameNS('*', 'p'))
        .map((p) => Array.from(p.getElementsByTagNameNS('*', 't')).map((t) => t.textContent).join('').trim()).filter(Boolean);
      slides.push({ title: paras[0] || `Slide ${i + 1}`, body: paras.slice(1).join('\n'), image: null });
    }
    const outName = cleanBaseName(fileName, 'Presentation') + '.pdf';
    const pdfBytes = await buildPdfFromSlides(slides, 'white');
    const res = App.saveBinaryFile(outName, MIME.pdf, pdfBytes);
    showToolStatus('✅ Converted PPT to PDF', res.path || outName, outName, MIME.pdf, pdfBytes);
  }

  function imageFileToJpegBytes(file) {
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(file), img = new Image();
      img.onload = () => {
        let w = img.width, h = img.height;
        if (w > 1600 || h > 1600) { const r = Math.min(1600 / w, 1600 / h); w = Math.round(w * r); h = Math.round(h * r); }
        const cv = document.createElement('canvas'); cv.width = w; cv.height = h;
        const ctx = cv.getContext('2d'); ctx.fillStyle = '#FFFFFF'; ctx.fillRect(0, 0, w, h); ctx.drawImage(img, 0, 0, w, h);
        URL.revokeObjectURL(url);
        resolve({ bytes: App.base64ToUint8(cv.toDataURL('image/jpeg', 0.88).split(',')[1]), width: w, height: h });
      };
      img.onerror = () => { URL.revokeObjectURL(url); reject(new Error('Invalid image')); };
      img.src = url;
    });
  }

  function parsePageRanges(str, total) {
    const set = new Set();
    String(str || '').split(',').forEach((part) => {
      const p = part.trim();
      if (!p) return;
      if (p.includes('-')) {
        const [a, b] = p.split('-').map((x) => parseInt(x.trim(), 10));
        if (!isNaN(a) && !isNaN(b)) for (let i = Math.max(1, a); i <= Math.min(total, b); i++) set.add(i - 1);
      } else {
        const n = parseInt(p, 10);
        if (!isNaN(n) && n >= 1 && n <= total) set.add(n - 1);
      }
    });
    return Array.from(set).sort((a, b) => a - b);
  }

  function initTools() {
    App.$('toolPdfToDocx').addEventListener('click', () => { App.$('inputPdfToDocx').value = ''; App.$('inputPdfToDocx').click(); });
    App.$('inputPdfToDocx').addEventListener('change', async (e) => {
      const f = e.target.files && e.target.files[0]; if (!f) return;
      if (!f.name.toLowerCase().endsWith('.pdf')) return App.toast('Please select a .pdf file');
      App.showLoading('Converting PDF to Word...');
      try { await convertPdfBytesToDocx(f.name, new Uint8Array(await f.arrayBuffer())); }
      catch (err) { App.toast('❌ ' + err.message); } finally { App.hideLoading(); }
    });

    App.$('toolDocxToPdf').addEventListener('click', () => { App.$('inputDocxToPdf').value = ''; App.$('inputDocxToPdf').click(); });
    App.$('inputDocxToPdf').addEventListener('change', async (e) => {
      const f = e.target.files && e.target.files[0]; if (!f) return;
      if (!f.name.toLowerCase().endsWith('.docx')) return App.toast('Please select a .docx file');
      App.showLoading('Converting Word to PDF...');
      try { await convertDocxBufferToPdf(f.name, await f.arrayBuffer()); }
      catch (err) { App.toast('❌ ' + err.message); } finally { App.hideLoading(); }
    });

    App.$('toolPptToPdf').addEventListener('click', () => { App.$('inputPptToPdf').value = ''; App.$('inputPptToPdf').click(); });
    App.$('inputPptToPdf').addEventListener('change', async (e) => {
      const f = e.target.files && e.target.files[0]; if (!f) return;
      if (!f.name.toLowerCase().endsWith('.pptx')) return App.toast('Please select a .pptx file');
      App.showLoading('Converting PPT to PDF...');
      try { await convertPptxBufferToPdf(f.name, await f.arrayBuffer()); }
      catch (err) { App.toast('❌ ' + err.message); } finally { App.hideLoading(); }
    });

    App.$('toolImgToPdf').addEventListener('click', () => { App.$('inputImgToPdf').value = ''; App.$('inputImgToPdf').click(); });
    App.$('inputImgToPdf').addEventListener('change', async (e) => {
      const files = Array.from(e.target.files || []); if (!files.length) return;
      App.showLoading(`Converting ${files.length} image(s) to PDF...`);
      try {
        const pdfDoc = await PDFLib.PDFDocument.create();
        for (const f of files) {
          const imgObj = await imageFileToJpegBytes(f);
          const jpg = await pdfDoc.embedJpg(imgObj.bytes);
          const page = pdfDoc.addPage([595.28, 841.89]);
          const sc = Math.min(547.28 / imgObj.width, 793.89 / imgObj.height);
          const dw = imgObj.width * sc, dh = imgObj.height * sc;
          page.drawImage(jpg, { x: (595.28 - dw) / 2, y: (841.89 - dh) / 2, width: dw, height: dh });
        }
        const outBytes = await pdfDoc.save(), outName = `MICAH_Images_${Date.now().toString().slice(-4)}.pdf`;
        const res = App.saveBinaryFile(outName, MIME.pdf, outBytes);
        showToolStatus('✅ Images Converted to PDF', res.path || outName, outName, MIME.pdf, outBytes);
      } catch (err) { App.toast('❌ ' + err.message); } finally { App.hideLoading(); }
    });

    App.$('toolMergePdf').addEventListener('click', () => { App.$('inputMergePdf').value = ''; App.$('inputMergePdf').click(); });
    App.$('inputMergePdf').addEventListener('change', async (e) => {
      const files = Array.from(e.target.files || []);
      if (files.length < 2) return App.toast('Please select 2 or more PDF files');
      App.showLoading('Merging PDFs...');
      try {
        const merged = await PDFLib.PDFDocument.create();
        for (const f of files) {
          const src = await PDFLib.PDFDocument.load(await f.arrayBuffer(), { ignoreEncryption: true });
          (await merged.copyPages(src, src.getPageIndices())).forEach((p) => merged.addPage(p));
        }
        const outBytes = await merged.save(), outName = `MICAH_Merged_${Date.now().toString().slice(-4)}.pdf`;
        const res = App.saveBinaryFile(outName, MIME.pdf, outBytes);
        showToolStatus('✅ PDFs Merged', res.path || outName, outName, MIME.pdf, outBytes);
      } catch (err) { App.toast('❌ ' + err.message); } finally { App.hideLoading(); }
    });

    App.$('toolSplitPdf').addEventListener('click', () => { App.$('inputSplitPdf').value = ''; App.$('inputSplitPdf').click(); });
    App.$('inputSplitPdf').addEventListener('change', async (e) => {
      const f = e.target.files && e.target.files[0]; if (!f) return;
      App.showLoading('Reading PDF pages...');
      try {
        const buf = await f.arrayBuffer();
        const src = await PDFLib.PDFDocument.load(buf, { ignoreEncryption: true });
        pendingSplitBytes = new Uint8Array(buf); pendingSplitTotal = src.getPageCount(); pendingSplitName = cleanBaseName(f.name, 'Document');
        App.$('splitFileName').textContent = 'File: ' + f.name;
        App.$('splitTotalPages').textContent = `Total pages: ${pendingSplitTotal}`;
        App.$('splitRangeInput').value = `1-${Math.min(2, pendingSplitTotal)}`;
        App.$('splitModal').classList.remove('hidden');
      } catch (err) { App.toast('❌ ' + err.message); } finally { App.hideLoading(); }
    });

    App.$('btnSplitCancel').addEventListener('click', () => App.$('splitModal').classList.add('hidden'));
    App.$('btnSplitConfirm').addEventListener('click', async () => {
      const indices = parsePageRanges(App.$('splitRangeInput').value, pendingSplitTotal);
      if (!indices.length) return App.toast('Enter valid page range (e.g. 1-3, 5)');
      App.$('splitModal').classList.add('hidden');
      App.showLoading('Splitting PDF...');
      try {
        const src = await PDFLib.PDFDocument.load(pendingSplitBytes, { ignoreEncryption: true });
        const out = await PDFLib.PDFDocument.create();
        (await out.copyPages(src, indices)).forEach((p) => out.addPage(p));
        const outBytes = await out.save(), outName = `${pendingSplitName}_split.pdf`;
        const res = App.saveBinaryFile(outName, MIME.pdf, outBytes);
        showToolStatus('✅ PDF Split Done', `${indices.length} page(s) saved: ${res.path || outName}`, outName, MIME.pdf, outBytes);
      } catch (err) { App.toast('❌ ' + err.message); } finally { App.hideLoading(); }
    });
    App.$('toolSignature').addEventListener('click', () => App.$('signModal').classList.remove('hidden'));
  }

  function initReaderBridge() {
    App.$('btnReaderEdit').addEventListener('click', () => {
      const rs = App.readerState;
      App.$('readerModal').classList.add('hidden'); rs.open = false;
      const base = cleanBaseName(rs.name, 'Document');

      if (rs.type === 'docx') {
        App.$('wordTitle').value = base;
        App.$('wordCanvas').innerHTML = rs.html || `<p>${App.escapeHtml(rs.text)}</p>`;
        updateWordStats(); App.switchEditor('word'); App.toast('📝 Opened in Word Studio');
      } else if (rs.type === 'pdf') {
        App.$('wordTitle').value = base + '_edited';
        const htmlParas = (rs.text || '').split(/\n+/).filter(Boolean).map((p) => `<p>${App.escapeHtml(p)}</p>`).join('');
        App.$('wordCanvas').innerHTML = htmlParas || '<p>(No selectable text found in PDF)</p>';
        updateWordStats(); App.switchEditor('word'); App.toast('📝 PDF text loaded for editing');
      } else if (['xlsx', 'xls', 'csv'].includes(rs.type) && rs.sheets) {
        excelSheets = Object.keys(rs.sheets).map((n) => ({
          name: n,
          rows: rs.sheets[n].length ? rs.sheets[n].map((r) => r.map((v) => String(v == null ? '' : v))) : [['', '', '']]
        }));
        activeSheetIdx = 0; selR = 0; selC = 0; App.$('excelTitle').value = base;
        renderExcelGrid(); App.switchEditor('excel'); App.toast('📊 Opened in Excel Studio');
      } else if (rs.type === 'pptx' && rs.slides && rs.slides.length) {
        pptSlides = rs.slides.map((s) => Object.assign({}, s));
        pptIdx = 0; App.$('pptTitle').value = base;
        renderPptUI(); App.switchEditor('ppt'); App.toast('📽️ Opened in PPT Studio');
      } else {
        App.$('wordTitle').value = base;
        App.$('wordCanvas').innerHTML = `<p>${App.escapeHtml(rs.text || '').replace(/\n/g, '<br/>')}</p>`;
        updateWordStats(); App.switchEditor('word'); App.toast('📝 Opened in Word Studio');
      }
    });

    App.$('btnReaderConvert').addEventListener('click', async () => {
      const rs = App.readerState;
      App.showLoading('Converting...');
      try {
        App.$('readerModal').classList.add('hidden'); rs.open = false; App.switchTab('tools');
        if (rs.type === 'pdf' && rs.bytes) await convertPdfBytesToDocx(rs.name, rs.bytes);
        else if (rs.type === 'docx' && rs.bytes) await convertDocxBufferToPdf(rs.name, rs.bytes.buffer);
        else if (rs.type === 'pptx' && rs.slides) {
          const outName = cleanBaseName(rs.name, 'Presentation') + '.pdf';
          const pdfBytes = await buildPdfFromSlides(rs.slides, 'white');
          const res = App.saveBinaryFile(outName, MIME.pdf, pdfBytes);
          showToolStatus('✅ Converted PPT to PDF', res.path || outName, outName, MIME.pdf, pdfBytes);
        }
      } catch (e) { App.toast('❌ ' + e.message); } finally { App.hideLoading(); }
    });

    const runReaderSaveAs = () => {
      const rs = App.readerState; if (!rs.bytes) return;
      const fmts = [{ value: rs.type, label: `Original (.${rs.type})` }];
      if (rs.type === 'pdf') fmts.push({ value: 'docx', label: 'Word (.docx)' }, { value: 'txt', label: 'Plain Text (.txt)' });
      else if (rs.type === 'docx') fmts.push({ value: 'pdf', label: 'PDF (.pdf)' }, { value: 'txt', label: 'Plain Text (.txt)' });
      else if (rs.type === 'pptx') fmts.push({ value: 'pdf', label: 'PDF Slides (.pdf)' });

      App.openSaveAsModal({
        defaultName: rs.name,
        formats: fmts,
        onConfirm: async (newName, fmt) => {
          const base = cleanBaseName(newName, 'Document');
          App.showLoading('Saving...');
          try {
            if (fmt === rs.type) App.saveBinaryFile(`${base}.${fmt}`, MIME[fmt] || 'application/octet-stream', rs.bytes);
            else if (fmt === 'docx' && rs.type === 'pdf') await convertPdfBytesToDocx(base + '.pdf', rs.bytes);
            else if (fmt === 'pdf' && rs.type === 'docx') await convertDocxBufferToPdf(base + '.docx', rs.bytes.buffer);
            else if (fmt === 'pdf' && rs.type === 'pptx' && rs.slides) App.saveBinaryFile(base + '.pdf', MIME.pdf, await buildPdfFromSlides(rs.slides, 'white'));
            else if (fmt === 'txt') App.saveBinaryFile(base + '.txt', MIME.txt, new TextEncoder().encode(rs.text || ''));
          } catch (e) { App.toast('❌ ' + e.message); } finally { App.hideLoading(); }
        }
      });
    };

    App.$('btnReaderSaveAs').addEventListener('click', runReaderSaveAs);
    App.$('btnReaderShare').addEventListener('click', () => {
      const rs = App.readerState;
      if (rs.bytes) App.shareBinaryFile(rs.name, MIME[rs.type] || '*/*', rs.bytes);
    });
    App.$('btnReaderExportMenu').addEventListener('click', () => {
      const rs = App.readerState;
      const opts = [
        { label: 'Save Copy', icon: '💾', badgeCls: 'badge-excel', onClick: () => rs.bytes && App.saveBinaryFile(rs.name, MIME[rs.type] || 'application/octet-stream', rs.bytes) },
        { label: 'Save As...', icon: '📝', badgeCls: 'badge-word', onClick: runReaderSaveAs },
        { label: 'Share File', icon: '↗', badgeCls: 'badge-ppt', onClick: () => rs.bytes && App.shareBinaryFile(rs.name, MIME[rs.type] || '*/*', rs.bytes) },
        { label: 'Print', icon: '🖨️', badgeCls: 'badge-txt', onClick: () => App.printHtmlToPdf(rs.name, rs.html || `<pre style="white-space:pre-wrap;">${App.escapeHtml(rs.text)}</pre>`) }
      ];
      if (rs.type === 'pdf') opts.unshift({ label: 'Export to Word', icon: 'W', badgeCls: 'badge-word', onClick: () => App.$('btnReaderConvert').click() });
      if (rs.type === 'docx' || rs.type === 'pptx') opts.unshift({ label: 'Export to PDF', icon: 'PDF', badgeCls: 'badge-pdf', onClick: () => App.$('btnReaderConvert').click() });
      App.openExportModal('📄 File Actions — ' + rs.name, opts);
    });
  }

  document.addEventListener('DOMContentLoaded', () => {
    initCreateHub();
    initWordEditor();
    initExcelEditor();
    initPptEditor();
    initSignatureModal();
    initTools();
    initReaderBridge();
  });
})();
