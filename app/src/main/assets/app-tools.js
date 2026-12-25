/* MICAH Office - Word, Excel, PowerPoint Editors & Offline Converters */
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
    png: 'image/png'
  };

  /* -------- Offline DOCX Generator (JSZip OOXML) -------- */
  function xmlEsc(s) {
    return String(s || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  async function buildDocxBytes(paragraphs) {
    if (!window.JSZip) throw new Error('JSZip engine not loaded');
    const NS = 'http://schemas.openxmlformats.org';
    const zip = new JSZip();

    const pXml = (paragraphs.length ? paragraphs : [{ text: '' }]).map((item) => {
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

  /* -------- WORD EDITOR -------- */
  const WORD_TEMPLATES = {
    blank: '<p></p>',
    letter:
      '<p style="text-align:right;">ቀን: _______________</p>' +
      '<h2>ለ ____________________</h2>' +
      '<h3>ጉዳዩ፡- የሥራ / የአገልግሎት ማመልከቻ</h3>' +
      '<p>ከላይ በርዕሱ እንደተገለጸው ____________________________ ሆኜ እንድቀጠር/አገልግሎት እንዳገኝ በአክብሮት እጠይቃለሁ።</p>' +
      '<p>ከሰላምታ ጋር፣<br/><b>ስም:</b> ____________________<br/><b>ስልክ:</b> ____________________</p>',
    cv:
      '<h1>ሙሉ ስም (FULL NAME)</h1>' +
      '<p>አዲስ አበባ፣ ኢትዮጵያ • ስልክ: +251 9XX XXX XXX • ኢሜይል: name@email.com</p>' +
      '<h2>ትምህርት (Education)</h2><p><b>B.Sc. in Statistics</b> — ዩኒቨርሲቲ ስም (2022 - 2026)</p>' +
      '<h2>ክህሎቶች (Skills)</h2><ul><li>Data Analysis (SPSS, CSPro, Excel)</li><li>Microsoft Office &amp; Reporting</li></ul>',
    cover:
      '<div style="text-align:center;"><h1>UNIVERSITY NAME</h1><h2>Department of _______________</h2>' +
      '<p><br/><b>Course Title:</b> _______________________</p>' +
      '<p><b>Assignment Title:</b> _______________________</p>' +
      '<p><br/><b>Prepared By:</b> _______________________<br/><b>ID No:</b> _______________________</p>' +
      '<p><b>Submitted To:</b> _______________________<br/><b>Date:</b> _______________________</p></div>'
  };

  function initWordEditor() {
    const canvas = App.$('wordCanvas');

    document.querySelectorAll('#editor-word .tb-btn[data-cmd]').forEach((btn) => {
      btn.addEventListener('click', () => {
        canvas.focus();
        document.execCommand(btn.dataset.cmd, false, null);
      });
    });

    App.$('btnWordH1').addEventListener('click', () => {
      canvas.focus();
      document.execCommand('formatBlock', false, 'H1');
    });
    App.$('btnWordH2').addEventListener('click', () => {
      canvas.focus();
      document.execCommand('formatBlock', false, 'H2');
    });
    App.$('wordColorPicker').addEventListener('input', (e) => {
      canvas.focus();
      document.execCommand('foreColor', false, e.target.value);
    });
    App.$('btnWordTable').addEventListener('click', () => {
      canvas.focus();
      document.execCommand('insertHTML', false,
        '<table><tr><th>ርዕስ 1</th><th>ርዕስ 2</th><th>ርዕስ 3</th></tr>' +
        '<tr><td>ውሂብ 1</td><td>ውሂብ 2</td><td>ውሂብ 3</td></tr></table><p></p>');
    });
    App.$('btnWordSign').addEventListener('click', () => openSignModal());

    App.$('btnWordPaperMode').addEventListener('click', () => {
      const isPaper = canvas.classList.toggle('paper-mode');
      canvas.classList.toggle('dark-mode', !isPaper);
      App.$('btnWordPaperMode').textContent = isPaper ? '☀️ Paper' : '🌙 Dark';
    });

    App.$('wordTemplate').addEventListener('change', (e) => {
      const key = e.target.value;
      if (key && WORD_TEMPLATES[key] !== undefined) {
        canvas.innerHTML = WORD_TEMPLATES[key];
        App.toast('ቴምፕሌት ተጫኗል');
      }
      e.target.value = '';
    });

    const getWordName = (ext) => ((App.$('wordTitle').value \vert{}\vert{} 'MICAH_Document').trim().replace(/\.[^.]+$/, '')) + '.' + ext;

    App.$('btnWordSaveDocx').addEventListener('click', async () => {
      App.showLoading('DOCX በማዘጋጀት ላይ...');
      try {
        const bytes = await buildDocxBytes(extractParagraphsFromHtml(canvas));
        App.saveBinaryFile(getWordName('docx'), MIME.docx, bytes);
      } catch (e) { App.toast('ስህተት: ' + e.message); }
      finally { App.hideLoading(); }
    });

    App.$('btnWordSavePdf').addEventListener('click', () => {
      App.printHtmlToPdf(getWordName('pdf'), canvas.innerHTML);
    });

    App.$('btnWordShare').addEventListener('click', async () => {
      App.showLoading('Share በማዘጋጀት ላይ...');
      try {
        const bytes = await buildDocxBytes(extractParagraphsFromHtml(canvas));
        App.shareBinaryFile(getWordName('docx'), MIME.docx, bytes);
      } catch (e) { App.toast('ስህተት: ' + e.message); }
      finally { App.hideLoading(); }
    });
  }

  /* -------- E-SIGNATURE MODAL -------- */
  let signCtx = null, signing = false, signHasInk = false;

  function openSignModal() {
    App.$('signModal').classList.remove('hidden');
  }

  function initSignatureModal() {
    const c = App.$('signCanvas');
    signCtx = c.getContext('2d');
    signCtx.lineWidth = 2.6;
    signCtx.lineCap = 'round';
    signCtx.strokeStyle = '#06142B';

    const getPos = (ev) => {
      const r = c.getBoundingClientRect();
      const pt = ev.touches ? ev.touches[0] : ev;
      return { x: (pt.clientX - r.left) * (c.width / r.width), y: (pt.clientY - r.top) * (c.height / r.height) };
    };

    const start = (ev) => {
      ev.preventDefault();
      signing = true;
      signHasInk = true;
      const p = getPos(ev);
      signCtx.beginPath();
      signCtx.moveTo(p.x, p.y);
    };
    const move = (ev) => {
      if (!signing) return;
      ev.preventDefault();
      const p = getPos(ev);
      signCtx.lineTo(p.x, p.y);
      signCtx.stroke();
    };
    const end = () => { signing = false; };

    c.addEventListener('mousedown', start);
    c.addEventListener('mousemove', move);
    window.addEventListener('mouseup', end);
    c.addEventListener('touchstart', start, { passive: false });
    c.addEventListener('touchmove', move, { passive: false });
    c.addEventListener('touchend', end);

    App.$('btnSignClear').addEventListener('click', () => {
      signCtx.clearRect(0, 0, c.width, c.height);
      signHasInk = false;
    });
    App.$('btnSignClose').addEventListener('click', () => App.$('signModal').classList.add('hidden'));

    App.$('btnSignSavePng').addEventListener('click', () => {
      if (!signHasInk) return App.toast('መጀመሪያ ፊርማዎን ይፈርሙ');
      const b64 = c.toDataURL('image/png').split(',')[1];
      App.saveBinaryFile('MICAH_Signature.png', MIME.png, App.base64ToUint8(b64));
      App.$('signModal').classList.add('hidden');
    });

    App.$('btnSignInsertWord').addEventListener('click', () => {
      if (!signHasInk) return App.toast('መጀመሪያ ፊርማዎን ይፈርሙ');
      const dataUrl = c.toDataURL('image/png');
      App.$('signModal').classList.add('hidden');
      App.switchEditor('word');
      App.$('wordCanvas').innerHTML += `<p><img src="${dataUrl}" alt="Signature" style="max-width:170px;"/></p>`;
      App.toast('✅ ፊርማው Word ሰነድ ላይ ገብቷል');
    });
  }
  /* -------- EXCEL EDITOR -------- */
  let excelRows = [
    ['ተ.ቁ', 'ዝርዝር (Item)', 'ብዛት', 'ዋጋ', 'ጠቅላላ'],
    ['1', 'ደብተር', '5', '120', '=C2*D2'],
    ['2', 'እስክሪብቶ', '10', '35', '=C3*D3'],
    ['', 'ድምር (Total)', '', '', '=SUM(E2:E3)'],
    ['', '', '', '', '']
  ];
  let selR = 0, selC = 0;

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

  function evalExcelCell(r, c, depth) {
    if ((depth || 0) > 8) return '#ERR';
    const raw = (excelRows[r] && excelRows[r][c] !== undefined) ? String(excelRows[r][c]) : '';
    if (!raw.startsWith('=')) return raw;
    try {
      let expr = raw.slice(1).trim().toUpperCase();
      expr = expr.replace(/(SUM|AVERAGE|AVG|COUNT|MIN|MAX)\(([A-Z]+\d+):([A-Z]+\d+)\)/g, (_, fn, a, b) => {
        const p1 = parseCellRef(a), p2 = parseCellRef(b);
        if (!p1 || !p2) return '0';
        const vals = [];
        for (let rr = Math.min(p1.r, p2.r); rr <= Math.max(p1.r, p2.r); rr++) {
          for (let cc = Math.min(p1.c, p2.c); cc <= Math.max(p1.c, p2.c); cc++) {
            const v = parseFloat(evalExcelCell(rr, cc, (depth || 0) + 1));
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
        const v = parseFloat(evalExcelCell(p.r, p.c, (depth || 0) + 1));
        return isNaN(v) ? '0' : String(v);
      });

      if (!/^[0-9+\-*/().\s]+$/.test(expr)) return '#ERR';
      const val = Function('"use strict"; return (' + expr + ');')();
      return Number.isFinite(val) ? String(Math.round(val * 100) / 100) : '#ERR';
    } catch (e) {
      return '#ERR';
    }
  }

  function renderExcelGrid() {
    const tbl = App.$('excelTable');
    const colCount = Math.max(5, ...excelRows.map((r) => r.length));
    excelRows.forEach((r) => { while (r.length < colCount) r.push(''); });

    let html = '<thead><tr><th>#</th>';
    for (let c = 0; c < colCount; c++) html += `<th>${colLabel(c)}</th>`;
    html += '</tr></thead><tbody>';

    for (let r = 0; r < excelRows.length; r++) {
      html += `<tr><td class="row-num">${r + 1}</td>`;
      for (let c = 0; c < colCount; c++) {
        const active = r === selR && c === selC ? ' selected-cell' : '';
        const disp = evalExcelCell(r, c, 0);
        html += `<td class="${active}" data-r="${r}" data-c="${c}" contenteditable="true">${App.escapeHtml(disp)}</td>`;
      }
      html += '</tr>';
    }
    html += '</tbody>';
    tbl.innerHTML = html;

    App.$('excelActiveCell').textContent = colLabel(selC) + (selR + 1);
    App.$('excelFormulaInput').value = excelRows[selR] ? (excelRows[selR][selC] || '') : '';

    tbl.querySelectorAll('td[data-r]').forEach((td) => {
      td.addEventListener('focus', () => {
        selR = parseInt(td.dataset.r, 10);
        selC = parseInt(td.dataset.c, 10);
        tbl.querySelectorAll('td.selected-cell').forEach((x) => x.classList.remove('selected-cell'));
        td.classList.add('selected-cell');
        const raw = excelRows[selR][selC] || '';
        if (raw.startsWith('=')) td.textContent = raw;
        App.$('excelActiveCell').textContent = colLabel(selC) + (selR + 1);
        App.$('excelFormulaInput').value = raw;
      });
      td.addEventListener('blur', () => {
        const r = parseInt(td.dataset.r, 10), c = parseInt(td.dataset.c, 10);
        excelRows[r][c] = td.textContent.trim();
        renderExcelGrid();
      });
    });
  }

  function buildEvaluatedMatrix() {
    return excelRows.map((row, r) => row.map((_, c) => {
      const v = evalExcelCell(r, c, 0);
      return v !== '' && !isNaN(Number(v)) ? Number(v) : v;
    }));
  }

  function initExcelEditor() {
    renderExcelGrid();

    const applyFormulaBar = () => {
      if (!excelRows[selR]) return;
      excelRows[selR][selC] = App.$('excelFormulaInput').value;
      renderExcelGrid();
    };
    App.$('btnExcelRecalc').addEventListener('click', applyFormulaBar);
    App.$('excelFormulaInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') applyFormulaBar(); });

    App.$('btnExcelAddRow').addEventListener('click', () => {
      excelRows.push(new Array(excelRows[0].length).fill(''));
      renderExcelGrid();
    });
    App.$('btnExcelAddCol').addEventListener('click', () => {
      excelRows.forEach((r) => r.push(''));
      renderExcelGrid();
    });
    App.$('btnExcelDelRow').addEventListener('click', () => {
      if (excelRows.length <= 2) return App.toast('ቢያንስ 2 ረድፍ ያስፈልጋል');
      excelRows.pop();
      selR = Math.min(selR, excelRows.length - 1);
      renderExcelGrid();
    });

    App.$('excelTemplate').addEventListener('change', (e) => {
      const k = e.target.value;
      if (k === 'blank') excelRows = Array.from({ length: 6 }, () => ['', '', '', '', '']);
      else if (k === 'budget') {
        excelRows = [
          ['ምድብ (Category)', 'የታቀደ (ETB)', 'ወጪ (ETB)', 'ቀሪ (Balance)'],
          ['ምግብ', '4500', '3900', '=B2-C2'],
          ['ትራንስፖርት', '1200', '1050', '=B3-C3'],
          ['ኢንተርኔት', '800', '800', '=B4-C4'],
          ['ጠቅላላ', '=SUM(B2:B4)', '=SUM(C2:C4)', '=SUM(D2:D4)']
        ];
      } else if (k === 'attendance') {
        excelRows = [
          ['ተ.ቁ', 'ሙሉ ስም', 'ሰኞ', 'ማክሰኞ', 'ረቡዕ', 'ጠቅላላ'],
          ['1', 'አበበ ከበደ', '1', '1', '1', '=SUM(C2:E2)'],
          ['2', 'ሳራ ታደሰ', '1', '0', '1', '=SUM(C3:E3)']
        ];
      }
      if (k) { selR = 0; selC = 0; renderExcelGrid(); App.toast('Excel ቴምፕሌት ተጫኗል'); }
      e.target.value = '';
    });

    const getName = (ext) => ((App.$('excelTitle').value \vert{}\vert{} 'MICAH_Sheet').trim().replace(/\.[^.]+$/, '')) + '.' + ext;
    const makeXlsxBytes = () => {
      const wb = XLSX.utils.book_new();
      const ws = XLSX.utils.aoa_to_sheet(buildEvaluatedMatrix());
      XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
      return new Uint8Array(XLSX.write(wb, { bookType: 'xlsx', type: 'array' }));
    };

    App.$('btnExcelSaveXlsx').addEventListener('click', () => {
      try { App.saveBinaryFile(getName('xlsx'), MIME.xlsx, makeXlsxBytes()); }
      catch (e) { App.toast('XLSX ስህተት: ' + e.message); }
    });
    App.$('btnExcelSaveCsv').addEventListener('click', () => {
      const csv = buildEvaluatedMatrix().map((r) => r.map((v) => `"${String(v).replace(/"/g, '""')}"`).join(',')).join('\n');
      App.saveBinaryFile(getName('csv'), MIME.csv, new TextEncoder().encode('\uFEFF' + csv));
    });
    App.$('btnExcelSavePdf').addEventListener('click', () => {
      const m = buildEvaluatedMatrix();
      const html = `<h2>${App.escapeHtml(App.$('excelTitle').value)}</h2><table>` +
        m.map((r, i) => '<tr>' + r.map((v) => i === 0 ? `<th>${App.escapeHtml(v)}</th>` : `<td>${App.escapeHtml(v)}</td>`).join('') + '</tr>').join('') + '</table>';
      App.printHtmlToPdf(getName('pdf'), html);
    });
    App.$('btnExcelShare').addEventListener('click', () => {
      try { App.shareBinaryFile(getName('xlsx'), MIME.xlsx, makeXlsxBytes()); }
      catch (e) { App.toast('Share ስህተት: ' + e.message); }
    });
  }

  /* -------- POWERPOINT EDITOR -------- */
  let pptSlides = [
    { title: 'MICAH Office Presentation', body: '• ዘመናዊ የፕሬዘንቴሽን ስላይድ\n• 100% Offline PPTX & PDF Export', image: null },
    { title: 'ዋና ነጥቦች (Key Points)', body: '• ቀላል ዲዛይን እና ፈጣን አሰራር\n• የአማርኛ እና እንግሊዝኛ ድጋፍ', image: null }
  ];
  let pptIdx = 0;

  const PPT_THEME_COLORS = {
    navy: { bg: '06142B', title: '96FF00', text: 'F5FAFF' },
    white: { bg: 'FFFFFF', title: '06142B', text: '1E293B' },
    blue: { bg: '0B5ED7', title: 'FFFFFF', text: 'E2F1FF' },
    dark: { bg: '111827', title: '00C8F0', text: 'F3F4F6' }
  };

  function renderPptUI() {
    const s = pptSlides[pptIdx] || pptSlides[0];
    const theme = App.$('pptTheme').value || 'navy';
    const card = App.$('pptPreviewCard');
    card.className = 'ppt-preview theme-' + theme;
    App.$('pptPreviewTitle').textContent = s.title || '(ርዕስ የለም)';
    App.$('pptPreviewBody').textContent = s.body || '';
    App.$('pptPreviewNum').textContent = `Slide ${pptIdx + 1} / ${pptSlides.length}`;

    const imgEl = App.$('pptPreviewImg');
    if (s.image) {
      imgEl.src = s.image;
      imgEl.classList.remove('hidden');
      App.$('btnPptClearImg').classList.remove('hidden');
    } else {
      imgEl.classList.add('hidden');
      App.$('btnPptClearImg').classList.add('hidden');
    }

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

  function initPptEditor() {
    renderPptUI();

    App.$('pptTheme').addEventListener('change', renderPptUI);
    App.$('pptSlideTitle').addEventListener('input', (e) => {
      pptSlides[pptIdx].title = e.target.value;
      App.$('pptPreviewTitle').textContent = e.target.value || '(ርዕስ የለም)';
    });
    App.$('pptSlideBody').addEventListener('input', (e) => {
      pptSlides[pptIdx].body = e.target.value;
      App.$('pptPreviewBody').textContent = e.target.value;
    });
    App.$('btnPptAddSlide').addEventListener('click', () => {
      pptSlides.push({ title: `Slide ${pptSlides.length + 1}`, body: '• አዲስ ነጥብ', image: null });
      pptIdx = pptSlides.length - 1;
      renderPptUI();
    });
    App.$('btnPptDupSlide').addEventListener('click', () => {
      pptSlides.splice(pptIdx + 1, 0, Object.assign({}, pptSlides[pptIdx]));
      pptIdx++;
      renderPptUI();
    });
    App.$('btnPptDelSlide').addEventListener('click', () => {
      if (pptSlides.length <= 1) return App.toast('ቢያንስ 1 ስላይድ ያስፈልጋል');
      pptSlides.splice(pptIdx, 1);
      pptIdx = Math.max(0, pptIdx - 1);
      renderPptUI();
    });

    App.$('btnPptAttachImg').addEventListener('click', () => {
      App.$('inputPptImage').value = '';
      App.$('inputPptImage').click();
    });
    App.$('inputPptImage').addEventListener('change', (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      const fr = new FileReader();
      fr.onload = () => { pptSlides[pptIdx].image = fr.result; renderPptUI(); };
      fr.readAsDataURL(f);
    });
    App.$('btnPptClearImg').addEventListener('click', () => {
      pptSlides[pptIdx].image = null;
      renderPptUI();
    });

    const getName = (ext) => ((App.$('pptTitle').value \vert{}\vert{} 'MICAH_Presentation').trim().replace(/\.[^.]+$/, '')) + '.' + ext;

    async function makePptxBytes() {
      if (!window.PptxGenJS) throw new Error('PPTX engine not loaded');
      const pptx = new PptxGenJS();
      pptx.layout = 'LAYOUT_16x9';
      const tc = PPT_THEME_COLORS[App.$('pptTheme').value] || PPT_THEME_COLORS.navy;

      pptSlides.forEach((s, i) => {
        const slide = pptx.addSlide();
        slide.background = { color: tc.bg };
        slide.addText(s.title || `Slide ${i + 1}`, {
          x: 0.6, y: 0.5, w: 8.8, h: 0.9, fontSize: 28, bold: true, color: tc.title
        });
        slide.addText(s.body || '', {
          x: 0.6, y: 1.6, w: s.image ? 5.2 : 8.8, h: 3.4, fontSize: 17, color: tc.text, valign: 'top'
        });
        if (s.image) {
          slide.addImage({ data: s.image, x: 6.0, y: 1.6, w: 3.4, h: 3.2 });
        }
        slide.addText(`MICAH Office • ${i + 1}/${pptSlides.length}`, {
          x: 0.6, y: 5.15, w: 8.8, h: 0.3, fontSize: 10, color: tc.text, align: 'right'
        });
      });

      const b64 = await pptx.write({ outputType: 'base64' });
      return App.base64ToUint8(b64);
    }

    App.$('btnPptSavePptx').addEventListener('click', async () => {
      App.showLoading('PPTX በማዘጋጀት ላይ...');
      try { App.saveBinaryFile(getName('pptx'), MIME.pptx, await makePptxBytes()); }
      catch (e) { App.toast('PPTX ስህተት: ' + e.message); }
      finally { App.hideLoading(); }
    });

    App.$('btnPptSavePdf').addEventListener('click', () => {
      const html = pptSlides.map((s, i) =>
        `<div class="ppt-print-slide"><h1>${App.escapeHtml(s.title)}</h1>` +
        `<p style="white-space:pre-wrap;font-size:16px;">${App.escapeHtml(s.body)}</p>` +
        (s.image ? `<img src="${s.image}" style="max-height:240px;margin-top:12px;"/>` : '') +
        `<div style="margin-top:16px;color:#64748B;font-size:12px;">Slide ${i + 1} / ${pptSlides.length}</div></div>`
      ).join('');
      App.printHtmlToPdf(getName('pdf'), html);
    });

    App.$('btnPptShare').addEventListener('click', async () => {
      App.showLoading('Share በማዘጋጀት ላይ...');
      try { App.shareBinaryFile(getName('pptx'), MIME.pptx, await makePptxBytes()); }
      catch (e) { App.toast('Share ስህተት: ' + e.message); }
      finally { App.hideLoading(); }
    });
  }
  /* -------- OFFLINE CONVERTERS & PDF TOOLKIT -------- */
  let pendingSplitBytes = null;
  let pendingSplitTotal = 0;
  let pendingSplitName = 'document';

  function showToolStatus(title, msg, fileName, mime, bytes) {
    App.$('toolStatusTitle').textContent = title;
    App.$('toolStatusMsg').textContent = msg;
    const acts = App.$('toolResultActions');
    acts.innerHTML = '';
    if (bytes) {
      const btnOpen = document.createElement('button');
      btnOpen.className = 'btn-blue small-btn';
      btnOpen.textContent = '👁️ ክፈት';
      btnOpen.addEventListener('click', () => App.openFileFromArrayBuffer(fileName, bytes.buffer));

      const btnShare = document.createElement('button');
      btnShare.className = 'btn-lime small-btn';
      btnShare.textContent = '↗ Share';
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
    if (!paras.length) {
      paras.push({ text: 'ማሳሰቢያ: ይህ PDF ፎቶ (Scanned Image) ስለሆነ ጽሁፍ አልተገኘበትም።' });
    }

    const outName = fileName.replace(/\.pdf$/i, '') + '.docx';
    const docxBytes = await buildDocxBytes(paras);
    const res = App.saveBinaryFile(outName, MIME.docx, docxBytes);
    showToolStatus('✅ PDF ወደ Word ተቀይሯል', res.path || outName, outName, MIME.docx, docxBytes);
  }

  function imageFileToJpegBytes(file) {
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.onload = () => {
        const maxDim = 1600;
        let w = img.width, h = img.height;
        if (w > maxDim || h > maxDim) {
          const ratio = Math.min(maxDim / w, maxDim / h);
          w = Math.round(w * ratio);
          h = Math.round(h * ratio);
        }
        const cv = document.createElement('canvas');
        cv.width = w;
        cv.height = h;
        const ctx = cv.getContext('2d');
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, w, h);
        ctx.drawImage(img, 0, 0, w, h);
        URL.revokeObjectURL(url);
        const b64 = cv.toDataURL('image/jpeg', 0.88).split(',')[1];
        resolve({ bytes: App.base64ToUint8(b64), width: w, height: h });
      };
      img.onerror = () => { URL.revokeObjectURL(url); reject(new Error('ፎቶውን ማንበብ አልተቻለም')); };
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
        if (!isNaN(a) && !isNaN(b)) {
          for (let i = Math.max(1, a); i <= Math.min(total, b); i++) set.add(i - 1);
        }
      } else {
        const n = parseInt(p, 10);
        if (!isNaN(n) && n >= 1 && n <= total) set.add(n - 1);
      }
    });
    return Array.from(set).sort((a, b) => a - b);
  }

  function initTools() {
    // 1. PDF -> Word (.docx)
    App.$('toolPdfToDocx').addEventListener('click', () => {
      App.$('inputPdfToDocx').value = '';
      App.$('inputPdfToDocx').click();
    });
    App.$('inputPdfToDocx').addEventListener('change', async (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      App.showLoading('PDF ወደ Word በመቀየር ላይ...');
      try { await convertPdfBytesToDocx(f.name, new Uint8Array(await f.arrayBuffer())); }
      catch (err) { App.toast('ስህተት: ' + err.message); }
      finally { App.hideLoading(); }
    });

    // 2. Word (.docx) -> PDF (Full Ethiopic Font Support via Native Print)
    App.$('toolDocxToPdf').addEventListener('click', () => {
      App.$('inputDocxToPdf').value = '';
      App.$('inputDocxToPdf').click();
    });
    App.$('inputDocxToPdf').addEventListener('change', async (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      App.showLoading('Word ወደ PDF በማዘጋጀት ላይ...');
      try {
        const res = await mammoth.convertToHtml({ arrayBuffer: await f.arrayBuffer() });
        App.hideLoading();
        App.printHtmlToPdf(f.name.replace(/\.docx$/i, '') + '.pdf', res.value || '<p></p>');
        showToolStatus('📄 ወደ PDF ዝግጁ ነው', 'በPrint መስኮቱ ላይ "Save as PDF" የሚለውን ይጫኑ።');
      } catch (err) {
        App.hideLoading();
        App.toast('ስህተት: ' + err.message);
      }
    });

    // 3. Images -> PDF
    App.$('toolImgToPdf').addEventListener('click', () => {
      App.$('inputImgToPdf').value = '';
      App.$('inputImgToPdf').click();
    });
    App.$('inputImgToPdf').addEventListener('change', async (e) => {
      const files = Array.from(e.target.files || []);
      if (!files.length) return;
      App.showLoading(`${files.length} ፎቶ ወደ PDF በመቀየር ላይ...`);
      try {
        const pdfDoc = await PDFLib.PDFDocument.create();
        for (const f of files) {
          const imgObj = await imageFileToJpegBytes(f);
          const jpg = await pdfDoc.embedJpg(imgObj.bytes);
          const page = pdfDoc.addPage([595.28, 841.89]); // A4
          const margin = 24;
          const scale = Math.min((595.28 - margin * 2) / imgObj.width, (841.89 - margin * 2) / imgObj.height);
          const dw = imgObj.width * scale, dh = imgObj.height * scale;
          page.drawImage(jpg, { x: (595.28 - dw) / 2, y: (841.89 - dh) / 2, width: dw, height: dh });
        }
        const outBytes = await pdfDoc.save();
        const outName = `MICAH_Images_${Date.now().toString().slice(-4)}.pdf`;
        const res = App.saveBinaryFile(outName, MIME.pdf, outBytes);
        showToolStatus('✅ ፎቶዎች PDF ሆነዋል', res.path || outName, outName, MIME.pdf, outBytes);
      } catch (err) { App.toast('ስህተት: ' + err.message); }
      finally { App.hideLoading(); }
    });

    // 4. Merge PDF
    App.$('toolMergePdf').addEventListener('click', () => {
      App.$('inputMergePdf').value = '';
      App.$('inputMergePdf').click();
    });
    App.$('inputMergePdf').addEventListener('change', async (e) => {
      const files = Array.from(e.target.files || []);
      if (files.length < 2) return App.toast('እባክዎ 2 ወይም ከዚያ በላይ PDF ፋይሎችን ይምረጡ');
      App.showLoading('PDFዎችን በማገናኘት ላይ...');
      try {
        const merged = await PDFLib.PDFDocument.create();
        for (const f of files) {
          const src = await PDFLib.PDFDocument.load(await f.arrayBuffer(), { ignoreEncryption: true });
          const copied = await merged.copyPages(src, src.getPageIndices());
          copied.forEach((p) => merged.addPage(p));
        }
        const outBytes = await merged.save();
        const outName = `MICAH_Merged_${Date.now().toString().slice(-4)}.pdf`;
        const res = App.saveBinaryFile(outName, MIME.pdf, outBytes);
        showToolStatus('✅ PDFዎች ተገናኝተዋል', res.path || outName, outName, MIME.pdf, outBytes);
      } catch (err) { App.toast('Merge ስህተት: ' + err.message); }
      finally { App.hideLoading(); }
    });

    // 5. Split PDF
    App.$('toolSplitPdf').addEventListener('click', () => {
      App.$('inputSplitPdf').value = '';
      App.$('inputSplitPdf').click();
    });
    App.$('inputSplitPdf').addEventListener('change', async (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      App.showLoading('PDF ገጾችን በማንበብ ላይ...');
      try {
        const buf = await f.arrayBuffer();
        const src = await PDFLib.PDFDocument.load(buf, { ignoreEncryption: true });
        pendingSplitBytes = new Uint8Array(buf);
        pendingSplitTotal = src.getPageCount();
        pendingSplitName = f.name.replace(/\.pdf$/i, '');
        App.$('splitFileName').textContent = 'ፋይል: ' + f.name;
        App.$('splitTotalPages').textContent = `ጠቅላላ ገጽ: ${pendingSplitTotal}`;
        App.$('splitRangeInput').value = `1-${Math.min(2, pendingSplitTotal)}`;
        App.$('splitModal').classList.remove('hidden');
      } catch (err) { App.toast('Split ስህተት: ' + err.message); }
      finally { App.hideLoading(); }
    });

    App.$('btnSplitCancel').addEventListener('click', () => App.$('splitModal').classList.add('hidden'));
    App.$('btnSplitConfirm').addEventListener('click', async () => {
      const indices = parsePageRanges(App.$('splitRangeInput').value, pendingSplitTotal);
      if (!indices.length) return App.toast('ትክክለኛ የገጽ ቁጥር ያስገቡ (ምሳሌ: 1-3, 5)');
      App.$('splitModal').classList.add('hidden');
      App.showLoading('PDF በመቁረጥ ላይ...');
      try {
        const src = await PDFLib.PDFDocument.load(pendingSplitBytes, { ignoreEncryption: true });
        const out = await PDFLib.PDFDocument.create();
        const copied = await out.copyPages(src, indices);
        copied.forEach((p) => out.addPage(p));
        const outBytes = await out.save();
        const outName = `${pendingSplitName}_split.pdf`;
        const res = App.saveBinaryFile(outName, MIME.pdf, outBytes);
        showToolStatus('✅ PDF ተቆርጧል', `${indices.length} ገጽ ተቀምጧል: ${res.path || outName}`, outName, MIME.pdf, outBytes);
      } catch (err) { App.toast('Split ስህተት: ' + err.message); }
      finally { App.hideLoading(); }
    });

    // 6. E-Signature Tool Card
    App.$('toolSignature').addEventListener('click', () => openSignModal());
  }

  /* -------- READER -> EDITOR / CONVERTER BRIDGE -------- */
  function initReaderBridge() {
    App.$('btnReaderEdit').addEventListener('click', () => {
      const rs = App.readerState;
      App.$('readerModal').classList.add('hidden');
      rs.open = false;
      const baseName = rs.name.replace(/\.[^.]+$/, '');

      if (rs.type === 'docx' || rs.type === 'txt' || rs.type === 'md') {
        App.$('wordTitle').value = baseName;
        App.$('wordCanvas').innerHTML = rs.html || `<p>${App.escapeHtml(rs.text).replace(/\n/g, '<br/>')}</p>`;
        App.switchEditor('word');
        App.toast('📝 ወደ Word Editor ገብቷል');
      } else if (['xlsx', 'xls', 'csv'].includes(rs.type) && rs.sheets) {
        const data = rs.sheets[rs.activeSheetName] || Object.values(rs.sheets)[0];
        if (data && data.length) {
          excelRows = data.map((r) => r.map((v) => String(v === undefined || v === null ? '' : v)));
          selR = 0; selC = 0;
          App.$('excelTitle').value = baseName;
          renderExcelGrid();
          App.switchEditor('excel');
          App.toast('📊 ወደ Excel Editor ገብቷል');
        }
      } else if (rs.type === 'pptx' && rs.slides && rs.slides.length) {
        pptSlides = rs.slides.map((s) => Object.assign({}, s));
        pptIdx = 0;
        App.$('pptTitle').value = baseName;
        renderPptUI();
        App.switchEditor('ppt');
        App.toast('📽️ ወደ PowerPoint Editor ገብቷል');
      }
    });

    App.$('btnReaderConvert').addEventListener('click', async () => {
      const rs = App.readerState;
      if (rs.type === 'docx') {
        App.printHtmlToPdf(rs.name.replace(/\.docx$/i, '.pdf'), rs.html);
      } else if (rs.type === 'pdf' && rs.bytes) {
        App.$('readerModal').classList.add('hidden');
        rs.open = false;
        App.switchTab('tools');
        App.showLoading('PDF ወደ Word በመቀየር ላይ...');
        try { await convertPdfBytesToDocx(rs.name, rs.bytes); }
        catch (e) { App.toast('ስህተት: ' + e.message); }
        finally { App.hideLoading(); }
      }
    });
  }

  document.addEventListener('DOMContentLoaded', () => {
    initWordEditor();
    initSignatureModal();
    initExcelEditor();
    initPptEditor();
    initTools();
    initReaderBridge();
  });
})();
