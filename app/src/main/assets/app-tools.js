/* MICAH Office v3.0 - CamScanner Studio, Offline Converters & Reader Menu Actions */
(function () {
  'use strict';

  const App = window.MicahApp;
  if (!App || !App.Utils) return;

  const {
    MIME, cleanBaseName, buildDocxBytes, extractParagraphsFromHtml,
    buildPdfFromParagraphs, buildPdfFromSlides, loadImgAsync
  } = App.Utils;

  /* ==================== CAMSCANNER STUDIO (CAMERA / GALLERY + EDITOR) ==================== */
  let scanPages = [];
  let scanIdx = -1;

  function triggerNativeCamera() {
    App.$('scanChoiceModal').classList.add('hidden');
    if (window.AndroidBridge && AndroidBridge.openCamera) {
      AndroidBridge.openCamera();
    } else {
      App.toast('Camera bridge available on Android APK — opening gallery...');
      App.$('inputScanGallery').value = '';
      App.$('inputScanGallery').click();
    }
  }

  function triggerScanGallery() {
    App.$('scanChoiceModal').classList.add('hidden');
    App.$('inputScanGallery').value = '';
    App.$('inputScanGallery').click();
  }

  function fileToNormalizedDataUrl(file) {
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.onload = () => {
        let w = img.width, h = img.height;
        const maxSide = 1600;
        if (w > maxSide || h > maxSide) {
          const r = Math.min(maxSide / w, maxSide / h);
          w = Math.round(w * r); h = Math.round(h * r);
        }
        const cv = document.createElement('canvas');
        cv.width = w; cv.height = h;
        const ctx = cv.getContext('2d');
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, w, h);
        ctx.drawImage(img, 0, 0, w, h);
        URL.revokeObjectURL(url);
        resolve(cv.toDataURL('image/jpeg', 0.9));
      };
      img.onerror = () => { URL.revokeObjectURL(url); reject(new Error('Invalid image file')); };
      img.src = url;
    });
  }

  async function renderScanPageToCanvas(page, canvas, maxDim) {
    const img = await loadImgAsync(page.src);
    if (!img) return false;

    const crop = Math.min(0.35, Math.max(0, (page.cropPct || 0) / 100));
    const sx = Math.round(img.width * crop);
    const sy = Math.round(img.height * crop);
    const sw = Math.max(20, Math.round(img.width * (1 - crop * 2)));
    const sh = Math.max(20, Math.round(img.height * (1 - crop * 2)));

    const rot = ((page.rotation || 0) % 360 + 360) % 360;
    const swap = rot === 90 || rot === 270;
    let outW = swap ? sh : sw;
    let outH = swap ? sw : sh;

    if (maxDim && (outW > maxDim || outH > maxDim)) {
      const sc = Math.min(maxDim / outW, maxDim / outH);
      outW = Math.round(outW * sc);
      outH = Math.round(outH * sc);
    }

    canvas.width = outW;
    canvas.height = outH;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, outW, outH);

    ctx.save();
    ctx.translate(outW / 2, outH / 2);
    ctx.rotate((rot * Math.PI) / 180);
    const drawW = swap ? outH : outW;
    const drawH = swap ? outW : outH;
    ctx.drawImage(img, sx, sy, sw, sh, -drawW / 2, -drawH / 2, drawW, drawH);
    ctx.restore();

    const flt = page.filter || 'original';
    const bright = Number(page.bright || 0);
    const contrast = Number(page.contrast || 0);

    if (flt !== 'original' || bright !== 0 || contrast !== 0) {
      const imgData = ctx.getImageData(0, 0, outW, outH);
      const d = imgData.data;
      const cFactor = (259 * (contrast + 255)) / (255 * (259 - contrast));

      for (let i = 0; i < d.length; i += 4) {
        let r = d[i] + bright;
        let g = d[i + 1] + bright;
        let b = d[i + 2] + bright;

        r = cFactor * (r - 128) + 128;
        g = cFactor * (g - 128) + 128;
        b = cFactor * (b - 128) + 128;

        if (flt === 'gray') {
          const lum = 0.299 * r + 0.587 * g + 0.114 * b;
          r = g = b = lum;
        } else if (flt === 'bw') {
          const lum = 0.299 * r + 0.587 * g + 0.114 * b;
          const v = lum > 142 ? 255 : 22;
          r = g = b = v;
        } else if (flt === 'magic') {
          const lum = 0.299 * r + 0.587 * g + 0.114 * b;
          if (lum > 180) {
            r = Math.min(255, r * 1.18 + 25);
            g = Math.min(255, g * 1.18 + 25);
            b = Math.min(255, b * 1.18 + 25);
          } else {
            r = (r - 128) * 1.38 + 120;
            g = (g - 128) * 1.38 + 120;
            b = (b - 128) * 1.38 + 120;
          }
        }
        d[i] = Math.max(0, Math.min(255, r));
        d[i + 1] = Math.max(0, Math.min(255, g));
        d[i + 2] = Math.max(0, Math.min(255, b));
      }
      ctx.putImageData(imgData, 0, 0);
    }
    return true;
  }

  async function refreshScanStudioUI() {
    const count = scanPages.length;
    App.$('scanPageCountBadge').textContent = `${count} Page${count === 1 ? '' : 's'}`;
    const cv = App.$('scanPreviewCanvas');
    const empty = App.$('scanEmptyHint');

    if (!count) {
      cv.classList.add('hidden');
      empty.classList.remove('hidden');
      App.$('scanThumbStrip').innerHTML = '';
      return;
    }

    if (scanIdx < 0 || scanIdx >= count) scanIdx = count - 1;
    cv.classList.remove('hidden');
    empty.classList.add('hidden');

    const page = scanPages[scanIdx];
    App.$('scanBright').value = page.bright;
    App.$('scanContrast').value = page.contrast;
    document.querySelectorAll('.scan-flt-btn').forEach((b) =>
      b.classList.toggle('active', b.dataset.sflt === page.filter)
    );

    await renderScanPageToCanvas(page, cv, 900);

    const strip = App.$('scanThumbStrip');
    strip.innerHTML = '';
    scanPages.forEach((pg, i) => {
      const th = document.createElement('div');
      th.className = 'scan-thumb' + (i === scanIdx ? ' active' : '');
      th.innerHTML = `<img src="${pg.src}" alt="P${i + 1}" /><span>${i + 1}</span>`;
      th.addEventListener('click', () => { scanIdx = i; refreshScanStudioUI(); });
      strip.appendChild(th);
    });
  }

  function addScannedDataUrl(dataUrl) {
    scanPages.push({ src: dataUrl, rotation: 0, cropPct: 0, filter: 'magic', bright: 0, contrast: 10 });
    scanIdx = scanPages.length - 1;
    App.$('scanStudioModal').classList.remove('hidden');
    refreshScanStudioUI();
  }

  window.onCameraPhotoCaptured = (payload) => {
    if (payload && payload.dataUrl) {
      addScannedDataUrl(payload.dataUrl);
      App.toast('📷 Photo added — edit or add more pages');
    }
  };
  function initCamScanner() {
    App.$('btnPickCamera').addEventListener('click', triggerNativeCamera);
    App.$('btnPickGallery').addEventListener('click', triggerScanGallery);
    App.$('btnScanChoiceClose').addEventListener('click', () => App.$('scanChoiceModal').classList.add('hidden'));

    App.$('btnScanClose').addEventListener('click', () => App.$('scanStudioModal').classList.add('hidden'));
    App.$('btnScanAddCam').addEventListener('click', triggerNativeCamera);
    App.$('btnScanAddGal').addEventListener('click', triggerScanGallery);

    App.$('inputScanGallery').addEventListener('change', async (e) => {
      const files = Array.from(e.target.files || []);
      if (!files.length) return;
      App.showLoading(`Loading ${files.length} photo(s)...`);
      try {
        for (const f of files) {
          const url = await fileToNormalizedDataUrl(f);
          scanPages.push({ src: url, rotation: 0, cropPct: 0, filter: 'original', bright: 0, contrast: 0 });
        }
        scanIdx = scanPages.length - 1;
        App.$('scanStudioModal').classList.remove('hidden');
        await refreshScanStudioUI();
      } catch (err) {
        App.toast('❌ ' + err.message);
      } finally {
        App.hideLoading();
      }
    });

    document.querySelectorAll('.scan-flt-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        if (!scanPages[scanIdx]) return;
        scanPages[scanIdx].filter = btn.dataset.sflt;
        refreshScanStudioUI();
      });
    });

    App.$('btnScanRotate').addEventListener('click', () => {
      if (!scanPages[scanIdx]) return;
      scanPages[scanIdx].rotation = (scanPages[scanIdx].rotation + 90) % 360;
      refreshScanStudioUI();
    });

    App.$('btnScanCrop').addEventListener('click', () => {
      if (!scanPages[scanIdx]) return;
      scanPages[scanIdx].cropPct = Math.min(30, (scanPages[scanIdx].cropPct || 0) + 5);
      refreshScanStudioUI();
      App.toast(`✂️ Cropped ${scanPages[scanIdx].cropPct}%`);
    });

    App.$('btnScanReset').addEventListener('click', () => {
      if (!scanPages[scanIdx]) return;
      Object.assign(scanPages[scanIdx], { rotation: 0, cropPct: 0, filter: 'original', bright: 0, contrast: 0 });
      refreshScanStudioUI();
    });

    App.$('btnScanDelPage').addEventListener('click', () => {
      if (!scanPages.length) return;
      scanPages.splice(scanIdx, 1);
      scanIdx = Math.max(0, scanIdx - 1);
      refreshScanStudioUI();
    });

    App.$('scanBright').addEventListener('input', (e) => {
      if (!scanPages[scanIdx]) return;
      scanPages[scanIdx].bright = parseInt(e.target.value, 10) || 0;
      refreshScanStudioUI();
    });

    App.$('scanContrast').addEventListener('input', (e) => {
      if (!scanPages[scanIdx]) return;
      scanPages[scanIdx].contrast = parseInt(e.target.value, 10) || 0;
      refreshScanStudioUI();
    });

    App.$('btnScanExportPdf').addEventListener('click', async () => {
      if (!scanPages.length) return App.toast('Please add at least 1 photo');
      App.showLoading(`Creating ${scanPages.length}-page PDF...`);
      try {
        const pdfDoc = await PDFLib.PDFDocument.create();
        const off = document.createElement('canvas');
        for (const pg of scanPages) {
          await renderScanPageToCanvas(pg, off, 1600);
          const jpgBytes = App.base64ToUint8(off.toDataURL('image/jpeg', 0.9).split(',')[1]);
          const jpg = await pdfDoc.embedJpg(jpgBytes);
          const landscape = off.width > off.height;
          const pw = landscape ? 841.89 : 595.28;
          const ph = landscape ? 595.28 : 841.89;
          const page = pdfDoc.addPage([pw, ph]);
          const margin = 16;
          const sc = Math.min((pw - margin * 2) / off.width, (ph - margin * 2) / off.height);
          const dw = off.width * sc, dh = off.height * sc;
          page.drawImage(jpg, { x: (pw - dw) / 2, y: (ph - dh) / 2, width: dw, height: dh });
        }
        const outBytes = await pdfDoc.save();
        const outName = cleanBaseName(App.$('scanPdfName').value, 'MICAH_Scan') + '.pdf';
        const res = App.saveBinaryFile(outName, MIME.pdf, outBytes);
        scanPages = []; scanIdx = -1;
        App.$('scanStudioModal').classList.add('hidden');
        App.switchTab('tools');
        showToolStatus('✅ Scanned PDF Created', res.path || outName, outName, MIME.pdf, outBytes);
      } catch (err) {
        App.toast('❌ ' + err.message);
      } finally {
        App.hideLoading();
      }
    });
  }

  /* ==================== E-SIGNATURE MODAL ==================== */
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
      App.$('signModal').classList.add('hidden');
      App.switchEditor('word');
      App.$('wordCanvas').innerHTML += `<p><img src="${c.toDataURL('image/png')}" alt="Signature" style="max-width:170px;"/></p>`;
      App.toast('✅ Signature inserted into Word');
    });
  }
  /* ==================== OFFLINE CONVERTERS & READER MENU ACTIONS ==================== */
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

  function parsePageRanges(str, total) {
    const set = new Set();
    String(str || '').split(',').forEach((part) => {
      const p = part.trim(); if (!p) return;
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

    // Opens CamScanner Camera/Gallery Choice
    App.$('toolImgToPdf').addEventListener('click', () => App.$('scanChoiceModal').classList.remove('hidden'));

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

  /* ==================== READER ⋮ MENU CALLBACKS ==================== */
  function bindReaderMenuCallbacks() {
    App.onReaderEdit = () => {
      const rs = App.readerState;
      App.$('readerModal').classList.add('hidden');
      rs.open = false;
      const base = cleanBaseName(rs.name, 'Document');

      if (rs.type === 'docx') {
        App.loadIntoWordEditor(base, rs.html || `<p>${App.escapeHtml(rs.text)}</p>`);
        App.toast('📝 Opened in Word Studio');
      } else if (rs.type === 'pdf') {
        const htmlParas = (rs.text || '').split(/\n+/).filter(Boolean).map((p) => `<p>${App.escapeHtml(p)}</p>`).join('');
        App.loadIntoWordEditor(base + '_edited', htmlParas || '<p>(No selectable text found in PDF)</p>');
        App.toast('📝 PDF text loaded for editing');
      } else if (['xlsx', 'xls', 'csv'].includes(rs.type) && rs.sheets) {
        App.loadIntoExcelEditor(base, rs.sheets);
        App.toast('📊 Opened in Excel Studio');
      } else if (rs.type === 'pptx' && rs.slides && rs.slides.length) {
        App.loadIntoPptEditor(base, rs.slides);
        App.toast('📽️ Opened in Slides Studio');
      } else {
        App.loadIntoWordEditor(base, `<p>${App.escapeHtml(rs.text || '').replace(/\n/g, '<br/>')}</p>`);
        App.toast('📝 Opened in Word Studio');
      }
    };

    App.onReaderConvert = async () => {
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
    };

    App.onReaderSaveCopy = () => {
      const rs = App.readerState;
      if (rs.bytes) App.saveBinaryFile(rs.name, MIME[rs.type] || 'application/octet-stream', rs.bytes);
    };

    App.onReaderShare = () => {
      const rs = App.readerState;
      if (rs.bytes) App.shareBinaryFile(rs.name, MIME[rs.type] || '*/*', rs.bytes);
    };

    App.onReaderSaveAs = () => {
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
  }

  document.addEventListener('DOMContentLoaded', () => {
    initCamScanner();
    initSignatureModal();
    initTools();
    bindReaderMenuCallbacks();
  });
})();
