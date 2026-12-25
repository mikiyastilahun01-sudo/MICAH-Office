/* MICAH Office v4.0 - Native Unlimited PdfRenderer (100MB+ / 5000+ Pages) & Fast History */
(function () {
  'use strict';

  const App = window.MicahApp;
  if (!App) return;

  /* Inject styles for Native PDF page images */
  const styleEl = document.createElement('style');
  styleEl.textContent =
    '.pdf-page-img{display:block;width:100%;height:100%;object-fit:contain;border-radius:8px;background:#fff;box-shadow:0 4px 16px rgba(0,0,0,0.4);}' +
    '.reader-content.dark-reader img.pdf-page-img{filter:invert(0.92) hue-rotate(180deg);}';
  document.head.appendChild(styleEl);

  /* ==================== 1. FAST 2-STORE HISTORY (WITH NATIVE URI SUPPORT) ==================== */
  const FAST_DB = 'MicahOfficeFastDB';
  const META_STORE = 'meta';
  const BLOB_STORE = 'blobs';
  const MAX_BLOB_BYTES = 12 * 1024 * 1024;
  let fastDbPromise = null;
  let pendingHistoryRecord = null;

  function getFastDB() {
    if (fastDbPromise) return fastDbPromise;
    fastDbPromise = new Promise((resolve, reject) => {
      const req = indexedDB.open(FAST_DB, 1);
      req.onupgradeneeded = (e) => {
        const db = e.target.result;
        if (!db.objectStoreNames.contains(META_STORE)) db.createObjectStore(META_STORE, { keyPath: 'id' });
        if (!db.objectStoreNames.contains(BLOB_STORE)) db.createObjectStore(BLOB_STORE, { keyPath: 'id' });
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
    return fastDbPromise;
  }

  async function getHistoryBlob(id) {
    try {
      const db = await getFastDB();
      const rec = await new Promise((res, rej) => {
        const tx = db.transaction(BLOB_STORE, 'readonly');
        const r = tx.objectStore(BLOB_STORE).get(id);
        r.onsuccess = () => res(r.result);
        r.onerror = () => rej(r.error);
      });
      return rec && rec.buffer ? rec.buffer : null;
    } catch (e) { return null; }
  }

  App.loadHistory = async () => {
    try {
      const db = await getFastDB();
      const all = await new Promise((res, rej) => {
        const tx = db.transaction(META_STORE, 'readonly');
        const r = tx.objectStore(META_STORE).getAll();
        r.onsuccess = () => res(r.result || []);
        r.onerror = () => rej(r.error);
      });
      all.sort((a, b) => (b.ts || 0) - (a.ts || 0));
      App.historyItems = all.slice(0, 40);
    } catch (e) { App.historyItems = []; }
    App.renderRecent();
  };

  App.saveToHistory = async (name, bytes, source, sizeHint, nativeUri) => {
    try {
      const db = await getFastDB();
      const id = String(name || 'document').toLowerCase();
      const existing = App.historyItems.find((x) => x.id === id);
      const canStore = !!(bytes && bytes.byteLength > 0 && bytes.byteLength <= MAX_BLOB_BYTES);
      const meta = {
        id,
        name: name || 'Document',
        type: App.getExt(name),
        size: bytes ? bytes.byteLength : (sizeHint || (existing && existing.size) || 0),
        source: source || 'Opened',
        date: new Date().toLocaleDateString(),
        ts: Date.now(),
        fav: existing ? !!existing.fav : false,
        hasBlob: canStore || !!(existing && existing.hasBlob),
        nativeUri: nativeUri || (existing && existing.nativeUri) || ''
      };
      await new Promise((res, rej) => {
        const tx = db.transaction([META_STORE, BLOB_STORE], 'readwrite');
        tx.objectStore(META_STORE).put(meta);
        if (canStore) tx.objectStore(BLOB_STORE).put({ id, buffer: bytes.slice().buffer });
        tx.oncomplete = res;
        tx.onerror = () => rej(tx.error);
      });
      await App.loadHistory();
    } catch (e) {}
  };

  App.toggleHistoryFav = async (id) => {
    try {
      const db = await getFastDB();
      const item = App.historyItems.find((x) => x.id === id);
      if (!item) return;
      item.fav = !item.fav;
      await new Promise((res) => {
        const tx = db.transaction(META_STORE, 'readwrite');
        tx.objectStore(META_STORE).put(item);
        tx.oncomplete = res;
      });
      App.renderRecent();
    } catch (e) {}
  };

  App.deleteHistoryItem = async (id) => {
    try {
      const db = await getFastDB();
      await new Promise((res) => {
        const tx = db.transaction([META_STORE, BLOB_STORE], 'readwrite');
        tx.objectStore(META_STORE).delete(id);
        tx.objectStore(BLOB_STORE).delete(id);
        tx.oncomplete = res;
      });
      await App.loadHistory();
    } catch (e) {}
  };

  App.clearAllHistory = async () => {
    try {
      const db = await getFastDB();
      await new Promise((res) => {
        const tx = db.transaction([META_STORE, BLOB_STORE], 'readwrite');
        tx.objectStore(META_STORE).clear();
        tx.objectStore(BLOB_STORE).clear();
        tx.oncomplete = res;
      });
      App.historyItems = []; App.renderRecent(); App.toast(App.t('msgCleared'));
    } catch (e) {}
  };

  function openSmartPicker() {
    if (window.AndroidBridge && AndroidBridge.openNativeDocumentPicker) {
      AndroidBridge.openNativeDocumentPicker();
    } else {
      App.$('inputOpenAny').value = '';
      App.$('inputOpenAny').click();
    }
  }

  App.renderRecent = () => {
    const list = App.$('recentList'), empty = App.$('recentEmpty');
    if (!list || !empty) return;
    const q = (App.$('homeSearch').value || '').trim().toLowerCase(), flt = App.currentFilter;
    const filtered = App.historyItems.filter((f) => {
      const mTxt = !q || f.name.toLowerCase().includes(q);
      let mTyp = flt === 'all';
      if (flt === 'fav') mTyp = !!f.fav;
      else if (flt === 'pdf') mTyp = f.type === 'pdf';
      else if (flt === 'docx') mTyp = f.type === 'docx' || f.type === 'doc';
      else if (flt === 'xlsx') mTyp = f.type === 'xlsx' || f.type === 'xls' || f.type === 'csv';
      else if (flt === 'pptx') mTyp = f.type === 'pptx' || f.type === 'ppt';
      else if (flt === 'txt') mTyp = ['txt', 'md', 'json', 'html'].includes(f.type);
      return mTxt && mTyp;
    });
    list.innerHTML = '';
    empty.classList.toggle('hidden', filtered.length > 0);
    filtered.forEach((f) => {
      const b = App.badgeForType(f.type);
      const row = document.createElement('div');
      row.className = 'file-item';
      row.innerHTML = `
        <div class="q-badge ${b.cls}">${b.lbl}</div>
        <div class="file-meta">
          <div class="file-name">${App.escapeHtml(f.name)}</div>
          <div class="file-sub">${f.type.toUpperCase()} • ${App.formatBytes(f.size)} • ${App.escapeHtml(f.source)} (${f.date})</div>
        </div>
        <div class="file-actions">
          <button class="mini-ico-btn ${f.fav ? 'fav-on' : ''}" data-act="fav">★</button>
          <button class="mini-ico-btn" data-act="del">🗑</button>
        </div>`;
      row.addEventListener('click', async (e) => {
        const ab = e.target.closest('[data-act]');
        if (ab) {
          e.stopPropagation();
          if (ab.dataset.act === 'fav') App.toggleHistoryFav(f.id);
          else App.deleteHistoryItem(f.id);
          return;
        }
        if (f.nativeUri && window.AndroidBridge && AndroidBridge.openNativeUri) {
          pendingHistoryRecord = f;
          App.showLoading(App.t('msgOpening'));
          AndroidBridge.openNativeUri(f.nativeUri);
          return;
        }
        if (f.hasBlob) {
          App.showLoading(App.t('msgOpening'));
          const buf = await getHistoryBlob(f.id);
          if (buf) return App.openFileFromArrayBuffer(f.name, buf, true);
          App.hideLoading();
        }
        App.toast('Select file from device');
        openSmartPicker();
      });
      list.appendChild(row);
    });
  };
  /* ==================== 2. NATIVE PDFRENDERER + JS FALLBACK ENGINE ==================== */
  const MAX_LOADED_PAGES = 8;
  let pdfObserver = null;
  let pageMetas = [];
  let renderedLRU = [];
  let renderQueue = [];
  let isQueueRunning = false;
  let renderToken = 0;
  let activePdfQuery = '';
  let activeHitKey = '';
  let currentVisiblePage = 1;
  let pdfTextCache = {};
  let activeBlobUrl = null;

  function resetPdfViews() {
    renderToken++;
    renderQueue = [];
    if (pdfObserver) { pdfObserver.disconnect(); pdfObserver = null; }
    pageMetas.forEach((m) => {
      if (m.canvas) { m.canvas.width = 1; m.canvas.height = 1; }
      if (m.img) { m.img.removeAttribute('src'); }
    });
    pageMetas = [];
    renderedLRU = [];
    const jb = App.$('pdfJumpBar');
    if (jb) jb.classList.add('hidden');
  }

  function releaseActiveDocument() {
    resetPdfViews();
    activePdfQuery = '';
    activeHitKey = '';
    currentVisiblePage = 1;
    pdfTextCache = {};
    if (App.readerState.nativePdf && window.AndroidBridge && AndroidBridge.closeNativePdf) {
      try { AndroidBridge.closeNativePdf(); } catch (e) {}
    }
    App.readerState.nativePdf = null;
    if (App.readerState.pdfDoc && App.readerState.pdfDoc.destroy) {
      try { App.readerState.pdfDoc.destroy(); } catch (e) {}
    }
    App.readerState.pdfDoc = null;
    if (activeBlobUrl) {
      try { URL.revokeObjectURL(activeBlobUrl); } catch (e) {}
      activeBlobUrl = null;
    }
  }

  function getPdfTotalPages() {
    const rs = App.readerState;
    if (rs.nativePdf) return rs.nativePdf.pageCount || 0;
    if (rs.pdfDoc) return rs.pdfDoc.numPages || 0;
    return 0;
  }

  function updatePdfPageBadge() {
    const total = getPdfTotalPages();
    if (App.readerState.type === 'pdf' && total > 0) {
      App.$('readerFileBadge').textContent = `PDF • P${currentVisiblePage} / ${total} ▾`;
    }
  }

  function touchLRU(pageNum) {
    renderedLRU = renderedLRU.filter((p) => p !== pageNum);
    renderedLRU.push(pageNum);
    while (renderedLRU.length > MAX_LOADED_PAGES) {
      const oldest = renderedLRU.shift();
      if (Math.abs(oldest - currentVisiblePage) <= 1) { renderedLRU.push(oldest); break; }
      const meta = pageMetas[oldest - 1];
      if (meta && meta.rendered && !meta.rendering) {
        if (meta.canvas) { meta.canvas.width = 1; meta.canvas.height = 1; }
        if (meta.img) { meta.img.removeAttribute('src'); }
        meta.hlLayer.innerHTML = '';
        meta.rendered = false;
      }
    }
  }

  function drawHighlightsForPage(meta, tcItems, viewport) {
    meta.hlLayer.innerHTML = '';
    if (!activePdfQuery || !tcItems) return;
    const ql = activePdfQuery.toLowerCase(), qLen = activePdfQuery.length;
    tcItems.forEach((it, itemIdx) => {
      const str = String(it.str || ''); if (!str.trim()) return;
      const low = str.toLowerCase();
      let pos = 0, idx;
      while ((idx = low.indexOf(ql, pos)) !== -1) {
        const tx = pdfjsLib.Util.transform(viewport.transform, it.transform);
        const fontH = Math.hypot(tx[2], tx[3]) || Math.abs(tx[0]) || 12;
        const x = tx[4], y = tx[5] - fontH * 0.85;
        const w = it.width ? it.width * viewport.scale : fontH * str.length * 0.52;
        const leftPct = Math.max(0, (x / viewport.width) * 100);
        const topPct = Math.max(0, (y / viewport.height) * 100);
        const widthPct = Math.max(1.2, (w / viewport.width) * 100);
        const heightPct = Math.max(1.2, ((fontH * 1.18) / viewport.height) * 100);
        const len = Math.max(1, str.length);
        const subLeft = leftPct + (idx / len) * widthPct;
        const subW = Math.max(1.8, (qLen / len) * widthPct);
        const key = `${meta.page}_${itemIdx}_${idx}`;
        const box = document.createElement('div');
        box.className = 'pdf-hl-box' + (key === activeHitKey ? ' active-hit' : '');
        box.dataset.hitKey = key;
        box.style.left = subLeft + '%'; box.style.top = topPct + '%';
        box.style.width = Math.min(100 - subLeft, subW) + '%'; box.style.height = heightPct + '%';
        meta.hlLayer.appendChild(box);
        pos = idx + qLen;
      }
    });
  }

  /* Render single page using Native Android PdfRenderer (Unlimited Size) */
  function loadNativePdfPage(pageNum, forceHighlights) {
    return new Promise((resolve) => {
      const rs = App.readerState;
      const np = rs.nativePdf;
      const meta = pageMetas[pageNum - 1];
      if (!np || !meta || !meta.img) return resolve();

      const applySearchHl = async () => {
        if (activePdfQuery && rs.pdfDoc) {
          try {
            const page = await rs.pdfDoc.getPage(pageNum);
            const vp = page.getViewport({ scale: 1 });
            const tc = await page.getTextContent();
            drawHighlightsForPage(meta, tc.items, vp);
          } catch (e) {}
        }
      };

      if (meta.rendered) {
        touchLRU(pageNum);
        if (forceHighlights) applySearchHl().finally(resolve);
        else resolve();
        return;
      }

      const container = App.$('readerContent');
      const availW = Math.max(320, (container.clientWidth || window.innerWidth) - 28);
      const zoomFactor = (rs.pdfScale || 1.25) / 1.25;
      const dpr = Math.min(window.devicePixelRatio || 1.35, 1.5);
      const reqW = Math.max(420, Math.min(2000, Math.round(availW * zoomFactor * dpr)));
      const url = `https://appassets.androidplatform.net/nativepdf/page/${np.docId}/${pageNum - 1}?w=${reqW}`;

      meta.rendering = true;
      let done = false;
      const finish = () => {
        if (done) return;
        done = true;
        meta.rendering = false;
        meta.rendered = true;
        touchLRU(pageNum);
        if (activePdfQuery) applySearchHl().finally(resolve);
        else resolve();
      };

      meta.img.onload = finish;
      meta.img.onerror = () => { meta.rendering = false; if (!done) { done = true; resolve(); } };
      meta.img.src = url;
      setTimeout(finish, 900);
    });
  }

  /* Render single page using PDF.js (fallback for history blobs/web) */
  async function renderJsPdfPage(pageNum, forceHighlights) {
    const rs = App.readerState, meta = pageMetas[pageNum - 1];
    if (!rs.pdfDoc || !meta || !meta.canvas) return;
    const token = renderToken;

    if (meta.rendered) {
      if (forceHighlights && meta.viewport) {
        try {
          const page = await rs.pdfDoc.getPage(pageNum);
          const tc = await page.getTextContent();
          if (token === renderToken) drawHighlightsForPage(meta, tc.items, meta.viewport);
        } catch (e) {}
      }
      touchLRU(pageNum);
      return;
    }
    if (meta.rendering) {
      while (meta.rendering && token === renderToken) await new Promise((r) => setTimeout(r, 30));
      if (forceHighlights && meta.rendered) await renderJsPdfPage(pageNum, true);
      return;
    }

    meta.rendering = true;
    try {
      const page = await rs.pdfDoc.getPage(pageNum);
      if (token !== renderToken) return;
      const baseVP = page.getViewport({ scale: 1 });
      const container = App.$('readerContent');
      const availW = Math.max(260, (container.clientWidth || window.innerWidth) - 28);
      const fitScale = availW / baseVP.width;
      const zoomFactor = (rs.pdfScale || 1.25) / 1.25;
      const dpr = Math.min(window.devicePixelRatio || 1.25, 1.35);
      const renderScale = fitScale * zoomFactor * dpr;

      meta.inner.style.width = Math.round(availW * zoomFactor) + 'px';
      meta.inner.style.height = Math.round(baseVP.height * fitScale * zoomFactor) + 'px';

      const viewport = page.getViewport({ scale: renderScale });
      meta.viewport = viewport;
      meta.canvas.width = viewport.width; meta.canvas.height = viewport.height;
      meta.canvas.style.width = '100%'; meta.canvas.style.height = '100%';

      await page.render({ canvasContext: meta.canvas.getContext('2d', { alpha: false }), viewport }).promise;
      if (token !== renderToken) return;
      meta.rendered = true;
      touchLRU(pageNum);
      if (activePdfQuery) {
        const tc = await page.getTextContent();
        if (token === renderToken) drawHighlightsForPage(meta, tc.items, viewport);
      }
    } catch (e) {
    } finally { meta.rendering = false; }
  }

  async function renderAnyPdfPage(pageNum, forceHighlights) {
    if (App.readerState.nativePdf) return loadNativePdfPage(pageNum, forceHighlights);
    return renderJsPdfPage(pageNum, forceHighlights);
  }

  function enqueuePageRender(pageNum, forceHighlights) {
    const ex = renderQueue.find((q) => q.pageNum === pageNum);
    if (ex) { if (forceHighlights) ex.forceHighlights = true; }
    else renderQueue.push({ pageNum, forceHighlights: !!forceHighlights });
    processRenderQueue();
  }

  async function processRenderQueue() {
    if (isQueueRunning) return;
    isQueueRunning = true;
    const token = renderToken;
    try {
      while (renderQueue.length && token === renderToken) {
        renderQueue.sort((a, b) => Math.abs(a.pageNum - currentVisiblePage) - Math.abs(b.pageNum - currentVisiblePage));
        const job = renderQueue.shift();
        await renderAnyPdfPage(job.pageNum, job.forceHighlights);
        await new Promise((r) => setTimeout(r, 8));
      }
    } finally { isQueueRunning = false; }
  }

  async function drawNativePdfPages() {
    const rs = App.readerState, np = rs.nativePdf;
    if (!np) return;
    const keepPage = currentVisiblePage || 1;
    resetPdfViews();
    currentVisiblePage = Math.min(keepPage, Math.max(1, np.pageCount));

    const container = App.$('readerContent'); container.innerHTML = '';
    const availW = Math.max(260, (container.clientWidth || window.innerWidth) - 28);
    const zoomFactor = (rs.pdfScale || 1.25) / 1.25;
    const estW = Math.round(availW * zoomFactor);
    const ratio = (np.pageH || 842) / Math.max(1, np.pageW || 595);
    const estH = Math.round(estW * ratio);

    const frag = document.createDocumentFragment();
    for (let p = 1; p <= np.pageCount; p++) {
      const wrap = document.createElement('div');
      wrap.className = 'pdf-page-wrap'; wrap.dataset.page = String(p);
      wrap.innerHTML = `<div class="pdf-page-badge">Page ${p} / ${np.pageCount}</div>`;
      const inner = document.createElement('div');
      inner.className = 'pdf-page-inner';
      inner.style.cssText = `width:${estW}px;height:${estH}px;background:#FFFFFF;border-radius:8px;`;
      const img = document.createElement('img');
      img.className = 'pdf-page-img';
      img.alt = `Page ${p}`;
      const hlLayer = document.createElement('div'); hlLayer.className = 'pdf-hl-layer';
      inner.append(img, hlLayer); wrap.appendChild(inner); frag.appendChild(wrap);
      pageMetas.push({ page: p, wrap, inner, img, canvas: null, hlLayer, rendered: false, rendering: false });
    }
    container.appendChild(frag);

    if (currentVisiblePage > 1 && pageMetas[currentVisiblePage - 1]) {
      pageMetas[currentVisiblePage - 1].wrap.scrollIntoView({ behavior: 'auto', block: 'start' });
    }
    updatePdfPageBadge();

    await loadNativePdfPage(currentVisiblePage, !!activePdfQuery);

    pdfObserver = new IntersectionObserver((entries) => {
      entries.forEach((entry) => {
        if (!entry.isIntersecting) return;
        const p = parseInt(entry.target.dataset.page, 10);
        if (!isNaN(p)) { currentVisiblePage = p; updatePdfPageBadge(); enqueuePageRender(p, false); }
      });
    }, { root: container, rootMargin: '320px 0px', threshold: 0.01 });
    pageMetas.forEach((m) => pdfObserver.observe(m.wrap));

    if (currentVisiblePage < np.pageCount) enqueuePageRender(currentVisiblePage + 1, !!activePdfQuery);
  }
  /* ==================== 3. NATIVE & UNIVERSAL OPENERS (TELEGRAM, FILE MANAGER, PICKER) ==================== */
  function prepReaderUI(name, ext) {
    releaseActiveDocument();
    const rs = App.readerState;
    rs.open = true; rs.type = ext; rs.name = name; rs.bytes = null;
    rs.nativePdf = null; rs.sourceFile = null; rs.sourceUrl = null; rs.nativeUri = '';
    rs.html = ''; rs.text = ''; rs.sheets = null; rs.activeSheetName = '';
    rs.slides = null; rs.pdfDoc = null; rs.pdfPageItems = []; rs.pdfScale = 1.25;
    rs.darkMode = !App.settings.paperDefault; rs.searchHits = []; rs.searchIdx = -1;

    App.$('readerFileName').textContent = name;
    App.$('readerFileBadge').textContent = ext.toUpperCase();
    App.$('readerContent').classList.toggle('dark-reader', rs.darkMode);
    App.$('readerContent').innerHTML = '';
    App.$('readerSearchBar').classList.add('hidden');
    App.$('readerSearchInput').value = '';
    App.$('readerSearchResult').textContent = '';
    App.$('readerModal').classList.remove('hidden');
    App.showLoading(App.t('msgOpening'));
  }

  /* Native Unlimited PDF Receiver (From Telegram, File Manager & Native Picker) */
  window.onNativePdfOpened = async (info) => {
    try {
      pendingHistoryRecord = null;
      if (!info) return;
      prepReaderUI(info.name || 'Document.pdf', 'pdf');
      App.readerState.nativePdf = info;
      App.readerState.sourceUrl = info.streamUrl || '';
      App.readerState.nativeUri = info.uri || '';
      await new Promise((r) => requestAnimationFrame(r));
      await drawNativePdfPages();
    } catch (err) {
      App.$('readerContent').innerHTML = `<div class="reader-paper"><h3>Unable to open PDF</h3><p>${App.escapeHtml(err.message || err)}</p></div>`;
    } finally {
      App.hideLoading();
      if (info && !info.fromHistory) {
        setTimeout(() => { App.saveToHistory(info.name || 'Document.pdf', null, 'Opened', info.size || 0, info.uri || ''); }, 900);
      }
    }
  };

  window.onNativeUriFailed = async () => {
    const rec = pendingHistoryRecord;
    pendingHistoryRecord = null;
    if (rec && rec.hasBlob) {
      const buf = await getHistoryBlob(rec.id);
      if (buf) return App.openFileFromArrayBuffer(rec.name, buf, true);
    }
    App.hideLoading();
    App.toast('File permission expired — please re-select file');
    openSmartPicker();
  };

  /* Native Non-PDF Receiver (Word, Excel, PPT, TXT, Images from Telegram & File Manager) */
  window.onNativeFileOpened = async (payload) => {
    try {
      pendingHistoryRecord = null;
      if (!payload) return;
      const name = payload.name || 'Document';
      if (payload.url) {
        const ext = App.getExt(name);
        prepReaderUI(name, ext);
        await new Promise((r) => requestAnimationFrame(r));
        const rs = App.readerState;
        rs.sourceUrl = payload.url;
        rs.nativeUri = payload.uri || '';
        try {
          if (ext === 'pdf') {
            await renderPdfFromJsSource({ url: payload.url });
          } else if (['png', 'jpg', 'jpeg', 'webp', 'gif'].includes(ext)) {
            App.$('readerContent').innerHTML = `<div style="text-align:center;"><img src="${payload.url}" style="max-width:100%;border-radius:12px;"/></div>`;
          } else {
            const buf = await (await fetch(payload.url)).arrayBuffer();
            rs.bytes = new Uint8Array(buf);
            if (ext === 'docx') await App.renderDocxReader(buf);
            else if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') await App.renderExcelReader(buf);
            else if (ext === 'pptx') await App.renderPptxReader(buf);
            else {
              const text = new TextDecoder('utf-8').decode(rs.bytes);
              rs.text = text;
              const paper = document.createElement('div'); paper.className = 'reader-paper';
              const pre = document.createElement('pre'); pre.style.cssText = 'white-space:pre-wrap;font-family:inherit;';
              pre.textContent = text; paper.appendChild(pre);
              App.$('readerContent').appendChild(paper);
            }
          }
        } catch (err) {
          App.$('readerContent').innerHTML = `<div class="reader-paper"><h3>Unable to read file</h3><p>${App.escapeHtml(err.message || err)}</p></div>`;
        } finally {
          App.hideLoading();
          if (!payload.fromHistory) {
            setTimeout(() => {
              const b = rs.bytes && rs.bytes.byteLength <= MAX_BLOB_BYTES ? rs.bytes : null;
              App.saveToHistory(name, b, 'Opened', payload.size || (rs.bytes ? rs.bytes.byteLength : 0), payload.uri || '');
            }, 1000);
          }
        }
        return;
      }
      if (payload.base64) {
        App.openFileFromArrayBuffer(name, App.base64ToUint8(payload.base64).buffer, false);
      }
    } catch (e) { App.hideLoading(); App.toast('Open error: ' + e.message); }
  };

  async function renderPdfFromJsSource(source) {
    if (!window.pdfjsLib) throw new Error('PDF engine not loaded');
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'libs/pdf.worker.min.js';
    resetPdfViews();
    activePdfQuery = ''; activeHitKey = ''; currentVisiblePage = 1; pdfTextCache = {};
    App.readerState.pdfDoc = await pdfjsLib.getDocument(source).promise;
    updatePdfPageBadge();
    await App.drawPdfPages();
  }

  App.renderPdfReader = async (bytes) => {
    await renderPdfFromJsSource({ data: bytes.slice() });
  };

  App.drawPdfPages = async () => {
    const rs = App.readerState;
    if (rs.nativePdf) return drawNativePdfPages();
    const pdf = rs.pdfDoc; if (!pdf) return;
    const keepPage = currentVisiblePage || 1;
    resetPdfViews();
    currentVisiblePage = Math.min(keepPage, pdf.numPages);

    const container = App.$('readerContent'); container.innerHTML = '';
    const page1 = await pdf.getPage(1);
    const baseVP = page1.getViewport({ scale: 1 });
    const availW = Math.max(260, (container.clientWidth || window.innerWidth) - 28);
    const fitScale = availW / baseVP.width;
    const zoomFactor = (rs.pdfScale || 1.25) / 1.25;
    const estW = Math.round(availW * zoomFactor);
    const estH = Math.round(baseVP.height * fitScale * zoomFactor);

    const frag = document.createDocumentFragment();
    for (let p = 1; p <= pdf.numPages; p++) {
      const wrap = document.createElement('div');
      wrap.className = 'pdf-page-wrap'; wrap.dataset.page = String(p);
      wrap.innerHTML = `<div class="pdf-page-badge">Page ${p} / ${pdf.numPages}</div>`;
      const inner = document.createElement('div');
      inner.className = 'pdf-page-inner';
      inner.style.cssText = `width:${estW}px;height:${estH}px;background:#FFFFFF;border-radius:8px;`;
      const canvas = document.createElement('canvas'); canvas.className = 'pdf-page-canvas';
      const hlLayer = document.createElement('div'); hlLayer.className = 'pdf-hl-layer';
      inner.append(canvas, hlLayer); wrap.appendChild(inner); frag.appendChild(wrap);
      pageMetas.push({ page: p, wrap, inner, img: null, canvas, hlLayer, rendered: false, rendering: false, viewport: null });
    }
    container.appendChild(frag);
    if (currentVisiblePage > 1 && pageMetas[currentVisiblePage - 1]) {
      pageMetas[currentVisiblePage - 1].wrap.scrollIntoView({ behavior: 'auto', block: 'start' });
    }
    updatePdfPageBadge();
    await renderJsPdfPage(currentVisiblePage, !!activePdfQuery);

    pdfObserver = new IntersectionObserver((entries) => {
      entries.forEach((entry) => {
        if (!entry.isIntersecting) return;
        const p = parseInt(entry.target.dataset.page, 10);
        if (!isNaN(p)) { currentVisiblePage = p; updatePdfPageBadge(); enqueuePageRender(p, false); }
      });
    }, { root: container, rootMargin: '260px 0px', threshold: 0.01 });
    pageMetas.forEach((m) => pdfObserver.observe(m.wrap));
    if (currentVisiblePage < pdf.numPages) enqueuePageRender(currentVisiblePage + 1, !!activePdfQuery);
  };

  App.openFileFromArrayBuffer = async (name, arrayBuffer, fromHistory) => {
    const ext = App.getExt(name);
    const bytes = new Uint8Array(arrayBuffer);
    prepReaderUI(name, ext);
    App.readerState.bytes = bytes;
    await new Promise((r) => requestAnimationFrame(r));
    try {
      if (ext === 'pdf') await App.renderPdfReader(bytes);
      else if (ext === 'docx') await App.renderDocxReader(arrayBuffer);
      else if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') await App.renderExcelReader(arrayBuffer);
      else if (ext === 'pptx') await App.renderPptxReader(arrayBuffer);
      else if (['png', 'jpg', 'jpeg', 'webp', 'gif'].includes(ext)) {
        activeBlobUrl = URL.createObjectURL(new Blob([bytes], { type: 'image/' + (ext === 'jpg' ? 'jpeg' : ext) }));
        App.$('readerContent').innerHTML = `<div style="text-align:center;"><img src="${activeBlobUrl}" style="max-width:100%;border-radius:12px;"/></div>`;
      } else {
        const text = new TextDecoder('utf-8').decode(bytes);
        App.readerState.text = text;
        const paper = document.createElement('div'); paper.className = 'reader-paper';
        const pre = document.createElement('pre'); pre.style.cssText = 'white-space:pre-wrap;font-family:inherit;';
        pre.textContent = text; paper.appendChild(pre);
        App.$('readerContent').appendChild(paper);
      }
    } catch (err) {
      App.$('readerContent').innerHTML = `<div class="reader-paper"><h3>Unable to read file</h3><p>${App.escapeHtml(err.message || err)}</p></div>`;
    } finally {
      App.hideLoading();
      if (!fromHistory) setTimeout(() => { App.saveToHistory(name, bytes, 'Opened', bytes.byteLength, ''); }, 1000);
    }
  };

  App.renderExcelReader = async (arrayBuffer) => {
    if (!window.XLSX) throw new Error('Excel engine not loaded');
    const wb = XLSX.read(new Uint8Array(arrayBuffer), { type: 'array' });
    App.readerState.sheets = {};
    wb.SheetNames.forEach((n) => { App.readerState.sheets[n] = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '' }); });
    const container = App.$('readerContent'); container.innerHTML = '';
    const tabBar = document.createElement('div'); tabBar.className = 'sheet-tabs';
    const tableWrap = document.createElement('div'); tableWrap.className = 'reader-table-wrap';
    const drawRows = (sheetName, limit) => {
      const rows = App.readerState.sheets[sheetName] || [], slice = limit ? rows.slice(0, limit) : rows;
      let html = '<table>';
      for (let r = 0; r < slice.length; r++) {
        html += '<tr>'; const row = slice[r] || [];
        for (let c = 0; c < row.length; c++) html += r === 0 ? `<th>${App.escapeHtml(row[c])}</th>` : `<td>${App.escapeHtml(row[c])}</td>`;
        html += '</tr>';
      }
      html += '</table>';
      if (limit && rows.length > limit) html += `<div style="padding:10px;text-align:center;"><button id="btnLoadAllExcel" class="btn-blue small-btn">Load All ${rows.length} Rows</button></div>`;
      tableWrap.innerHTML = html;
      const moreBtn = App.$('btnLoadAllExcel');
      if (moreBtn) moreBtn.addEventListener('click', () => drawRows(sheetName, 0));
    };
    const showSheet = (sheetName) => {
      tabBar.querySelectorAll('.sheet-tab-btn').forEach((b) => b.classList.toggle('active', b.dataset.sheet === sheetName));
      App.readerState.activeSheetName = sheetName;
      App.readerState.text = (App.readerState.sheets[sheetName] || []).map((r) => r.join(' ')).join('\n');
      drawRows(sheetName, 250);
    };
    wb.SheetNames.forEach((n) => {
      const btn = document.createElement('button'); btn.className = 'sheet-tab-btn'; btn.dataset.sheet = n; btn.textContent = n;
      btn.addEventListener('click', () => showSheet(n)); tabBar.appendChild(btn);
    });
    container.append(tabBar, tableWrap);
    if (wb.SheetNames.length) showSheet(wb.SheetNames[0]);
  };
  /* ==================== 4. SEARCH, GO-TO-PAGE & 100MB+ NATIVE ACTIONS ==================== */
  function scrollReaderToEl(el) {
    const container = App.$('readerContent');
    if (!container || !el) return;
    const cRect = container.getBoundingClientRect(), eRect = el.getBoundingClientRect();
    const top = container.scrollTop + (eRect.top - cRect.top) - Math.round(container.clientHeight * 0.36);
    const left = container.scrollLeft + (eRect.left - cRect.left) - Math.round(container.clientWidth * 0.25);
    container.scrollTo({ top: Math.max(0, top), left: Math.max(0, left), behavior: 'smooth' });
  }

  function clearAllHighlights() {
    const root = App.$('readerContent');
    root.querySelectorAll('mark.search-hit').forEach((m) => {
      const parent = m.parentNode;
      parent.replaceChild(document.createTextNode(m.textContent), m);
      parent.normalize();
    });
    root.querySelectorAll('.pdf-hl-layer').forEach((l) => { l.innerHTML = ''; });
    activePdfQuery = ''; activeHitKey = '';
    App.readerState.searchHits = []; App.readerState.searchIdx = -1;
  }

  async function ensureJsPdfForText() {
    const rs = App.readerState;
    if (rs.pdfDoc) return rs.pdfDoc;
    if (rs.nativePdf && rs.nativePdf.streamUrl && window.pdfjsLib) {
      pdfjsLib.GlobalWorkerOptions.workerSrc = 'libs/pdf.worker.min.js';
      rs.pdfDoc = await pdfjsLib.getDocument({ url: rs.nativePdf.streamUrl, disableAutoFetch: true }).promise;
      return rs.pdfDoc;
    }
    return null;
  }

  async function ensureReaderBytes() {
    const rs = App.readerState;
    if (rs.bytes) return rs.bytes;
    if (rs.sourceFile) { rs.bytes = new Uint8Array(await rs.sourceFile.arrayBuffer()); return rs.bytes; }
    if (rs.sourceUrl) { rs.bytes = new Uint8Array(await (await fetch(rs.sourceUrl)).arrayBuffer()); return rs.bytes; }
    return null;
  }

  async function jumpToHit(index) {
    const rs = App.readerState; if (!rs.searchHits.length) return;
    rs.searchIdx = (index + rs.searchHits.length) % rs.searchHits.length;
    const cur = rs.searchHits[rs.searchIdx];

    if (rs.type === 'pdf') {
      activeHitKey = cur.key;
      const meta = pageMetas[cur.page - 1]; if (!meta) return;
      currentVisiblePage = cur.page; updatePdfPageBadge();
      meta.wrap.scrollIntoView({ behavior: 'auto', block: 'start' });
      await renderAnyPdfPage(cur.page, true);
      App.$('readerContent').querySelectorAll('.pdf-hl-box.active-hit').forEach((b) => b.classList.remove('active-hit'));
      const box = meta.hlLayer.querySelector(`[data-hit-key="${cur.key}"]`);
      if (box) { box.classList.add('active-hit'); scrollReaderToEl(box); }
      App.$('readerSearchResult').textContent = `${rs.searchIdx + 1}/${rs.searchHits.length} (P${cur.page})`;
      return;
    }

    rs.searchHits.forEach((h) => h.el.classList.remove('active-hit'));
    cur.el.classList.add('active-hit');
    scrollReaderToEl(cur.el);
    App.$('readerSearchResult').textContent = `${rs.searchIdx + 1}/${rs.searchHits.length}`;
  }

  async function runFullSearch() {
    clearAllHighlights();
    const q = (App.$('readerSearchInput').value || '').trim();
    if (!q) { App.$('readerSearchResult').textContent = ''; return; }
    const rs = App.readerState, ql = q.toLowerCase();

    if (rs.type === 'pdf') {
      activePdfQuery = q;
      const total = getPdfTotalPages();
      App.showLoading(`Searching ${total} pages...`);
      const hits = [];
      try {
        const pdf = await ensureJsPdfForText();
        if (!pdf) throw new Error('Text index unavailable');
        for (let p = 1; p <= pdf.numPages; p++) {
          let strs = pdfTextCache[p];
          if (!strs) {
            const page = await pdf.getPage(p);
            const tc = await page.getTextContent();
            strs = tc.items.map((it) => String(it.str || ''));
            pdfTextCache[p] = strs;
          }
          for (let itemIdx = 0; itemIdx < strs.length; itemIdx++) {
            const low = strs[itemIdx].toLowerCase();
            let pos = 0, idx;
            while ((idx = low.indexOf(ql, pos)) !== -1) {
              hits.push({ page: p, key: `${p}_${itemIdx}_${idx}` });
              pos = idx + q.length;
            }
          }
        }
      } catch (e) {
        App.toast('Search error: ' + e.message);
      } finally { App.hideLoading(); }

      if (!hits.length) { App.$('readerSearchResult').textContent = App.t('msgNoMatch'); App.toast('No match found'); return; }
      rs.searchHits = hits; await jumpToHit(0); return;
    }

    const root = App.$('readerContent');
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
    const nodes = []; let n;
    while ((n = walker.nextNode())) { if (n.nodeValue && n.nodeValue.toLowerCase().includes(ql)) nodes.push(n); }
    const hits = [];
    nodes.forEach((textNode) => {
      const text = textNode.nodeValue, lower = text.toLowerCase();
      const frag = document.createDocumentFragment(); let pos = 0, idx;
      while ((idx = lower.indexOf(ql, pos)) !== -1) {
        if (idx > pos) frag.appendChild(document.createTextNode(text.slice(pos, idx)));
        const mark = document.createElement('mark'); mark.className = 'search-hit';
        mark.textContent = text.slice(idx, idx + q.length);
        frag.appendChild(mark); hits.push({ el: mark, page: 0 });
        pos = idx + q.length;
      }
      if (pos < text.length) frag.appendChild(document.createTextNode(text.slice(pos)));
      textNode.parentNode.replaceChild(frag, textNode);
    });
    if (!hits.length) { App.$('readerSearchResult').textContent = App.t('msgNoMatch'); App.toast('No match found'); return; }
    rs.searchHits = hits; await jumpToHit(0);
  }

  function injectJumpToPageBar() {
    const searchBar = App.$('readerSearchBar');
    if (!searchBar || App.$('pdfJumpBar')) return;
    const bar = document.createElement('div');
    bar.id = 'pdfJumpBar'; bar.className = 'reader-search-bar hidden';
    bar.innerHTML = `<input id="pdfJumpInput" type="number" min="1" placeholder="Go to page..." /><button id="btnPdfJumpGo" class="btn-lime small-btn">Go</button><button id="btnPdfJumpClose" class="tb-btn danger-text">✕</button>`;
    searchBar.parentNode.insertBefore(bar, searchBar);

    const doJump = async () => {
      const total = getPdfTotalPages();
      if (App.readerState.type !== 'pdf' || !total) return;
      const num = parseInt(App.$('pdfJumpInput').value, 10);
      if (isNaN(num) || num < 1 || num > total) return App.toast(`Enter page 1 - ${total}`);
      bar.classList.add('hidden');
      currentVisiblePage = num; updatePdfPageBadge();
      const meta = pageMetas[num - 1];
      if (meta) { meta.wrap.scrollIntoView({ behavior: 'auto', block: 'start' }); await renderAnyPdfPage(num, !!activePdfQuery); }
    };
    App.$('btnPdfJumpGo').addEventListener('click', doJump);
    App.$('pdfJumpInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') doJump(); });
    App.$('btnPdfJumpClose').addEventListener('click', () => bar.classList.add('hidden'));

    const badge = App.$('readerFileBadge');
    if (badge) {
      badge.style.cursor = 'pointer';
      badge.addEventListener('click', () => {
        const total = getPdfTotalPages();
        if (App.readerState.type !== 'pdf' || !total) return;
        bar.classList.toggle('hidden');
        if (!bar.classList.contains('hidden')) {
          App.$('pdfJumpInput').max = String(total);
          App.$('pdfJumpInput').value = String(currentVisiblePage);
          App.$('pdfJumpInput').focus();
        }
      });
    }
  }

  function replaceEl(id) {
    const el = App.$(id); if (!el || !el.parentNode) return el;
    const c = el.cloneNode(true); el.parentNode.replaceChild(c, el); return c;
  }

  document.addEventListener('DOMContentLoaded', () => {
    setTimeout(() => { const sp = App.$('splashScreen'); if (sp) sp.classList.add('fade-out'); }, 260);
    injectJumpToPageBar();

    // Route "Open File" buttons to Native Unlimited Picker on Android
    const quickBtn = replaceEl('btnQuickOpen');
    const homeBtn = replaceEl('homeOpenBtn');
    if (quickBtn) quickBtn.addEventListener('click', openSmartPicker);
    if (homeBtn) homeBtn.addEventListener('click', openSmartPicker);

    const openInput = replaceEl('inputOpenAny');
    if (openInput) {
      openInput.addEventListener('change', async (e) => {
        const f = e.target.files && e.target.files[0];
        if (f) App.openFileFromArrayBuffer(f.name, await f.arrayBuffer(), false);
      });
    }

    const inp = replaceEl('readerSearchInput'), go = replaceEl('btnReaderSearchGo');
    const next = replaceEl('btnSearchNext'), prev = replaceEl('btnSearchPrev'), close = replaceEl('btnSearchClose');
    if (go) go.addEventListener('click', runFullSearch);
    if (inp) inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') runFullSearch(); });
    if (next) next.addEventListener('click', () => jumpToHit(App.readerState.searchIdx + 1));
    if (prev) prev.addEventListener('click', () => jumpToHit(App.readerState.searchIdx - 1));
    if (close) close.addEventListener('click', () => { clearAllHighlights(); App.$('readerSearchBar').classList.add('hidden'); App.$('readerSearchResult').textContent = ''; });
    if (App.$('btnReaderClose')) App.$('btnReaderClose').addEventListener('click', releaseActiveDocument);

    // 100MB+ Native Streaming Save Copy & Share
    const origSaveCopy = App.onReaderSaveCopy;
    App.onReaderSaveCopy = async () => {
      const rs = App.readerState;
      if ((rs.nativePdf || rs.nativeUri) && window.AndroidBridge && AndroidBridge.saveCurrentNativeFile) {
        App.showLoading('Saving...');
        try {
          const res = JSON.parse(AndroidBridge.saveCurrentNativeFile(rs.name));
          App.toast(res.ok ? ('✅ ' + App.t('msgSaved') + res.path) : ('❌ ' + res.error));
        } finally { App.hideLoading(); }
        return;
      }
      if (!rs.bytes) await ensureReaderBytes();
      if (origSaveCopy) origSaveCopy();
    };

    const origShare = App.onReaderShare;
    App.onReaderShare = async () => {
      const rs = App.readerState;
      if ((rs.nativePdf || rs.nativeUri) && window.AndroidBridge && AndroidBridge.shareCurrentNativeFile) {
        AndroidBridge.shareCurrentNativeFile();
        return;
      }
      if (!rs.bytes) await ensureReaderBytes();
      if (origShare) origShare();
    };

    const origSaveAs = App.onReaderSaveAs;
    App.onReaderSaveAs = async () => {
      const rs = App.readerState;
      if (rs.nativePdf && window.AndroidBridge && AndroidBridge.saveCurrentNativeFile) {
        App.openSaveAsModal({
          defaultName: rs.name,
          formats: [{ value: 'pdf', label: 'Original (.pdf)' }, { value: 'docx', label: 'Word (.docx)' }, { value: 'txt', label: 'Plain Text (.txt)' }],
          onConfirm: async (newName, fmt) => {
            const base = App.Utils.cleanBaseName(newName, 'Document');
            if (fmt === 'pdf') {
              const res = JSON.parse(AndroidBridge.saveCurrentNativeFile(base + '.pdf'));
              App.toast(res.ok ? ('✅ ' + App.t('msgSaved') + res.path) : ('❌ ' + res.error));
            } else {
              App.showLoading('Converting...');
              try {
                const pdf = await ensureJsPdfForText();
                let txt = '';
                const paras = [];
                for (let p = 1; p <= pdf.numPages; p++) {
                  const tc = await (await pdf.getPage(p)).getTextContent();
                  const line = tc.items.map((it) => it.str).join(' ').replace(/\s+/g, ' ').trim();
                  if (line) { paras.push({ text: line }); txt += line + '\n\n'; }
                }
                if (fmt === 'docx') App.saveBinaryFile(base + '.docx', App.Utils.MIME.docx, await App.Utils.buildDocxBytes(paras));
                else App.saveBinaryFile(base + '.txt', App.Utils.MIME.txt, new TextEncoder().encode(txt.trim()));
              } catch (e) { App.toast('❌ ' + e.message); }
              finally { App.hideLoading(); }
            }
          }
        });
        return;
      }
      if (!rs.bytes) await ensureReaderBytes();
      if (origSaveAs) origSaveAs();
    };

    const origConvert = App.onReaderConvert;
    App.onReaderConvert = async () => {
      if (!App.readerState.bytes) {
        App.showLoading(App.t('msgProcessing'));
        try { await ensureReaderBytes(); } finally { App.hideLoading(); }
      }
      if (origConvert) origConvert();
    };

    const origEdit = App.onReaderEdit;
    if (origEdit) {
      App.onReaderEdit = async () => {
        const rs = App.readerState;
        if (rs.type === 'pdf' && !rs.text) {
          App.showLoading('Extracting PDF text...');
          try {
            const pdf = await ensureJsPdfForText();
            if (pdf) {
              const limit = Math.min(pdf.numPages, 200); let txt = '';
              for (let p = 1; p <= limit; p++) {
                const tc = await (await pdf.getPage(p)).getTextContent();
                const line = tc.items.map((it) => it.str).join(' ').replace(/\s+/g, ' ').trim();
                if (line) txt += line + '\n\n';
              }
              rs.text = txt.trim();
            }
          } finally { App.hideLoading(); }
        }
        origEdit();
      };
    }
  });
    /* Reliable Cold-Start & Warm-Start Handshake for Telegram / File Manager */
  window.checkPendingNativeOpen = () => {
    if (!window.AndroidBridge || !AndroidBridge.consumePendingNativeOpen) return;
    const raw = AndroidBridge.consumePendingNativeOpen();
    if (!raw) return;
    try {
      const data = JSON.parse(raw);
      if (data.kind === 'pdf') window.onNativePdfOpened(data);
      else window.onNativeFileOpened(data);
    } catch (e) {
      App.toast('Open error: ' + e.message);
    }
  };

  function notifyJsReady() {
    if (window.AndroidBridge && AndroidBridge.markJsReady) AndroidBridge.markJsReady();
    window.checkPendingNativeOpen();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', () => setTimeout(notifyJsReady, 120));
  } else {
    setTimeout(notifyJsReady, 120);
  }
})();

