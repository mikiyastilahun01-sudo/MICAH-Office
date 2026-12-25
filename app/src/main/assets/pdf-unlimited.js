/* MICAH Office - Unlimited Lazy PDF Reader, Go-to-Page & Full-Document Search */
(function () {
  'use strict';

  const App = window.MicahApp;
  if (!App) return;

  const MAX_CANVASES = 12;
  let pdfObserver = null;
  let pageMetas = [];
  let renderedLRU = [];
  let renderToken = 0;
  let activePdfQuery = '';
  let activeHitKey = '';
  let currentVisiblePage = 1;
  let pdfTextCache = {};

  function cleanupPdfViewer() {
    renderToken++;
    if (pdfObserver) { pdfObserver.disconnect(); pdfObserver = null; }
    pageMetas.forEach((m) => {
      if (m.canvas) { m.canvas.width = 1; m.canvas.height = 1; }
    });
    pageMetas = [];
    renderedLRU = [];
    activePdfQuery = '';
    activeHitKey = '';
    currentVisiblePage = 1;
    pdfTextCache = {};
    const jb = App.$('pdfJumpBar');
    if (jb) jb.classList.add('hidden');
  }

  function updatePdfPageBadge() {
    const rs = App.readerState;
    if (rs.type === 'pdf' && rs.pdfDoc) {
      App.$('readerFileBadge').textContent = `PDF • P${currentVisiblePage} / ${rs.pdfDoc.numPages} ▾`;
    }
  }

  function touchLRU(pageNum) {
    renderedLRU = renderedLRU.filter((p) => p !== pageNum);
    renderedLRU.push(pageNum);
    while (renderedLRU.length > MAX_CANVASES) {
      const oldest = renderedLRU.shift();
      if (Math.abs(oldest - currentVisiblePage) <= 2) {
        renderedLRU.push(oldest);
        break;
      }
      const meta = pageMetas[oldest - 1];
      if (meta && meta.rendered && !meta.rendering) {
        meta.canvas.width = 1;
        meta.canvas.height = 1;
        meta.hlLayer.innerHTML = '';
        meta.rendered = false;
      }
    }
  }

  function drawHighlightsForPage(meta, tcItems, viewport) {
    meta.hlLayer.innerHTML = '';
    if (!activePdfQuery || !tcItems) return;
    const ql = activePdfQuery.toLowerCase();
    const qLen = activePdfQuery.length;

    tcItems.forEach((it, itemIdx) => {
      const str = String(it.str || '');
      if (!str.trim()) return;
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
        box.style.left = subLeft + '%';
        box.style.top = topPct + '%';
        box.style.width = Math.min(100 - subLeft, subW) + '%';
        box.style.height = heightPct + '%';
        meta.hlLayer.appendChild(box);
        pos = idx + qLen;
      }
    });
  }

  async function renderSinglePdfPage(pageNum, forceHighlights) {
    const rs = App.readerState;
    const meta = pageMetas[pageNum - 1];
    if (!rs.pdfDoc || !meta) return;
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
      while (meta.rendering && token === renderToken) {
        await new Promise((r) => setTimeout(r, 40));
      }
      if (forceHighlights && meta.rendered) await renderSinglePdfPage(pageNum, true);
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
      const dpr = Math.min(window.devicePixelRatio || 1.5, 2);
      const renderScale = fitScale * zoomFactor * dpr;

      const displayW = Math.round(availW * zoomFactor);
      const displayH = Math.round(baseVP.height * fitScale * zoomFactor);
      meta.inner.style.width = displayW + 'px';
      meta.inner.style.height = displayH + 'px';

      const viewport = page.getViewport({ scale: renderScale });
      meta.viewport = viewport;
      meta.canvas.width = viewport.width;
      meta.canvas.height = viewport.height;
      meta.canvas.style.width = '100%';
      meta.canvas.style.height = '100%';

      await page.render({ canvasContext: meta.canvas.getContext('2d'), viewport }).promise;
      if (token !== renderToken) return;

      meta.rendered = true;
      touchLRU(pageNum);

      if (activePdfQuery) {
        const tc = await page.getTextContent();
        if (token === renderToken) drawHighlightsForPage(meta, tc.items, viewport);
      }
    } catch (e) {
    } finally {
      meta.rendering = false;
    }
  }

  /* Override Core PDF Reader for Unlimited Pages */
  App.renderPdfReader = async (bytes) => {
    if (!window.pdfjsLib) throw new Error('PDF engine not loaded');
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'libs/pdf.worker.min.js';
    cleanupPdfViewer();
    App.readerState.pdfDoc = await pdfjsLib.getDocument({ data: bytes.slice() }).promise;
    currentVisiblePage = 1;
    updatePdfPageBadge();
    await App.drawPdfPages();
  };

  App.drawPdfPages = async () => {
    const rs = App.readerState;
    const pdf = rs.pdfDoc;
    if (!pdf) return;

    const keepPage = currentVisiblePage || 1;
    const keepQuery = activePdfQuery;
    const keepKey = activeHitKey;
    cleanupPdfViewer();
    activePdfQuery = keepQuery;
    activeHitKey = keepKey;
    currentVisiblePage = Math.min(keepPage, pdf.numPages);

    const container = App.$('readerContent');
    container.innerHTML = '';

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
      wrap.className = 'pdf-page-wrap';
      wrap.dataset.page = String(p);
      wrap.innerHTML = `<div class="pdf-page-badge">Page ${p} / ${pdf.numPages}</div>`;

      const inner = document.createElement('div');
      inner.className = 'pdf-page-inner';
      inner.style.width = estW + 'px';
      inner.style.height = estH + 'px';
      inner.style.background = '#FFFFFF';
      inner.style.borderRadius = '8px';

      const canvas = document.createElement('canvas');
      canvas.className = 'pdf-page-canvas';
      const hlLayer = document.createElement('div');
      hlLayer.className = 'pdf-hl-layer';

      inner.append(canvas, hlLayer);
      wrap.appendChild(inner);
      frag.appendChild(wrap);

      pageMetas.push({ page: p, wrap, inner, canvas, hlLayer, rendered: false, rendering: false, viewport: null });
    }
    container.appendChild(frag);

    pdfObserver = new IntersectionObserver((entries) => {
      entries.forEach((entry) => {
        if (!entry.isIntersecting) return;
        const p = parseInt(entry.target.dataset.page, 10);
        if (!isNaN(p)) {
          currentVisiblePage = p;
          updatePdfPageBadge();
          renderSinglePdfPage(p, false);
        }
      });
    }, { root: container, rootMargin: '700px 0px', threshold: 0.01 });

    pageMetas.forEach((m) => pdfObserver.observe(m.wrap));

    if (currentVisiblePage > 1 && pageMetas[currentVisiblePage - 1]) {
      pageMetas[currentVisiblePage - 1].wrap.scrollIntoView({ behavior: 'auto', block: 'start' });
    }
    updatePdfPageBadge();
    await renderSinglePdfPage(currentVisiblePage, !!activePdfQuery);
    if (currentVisiblePage < pdf.numPages) renderSinglePdfPage(currentVisiblePage + 1, !!activePdfQuery);
  };
  /* Full-Document Search (All 220+ PDF Pages + All Other Formats) & Go-to-Page */
  function scrollReaderToEl(el) {
    const container = App.$('readerContent');
    if (!container || !el) return;
    const cRect = container.getBoundingClientRect();
    const eRect = el.getBoundingClientRect();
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
    activePdfQuery = '';
    activeHitKey = '';
    App.readerState.searchHits = [];
    App.readerState.searchIdx = -1;
  }

  async function jumpToHit(index) {
    const rs = App.readerState;
    if (!rs.searchHits.length) return;
    rs.searchIdx = (index + rs.searchHits.length) % rs.searchHits.length;
    const cur = rs.searchHits[rs.searchIdx];

    if (rs.type === 'pdf') {
      activeHitKey = cur.key;
      const meta = pageMetas[cur.page - 1];
      if (!meta) return;
      currentVisiblePage = cur.page;
      updatePdfPageBadge();

      meta.wrap.scrollIntoView({ behavior: 'auto', block: 'start' });
      await renderSinglePdfPage(cur.page, true);

      App.$('readerContent').querySelectorAll('.pdf-hl-box.active-hit').forEach((b) => b.classList.remove('active-hit'));
      const box = meta.hlLayer.querySelector(`[data-hit-key="${cur.key}"]`);
      if (box) {
        box.classList.add('active-hit');
        scrollReaderToEl(box);
      }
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
    const rs = App.readerState;
    const ql = q.toLowerCase();

    if (rs.type === 'pdf' && rs.pdfDoc) {
      activePdfQuery = q;
      const total = rs.pdfDoc.numPages;
      App.showLoading(`Searching ${total} pages...`);
      const hits = [];
      try {
        for (let p = 1; p <= total; p++) {
          let strs = pdfTextCache[p];
          if (!strs) {
            const page = await rs.pdfDoc.getPage(p);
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
      } finally {
        App.hideLoading();
      }

      if (!hits.length) {
        App.$('readerSearchResult').textContent = App.t('msgNoMatch');
        App.toast('No match found');
        return;
      }
      rs.searchHits = hits;
      await jumpToHit(0);
      return;
    }

    // DOCX / Excel / PPT / TXT Search
    const root = App.$('readerContent');
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
    const nodes = []; let n;
    while ((n = walker.nextNode())) {
      if (n.nodeValue && n.nodeValue.toLowerCase().includes(ql)) nodes.push(n);
    }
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
    rs.searchHits = hits;
    await jumpToHit(0);
  }

  function injectJumpToPageBar() {
    const searchBar = App.$('readerSearchBar');
    if (!searchBar || App.$('pdfJumpBar')) return;
    const bar = document.createElement('div');
    bar.id = 'pdfJumpBar';
    bar.className = 'reader-search-bar hidden';
    bar.innerHTML = `
      <input id="pdfJumpInput" type="number" min="1" placeholder="Go to page number..." />
      <button id="btnPdfJumpGo" class="btn-lime small-btn">Go</button>
      <button id="btnPdfJumpClose" class="tb-btn danger-text">✕</button>`;
    searchBar.parentNode.insertBefore(bar, searchBar);

    const doJump = async () => {
      const rs = App.readerState;
      if (rs.type !== 'pdf' || !rs.pdfDoc) return;
      const num = parseInt(App.$('pdfJumpInput').value, 10);
      if (isNaN(num) || num < 1 || num > rs.pdfDoc.numPages) {
        return App.toast(`Enter page 1 - ${rs.pdfDoc.numPages}`);
      }
      bar.classList.add('hidden');
      currentVisiblePage = num;
      updatePdfPageBadge();
      const meta = pageMetas[num - 1];
      if (meta) {
        meta.wrap.scrollIntoView({ behavior: 'auto', block: 'start' });
        await renderSinglePdfPage(num, !!activePdfQuery);
      }
    };

    App.$('btnPdfJumpGo').addEventListener('click', doJump);
    App.$('pdfJumpInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') doJump(); });
    App.$('btnPdfJumpClose').addEventListener('click', () => bar.classList.add('hidden'));

    // Tap the green "PDF • P1 / 220 ▾" badge to open Go-to-Page
    const badge = App.$('readerFileBadge');
    if (badge) {
      badge.style.cursor = 'pointer';
      badge.addEventListener('click', () => {
        if (App.readerState.type !== 'pdf' || !App.readerState.pdfDoc) return;
        bar.classList.toggle('hidden');
        if (!bar.classList.contains('hidden')) {
          App.$('pdfJumpInput').max = String(App.readerState.pdfDoc.numPages);
          App.$('pdfJumpInput').value = String(currentVisiblePage);
          App.$('pdfJumpInput').focus();
        }
      });
    }
  }

  function replaceEl(id) {
    const el = App.$(id);
    if (!el || !el.parentNode) return el;
    const c = el.cloneNode(true);
    el.parentNode.replaceChild(c, el);
    return c;
  }

  document.addEventListener('DOMContentLoaded', () => {
    injectJumpToPageBar();

    // Upgrade Search Bar buttons to Full-Document Search
    const inp = replaceEl('readerSearchInput');
    const go = replaceEl('btnReaderSearchGo');
    const next = replaceEl('btnSearchNext');
    const prev = replaceEl('btnSearchPrev');
    const close = replaceEl('btnSearchClose');

    if (go) go.addEventListener('click', runFullSearch);
    if (inp) inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') runFullSearch(); });
    if (next) next.addEventListener('click', () => jumpToHit(App.readerState.searchIdx + 1));
    if (prev) prev.addEventListener('click', () => jumpToHit(App.readerState.searchIdx - 1));
    if (close) close.addEventListener('click', () => {
      clearAllHighlights();
      App.$('readerSearchBar').classList.add('hidden');
      App.$('readerSearchResult').textContent = '';
    });

    if (App.$('btnReaderClose')) App.$('btnReaderClose').addEventListener('click', cleanupPdfViewer);

    // Ensure Edit Document works on large PDFs by extracting text on demand
    const origEdit = App.onReaderEdit;
    if (origEdit) {
      App.onReaderEdit = async () => {
        const rs = App.readerState;
        if (rs.type === 'pdf' && rs.pdfDoc && !rs.text) {
          App.showLoading('Extracting PDF text...');
          try {
            const limit = Math.min(rs.pdfDoc.numPages, 120);
            let txt = '';
            for (let p = 1; p <= limit; p++) {
              const page = await rs.pdfDoc.getPage(p);
              const tc = await page.getTextContent();
              const line = tc.items.map((it) => it.str).join(' ').replace(/\s+/g, ' ').trim();
              if (line) txt += line + '\n\n';
            }
            rs.text = txt.trim();
          } finally { App.hideLoading(); }
        }
        origEdit();
      };
    }
  });
})();
