/* MICAH Office - Core Shell, Bridge Helpers & Document Reader */
(function () {
  'use strict';

  const RECENT_KEY = 'micah_office_recent_v1';
  const SETTINGS_KEY = 'micah_office_settings_v1';

  const App = (window.MicahApp = {
    activeTab: 'home',
    activeEditor: 'word',
    currentFilter: 'all',
    recentFiles: [],
    settings: { paperDefault: true },
    readerState: {
      open: false,
      type: '',
      name: '',
      bytes: null,
      html: '',
      text: '',
      sheets: null,
      slides: null,
      pdfDoc: null,
      pdfScale: 1.25,
      darkMode: false
    },
    lastBackPress: 0
  });

  App.$ = (id) => document.getElementById(id);

  App.escapeHtml = (str) =>
    String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');

  App.showLoading = (msg) => {
    App.$('loadingText').textContent = msg || 'በማዘጋጀት ላይ...';
    App.$('loadingOverlay').classList.remove('hidden');
  };

  App.hideLoading = () => {
    App.$('loadingOverlay').classList.add('hidden');
  };

  let toastTimer = null;
  App.toast = (msg) => {
    const box = App.$('toastBox');
    box.textContent = msg;
    box.classList.remove('hidden');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => box.classList.add('hidden'), 2800);
  };

  App.uint8ToBase64 = (u8) => {
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < u8.length; i += chunk) {
      bin += String.fromCharCode.apply(null, u8.subarray(i, i + chunk));
    }
    return btoa(bin);
  };

  App.base64ToUint8 = (b64) => {
    const bin = atob(b64);
    const u8 = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    return u8;
  };

  App.saveBinaryFile = (fileName, mimeType, u8Bytes) => {
    const b64 = App.uint8ToBase64(u8Bytes);
    if (window.AndroidBridge && AndroidBridge.saveFile) {
      try {
        const res = JSON.parse(AndroidBridge.saveFile(fileName, mimeType, b64));
        if (res.ok) {
          App.addRecent({ name: res.fileName, type: App.getExt(res.fileName), size: u8Bytes.length, source: 'Saved' });
          App.toast('✅ ተቀምጧል: ' + res.path);
          return res;
        }
        App.toast('❌ ስህተት: ' + (res.error || 'Save failed'));
        return res;
      } catch (e) {
        App.toast('❌ Save ስህተት: ' + e.message);
        return { ok: false, error: e.message };
      }
    }
    // Browser fallback
    const blob = new Blob([u8Bytes], { type: mimeType });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = fileName;
    a.click();
    App.addRecent({ name: fileName, type: App.getExt(fileName), size: u8Bytes.length, source: 'Saved' });
    App.toast('✅ ወርዷል: ' + fileName);
    return { ok: true, fileName, path: fileName };
  };

  App.shareBinaryFile = (fileName, mimeType, u8Bytes) => {
    const b64 = App.uint8ToBase64(u8Bytes);
    if (window.AndroidBridge && AndroidBridge.shareFile) {
      AndroidBridge.shareFile(fileName, mimeType, b64);
    } else {
      App.saveBinaryFile(fileName, mimeType, u8Bytes);
    }
  };

  App.printHtmlToPdf = (title, bodyHtml) => {
    const fullHtml = `<!DOCTYPE html><html lang="am"><head><meta charset="UTF-8"/>
      <style>
        @font-face {
          font-family: 'NotoEthiopic';
          src: url('https://appassets.androidplatform.net/assets/libs/NotoSansEthiopic.ttf') format('truetype');
        }
        body {
          font-family: 'NotoEthiopic', sans-serif;
          color: #111827; background: #fff; padding: 24px; line-height: 1.6; font-size: 14px;
        }
        h1,h2,h3 { color: #06142B; margin: 10px 0 6px; }
        table { width: 100%; border-collapse: collapse; margin: 10px 0; }
        td, th { border: 1px solid #94A3B8; padding: 6px 8px; text-align: left; }
        img { max-width: 100%; height: auto; }
        .ppt-print-slide {
          page-break-after: always; border: 1px solid #CBD5E1; border-radius: 10px;
          padding: 24px; margin-bottom: 18px; min-height: 360px;
        }
      </style></head><body>${bodyHtml}</body></html>`;
    if (window.AndroidBridge && AndroidBridge.printHtmlToPdf) {
      AndroidBridge.printHtmlToPdf(title || 'MICAH_Document', fullHtml);
    } else {
      const w = window.open('', '_blank');
      if (w) { w.document.write(fullHtml); w.document.close(); w.print(); }
    }
  };

  App.getExt = (name) => {
    const m = String(name || '').toLowerCase().match(/\.([a-z0-9]+)$/);
    return m ? m[1] : 'txt';
  };

  App.formatBytes = (b) => {
    if (!b || b < 1024) return (b || 0) + ' B';
    if (b < 1048576) return (b / 1024).toFixed(1) + ' KB';
    return (b / 1048576).toFixed(2) + ' MB';
  };

  App.switchTab = (tabName) => {
    App.activeTab = tabName;
    document.querySelectorAll('.tab-view').forEach((s) => s.classList.remove('active'));
    document.querySelectorAll('.nav-item').forEach((b) => b.classList.remove('active'));
    const target = App.$('tab-' + tabName);
    if (target) target.classList.add('active');
    const navBtn = document.querySelector(`.nav-item[data-tab="${tabName}"]`);
    if (navBtn) navBtn.classList.add('active');
    App.$('fabCreate').classList.toggle('hidden', tabName !== 'home');
  };

  App.switchEditor = (edName) => {
    App.activeEditor = edName;
    App.switchTab('editor');
    document.querySelectorAll('.subtab-btn').forEach((b) => b.classList.remove('active'));
    document.querySelectorAll('.editor-panel').forEach((p) => p.classList.remove('active'));
    const btn = document.querySelector(`.subtab-btn[data-editor="${edName}"]`);
    const panel = App.$('editor-' + edName);
    if (btn) btn.classList.add('active');
    if (panel) panel.classList.add('active');
  };
  /* Recent Files & Settings Persistence */
  App.loadSettings = () => {
    try {
      const raw = localStorage.getItem(SETTINGS_KEY);
      if (raw) App.settings = Object.assign({ paperDefault: true }, JSON.parse(raw));
    } catch (e) {}
    const chk = App.$('settingPaperDefault');
    if (chk) chk.checked = !!App.settings.paperDefault;
    App.applyPaperDefault();
  };

  App.applyPaperDefault = () => {
    const wc = App.$('wordCanvas');
    if (!wc) return;
    wc.classList.toggle('paper-mode', !!App.settings.paperDefault);
    wc.classList.toggle('dark-mode', !App.settings.paperDefault);
  };

  App.loadRecent = () => {
    try {
      const raw = localStorage.getItem(RECENT_KEY);
      App.recentFiles = raw ? JSON.parse(raw) : [];
    } catch (e) {
      App.recentFiles = [];
    }
    App.renderRecent();
  };

  App.addRecent = (item) => {
    const entry = {
      name: item.name || 'Document',
      type: (item.type || App.getExt(item.name)).toLowerCase(),
      size: item.size || 0,
      source: item.source || 'Opened',
      date: new Date().toLocaleDateString()
    };
    App.recentFiles = [entry, ...App.recentFiles.filter((f) => f.name !== entry.name)].slice(0, 25);
    try { localStorage.setItem(RECENT_KEY, JSON.stringify(App.recentFiles)); } catch (e) {}
    App.renderRecent();
  };

  App.badgeForType = (ext) => {
    if (ext === 'pdf') return { cls: 'badge-pdf', lbl: 'PDF' };
    if (ext === 'docx' || ext === 'doc') return { cls: 'badge-word', lbl: 'W' };
    if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') return { cls: 'badge-excel', lbl: 'X' };
    if (ext === 'pptx' || ext === 'ppt') return { cls: 'badge-ppt', lbl: 'P' };
    return { cls: 'badge-txt', lbl: 'T' };
  };

  App.renderRecent = () => {
    const list = App.$('recentList');
    const empty = App.$('recentEmpty');
    const query = (App.$('homeSearch').value || '').trim().toLowerCase();
    const filter = App.currentFilter;

    const filtered = App.recentFiles.filter((f) => {
      const matchText = !query || f.name.toLowerCase().includes(query);
      let matchType = filter === 'all';
      if (filter === 'pdf') matchType = f.type === 'pdf';
      else if (filter === 'docx') matchType = f.type === 'docx' || f.type === 'doc';
      else if (filter === 'xlsx') matchType = f.type === 'xlsx' || f.type === 'xls' || f.type === 'csv';
      else if (filter === 'pptx') matchType = f.type === 'pptx' || f.type === 'ppt';
      else if (filter === 'txt') matchType = ['txt', 'md', 'json', 'html'].includes(f.type);
      return matchText && matchType;
    });

    list.innerHTML = '';
    empty.classList.toggle('hidden', filtered.length > 0);

    filtered.forEach((f) => {
      const b = App.badgeForType(f.type);
      const row = document.createElement('div');
      row.className = 'file-item';
      row.innerHTML = `
        <div class="q-badge ${b.cls}" style="margin:0;">${b.lbl}</div>
        <div class="file-meta">
          <div class="file-name">${App.escapeHtml(f.name)}</div>
          <div class="file-sub">${f.type.toUpperCase()} • ${App.formatBytes(f.size)} • ${App.escapeHtml(f.source)} (${f.date})</div>
        </div>
        <span style="color:var(--cyan);font-size:16px;">›</span>`;
      row.addEventListener('click', () => {
        App.toast('ፋይሉን ከስልክ ለመክፈት ይምረጡ (Downloads/MICAH Office)');
        App.$('inputOpenAny').click();
      });
      list.appendChild(row);
    });
  };

  /* Universal File Opener */
  App.openFileFromArrayBuffer = async (name, arrayBuffer) => {
    const ext = App.getExt(name);
    const bytes = new Uint8Array(arrayBuffer);
    App.addRecent({ name, type: ext, size: bytes.length, source: 'Opened' });

    const rs = App.readerState;
    rs.open = true;
    rs.type = ext;
    rs.name = name;
    rs.bytes = bytes;
    rs.html = '';
    rs.text = '';
    rs.sheets = null;
    rs.slides = null;
    rs.pdfDoc = null;
    rs.pdfScale = 1.25;
    rs.darkMode = !App.settings.paperDefault;

    App.$('readerFileName').textContent = name;
    App.$('readerFileBadge').textContent = ext.toUpperCase();
    App.$('readerContent').classList.toggle('dark-reader', rs.darkMode);
    App.$('readerSearchBar').classList.add('hidden');
    App.$('readerSearchResult').textContent = '';

    // Reset toolbar buttons
    ['btnPdfZoomOut', 'readerPageInfo', 'btnPdfZoomIn', 'btnReaderSearchToggle', 'btnReaderEdit', 'btnReaderConvert']
      .forEach((id) => App.$(id).classList.add('hidden'));

    App.$('readerModal').classList.remove('hidden');
    App.showLoading('ፋይሉን በመክፈት ላይ...');

    try {
      if (ext === 'pdf') {
        await App.renderPdfReader(bytes);
      } else if (ext === 'docx') {
        await App.renderDocxReader(arrayBuffer);
      } else if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') {
        await App.renderExcelReader(arrayBuffer);
      } else if (ext === 'pptx') {
        await App.renderPptxReader(arrayBuffer);
      } else if (['png', 'jpg', 'jpeg', 'webp', 'gif'].includes(ext)) {
        const b64 = App.uint8ToBase64(bytes);
        App.$('readerContent').innerHTML = `<div style="text-align:center;"><img src="data:image/${ext === 'jpg' ? 'jpeg' : ext};base64,${b64}" style="max-width:100%;border-radius:12px;"/></div>`;
      } else {
        const text = new TextDecoder('utf-8').decode(bytes);
        rs.text = text;
        App.$('readerContent').innerHTML = `<div class="reader-paper"><pre style="white-space:pre-wrap;font-family:inherit;">${App.escapeHtml(text)}</pre></div>`;
        App.$('btnReaderSearchToggle').classList.remove('hidden');
        App.$('btnReaderEdit').classList.remove('hidden');
      }
    } catch (err) {
      App.$('readerContent').innerHTML = `<div class="reader-paper"><h3>ፋይሉን ማንበብ አልተቻለም</h3><p>${App.escapeHtml(err.message || err)}</p><p style="margin-top:8px;color:#64748B;">ማሳሰቢያ: የቆዩ .doc/.ppt ፋይሎች ወደ .docx/.pptx ሲቀየሩ በሙሉ ይነበባሉ።</p></div>`;
    } finally {
      App.hideLoading();
    }
  };

  window.onNativeFileOpened = (payload) => {
    try {
      if (!payload || !payload.base64) return;
      const u8 = App.base64ToUint8(payload.base64);
      App.openFileFromArrayBuffer(payload.name || 'Document', u8.buffer);
    } catch (e) {
      App.toast('ፋይሉን መክፈት አልተቻለም: ' + e.message);
    }
  };
  /* Format-Specific Readers */
  App.renderPdfReader = async (bytes) => {
    if (!window.pdfjsLib) throw new Error('PDF engine not loaded');
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'libs/pdf.worker.min.js';
    const pdf = await pdfjsLib.getDocument({ data: bytes.slice() }).promise;
    App.readerState.pdfDoc = pdf;

    App.$('btnPdfZoomOut').classList.remove('hidden');
    App.$('readerPageInfo').classList.remove('hidden');
    App.$('btnPdfZoomIn').classList.remove('hidden');
    App.$('btnReaderSearchToggle').classList.remove('hidden');
    App.$('btnReaderConvert').classList.remove('hidden');
    App.$('btnReaderConvert').textContent = '⇄ ወደ Word';
    App.$('readerPageInfo').textContent = `${pdf.numPages} ገጽ`;

    await App.drawPdfPages();
  };

  App.drawPdfPages = async () => {
    const pdf = App.readerState.pdfDoc;
    if (!pdf) return;
    const container = App.$('readerContent');
    container.innerHTML = '';
    const maxPages = Math.min(pdf.numPages, 40);
    let allText = '';

    for (let p = 1; p <= maxPages; p++) {
      const page = await pdf.getPage(p);
      const viewport = page.getViewport({ scale: App.readerState.pdfScale });
      const wrap = document.createElement('div');
      wrap.className = 'pdf-page-wrap';
      const canvas = document.createElement('canvas');
      canvas.className = 'pdf-page-canvas';
      canvas.width = viewport.width;
      canvas.height = viewport.height;
      wrap.appendChild(canvas);
      container.appendChild(wrap);
      await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;

      try {
        const tc = await page.getTextContent();
        allText += tc.items.map((it) => it.str).join(' ') + '\n';
      } catch (e) {}
    }
    App.readerState.text = allText;
    if (pdf.numPages > maxPages) {
      const note = document.createElement('p');
      note.style.cssText = 'text-align:center;color:var(--gray);font-size:12px;margin:10px 0;';
      note.textContent = `የመጀመሪያዎቹ ${maxPages} ገጾች ታይተዋል (ጠቅላላ ${pdf.numPages} ገጽ)`;
      container.appendChild(note);
    }
  };

  App.renderDocxReader = async (arrayBuffer) => {
    if (!window.mammoth) throw new Error('DOCX engine not loaded');
    const result = await mammoth.convertToHtml({ arrayBuffer });
    App.readerState.html = result.value || '<p>(ባዶ ሰነድ)</p>';
    App.readerState.text = App.readerState.html.replace(/<[^>]+>/g, ' ');
    App.$('readerContent').innerHTML = `<div class="reader-paper">${App.readerState.html}</div>`;
    App.$('btnReaderSearchToggle').classList.remove('hidden');
    App.$('btnReaderEdit').classList.remove('hidden');
    App.$('btnReaderConvert').classList.remove('hidden');
    App.$('btnReaderConvert').textContent = '⇄ ወደ PDF';
  };

  App.renderExcelReader = async (arrayBuffer) => {
    if (!window.XLSX) throw new Error('Excel engine not loaded');
    const wb = XLSX.read(new Uint8Array(arrayBuffer), { type: 'array' });
    App.readerState.sheets = {};
    wb.SheetNames.forEach((n) => {
      App.readerState.sheets[n] = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '' });
    });

    const container = App.$('readerContent');
    container.innerHTML = '';
    const tabBar = document.createElement('div');
    tabBar.className = 'sheet-tabs';
    const tableWrap = document.createElement('div');
    tableWrap.className = 'reader-table-wrap';

    const showSheet = (sheetName) => {
      tabBar.querySelectorAll('.sheet-tab-btn').forEach((b) =>
        b.classList.toggle('active', b.dataset.sheet === sheetName)
      );
      const htmlTable = XLSX.utils.sheet_to_html(wb.Sheets[sheetName]);
      tableWrap.innerHTML = htmlTable;
      App.readerState.activeSheetName = sheetName;
      App.readerState.text = (App.readerState.sheets[sheetName] || []).map((r) => r.join(' ')).join('\n');
    };

    wb.SheetNames.forEach((n) => {
      const btn = document.createElement('button');
      btn.className = 'sheet-tab-btn';
      btn.dataset.sheet = n;
      btn.textContent = n;
      btn.addEventListener('click', () => showSheet(n));
      tabBar.appendChild(btn);
    });

    container.appendChild(tabBar);
    container.appendChild(tableWrap);
    if (wb.SheetNames.length) showSheet(wb.SheetNames[0]);

    App.$('btnReaderSearchToggle').classList.remove('hidden');
    App.$('btnReaderEdit').classList.remove('hidden');
  };

  App.renderPptxReader = async (arrayBuffer) => {
    if (!window.JSZip) throw new Error('PPTX engine not loaded');
    const zip = await JSZip.loadAsync(arrayBuffer);
    const slidePaths = Object.keys(zip.files)
      .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
      .sort((a, b) => parseInt(a.match(/\d+/)[0], 10) - parseInt(b.match(/\d+/)[0], 10));

    if (!slidePaths.length) throw new Error('ምንም ስላይድ አልተገኘም');

    const slides = [];
    const parser = new DOMParser();
    for (let i = 0; i < slidePaths.length; i++) {
      const xmlStr = await zip.files[slidePaths[i]].async('string');
      const doc = parser.parseFromString(xmlStr, 'application/xml');
      const paras = Array.from(doc.getElementsByTagNameNS('*', 'p'))
        .map((p) => Array.from(p.getElementsByTagNameNS('*', 't')).map((t) => t.textContent).join('').trim())
        .filter(Boolean);
      slides.push({
        title: paras[0] || `Slide ${i + 1}`,
        body: paras.slice(1).join('\n'),
        image: null
      });
    }

    App.readerState.slides = slides;
    App.readerState.text = slides.map((s) => s.title + '\n' + s.body).join('\n\n');
    App.$('readerContent').innerHTML = slides
      .map((s, idx) => `
        <div class="ppt-read-slide">
          <div style="font-size:11px;color:var(--blue);font-weight:800;margin-bottom:4px;">SLIDE ${idx + 1}</div>
          <h3 style="margin-bottom:8px;">${App.escapeHtml(s.title)}</h3>
          <div style="white-space:pre-wrap;font-size:14px;line-height:1.55;">${App.escapeHtml(s.body || '(ጽሁፍ የለም)')}</div>
        </div>`)
      .join('');

    App.$('btnReaderSearchToggle').classList.remove('hidden');
    App.$('btnReaderEdit').classList.remove('hidden');
  };

  /* Core UI Bindings */
  document.addEventListener('DOMContentLoaded', () => {
    setTimeout(() => App.$('splashScreen').classList.add('fade-out'), 950);
    App.loadSettings();
    App.loadRecent();

    if (window.AndroidBridge && AndroidBridge.getAppInfo) {
      try {
        const info = JSON.parse(AndroidBridge.getAppInfo());
        App.$('deviceInfoText').textContent = `${info.device} • Android API ${info.sdk}`;
      } catch (e) {}
    }

    // Bottom Navigation & Subtabs
    document.querySelectorAll('.nav-item').forEach((btn) =>
      btn.addEventListener('click', () => App.switchTab(btn.dataset.tab))
    );
    document.querySelectorAll('.subtab-btn').forEach((btn) =>
      btn.addEventListener('click', () => App.switchEditor(btn.dataset.editor))
    );

    // Home Quick Actions
    const triggerOpen = () => {
      App.$('inputOpenAny').value = '';
      App.$('inputOpenAny').click();
    };
    App.$('btnQuickOpen').addEventListener('click', triggerOpen);
    App.$('homeOpenBtn').addEventListener('click', triggerOpen);
    App.$('homeNewWord').addEventListener('click', () => App.switchEditor('word'));
    App.$('homeNewExcel').addEventListener('click', () => App.switchEditor('excel'));
    App.$('homeNewPpt').addEventListener('click', () => App.switchEditor('ppt'));
    App.$('homeGoTools').addEventListener('click', () => App.switchTab('tools'));

    App.$('homeSearch').addEventListener('input', App.renderRecent);
    document.querySelectorAll('.filter-chip').forEach((chip) =>
      chip.addEventListener('click', () => {
        document.querySelectorAll('.filter-chip').forEach((c) => c.classList.remove('active'));
        chip.classList.add('active');
        App.currentFilter = chip.dataset.filter;
        App.renderRecent();
      })
    );

    // FAB & Create Sheet
    App.$('fabCreate').addEventListener('click', () => App.$('createSheet').classList.remove('hidden'));
    App.$('btnCloseSheet').addEventListener('click', () => App.$('createSheet').classList.add('hidden'));
    document.querySelectorAll('.sheet-item').forEach((item) =>
      item.addEventListener('click', () => {
        App.$('createSheet').classList.add('hidden');
        const c = item.dataset.create;
        if (c === 'open') triggerOpen();
        else App.switchEditor(c);
      })
    );

    // Universal File Picker Input
    App.$('inputOpenAny').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      const buf = await file.arrayBuffer();
      App.openFileFromArrayBuffer(file.name, buf);
    });

    // Reader Controls
    App.$('btnReaderClose').addEventListener('click', () => {
      App.readerState.open = false;
      App.$('readerModal').classList.add('hidden');
    });
    App.$('btnReaderMode').addEventListener('click', () => {
      App.readerState.darkMode = !App.readerState.darkMode;
      App.$('readerContent').classList.toggle('dark-reader', App.readerState.darkMode);
    });
    App.$('btnPdfZoomIn').addEventListener('click', async () => {
      App.readerState.pdfScale = Math.min(2.4, App.readerState.pdfScale + 0.25);
      App.showLoading('በማጉላት ላይ...');
      await App.drawPdfPages();
      App.hideLoading();
    });
    App.$('btnPdfZoomOut').addEventListener('click', async () => {
      App.readerState.pdfScale = Math.max(0.75, App.readerState.pdfScale - 0.25);
      App.showLoading('በማሳነስ ላይ...');
      await App.drawPdfPages();
      App.hideLoading();
    });
    App.$('btnReaderSearchToggle').addEventListener('click', () => {
      App.$('readerSearchBar').classList.toggle('hidden');
      App.$('readerSearchInput').focus();
    });
    App.$('btnReaderSearchGo').addEventListener('click', () => {
      const q = (App.$('readerSearchInput').value || '').trim().toLowerCase();
      if (!q) return;
      const txt = (App.readerState.text || '').toLowerCase();
      let count = 0, idx = -1;
      while ((idx = txt.indexOf(q, idx + 1)) !== -1) count++;
      App.$('readerSearchResult').textContent = count > 0 ? `${count} ቦታ ተገኝቷል` : 'አልተገኘም';
    });

    // Settings
    App.$('settingPaperDefault').addEventListener('change', (e) => {
      App.settings.paperDefault = e.target.checked;
      try { localStorage.setItem(SETTINGS_KEY, JSON.stringify(App.settings)); } catch (err) {}
      App.applyPaperDefault();
    });
    App.$('btnClearRecent').addEventListener('click', () => {
      App.recentFiles = [];
      try { localStorage.removeItem(RECENT_KEY); } catch (e) {}
      App.renderRecent();
      App.toast('የቅርብ ጊዜ ዝርዝር ጸድቷል');
    });
    App.$('btnTelegramLink').addEventListener('click', () => {
      if (window.AndroidBridge && AndroidBridge.openExternalUrl) {
        AndroidBridge.openExternalUrl('https://t.me/micah_t');
      }
    });
  });

  /* Android Hardware Back Button */
  window.handleAndroidBack = () => {
    if (!App.$('signModal').classList.contains('hidden')) {
      App.$('signModal').classList.add('hidden'); return;
    }
    if (!App.$('splitModal').classList.contains('hidden')) {
      App.$('splitModal').classList.add('hidden'); return;
    }
    if (!App.$('createSheet').classList.contains('hidden')) {
      App.$('createSheet').classList.add('hidden'); return;
    }
    if (App.readerState.open) {
      App.readerState.open = false;
      App.$('readerModal').classList.add('hidden'); return;
    }
    if (App.activeTab !== 'home') {
      App.switchTab('home'); return;
    }
    const now = Date.now();
    if (now - App.lastBackPress < 2000) {
      if (window.AndroidBridge && AndroidBridge.exitApp) AndroidBridge.exitApp();
    } else {
      App.lastBackPress = now;
      App.toast('ለመውጣት እንደገና Back ይጫኑ');
    }
  };
})();
