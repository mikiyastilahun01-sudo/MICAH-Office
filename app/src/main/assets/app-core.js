/* MICAH Office v3.0 - Language, IndexedDB History, Exact Search & Clean Reader */
(function () {
  'use strict';

  const LANG_KEY = 'micah_office_lang_v3';
  const SETTINGS_KEY = 'micah_office_settings_v3';
  const DB_NAME = 'MicahOfficeHistoryDB';
  const DB_STORE = 'files';

  const I18N = {
    en: {
      heroTitle: 'All Your Documents in One Place',
      heroDesc: 'Read, create, scan, edit, and convert PDF, Word, Excel, PowerPoint, and TXT 100% offline.',
      homeOpenBtn: '📂 Open File from Device',
      searchPh: 'Search saved history files...',
      filterAll: 'All',
      secHistory: 'Recent History (Saved Offline)',
      emptyTitle: 'No files in history yet',
      emptySub: 'Opened, created, and scanned files are automatically saved here.',
      createPickTitle: 'Create New',
      blankFullSub: 'Home • Insert • Page Layout • Reference • Review',
      wordTitlePh: 'Document name...',
      excelTitlePh: 'Spreadsheet name...',
      excelFormulaPh: 'Value or formula (e.g. =SUM(B2:B5))',
      pptTitlePh: 'Presentation name...',
      pptSlideTitlePh: 'Slide title...',
      pptSlideBodyPh: 'Slide bullet points (one per line)...',
      rHome: 'Home', rInsert: 'Insert', rLayout: 'Page Layout', rRef: 'Reference', rReview: 'Review',
      actSave: '💾 Save', actSaveAs: '📝 Save As', actExport: '📤 Export', actShare: '↗ Share',
      secTools: 'File Converters & PDF Toolkit (100% Offline)',
      tPdfWord: 'PDF to Word', tPdfWordD: 'Convert PDF into editable .docx',
      tWordPdf: 'Word to PDF', tWordPdfD: 'Direct .docx to .pdf converter',
      tPptPdf: 'PPT to PDF', tPptPdfD: 'Convert PowerPoint slides to .pdf',
      tImgPdf: 'Scan / Photo to PDF', tImgPdfD: 'Camera or Gallery with photo editor',
      tMerge: 'Merge PDF', tMergeD: 'Join 2 or more PDF files',
      tSplit: 'Split PDF', tSplitD: 'Extract selected pages only',
      tSign: 'E-Signature', tSignD: 'Draw signature, save PNG or insert into Word',
      aboutDesc: 'All-in-one offline document suite to read, create, scan, edit Word/Excel/Slides, and convert PDF ↔ DOC / PPT.',
      setLang: 'App Language', setLangSub: 'Primary: English • Secondary: Amharic',
      setPaper: 'Paper Mode Default', setPaperSub: 'White paper background for reading & writing',
      setSaveLoc: 'Save Location', setDevice: 'Device Info',
      btnClearHist: '🧹 Clear Saved History',
      readerSearchPh: 'Find in document...', searchBtn: 'Find',
      scanStudioTitle: 'MICAH CamScanner',
      scanEmptyP: 'No scanned pages yet', scanEmptyS: 'Use Camera or Gallery above to add pages',
      btnCreatePdf: '📄 Create PDF',
      scanPickTitle: '📷 Scan to PDF', scanPickSub: 'Choose photo source, edit pages, and create PDF',
      pickCam: 'Camera', pickGal: 'Gallery',
      close: 'Close', cancel: 'Cancel',
      saveAsTitle: '📝 Save As', saveAsSub: 'Enter file name and choose format',
      signTitle: '✍️ Draw Your Signature', signSub: 'Sign with your finger inside the white box below',
      btnClear: 'Clear', splitTitle: '✂️ Split PDF Pages', btnSplitGo: '✂️ Split & Save',
      navHome: 'Home', navCreate: 'Create', navTools: 'Tools', navSettings: 'Settings',
      msgSaved: 'Saved: ', msgOpening: 'Opening file...', msgProcessing: 'Processing...',
      msgNoMatch: '0/0', msgCleared: 'History cleared', msgBackExit: 'Press Back again to exit'
    },
    am: {
      heroTitle: 'ሁሉንም ሰነዶች በአንድ ቦታ',
      heroDesc: 'PDF, Word, Excel, PowerPoint እና TXT ያለ ኢንተርኔት ያንብቡ፣ ይፍጠሩ፣ ስካን ያድርጉና ይቀይሩ።',
      homeOpenBtn: '📂 ከስልክ ፋይል ክፈት',
      searchPh: 'በሂስትሪ የተቀመጡ ፋይሎችን ፈልግ...',
      filterAll: 'ሁሉም',
      secHistory: 'የቅርብ ጊዜ ሂስትሪ (Offline የተቀመጡ)',
      emptyTitle: 'እስካሁን ሂስትሪ ውስጥ ፋይል የለም',
      emptySub: 'የከፈቷቸው፣ የሰሯቸውና ስካን ያደረጓቸው ፋይሎች እዚህ ይቀመጣሉ።',
      createPickTitle: 'አዲስ ፍጠር',
      blankFullSub: 'Home • Insert • Page Layout • Reference • Review',
      wordTitlePh: 'የሰነዱ ስም...',
      excelTitlePh: 'የExcel ስም...',
      excelFormulaPh: 'ዋጋ ወይም ፎርሙላ (ምሳሌ: =SUM(B2:B5))',
      pptTitlePh: 'የPresentation ስም...',
      pptSlideTitlePh: 'የስላይዱ ርዕስ...',
      pptSlideBodyPh: 'የስላይዱ ነጥቦች (በየመስመሩ)...',
      rHome: 'Home', rInsert: 'Insert', rLayout: 'Page Layout', rRef: 'Reference', rReview: 'Review',
      actSave: '💾 አስቀምጥ', actSaveAs: '📝 በስም አስቀምጥ', actExport: '📤 Export', actShare: '↗ አጋራ',
      secTools: 'ፋይል መቀየሪያ እና PDF መሳሪያዎች (100% Offline)',
      tPdfWord: 'PDF ወደ Word', tPdfWordD: 'PDFን ወደሚስተካከል .docx ይቀይራል',
      tWordPdf: 'Word ወደ PDF', tWordPdfD: 'ቀጥታ .docx ወደ .pdf መቀየሪያ',
      tPptPdf: 'PPT ወደ PDF', tPptPdfD: 'PowerPoint ስላይዶችን ወደ .pdf ይቀይራል',
      tImgPdf: 'ስካን / ፎቶ ወደ PDF', tImgPdfD: 'ከካሜራ ወይም ጋለሪ ኤዲት አድርጎ PDF',
      tMerge: 'PDF አገናኝ', tMergeD: '2 እና ከዚያ በላይ PDFዎችን ያገናኛል',
      tSplit: 'PDF ቁረጥ', tSplitD: 'የመረጡትን ገጾች ብቻ ያወጣል',
      tSign: 'ፊርማ (E-Sign)', tSignD: 'በጣት ፈርሞ PNG ወይም Word ላይ ማስገባት',
      aboutDesc: 'ሁሉንም የሰነድ አይነቶች የሚያነብ፣ Word / Excel / Slides የሚፈጥር፣ ስካን የሚያደርግና PDF ↔ DOC / PPT የሚቀይር አፕ።',
      setLang: 'የአፑ ቋንቋ', setLangSub: 'ዋና: English • ሁለተኛ: አማርኛ',
      setPaper: 'የወረቀት ገጽታ (Paper Mode)', setPaperSub: 'ለንባብና ለጽሁፍ ነጭ ወረቀት መጠቀም',
      setSaveLoc: 'የፋይል ማስቀመጫ ቦታ', setDevice: 'የመሳሪያ መረጃ',
      btnClearHist: '🧹 የተቀመጠ ሂስትሪ አጽዳ',
      readerSearchPh: 'በሰነዱ ውስጥ ቃል ፈልግ...', searchBtn: 'ፈልግ',
      scanStudioTitle: 'MICAH CamScanner',
      scanEmptyP: 'እስካሁን ስካን የተደረገ ገጽ የለም', scanEmptyS: 'ከላይ ካሜራ ወይም ጋለሪ በመጫን ፎቶ ያስገቡ',
      btnCreatePdf: '📄 PDF ፍጠር',
      scanPickTitle: '📷 ወደ PDF ስካን አድርግ', scanPickSub: 'ካሜራ ወይም ጋለሪ ይምረጡ፣ ፎቶውን ኤዲት አድርገው PDF ይፍጠሩ',
      pickCam: 'ካሜራ (Camera)', pickGal: 'ጋለሪ (Gallery)',
      close: 'ዝጋ', cancel: 'ሰርዝ',
      saveAsTitle: '📝 በአዲስ ስም አስቀምጥ', saveAsSub: 'የፋይል ስም ያስገቡ እና ፎርማት ይምረጡ',
      signTitle: '✍️ ፊርማዎን ይፈርሙ', signSub: 'ከታች ባለው ነጭ ቦታ ላይ በጣትዎ ይፈርሙ',
      btnClear: 'አጥፋ', splitTitle: '✂️ PDF ገጾች መቁረጫ', btnSplitGo: '✂️ ቁረጥና አስቀምጥ',
      navHome: 'መነሻ', navCreate: 'ፍጠር', navTools: 'መሳሪያዎች', navSettings: 'ቅንብሮች',
      msgSaved: 'ተቀምጧል: ', msgOpening: 'ፋይሉን በመክፈት ላይ...', msgProcessing: 'በማዘጋጀት ላይ...',
      msgNoMatch: '0/0', msgCleared: 'ሂስትሪ ጸድቷል', msgBackExit: 'ለመውጣት እንደገና Back ይጫኑ'
    }
  };

  const App = (window.MicahApp = {
    lang: 'en',
    activeTab: 'home',
    activeEditor: 'hub',
    currentFilter: 'all',
    historyItems: [],
    settings: { paperDefault: true },
    readerState: {
      open: false, type: '', name: '', bytes: null, html: '', text: '',
      sheets: null, activeSheetName: '', slides: null, pdfDoc: null,
      pdfPageItems: [], pdfScale: 1.25, darkMode: false,
      searchHits: [], searchIdx: -1
    },
    saveAsHandler: null,
    findReplaceHandler: null,
    lastBackPress: 0
  });

  App.$ = (id) => document.getElementById(id);
  App.t = (key) => (I18N[App.lang] && I18N[App.lang][key]) || I18N.en[key] || key;
  App.escapeHtml = (s) => String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  App.applyLanguage = (code) => {
    App.lang = code === 'am' ? 'am' : 'en';
    try { localStorage.setItem(LANG_KEY, App.lang); } catch (e) {}
    document.documentElement.lang = App.lang;
    document.querySelectorAll('[data-i18n]').forEach((el) => { el.textContent = App.t(el.getAttribute('data-i18n')); });
    document.querySelectorAll('[data-i18n-ph]').forEach((el) => { el.placeholder = App.t(el.getAttribute('data-i18n-ph')); });
    if (App.$('btnLangToggle')) App.$('btnLangToggle').textContent = App.lang === 'en' ? 'EN' : 'አማ';
    if (App.$('settingLangSelect')) App.$('settingLangSelect').value = App.lang;
  };

  App.showLoading = (msg) => { App.$('loadingText').textContent = msg \vert{}\vert{} App.t('msgProcessing'); App.$('loadingOverlay').classList.remove('hidden'); };
  App.hideLoading = () => App.$('loadingOverlay').classList.add('hidden');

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
    for (let i = 0; i < u8.length; i += 0x8000) bin += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000));
    return btoa(bin);
  };

  App.base64ToUint8 = (b64) => {
    const bin = atob(b64), u8 = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    return u8;
  };

  App.getExt = (name) => { const m = String(name || '').toLowerCase().match(/\.([a-z0-9]+)$/); return m ? m[1] : 'txt'; };
  App.formatBytes = (b) => (!b || b < 1024) ? (b || 0) + ' B' : b < 1048576 ? (b / 1024).toFixed(1) + ' KB' : (b / 1048576).toFixed(2) + ' MB';
  /* -------- IndexedDB Real Offline File History -------- */
  let dbPromise = null;
  function getHistoryDB() {
    if (dbPromise) return dbPromise;
    dbPromise = new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = (e) => {
        const db = e.target.result;
        if (!db.objectStoreNames.contains(DB_STORE)) db.createObjectStore(DB_STORE, { keyPath: 'id' });
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
    return dbPromise;
  }

  App.saveToHistory = async (name, bytes, source) => {
    try {
      const db = await getHistoryDB();
      const id = String(name || 'document').toLowerCase();
      const existing = App.historyItems.find((x) => x.id === id);
      const canStore = bytes && bytes.byteLength <= 18 * 1024 * 1024;
      const record = {
        id, name: name || 'Document', type: App.getExt(name),
        size: bytes ? bytes.byteLength : 0, source: source || 'Opened',
        date: new Date().toLocaleDateString(), ts: Date.now(),
        fav: existing ? !!existing.fav : false,
        buffer: canStore ? bytes.slice().buffer : null
      };
      await new Promise((res, rej) => {
        const tx = db.transaction(DB_STORE, 'readwrite');
        tx.objectStore(DB_STORE).put(record);
        tx.oncomplete = res; tx.onerror = () => rej(tx.error);
      });
      await App.loadHistory();
    } catch (e) {}
  };

  App.loadHistory = async () => {
    try {
      const db = await getHistoryDB();
      const all = await new Promise((res, rej) => {
        const tx = db.transaction(DB_STORE, 'readonly');
        const r = tx.objectStore(DB_STORE).getAll();
        r.onsuccess = () => res(r.result || []); r.onerror = () => rej(r.error);
      });
      all.sort((a, b) => (b.ts || 0) - (a.ts || 0));
      App.historyItems = all.slice(0, 35);
    } catch (e) { App.historyItems = []; }
    App.renderRecent();
  };

  App.toggleHistoryFav = async (id) => {
    try {
      const db = await getHistoryDB();
      const item = App.historyItems.find((x) => x.id === id);
      if (!item) return;
      item.fav = !item.fav;
      await new Promise((res) => { const tx = db.transaction(DB_STORE, 'readwrite'); tx.objectStore(DB_STORE).put(item); tx.oncomplete = res; });
      App.renderRecent();
    } catch (e) {}
  };

  App.deleteHistoryItem = async (id) => {
    try {
      const db = await getHistoryDB();
      await new Promise((res) => { const tx = db.transaction(DB_STORE, 'readwrite'); tx.objectStore(DB_STORE).delete(id); tx.oncomplete = res; });
      await App.loadHistory();
    } catch (e) {}
  };

  App.clearAllHistory = async () => {
    try {
      const db = await getHistoryDB();
      await new Promise((res) => { const tx = db.transaction(DB_STORE, 'readwrite'); tx.objectStore(DB_STORE).clear(); tx.oncomplete = res; });
      App.historyItems = []; App.renderRecent(); App.toast(App.t('msgCleared'));
    } catch (e) {}
  };

  /* -------- Save, Share, Print & Modals -------- */
  App.saveBinaryFile = (fileName, mimeType, u8Bytes) => {
    const b64 = App.uint8ToBase64(u8Bytes);
    App.saveToHistory(fileName, u8Bytes, 'Saved');
    if (window.AndroidBridge && AndroidBridge.saveFile) {
      try {
        const res = JSON.parse(AndroidBridge.saveFile(fileName, mimeType, b64));
        if (res.ok) { App.toast('✅ ' + App.t('msgSaved') + res.path); return res; }
        App.toast('❌ ' + (res.error || 'Save failed')); return res;
      } catch (e) { App.toast('❌ ' + e.message); return { ok: false, error: e.message }; }
    }
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([u8Bytes], { type: mimeType }));
    a.download = fileName; a.click();
    App.toast('✅ ' + App.t('msgSaved') + fileName);
    return { ok: true, fileName, path: fileName };
  };

  App.shareBinaryFile = (fileName, mimeType, u8Bytes) => {
    const b64 = App.uint8ToBase64(u8Bytes);
    if (window.AndroidBridge && AndroidBridge.shareFile) AndroidBridge.shareFile(fileName, mimeType, b64);
    else App.saveBinaryFile(fileName, mimeType, u8Bytes);
  };

  App.printHtmlToPdf = (title, bodyHtml) => {
    const fullHtml = `<!DOCTYPE html><html><head><meta charset="UTF-8"/><style>
      @font-face{font-family:'NotoEthiopic';src:url('https://appassets.androidplatform.net/assets/libs/NotoSansEthiopic.ttf') format('truetype');}
      body{font-family:'NotoEthiopic',sans-serif;color:#111827;background:#fff;padding:24px;line-height:1.6;font-size:14px;}
      h1,h2,h3{color:#06142B;margin:10px 0 6px;} table{width:100%;border-collapse:collapse;margin:10px 0;}
      td,th{border:1px solid #94A3B8;padding:6px 8px;} img{max-width:100%;height:auto;}
    </style></head><body>${bodyHtml}</body></html>`;
    if (window.AndroidBridge && AndroidBridge.printHtmlToPdf) AndroidBridge.printHtmlToPdf(title || 'MICAH_Document', fullHtml);
    else { const w = window.open('', '_blank'); if (w) { w.document.write(fullHtml); w.document.close(); w.print(); } }
  };

  App.openSaveAsModal = ({ defaultName, formats, onConfirm }) => {
    App.$('saveAsNameInput').value = (defaultName || 'MICAH_Document').replace(/\.[^.]+$/, '');
    const sel = App.$('saveAsFormatSelect'); sel.innerHTML = '';
    (formats || []).forEach((f) => { const o = document.createElement('option'); o.value = f.value; o.textContent = f.label; sel.appendChild(o); });
    App.saveAsHandler = onConfirm;
    App.$('saveAsModal').classList.remove('hidden');
    setTimeout(() => App.$('saveAsNameInput').focus(), 80);
  };

  App.openExportModal = (title, options) => {
    App.$('exportModalTitle').textContent = title || 'Options';
    const grid = App.$('exportOptionsGrid'); grid.innerHTML = '';
    (options || []).forEach((opt) => {
      const btn = document.createElement('button');
      btn.className = 'sheet-item';
      btn.innerHTML = `<span class="q-badge ${opt.badgeCls || 'badge-word'}">${opt.icon || '📄'}</span> <span>${App.escapeHtml(opt.label)}</span>`;
      btn.addEventListener('click', () => { App.$('exportModal').classList.add('hidden'); if (opt.onClick) opt.onClick(); });
      grid.appendChild(btn);
    });
    App.$('exportModal').classList.remove('hidden');
  };

  App.openFindReplaceModal = (onConfirm) => {
    App.$('frFindInput').value = '';
    App.$('frReplaceInput').value = '';
    App.findReplaceHandler = onConfirm;
    App.$('findReplaceModal').classList.remove('hidden');
    setTimeout(() => App.$('frFindInput').focus(), 80);
  };

  /* -------- Navigation & Create Hub -------- */
  App.switchTab = (tabName) => {
    App.activeTab = tabName;
    document.querySelectorAll('.tab-view').forEach((s) => s.classList.remove('active'));
    document.querySelectorAll('.nav-item').forEach((b) => b.classList.remove('active'));
    const target = App.$('tab-' + tabName);
    if (target) target.classList.add('active');
    const navBtn = document.querySelector(`.nav-item[data-tab="${tabName}"]`);
    if (navBtn) navBtn.classList.add('active');
    App.$('fabCreate').classList.toggle('hidden', tabName !== 'home');
    if (tabName === 'create' && App.activeEditor === 'hub') App.showCreateHub();
  };

  App.showCreateHub = () => {
    App.activeEditor = 'hub';
    App.$('createHubView').classList.remove('hidden');
    document.querySelectorAll('.editor-panel').forEach((p) => p.classList.remove('active'));
  };

  App.switchEditor = (edName) => {
    App.activeEditor = edName;
    App.switchTab('create');
    App.$('createHubView').classList.add('hidden');
    document.querySelectorAll('.editor-panel').forEach((p) => p.classList.remove('active'));
    const panel = App.$('editor-' + edName);
    if (panel) panel.classList.add('active');
  };

  App.badgeForType = (ext) => {
    if (ext === 'pdf') return { cls: 'badge-pdf', lbl: 'PDF' };
    if (ext === 'docx' || ext === 'doc') return { cls: 'badge-word', lbl: 'W' };
    if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') return { cls: 'badge-excel', lbl: 'X' };
    if (ext === 'pptx' || ext === 'ppt') return { cls: 'badge-ppt', lbl: 'P' };
    return { cls: 'badge-txt', lbl: 'T' };
  };

  App.renderRecent = () => {
    const list = App.$('recentList'), empty = App.$('recentEmpty');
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
      row.addEventListener('click', (e) => {
        const ab = e.target.closest('[data-act]');
        if (ab) {
          e.stopPropagation();
          if (ab.dataset.act === 'fav') App.toggleHistoryFav(f.id);
          else App.deleteHistoryItem(f.id);
          return;
        }
        if (f.buffer) App.openFileFromArrayBuffer(f.name, f.buffer, true);
        else { App.toast('Select file from Downloads/MICAH Office'); App.$('inputOpenAny').click(); }
      });
      list.appendChild(row);
    });
  };
  /* -------- Clean Reader & Pixel-Accurate Search Highlighting -------- */
  App.openFileFromArrayBuffer = async (name, arrayBuffer, fromHistory) => {
    const ext = App.getExt(name);
    const bytes = new Uint8Array(arrayBuffer);
    if (!fromHistory) App.saveToHistory(name, bytes, 'Opened');

    const rs = App.readerState;
    rs.open = true; rs.type = ext; rs.name = name; rs.bytes = bytes;
    rs.html = ''; rs.text = ''; rs.sheets = null; rs.activeSheetName = '';
    rs.slides = null; rs.pdfDoc = null; rs.pdfPageItems = []; rs.pdfScale = 1.25;
    rs.darkMode = !App.settings.paperDefault;
    rs.searchHits = []; rs.searchIdx = -1;

    App.$('readerFileName').textContent = name;
    App.$('readerFileBadge').textContent = ext.toUpperCase();
    App.$('readerContent').classList.toggle('dark-reader', rs.darkMode);
    App.$('readerSearchBar').classList.add('hidden');
    App.$('readerSearchInput').value = '';
    App.$('readerSearchResult').textContent = '';

    App.$('readerModal').classList.remove('hidden');
    App.showLoading(App.t('msgOpening'));

    try {
      if (ext === 'pdf') await App.renderPdfReader(bytes);
      else if (ext === 'docx') await App.renderDocxReader(arrayBuffer);
      else if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') await App.renderExcelReader(arrayBuffer);
      else if (ext === 'pptx') await App.renderPptxReader(arrayBuffer);
      else if (['png', 'jpg', 'jpeg', 'webp', 'gif'].includes(ext)) {
        const b64 = App.uint8ToBase64(bytes);
        App.$('readerContent').innerHTML = `<div style="text-align:center;"><img src="data:image/${ext === 'jpg' ? 'jpeg' : ext};base64,${b64}" style="max-width:100%;border-radius:12px;"/></div>`;
      } else {
        const text = new TextDecoder('utf-8').decode(bytes);
        rs.text = text;
        App.$('readerContent').innerHTML = `<div class="reader-paper"><pre style="white-space:pre-wrap;font-family:inherit;">${App.escapeHtml(text)}</pre></div>`;
      }
    } catch (err) {
      App.$('readerContent').innerHTML = `<div class="reader-paper"><h3>Unable to read file</h3><p>${App.escapeHtml(err.message || err)}</p></div>`;
    } finally { App.hideLoading(); }
  };

  window.onNativeFileOpened = (payload) => {
    try {
      if (!payload || !payload.base64) return;
      App.openFileFromArrayBuffer(payload.name || 'Document', App.base64ToUint8(payload.base64).buffer, false);
    } catch (e) { App.toast('Open error: ' + e.message); }
  };

  App.renderPdfReader = async (bytes) => {
    if (!window.pdfjsLib) throw new Error('PDF engine not loaded');
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'libs/pdf.worker.min.js';
    App.readerState.pdfDoc = await pdfjsLib.getDocument({ data: bytes.slice() }).promise;
    App.$('readerFileBadge').textContent = `PDF • ${App.readerState.pdfDoc.numPages} pg`;
    await App.drawPdfPages();
  };

  App.drawPdfPages = async () => {
    const pdf = App.readerState.pdfDoc;
    if (!pdf) return;
    const container = App.$('readerContent');
    container.innerHTML = '';
    const maxPages = Math.min(pdf.numPages, 40);
    App.readerState.pdfPageItems = [];
    let allText = '';

    for (let p = 1; p <= maxPages; p++) {
      const page = await pdf.getPage(p);
      const viewport = page.getViewport({ scale: App.readerState.pdfScale });

      const wrap = document.createElement('div');
      wrap.className = 'pdf-page-wrap';
      wrap.dataset.page = String(p);
      wrap.innerHTML = `<div class="pdf-page-badge">Page ${p} / ${pdf.numPages}</div>`;

      const inner = document.createElement('div');
      inner.className = 'pdf-page-inner';
      const canvas = document.createElement('canvas');
      canvas.className = 'pdf-page-canvas';
      canvas.width = viewport.width;
      canvas.height = viewport.height;
      const hlLayer = document.createElement('div');
      hlLayer.className = 'pdf-hl-layer';
      hlLayer.dataset.hlPage = String(p);

      inner.append(canvas, hlLayer);
      wrap.appendChild(inner);
      container.appendChild(wrap);

      await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;

      const itemsMeta = [];
      let pageStr = '';
      try {
        const tc = await page.getTextContent();
        tc.items.forEach((it) => {
          const str = String(it.str || '');
          if (!str.trim()) return;
          pageStr += str + ' ';
          const tx = pdfjsLib.Util.transform(viewport.transform, it.transform);
          const fontH = Math.hypot(tx[2], tx[3]) || Math.abs(tx[0]) || 12;
          const x = tx[4];
          const y = tx[5] - fontH * 0.85;
          const w = (it.width ? it.width * viewport.scale : fontH * str.length * 0.52);
          itemsMeta.push({
            str,
            leftPct: Math.max(0, (x / viewport.width) * 100),
            topPct: Math.max(0, (y / viewport.height) * 100),
            widthPct: Math.max(1.2, (w / viewport.width) * 100),
            heightPct: Math.max(1.2, ((fontH * 1.18) / viewport.height) * 100)
          });
        });
      } catch (e) {}
      App.readerState.pdfPageItems.push({ page: p, hlLayer, items: itemsMeta });
      allText += pageStr.trim() + '\n\n';
    }
    App.readerState.text = allText.trim();
  };

  App.renderDocxReader = async (arrayBuffer) => {
    if (!window.mammoth) throw new Error('DOCX engine not loaded');
    const result = await mammoth.convertToHtml({ arrayBuffer });
    App.readerState.html = result.value || '<p>(Empty document)</p>';
    App.readerState.text = App.readerState.html.replace(/<[^>]+>/g, ' ');
    App.$('readerContent').innerHTML = `<div class="reader-paper">${App.readerState.html}</div>`;
  };

  App.renderExcelReader = async (arrayBuffer) => {
    if (!window.XLSX) throw new Error('Excel engine not loaded');
    const wb = XLSX.read(new Uint8Array(arrayBuffer), { type: 'array' });
    App.readerState.sheets = {};
    wb.SheetNames.forEach((n) => { App.readerState.sheets[n] = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '' }); });
    const container = App.$('readerContent'); container.innerHTML = '';
    const tabBar = document.createElement('div'); tabBar.className = 'sheet-tabs';
    const tableWrap = document.createElement('div'); tableWrap.className = 'reader-table-wrap';
    const showSheet = (sheetName) => {
      tabBar.querySelectorAll('.sheet-tab-btn').forEach((b) => b.classList.toggle('active', b.dataset.sheet === sheetName));
      tableWrap.innerHTML = XLSX.utils.sheet_to_html(wb.Sheets[sheetName]);
      App.readerState.activeSheetName = sheetName;
      App.readerState.text = (App.readerState.sheets[sheetName] || []).map((r) => r.join(' ')).join('\n');
    };
    wb.SheetNames.forEach((n) => {
      const btn = document.createElement('button'); btn.className = 'sheet-tab-btn'; btn.dataset.sheet = n; btn.textContent = n;
      btn.addEventListener('click', () => showSheet(n)); tabBar.appendChild(btn);
    });
    container.append(tabBar, tableWrap);
    if (wb.SheetNames.length) showSheet(wb.SheetNames[0]);
  };

  App.renderPptxReader = async (arrayBuffer) => {
    if (!window.JSZip) throw new Error('PPTX engine not loaded');
    const zip = await JSZip.loadAsync(arrayBuffer);
    const slidePaths = Object.keys(zip.files)
      .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
      .sort((a, b) => parseInt(a.match(/\d+/)[0], 10) - parseInt(b.match(/\d+/)[0], 10));
    if (!slidePaths.length) throw new Error('No slides found');
    const slides = [], parser = new DOMParser();
    for (let i = 0; i < slidePaths.length; i++) {
      const doc = parser.parseFromString(await zip.files[slidePaths[i]].async('string'), 'application/xml');
      const paras = Array.from(doc.getElementsByTagNameNS('*', 'p'))
        .map((p) => Array.from(p.getElementsByTagNameNS('*', 't')).map((t) => t.textContent).join('').trim()).filter(Boolean);
      slides.push({ title: paras[0] || `Slide ${i + 1}`, body: paras.slice(1).join('\n'), image: null, notes: '' });
    }
    App.readerState.slides = slides;
    App.readerState.text = slides.map((s) => s.title + '\n' + s.body).join('\n\n');
    App.$('readerContent').innerHTML = slides.map((s, idx) => `
      <div class="ppt-read-slide">
        <div style="font-size:11px;color:var(--blue);font-weight:800;margin-bottom:4px;">SLIDE ${idx + 1}</div>
        <h3 style="margin-bottom:8px;">${App.escapeHtml(s.title)}</h3>
        <div style="white-space:pre-wrap;font-size:14px;line-height:1.55;">${App.escapeHtml(s.body || '(No text)')}</div>
      </div>`).join('');
  };
  /* -------- Fixed Exact-Location Scroll & Highlight Search (PDF + All Docs) -------- */
  function clearReaderHighlights() {
    const root = App.$('readerContent');
    root.querySelectorAll('mark.search-hit').forEach((m) => {
      const parent = m.parentNode;
      parent.replaceChild(document.createTextNode(m.textContent), m);
      parent.normalize();
    });
    root.querySelectorAll('.pdf-hl-layer').forEach((l) => { l.innerHTML = ''; });
    App.readerState.searchHits = [];
    App.readerState.searchIdx = -1;
  }

  function scrollReaderToEl(targetEl) {
    const container = App.$('readerContent');
    if (!container || !targetEl) return;
    const cRect = container.getBoundingClientRect();
    const eRect = targetEl.getBoundingClientRect();
    const targetTop = container.scrollTop + (eRect.top - cRect.top) - Math.round(container.clientHeight * 0.36);
    const targetLeft = container.scrollLeft + (eRect.left - cRect.left) - Math.round(container.clientWidth * 0.25);
    container.scrollTo({ top: Math.max(0, targetTop), left: Math.max(0, targetLeft), behavior: 'smooth' });
  }

  function jumpToSearchHit(index) {
    const rs = App.readerState;
    if (!rs.searchHits.length) return;
    rs.searchIdx = (index + rs.searchHits.length) % rs.searchHits.length;
    rs.searchHits.forEach((h) => h.el.classList.remove('active-hit'));
    const cur = rs.searchHits[rs.searchIdx];
    cur.el.classList.add('active-hit');
    scrollReaderToEl(cur.el);
    App.$('readerSearchResult').textContent = cur.page
      ? `${rs.searchIdx + 1}/${rs.searchHits.length} (P${cur.page})`
      : `${rs.searchIdx + 1}/${rs.searchHits.length}`;
  }

  function runReaderSearch() {
    clearReaderHighlights();
    const q = (App.$('readerSearchInput').value || '').trim();
    if (!q) { App.$('readerSearchResult').textContent = ''; return; }
    const rs = App.readerState;
    const ql = q.toLowerCase();

    if (rs.type === 'pdf') {
      const hits = [];
      rs.pdfPageItems.forEach((pg) => {
        pg.items.forEach((it) => {
          const low = it.str.toLowerCase();
          let pos = 0, idx;
          while ((idx = low.indexOf(ql, pos)) !== -1) {
            const len = Math.max(1, it.str.length);
            const subLeft = it.leftPct + (idx / len) * it.widthPct;
            const subW = Math.max(1.8, (q.length / len) * it.widthPct);
            const box = document.createElement('div');
            box.className = 'pdf-hl-box';
            box.style.left = subLeft + '%';
            box.style.top = it.topPct + '%';
            box.style.width = Math.min(100 - subLeft, subW) + '%';
            box.style.height = it.heightPct + '%';
            pg.hlLayer.appendChild(box);
            hits.push({ el: box, page: pg.page });
            pos = idx + q.length;
          }
        });
      });
      if (!hits.length) { App.$('readerSearchResult').textContent = App.t('msgNoMatch'); App.toast('No match found'); return; }
      rs.searchHits = hits;
      jumpToSearchHit(0);
      return;
    }

    const root = App.$('readerContent');
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
    const nodes = [];
    let n;
    while ((n = walker.nextNode())) {
      if (n.nodeValue && n.nodeValue.toLowerCase().includes(ql)) nodes.push(n);
    }

    const hits = [];
    nodes.forEach((textNode) => {
      const text = textNode.nodeValue, lower = text.toLowerCase();
      const frag = document.createDocumentFragment();
      let pos = 0, idx;
      while ((idx = lower.indexOf(ql, pos)) !== -1) {
        if (idx > pos) frag.appendChild(document.createTextNode(text.slice(pos, idx)));
        const mark = document.createElement('mark');
        mark.className = 'search-hit';
        mark.textContent = text.slice(idx, idx + q.length);
        frag.appendChild(mark);
        hits.push({ el: mark, page: 0 });
        pos = idx + q.length;
      }
      if (pos < text.length) frag.appendChild(document.createTextNode(text.slice(pos)));
      textNode.parentNode.replaceChild(frag, textNode);
    });

    if (!hits.length) { App.$('readerSearchResult').textContent = App.t('msgNoMatch'); App.toast('No match found'); return; }
    rs.searchHits = hits;
    jumpToSearchHit(0);
  }

  /* -------- Reader ⋮ Menu (All Reader Options Together) -------- */
  function openReaderMenu() {
    const rs = App.readerState;
    const opts = [
      {
        label: 'Search in File', icon: '🔍', badgeCls: 'badge-word',
        onClick: () => { App.$('readerSearchBar').classList.remove('hidden'); setTimeout(() => App.$('readerSearchInput').focus(), 60); }
      },
      {
        label: 'Edit Document', icon: '✏️', badgeCls: 'badge-excel',
        onClick: () => { if (App.onReaderEdit) App.onReaderEdit(); }
      },
      {
        label: 'Save Copy', icon: '💾', badgeCls: 'badge-excel',
        onClick: () => { if (App.onReaderSaveCopy) App.onReaderSaveCopy(); }
      },
      {
        label: 'Save As...', icon: '📝', badgeCls: 'badge-word',
        onClick: () => { if (App.onReaderSaveAs) App.onReaderSaveAs(); }
      },
      {
        label: 'Share File', icon: '↗', badgeCls: 'badge-ppt',
        onClick: () => { if (App.onReaderShare) App.onReaderShare(); }
      },
      {
        label: rs.darkMode ? 'Light Paper Mode' : 'Dark Read Mode', icon: '🌗', badgeCls: 'badge-txt',
        onClick: () => { rs.darkMode = !rs.darkMode; App.$('readerContent').classList.toggle('dark-reader', rs.darkMode); }
      },
      {
        label: 'Print', icon: '🖨️', badgeCls: 'badge-txt',
        onClick: () => App.printHtmlToPdf(rs.name, rs.html || `<pre style="white-space:pre-wrap;">${App.escapeHtml(rs.text)}</pre>`)
      }
    ];

    if (rs.type === 'pdf') {
      opts.splice(2, 0,
        { label: 'Convert to Word', icon: 'W', badgeCls: 'badge-word', onClick: () => App.onReaderConvert && App.onReaderConvert() },
        { label: 'Zoom In (+)', icon: '➕', badgeCls: 'badge-pdf', onClick: async () => { rs.pdfScale = Math.min(2.4, rs.pdfScale + 0.25); App.showLoading('Zooming...'); await App.drawPdfPages(); App.hideLoading(); } },
        { label: 'Zoom Out (−)', icon: '➖', badgeCls: 'badge-pdf', onClick: async () => { rs.pdfScale = Math.max(0.75, rs.pdfScale - 0.25); App.showLoading('Zooming...'); await App.drawPdfPages(); App.hideLoading(); } }
      );
    } else if (rs.type === 'docx' || rs.type === 'pptx') {
      opts.splice(2, 0,
        { label: 'Export to PDF', icon: 'PDF', badgeCls: 'badge-pdf', onClick: () => App.onReaderConvert && App.onReaderConvert() }
      );
    }
    App.openExportModal('⋮ ' + rs.name, opts);
  }

  /* -------- Core Initialization -------- */
  document.addEventListener('DOMContentLoaded', () => {
    setTimeout(() => App.$('splashScreen').classList.add('fade-out'), 800);
    try { App.applyLanguage(localStorage.getItem(LANG_KEY) || 'en'); } catch (e) { App.applyLanguage('en'); }
    try { const rs = localStorage.getItem(SETTINGS_KEY); if (rs) App.settings = Object.assign({ paperDefault: true }, JSON.parse(rs)); } catch (e) {}

    App.$('settingPaperDefault').checked = !!App.settings.paperDefault;
    App.$('wordCanvas').classList.toggle('paper-mode', !!App.settings.paperDefault);
    App.$('wordCanvas').classList.toggle('dark-mode', !App.settings.paperDefault);
    App.loadHistory();

    if (window.AndroidBridge && AndroidBridge.getAppInfo) {
      try { const info = JSON.parse(AndroidBridge.getAppInfo()); App.$('deviceInfoText').textContent = `${info.device} • Android API ${info.sdk}`; } catch (e) {}
    }

    // Language Switches
    App.$('btnLangToggle').addEventListener('click', () => {
      const next = App.lang === 'en' ? 'am' : 'en';
      App.applyLanguage(next); App.toast(next === 'en' ? 'Language: English' : 'ቋንቋ: አማርኛ');
    });
    App.$('settingLangSelect').addEventListener('change', (e) => {
      App.applyLanguage(e.target.value); App.toast(e.target.value === 'en' ? 'Language: English' : 'ቋንቋ: አማርኛ');
    });

    // Bottom Nav, FAB & Back-to-Hub
    document.querySelectorAll('.nav-item').forEach((b) => b.addEventListener('click', () => App.switchTab(b.dataset.tab)));
    App.$('fabCreate').addEventListener('click', () => { App.showCreateHub(); App.switchTab('create'); });
    document.querySelectorAll('[data-back-hub]').forEach((b) => b.addEventListener('click', () => App.showCreateHub()));

    // 5-Ribbon Tab Switcher (Word, Excel, Slides)
    document.querySelectorAll('.ribbon-tabs').forEach((bar) => {
      const grp = bar.dataset.ribbonGroup;
      const body = document.querySelector(`.ribbon-body[data-ribbon-body="${grp}"]`);
      bar.querySelectorAll('.r-tab').forEach((tab) => {
        tab.addEventListener('click', () => {
          bar.querySelectorAll('.r-tab').forEach((t) => t.classList.remove('active'));
          tab.classList.add('active');
          if (body) {
            body.querySelectorAll('.ribbon-pane').forEach((p) => p.classList.remove('active'));
            const pane = App.$(tab.dataset.rtab);
            if (pane) pane.classList.add('active');
          }
        });
      });
    });

    // Home Actions
    const triggerOpen = () => { App.$('inputOpenAny').value = ''; App.$('inputOpenAny').click(); };
    App.$('btnQuickOpen').addEventListener('click', triggerOpen);
    App.$('homeOpenBtn').addEventListener('click', triggerOpen);
    App.$('homeSearch').addEventListener('input', App.renderRecent);
    document.querySelectorAll('.filter-chip').forEach((chip) => chip.addEventListener('click', () => {
      document.querySelectorAll('.filter-chip').forEach((c) => c.classList.remove('active'));
      chip.classList.add('active'); App.currentFilter = chip.dataset.filter; App.renderRecent();
    }));
    App.$('inputOpenAny').addEventListener('change', async (e) => {
      const f = e.target.files && e.target.files[0]; if (!f) return;
      App.openFileFromArrayBuffer(f.name, await f.arrayBuffer(), false);
    });

    // Shared Modal Controls
    App.$('btnSaveAsCancel').addEventListener('click', () => App.$('saveAsModal').classList.add('hidden'));
    App.$('btnSaveAsConfirm').addEventListener('click', () => {
      const name = (App.$('saveAsNameInput').value || 'MICAH_Document').trim();
      const fmt = App.$('saveAsFormatSelect').value;
      App.$('saveAsModal').classList.add('hidden');
      if (App.saveAsHandler) App.saveAsHandler(name, fmt);
    });
    App.$('btnExportClose').addEventListener('click', () => App.$('exportModal').classList.add('hidden'));
    App.$('btnFrCancel').addEventListener('click', () => App.$('findReplaceModal').classList.add('hidden'));
    App.$('btnFrConfirm').addEventListener('click', () => {
      const find = App.$('frFindInput').value, rep = App.$('frReplaceInput').value;
      App.$('findReplaceModal').classList.add('hidden');
      if (App.findReplaceHandler && find) App.findReplaceHandler(find, rep);
    });

    // Reader Header & Search Controls
    App.$('btnReaderClose').addEventListener('click', () => { App.readerState.open = false; App.$('readerModal').classList.add('hidden'); });
    App.$('btnReaderMenu').addEventListener('click', openReaderMenu);
    App.$('btnReaderSearchGo').addEventListener('click', runReaderSearch);
    App.$('readerSearchInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') runReaderSearch(); });
    App.$('btnSearchNext').addEventListener('click', () => jumpToSearchHit(App.readerState.searchIdx + 1));
    App.$('btnSearchPrev').addEventListener('click', () => jumpToSearchHit(App.readerState.searchIdx - 1));
    App.$('btnSearchClose').addEventListener('click', () => { clearReaderHighlights(); App.$('readerSearchBar').classList.add('hidden'); App.$('readerSearchResult').textContent = ''; });

    // Settings
    App.$('settingPaperDefault').addEventListener('change', (e) => {
      App.settings.paperDefault = e.target.checked;
      try { localStorage.setItem(SETTINGS_KEY, JSON.stringify(App.settings)); } catch (err) {}
      App.$('wordCanvas').classList.toggle('paper-mode', !!App.settings.paperDefault);
      App.$('wordCanvas').classList.toggle('dark-mode', !App.settings.paperDefault);
    });
    App.$('btnClearRecent').addEventListener('click', App.clearAllHistory);
    App.$('btnTelegramLink').addEventListener('click', () => { if (window.AndroidBridge && AndroidBridge.openExternalUrl) AndroidBridge.openExternalUrl('https://t.me/micah_t'); });
  });

  window.handleAndroidBack = () => {
    const modals = ['findReplaceModal', 'saveAsModal', 'exportModal', 'scanChoiceModal', 'slideshowModal', 'signModal', 'splitModal', 'scanStudioModal'];
    for (let i = 0; i < modals.length; i++) {
      if (!App.$(modals[i]).classList.contains('hidden')) { App.$(modals[i]).classList.add('hidden'); return; }
    }
    if (App.readerState.open) { App.readerState.open = false; App.$('readerModal').classList.add('hidden'); return; }
    if (App.activeTab === 'create' && App.activeEditor !== 'hub') { App.showCreateHub(); return; }
    if (App.activeTab !== 'home') { App.switchTab('home'); return; }
    const now = Date.now();
    if (now - App.lastBackPress < 2000) { if (window.AndroidBridge && AndroidBridge.exitApp) AndroidBridge.exitApp(); }
    else { App.lastBackPress = now; App.toast(App.t('msgBackExit')); }
  };
})();
