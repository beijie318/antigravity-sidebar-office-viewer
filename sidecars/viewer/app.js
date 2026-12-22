(() => {
  const $ = (id) => document.getElementById(id);

  if (window.pdfjsLib) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc = '/vendor/pdf.worker.min.js';
  }

  function syncTheme() {
    const probe = document.createElement('span');
    probe.style.cssText = 'position:absolute;visibility:hidden;color:var(--background, #f6f7f9)';
    document.documentElement.appendChild(probe);
    const c = getComputedStyle(probe).color;
    probe.remove();
    const nums = (c.match(/[\d.]+/g) || []).map(Number);
    if (nums.length >= 3) {
      const scale = c.startsWith('color(') ? 1 : 255;
      const [r, g, b] = nums.slice(0, 3).map((v) => v / scale);
      const lum = 0.2126 * r + 0.7152 * g + 0.0722 * b;
      document.documentElement.dataset.theme = lum < 0.5 ? 'dark' : 'light';
    }
  }
  syncTheme();
  new MutationObserver(syncTheme).observe(document.documentElement, {
    attributes: true,
    attributeFilter: ['style', 'class'],
  });

  // 缓存每个已打开标签页的独立阅读状态与已渲染 DOM（上限 6 个 DOM 缓存，秒切零重绘）
  const MAX_DOM_CACHE = 6;
  const tabCache = new Map(); // docId -> { renderKey, domNode, naturalPageWidth, scrollTop, zoomMode, zoomScale, workbook, activeSheet, lastUsed }

  const state = {
    etag: '',
    activeDocId: '',
    tabs: [],
    currentFile: '',
    ext: '',
    mtimeMs: 0,
    size: 0,
    viewMode: 'native',
    hasCachedPdf: false,
    canConvertPdf: false,
    isLegacyOnly: false,
    isTempDrop: false,
    renderKey: '',
    renderGen: 0,
    activePdfTask: null,
    pollInFlight: false,
    zoomMode: 'fit',
    zoomScale: 1.0,
    naturalPageWidth: 794,
    workbook: null,
    activeSheet: '',
    pptxLoaded: false,
    toastTimer: 0,
    lastHandledSearchSig: '',
  };

  function extractDocIdFromText(str) {
    if (typeof str !== 'string' || !str) return '';
    const m = str.match(/(?:[?&#]|^)doc=([0-9a-f]{10})(?:&|$|#)/i);
    return m ? m[1].toLowerCase() : '';
  }

  async function jumpToDocId(docId) {
    const cleanId = String(docId || '').trim().toLowerCase();
    if (!/^[0-9a-f]{10}$/.test(cleanId)) return;
    if (cleanId === state.activeDocId && state.currentFile) return;
    saveCurrentTabViewState();
    try {
      const res = await apiPostJson('/api/tab-activate', { docId: cleanId });
      if (res?.ok) {
        state.etag = '';
        await pollStatus(false);
      }
    } catch {}
  }

  async function checkUrlDocNavigation() {
    if (typeof window.__OV_INITIAL_DOC__ === 'string' && window.__OV_INITIAL_DOC__) {
      const initId = window.__OV_INITIAL_DOC__;
      window.__OV_INITIAL_DOC__ = '';
      await jumpToDocId(initId);
    }

    const sidecarSearch = typeof window.__ANTIGRAVITY_SIDECAR_SEARCH__ === 'string'
      ? window.__ANTIGRAVITY_SIDECAR_SEARCH__
      : '';
    const locSearch = location.search || '';
    const locHash = location.hash || '';
    const sig = `${sidecarSearch}|${locSearch}|${locHash}`;
    if (sig === state.lastHandledSearchSig) return;
    state.lastHandledSearchSig = sig;

    const targetId =
      extractDocIdFromText(sidecarSearch) ||
      extractDocIdFromText(locSearch) ||
      extractDocIdFromText(locHash);
    if (targetId) {
      await jumpToDocId(targetId);
    }
  }

  window.addEventListener('hashchange', () => { void checkUrlDocNavigation(); });
  window.addEventListener('popstate', () => { void checkUrlDocNavigation(); });
  window.addEventListener('message', (e) => {
    try {
      const payload = typeof e.data === 'string' ? e.data : JSON.stringify(e.data || {});
      const hitId = extractDocIdFromText(payload);
      if (hitId) void jumpToDocId(hitId);
    } catch {}
  });

  function saveCurrentTabViewState() {
    if (!state.activeDocId) return;
    const prev = tabCache.get(state.activeDocId) || {};
    tabCache.set(state.activeDocId, {
      ...prev,
      scrollTop: $('viewport').scrollTop,
      zoomMode: state.zoomMode,
      zoomScale: state.zoomScale,
      naturalPageWidth: state.naturalPageWidth,
      workbook: state.workbook,
      activeSheet: state.activeSheet,
      lastUsed: Date.now(),
    });
  }

  function pruneDomCache() {
    const withDom = [...tabCache.entries()].filter(([, v]) => Boolean(v.domNode));
    if (withDom.length <= MAX_DOM_CACHE) return;
    withDom.sort((a, b) => (a[1].lastUsed || 0) - (b[1].lastUsed || 0));
    while (withDom.length > MAX_DOM_CACHE) {
      const [evictId, entry] = withDom.shift();
      if (evictId !== state.activeDocId) {
        entry.domNode = null;
      }
    }
  }

  function apiFetch(path, init = {}) {
    const fn = window.sidecar?.fetch ? window.sidecar.fetch.bind(window.sidecar) : fetch;
    return fn(path, init);
  }

  async function apiGetJson(path, background = false) {
    const headers = background ? { 'X-Sidecar-Background-Poll': '1' } : {};
    const res = await apiFetch(path, { method: 'GET', headers });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
  }

  async function apiPostJson(path, body = {}) {
    if (typeof window.sidecar?.api === 'function') {
      try {
        return await window.sidecar.api(path, body);
      } catch {}
    }

    try {
      const res = await apiFetch(path, {
        method: 'POST',
        body: JSON.stringify(body),
      });
      if (res.ok) return await res.json();
    } catch {}

    if (!body?.base64) {
      const qs = new URLSearchParams();
      for (const [k, v] of Object.entries(body || {})) {
        if (v !== undefined && v !== null) qs.set(k, String(v));
      }
      const getRoute = `${path}-get?${qs.toString()}`;
      const resGet = await apiFetch(getRoute, { method: 'GET' });
      if (!resGet.ok) throw new Error(`HTTP ${resGet.status}`);
      return resGet.json();
    }

    throw new Error('请求本地预览服务失败');
  }

  function showToast(msg, durationMs = 2400) {
    const el = $('toast');
    el.textContent = msg;
    el.classList.remove('hidden');
    clearTimeout(state.toastTimer);
    state.toastTimer = setTimeout(() => el.classList.add('hidden'), durationMs);
  }

  function setLoading(on, text = '正在加载文档…') {
    $('loading-text').textContent = text;
    $('loading-overlay').classList.toggle('hidden', !on);
  }

  function formatSize(bytes) {
    if (!bytes) return '0 B';
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function formatTime(ms) {
    if (!ms) return '';
    const d = new Date(ms);
    const pad = (n) => String(n).padStart(2, '0');
    return `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
  }

  function dotClassForExt(ext) {
    if (ext === '.docx' || ext === '.doc') return 'dot-word';
    if (ext === '.pdf') return 'dot-pdf';
    if (ext === '.xlsx' || ext === '.xls' || ext === '.csv') return 'dot-excel';
    if (ext === '.pptx' || ext === '.ppt') return 'dot-ppt';
    return '';
  }

  function renderDocTabs(tabs) {
    const bar = $('doc-tabs');
    if (!Array.isArray(tabs) || tabs.length === 0) {
      bar.innerHTML = '';
      bar.classList.add('hidden');
      return;
    }

    bar.classList.remove('hidden');
    const frag = document.createDocumentFragment();
    for (const t of tabs) {
      const item = document.createElement('div');
      item.className = `doc-tab${t.active ? ' active' : ''}`;
      item.setAttribute('role', 'tab');
      item.setAttribute('aria-selected', String(Boolean(t.active)));
      item.dataset.docId = t.id;
      item.title = t.path;

      const dot = document.createElement('span');
      dot.className = `doc-tab-dot ${dotClassForExt(t.ext)}`;

      const label = document.createElement('span');
      label.className = 'doc-tab-label';
      label.textContent = t.label || t.name;

      const closeBtn = document.createElement('button');
      closeBtn.type = 'button';
      closeBtn.className = 'doc-tab-close';
      closeBtn.title = '关闭此文档标签页';
      closeBtn.setAttribute('aria-label', `关闭 ${t.name}`);
      closeBtn.textContent = '×';
      closeBtn.dataset.closeId = t.id;

      item.appendChild(dot);
      item.appendChild(label);
      item.appendChild(closeBtn);
      frag.appendChild(item);
    }

    bar.replaceChildren(frag);
    const activeEl = bar.querySelector('.doc-tab.active');
    if (activeEl) {
      activeEl.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }
  }

  // 支持鼠标滚轮在顶部文档标签栏横向滚动
  $('doc-tabs').addEventListener('wheel', (e) => {
    if (Math.abs(e.deltaY) > Math.abs(e.deltaX)) {
      e.preventDefault();
      $('doc-tabs').scrollLeft += e.deltaY;
    }
  }, { passive: false });

  // 点击切换或关闭标签页
  $('doc-tabs').addEventListener('click', async (e) => {
    const closeBtn = e.target.closest('[data-close-id]');
    if (closeBtn) {
      e.stopPropagation();
      const closeId = closeBtn.dataset.closeId;
      tabCache.delete(closeId);
      await apiPostJson('/api/tab-close', { docId: closeId });
      state.etag = '';
      await pollStatus(false);
      return;
    }

    const tabEl = e.target.closest('[data-doc-id]');
    if (!tabEl) return;
    const targetId = tabEl.dataset.docId;
    if (!targetId || targetId === state.activeDocId) return;

    saveCurrentTabViewState();
    await apiPostJson('/api/tab-activate', { docId: targetId });
    state.etag = '';
    await pollStatus(false);
  });

  // 支持鼠标中键点击标签页快速关闭
  $('doc-tabs').addEventListener('auxclick', async (e) => {
    if (e.button !== 1) return;
    const tabEl = e.target.closest('[data-doc-id]');
    if (!tabEl) return;
    e.preventDefault();
    const closeId = tabEl.dataset.docId;
    tabCache.delete(closeId);
    await apiPostJson('/api/tab-close', { docId: closeId });
    state.etag = '';
    await pollStatus(false);
  });

  // 全局释放 TextLayer 拖拽防跳动遮罩
  window.addEventListener('mouseup', () => {
    document.querySelectorAll('.textLayer .endOfContent.active').forEach((el) => {
      el.classList.remove('active');
    });
  });

  function updateBadgeAndButtons() {
    const badge = $('ext-badge');
    const cachePill = $('cache-pdf-pill');
    const ext = state.ext;
    badge.className = 'ext-badge';

    if (!state.currentFile) {
      badge.textContent = 'DOC';
    } else if (ext === '.docx' || ext === '.doc') {
      badge.textContent = 'WORD';
      badge.classList.add('ext-word');
    } else if (ext === '.pdf') {
      badge.textContent = 'PDF';
      badge.classList.add('ext-pdf');
    } else if (ext === '.xlsx' || ext === '.xls' || ext === '.csv') {
      badge.textContent = 'EXCEL';
      badge.classList.add('ext-excel');
    } else if (ext === '.pptx' || ext === '.ppt') {
      badge.textContent = 'PPT';
      badge.classList.add('ext-ppt');
    }

    // 当画面由非 PDF 源文档经临时缓存 PDF 生成时，在上半部分状态栏明确标示
    const isShowingTempCachePdf = Boolean(
      state.currentFile &&
      ext !== '.pdf' &&
      state.viewMode === 'pdf' &&
      state.hasCachedPdf
    );
    cachePill.classList.toggle('hidden', !isShowingTempCachePdf);

    const btnConvert = $('btn-convert-pdf');
    const btnSavePdf = $('btn-save-pdf');
    const btnOpenExt = $('btn-open-ext');

    btnOpenExt.disabled = !state.currentFile;

    // 旧版 .doc / .ppt 打开自动走临时缓存 PDF，无需手动切换按钮；现代格式保留双模切换按钮
    if (state.currentFile && state.canConvertPdf && !state.isLegacyOnly) {
      btnConvert.classList.remove('hidden');
      if (state.viewMode === 'pdf') {
        btnConvert.textContent = '切回快速视图';
        btnConvert.classList.add('active-pdf');
      } else {
        btnConvert.textContent = '转精准 PDF';
        btnConvert.classList.remove('active-pdf');
      }
    } else {
      btnConvert.classList.add('hidden');
    }

    if (isShowingTempCachePdf && !state.isTempDrop) {
      btnSavePdf.classList.remove('hidden');
    } else {
      btnSavePdf.classList.add('hidden');
    }
  }

  function populateFileDropdown(files, currentFile) {
    const sel = $('file-select');
    if (!Array.isArray(files) || files.length === 0) {
      sel.innerHTML = '<option value="">工作区暂无文档（可拖入文件）</option>';
      return;
    }

    const groups = new Map();
    for (const f of files) {
      const g = f.group || '工作区';
      if (!groups.has(g)) groups.set(g, []);
      groups.get(g).push(f);
    }

    const frag = document.createDocumentFragment();
    const placeholder = document.createElement('option');
    placeholder.value = '';
    placeholder.textContent = currentFile ? '从工作区新开 / 切换其他文档…' : '选择工作区文档以打开预览…';
    if (!currentFile) placeholder.selected = true;
    frag.appendChild(placeholder);

    for (const [groupName, items] of groups.entries()) {
      const optgroup = document.createElement('optgroup');
      optgroup.label = `📁 ${groupName}`;
      for (const item of items) {
        const opt = document.createElement('option');
        opt.value = item.path;
        opt.textContent = item.name;
        if (currentFile && item.path.toLowerCase() === currentFile.toLowerCase()) {
          opt.selected = true;
        }
        optgroup.appendChild(opt);
      }
      frag.appendChild(optgroup);
    }

    sel.innerHTML = '';
    sel.appendChild(frag);
  }

  function applyZoom() {
    const stage = $('stage');
    const viewport = $('viewport');
    const btnFit = $('btn-zoom-fit');
    if (!stage || $('stage-wrap').classList.contains('hidden')) return;

    const isExcel = (state.viewMode === 'native') && ['.xlsx', '.xls', '.csv'].includes(state.ext);
    if (isExcel) {
      stage.style.zoom = state.zoomMode === 'fit' ? '1' : String(state.zoomScale);
      btnFit.textContent = state.zoomMode === 'fit' ? '100%' : `${Math.round(state.zoomScale * 100)}%`;
      btnFit.classList.toggle('active', state.zoomMode === 'fit');
      return;
    }

    let scale = state.zoomScale;
    if (state.zoomMode === 'fit') {
      const avail = Math.max(260, viewport.clientWidth - 28);
      const baseW = Math.max(320, state.naturalPageWidth || 794);
      scale = Math.min(1.25, avail / baseW);
      btnFit.textContent = '适应页宽';
      btnFit.classList.add('active');
    } else {
      btnFit.textContent = `${Math.round(scale * 100)}%`;
      btnFit.classList.remove('active');
    }
    stage.style.zoom = String(Number(scale.toFixed(3)));
  }

  new ResizeObserver(() => {
    if (state.zoomMode === 'fit') applyZoom();
  }).observe($('viewport'));

  function showViewSection(which) {
    $('empty-state').classList.toggle('hidden', which !== 'empty');
    $('notice-card').classList.toggle('hidden', which !== 'notice');
    $('stage-wrap').classList.toggle('hidden', which !== 'stage');
    if (which !== 'stage') {
      $('sheet-tabs').classList.add('hidden');
    }
  }

  async function ensurePptxScript() {
    if (state.pptxLoaded && window.pptxPreview) return;
    await new Promise((resolvePromise, rejectPromise) => {
      const s = document.createElement('script');
      s.src = '/vendor/pptx-preview.bundle.js';
      s.onload = () => {
        state.pptxLoaded = true;
        resolvePromise();
      };
      s.onerror = () => rejectPromise(new Error('无法加载 PPT 离线渲染组件'));
      document.head.appendChild(s);
    });
  }

  async function fetchDocumentArrayBuffer(filePath, mode) {
    const url = `/api/raw?path=${encodeURIComponent(filePath)}&mode=${encodeURIComponent(mode)}&_t=${Date.now()}`;
    const res = await apiFetch(url, { method: 'GET' });
    if (!res.ok) {
      const msg = await res.text().catch(() => '');
      throw new Error(msg || `读取文件失败 (HTTP ${res.status})`);
    }
    return res.arrayBuffer();
  }

  function decodeCsvText(buffer) {
    let text = '';
    try {
      text = new TextDecoder('utf-8', { fatal: true }).decode(buffer);
    } catch {
      try {
        text = new TextDecoder('gb18030').decode(buffer);
      } catch {
        text = new TextDecoder('utf-8').decode(buffer);
      }
    }
    return text.charCodeAt(0) === 0xFEFF ? text.slice(1) : text;
  }

  function rebuildExcelSheetTabs(wb, activeSheetName) {
    const names = wb?.SheetNames || [];
    const tabsEl = $('sheet-tabs');
    tabsEl.innerHTML = '';

    if (names.length > 1) {
      for (const name of names) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = `sheet-tab${name === activeSheetName ? ' active' : ''}`;
        btn.dataset.sheet = name;
        btn.textContent = name;
        btn.addEventListener('click', () => renderExcelSheet(name));
        tabsEl.appendChild(btn);
      }
      tabsEl.classList.remove('hidden');
    } else {
      tabsEl.classList.add('hidden');
    }
  }

  function renderExcelSheet(sheetName) {
    if (!state.workbook) return;
    state.activeSheet = sheetName;
    const sheet = state.workbook.Sheets[sheetName];
    const stage = $('stage');

    const host = document.createElement('div');
    host.style.width = '100%';
    const box = document.createElement('div');
    box.className = 'excel-container';
    const html = window.XLSX.utils.sheet_to_html(sheet, { id: 'excel-table', editable: false });
    box.innerHTML = html;
    host.appendChild(box);
    stage.replaceChildren(host);

    if (state.activeDocId) {
      const prev = tabCache.get(state.activeDocId) || {};
      tabCache.set(state.activeDocId, {
        ...prev,
        renderKey: state.renderKey,
        domNode: host,
        workbook: state.workbook,
        activeSheet: sheetName,
        lastUsed: Date.now(),
      });
    }

    document.querySelectorAll('.sheet-tab').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.sheet === sheetName);
    });
    applyZoom();
  }

  async function renderPdfBuffer(buffer, myGen) {
    const loadingTask = window.pdfjsLib.getDocument({
      data: new Uint8Array(buffer),
      cMapUrl: '/api/cmap?name=',
      cMapPacked: true,
    });
    state.activePdfTask = loadingTask;

    const pdf = await loadingTask.promise;
    if (myGen !== state.renderGen) {
      try { loadingTask.destroy(); } catch {}
      return null;
    }

    const host = document.createElement('div');
    host.style.width = '100%';
    host.style.display = 'flex';
    host.style.flexDirection = 'column';
    host.style.alignItems = 'center';

    const stage = $('stage');
    $('sheet-tabs').classList.add('hidden');
    stage.replaceChildren(host);

    const dpr = Math.min(window.devicePixelRatio || 1, 2.2);
    const renderScale = 1.5;

    let firstWidth = 794;
    for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
      if (myGen !== state.renderGen) {
        try { loadingTask.destroy(); } catch {}
        return null;
      }
      const page = await pdf.getPage(pageNum);
      if (myGen !== state.renderGen) {
        try { loadingTask.destroy(); } catch {}
        return null;
      }

      const vp = page.getViewport({ scale: renderScale });
      if (pageNum === 1) firstWidth = vp.width;

      const card = document.createElement('div');
      card.className = 'pdf-page-card';
      card.style.width = `${Math.round(vp.width)}px`;
      card.style.height = `${Math.round(vp.height)}px`;
      card.style.setProperty('--scale-factor', String(renderScale));

      const canvas = document.createElement('canvas');
      canvas.width = Math.round(vp.width * dpr);
      canvas.height = Math.round(vp.height * dpr);
      canvas.style.width = `${Math.round(vp.width)}px`;
      canvas.style.height = `${Math.round(vp.height)}px`;

      const ctx = canvas.getContext('2d');
      ctx.scale(dpr, dpr);

      const textLayerDiv = document.createElement('div');
      textLayerDiv.className = 'textLayer';
      textLayerDiv.style.setProperty('--scale-factor', String(renderScale));

      const badge = document.createElement('span');
      badge.className = 'pdf-page-badge';
      badge.textContent = `${pageNum} / ${pdf.numPages}`;

      card.appendChild(canvas);
      card.appendChild(textLayerDiv);
      card.appendChild(badge);

      const renderCanvasPromise = page.render({ canvasContext: ctx, viewport: vp }).promise;
      const renderTextPromise = (typeof window.pdfjsLib.renderTextLayer === 'function')
        ? window.pdfjsLib.renderTextLayer({
            textContentSource: typeof page.streamTextContent === 'function'
              ? page.streamTextContent()
              : await page.getTextContent(),
            container: textLayerDiv,
            viewport: vp,
            textDivs: [],
          }).promise.catch(() => {})
        : Promise.resolve();

      await Promise.all([renderCanvasPromise, renderTextPromise]);
      if (myGen !== state.renderGen) {
        try { loadingTask.destroy(); } catch {}
        return null;
      }

      const endOfContent = document.createElement('div');
      endOfContent.className = 'endOfContent';
      textLayerDiv.appendChild(endOfContent);
      textLayerDiv.addEventListener('mousedown', () => {
        endOfContent.classList.add('active');
      });

      host.appendChild(card);
      if (pageNum === 1) {
        state.naturalPageWidth = firstWidth;
        applyZoom();
      }
    }

    if (state.activePdfTask === loadingTask) {
      state.activePdfTask = null;
    }
    state.naturalPageWidth = firstWidth;
    applyZoom();
    return host;
  }

  async function renderDocxBuffer(buffer, myGen) {
    const tempHost = document.createElement('div');
    tempHost.style.width = '100%';

    await window.docx.renderAsync(buffer, tempHost, null, {
      className: 'docx',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      breakPages: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      useBase64URL: true,
    });

    if (myGen !== state.renderGen) return null;

    const stage = $('stage');
    $('sheet-tabs').classList.add('hidden');
    stage.replaceChildren(tempHost);

    const firstPage = stage.querySelector('section.docx');
    state.naturalPageWidth = firstPage ? firstPage.offsetWidth || 794 : 794;
    applyZoom();
    return tempHost;
  }

  async function renderExcelBuffer(buffer, myGen) {
    const wb = state.ext === '.csv'
      ? window.XLSX.read(decodeCsvText(buffer), { type: 'string', cellDates: true })
      : window.XLSX.read(buffer, { type: 'array', cellDates: true });

    if (myGen !== state.renderGen) return null;

    state.workbook = wb;
    const names = wb.SheetNames || [];
    const targetSheet = names.includes(state.activeSheet) ? state.activeSheet : (names[0] || '');
    rebuildExcelSheetTabs(wb, targetSheet);
    if (targetSheet) {
      renderExcelSheet(targetSheet);
    }
    return $('stage').firstElementChild;
  }

  async function renderPptxBuffer(buffer, myGen) {
    await ensurePptxScript();
    if (myGen !== state.renderGen) return null;

    const host = document.createElement('div');
    host.className = 'pptx-stage-host';

    const slideW = 960;
    const slideH = 540;
    const previewer = window.pptxPreview.init(host, {
      width: slideW,
      height: slideH,
      mode: 'list',
    });
    await previewer.preview(buffer);

    if (myGen !== state.renderGen) {
      try { previewer.destroy?.(); } catch {}
      return null;
    }

    const stage = $('stage');
    $('sheet-tabs').classList.add('hidden');
    stage.replaceChildren(host);

    state.naturalPageWidth = slideW;
    applyZoom();
    return host;
  }

  async function renderCurrentDocument({ preserveScroll = false, switchedTab = false } = {}) {
    const myGen = ++state.renderGen;
    if (state.activePdfTask) {
      try { state.activePdfTask.destroy(); } catch {}
      state.activePdfTask = null;
    }

    if (!state.currentFile || !state.activeDocId) {
      $('stage').innerHTML = '';
      showViewSection('empty');
      setLoading(false);
      return;
    }

    const viewport = $('viewport');
    const cached = tabCache.get(state.activeDocId);

    if (switchedTab && cached) {
      state.zoomMode = cached.zoomMode || 'fit';
      state.zoomScale = cached.zoomScale || 1.0;
      state.activeSheet = cached.activeSheet || '';
    } else if (switchedTab) {
      state.zoomMode = 'fit';
      state.zoomScale = 1.0;
      state.activeSheet = '';
    }

    // 命中当前标签页的已渲染 DOM 缓存：0ms 瞬切并恢复阅读位置！
    if (cached && cached.renderKey === state.renderKey && cached.domNode) {
      showViewSection('stage');
      setLoading(false);
      state.naturalPageWidth = cached.naturalPageWidth || 794;
      state.workbook = cached.workbook || null;
      const isExcelNative = state.viewMode === 'native' && ['.xlsx', '.xls', '.csv'].includes(state.ext);
      if (isExcelNative && state.workbook) {
        rebuildExcelSheetTabs(state.workbook, cached.activeSheet || state.workbook.SheetNames?.[0] || '');
      } else {
        $('sheet-tabs').classList.add('hidden');
      }
      $('stage').replaceChildren(cached.domNode);
      cached.lastUsed = Date.now();
      applyZoom();
      viewport.scrollTop = cached.scrollTop || 0;
      return;
    }

    const targetScrollTop = preserveScroll
      ? viewport.scrollTop
      : (switchedTab && cached ? (cached.scrollTop || 0) : 0);

    // 旧版二进制 .doc / .ppt 免点按钮：若尚无缓存 PDF，自动在后台调用本机 Office 静默生成临时缓存 PDF 并原地展示
    if (state.isLegacyOnly && (!state.hasCachedPdf || state.viewMode !== 'pdf')) {
      showViewSection('stage');
      $('stage').innerHTML = '';
      $('sheet-tabs').classList.add('hidden');
      setLoading(true, `正在静默解析旧版格式 (${state.ext}) 生成临时缓存 PDF…`);
      try {
        const res = await apiPostJson('/api/convert-pdf', { path: state.currentFile });
        if (myGen !== state.renderGen) return;
        if (!res?.ok) {
          showViewSection('notice');
          $('notice-title').textContent = `旧版格式 (${state.ext}) 自动转换失败`;
          $('notice-body').textContent = res?.error || '调用本机 Office 导出临时缓存 PDF 未成功，可点击下方按钮重试或用本机软件打开。';
          $('btn-notice-pdf').textContent = '重试生成临时缓存 PDF';
          $('btn-notice-pdf').classList.remove('hidden');
          setLoading(false);
          return;
        }
        state.viewMode = 'pdf';
        state.hasCachedPdf = true;
        state.renderKey = `${state.activeDocId}|${state.currentFile}|${state.mtimeMs}|${state.size}|${state.viewMode}|${state.hasCachedPdf}`;
        updateBadgeAndButtons();
      } catch (err) {
        if (myGen !== state.renderGen) return;
        showViewSection('notice');
        $('notice-title').textContent = `旧版格式 (${state.ext}) 自动转换异常`;
        $('notice-body').textContent = err.message || String(err);
        $('btn-notice-pdf').textContent = '重试生成临时缓存 PDF';
        $('btn-notice-pdf').classList.remove('hidden');
        setLoading(false);
        return;
      }
    }

    setLoading(true, (state.viewMode === 'pdf' && state.ext !== '.pdf') ? '正在加载临时缓存 PDF 视图…' : '正在渲染文档…');
    showViewSection('stage');

    try {
      const effectiveMode = state.viewMode === 'pdf' ? 'pdf' : 'native';
      const buffer = await fetchDocumentArrayBuffer(state.currentFile, effectiveMode);
      if (myGen !== state.renderGen) return;

      let mountedDom = null;
      if (effectiveMode === 'pdf' || state.ext === '.pdf') {
        mountedDom = await renderPdfBuffer(buffer, myGen);
      } else if (state.ext === '.docx') {
        mountedDom = await renderDocxBuffer(buffer, myGen);
      } else if (['.xlsx', '.xls', '.csv'].includes(state.ext)) {
        mountedDom = await renderExcelBuffer(buffer, myGen);
      } else if (state.ext === '.pptx') {
        mountedDom = await renderPptxBuffer(buffer, myGen);
      }

      if (myGen !== state.renderGen) return;

      if (mountedDom && state.activeDocId) {
        tabCache.set(state.activeDocId, {
          renderKey: state.renderKey,
          domNode: mountedDom,
          naturalPageWidth: state.naturalPageWidth,
          scrollTop: targetScrollTop,
          zoomMode: state.zoomMode,
          zoomScale: state.zoomScale,
          workbook: state.workbook,
          activeSheet: state.activeSheet,
          lastUsed: Date.now(),
        });
        pruneDomCache();
      }

      viewport.scrollTop = targetScrollTop;
    } catch (err) {
      if (myGen !== state.renderGen) return;
      showViewSection('notice');
      $('notice-title').textContent = '渲染文档时遇到问题';
      $('notice-body').textContent = err.message || String(err);
      $('btn-notice-pdf').classList.toggle('hidden', !state.canConvertPdf);
    } finally {
      if (myGen === state.renderGen) {
        setLoading(false);
      }
    }
  }

  async function triggerConvertToPdf() {
    if (!state.currentFile) return;

    if (state.viewMode === 'pdf' && !state.isLegacyOnly) {
      await apiPostJson('/api/select', { path: state.currentFile, viewMode: 'native' });
      state.etag = '';
      await pollStatus(false);
      return;
    }

    const btn = $('btn-convert-pdf');
    btn.disabled = true;
    setLoading(true, '正在调用本机 Office 导出精准排版 PDF（首次约需 2~5 秒）…');
    try {
      const res = await apiPostJson('/api/convert-pdf', { path: state.currentFile });
      if (!res.ok) {
        showToast(res.error || '转换失败', 4000);
        setLoading(false);
        return;
      }
      showToast('已切换至 100% 精准 PDF 视图');
      state.etag = '';
      await pollStatus(false);
    } catch (err) {
      showToast(`转换请求异常：${err.message}`, 4000);
      setLoading(false);
    } finally {
      btn.disabled = false;
    }
  }

  async function pollStatus(background = true) {
    if (background && state.pollInFlight) return;
    state.pollInFlight = true;
    try {
      const url = state.etag ? `/api/status?etag=${encodeURIComponent(state.etag)}` : '/api/status';
      const data = await apiGetJson(url, background);
      if (data.unchanged) return;

      const prevDocId = state.activeDocId;
      const prevFile = state.currentFile;
      const prevMtime = state.mtimeMs;
      const switchedTab = prevDocId !== (data.activeDocId || '');
      if (switchedTab && prevDocId) {
        saveCurrentTabViewState();
      }
      const isHotReload = Boolean(!switchedTab && prevFile && prevFile === data.currentFile && prevMtime && prevMtime !== data.mtimeMs);

      state.etag = data.etag || '';
      state.activeDocId = data.activeDocId || '';
      state.tabs = Array.isArray(data.tabs) ? data.tabs : [];
      state.currentFile = data.currentFile || '';
      state.ext = data.ext || '';
      state.mtimeMs = data.mtimeMs || 0;
      state.size = data.size || 0;
      state.viewMode = data.viewMode || 'native';
      state.hasCachedPdf = Boolean(data.hasCachedPdf);
      state.canConvertPdf = Boolean(data.canConvertPdf);
      state.isLegacyOnly = Boolean(data.isLegacyOnly);
      state.isTempDrop = Boolean(data.isTempDrop);

      renderDocTabs(state.tabs);
      populateFileDropdown(data.files || [], state.currentFile);
      updateBadgeAndButtons();

      if (state.currentFile) {
        $('file-meta').textContent = `${data.dirName ? data.dirName.split(/[\\/]/).pop() + ' · ' : ''}${formatSize(state.size)} · 更新于 ${formatTime(state.mtimeMs)}`;
      } else {
        $('file-meta').textContent = '可从上方下拉框选文档新开标签页，或直接拖入文件';
      }

      if (isHotReload && state.viewMode === 'pdf' && state.canConvertPdf && !state.hasCachedPdf) {
        showToast('检测到文件保存，正在同步更新精准 PDF…');
        await apiPostJson('/api/convert-pdf', { path: state.currentFile });
        state.etag = '';
        state.pollInFlight = false;
        await pollStatus(false);
        return;
      }

      const nextRenderKey = state.activeDocId
        ? `${state.activeDocId}|${state.currentFile}|${state.mtimeMs}|${state.size}|${state.viewMode}|${state.hasCachedPdf}`
        : '';

      if (nextRenderKey !== state.renderKey) {
        state.renderKey = nextRenderKey;
        if (isHotReload) {
          $('sync-text').textContent = '已同步保存';
          setTimeout(() => { $('sync-text').textContent = '自动同步'; }, 2000);
          showToast('检测到文件修改，已自动热刷新');
        }
        await renderCurrentDocument({ preserveScroll: isHotReload, switchedTab });
      }
    } catch {} finally {
      state.pollInFlight = false;
    }
  }

  // 下拉框选择文档：新开（或跳转至已有）内部标签页
  $('file-select').addEventListener('change', async (e) => {
    const target = e.target.value;
    if (!target) return;
    saveCurrentTabViewState();
    await apiPostJson('/api/select', { path: target });
    state.etag = '';
    await pollStatus(false);
  });

  $('btn-refresh').addEventListener('click', async () => {
    if (state.activeDocId) tabCache.delete(state.activeDocId);
    state.renderKey = '';
    state.etag = '';
    await pollStatus(false);
    showToast('已刷新当前文档');
  });

  $('btn-convert-pdf').addEventListener('click', triggerConvertToPdf);
  $('btn-notice-pdf').addEventListener('click', triggerConvertToPdf);

  $('btn-save-pdf').addEventListener('click', async () => {
    const btn = $('btn-save-pdf');
    btn.disabled = true;
    try {
      const res = await apiPostJson('/api/save-pdf-adjacent', { path: state.currentFile });
      if (res.ok) {
        showToast(`已导出至原目录：${res.fileName}`, 3200);
        state.etag = '';
        await pollStatus(false);
      } else {
        showToast(res.error || '另存失败', 3600);
      }
    } catch (err) {
      showToast(`另存异常：${err.message}`, 3600);
    } finally {
      btn.disabled = false;
    }
  });

  $('btn-open-ext').addEventListener('click', async () => {
    if (!state.currentFile) {
      showToast('当前尚未选中文档');
      return;
    }
    const btn = $('btn-open-ext');
    const origText = btn.textContent;
    btn.disabled = true;
    btn.textContent = '正在打开…';
    try {
      const res = await apiPostJson('/api/open-external', { path: state.currentFile });
      if (res?.ok) {
        showToast('已唤起本机默认软件打开');
      } else {
        showToast(res?.error || '打开失败', 3800);
      }
    } catch (err) {
      showToast(`调用失败：${err.message}`, 3800);
    } finally {
      btn.disabled = false;
      btn.textContent = origText;
    }
  });

  $('btn-zoom-fit').addEventListener('click', () => {
    if (state.zoomMode === 'fit') {
      state.zoomMode = 'custom';
      state.zoomScale = 1.0;
    } else {
      state.zoomMode = 'fit';
    }
    applyZoom();
    saveCurrentTabViewState();
  });

  $('btn-zoom-in').addEventListener('click', () => {
    state.zoomMode = 'custom';
    state.zoomScale = Math.min(2.5, Number((state.zoomScale + 0.15).toFixed(2)));
    applyZoom();
    saveCurrentTabViewState();
  });

  $('btn-zoom-out').addEventListener('click', () => {
    state.zoomMode = 'custom';
    state.zoomScale = Math.max(0.35, Number((state.zoomScale - 0.15).toFixed(2)));
    applyZoom();
    saveCurrentTabViewState();
  });

  async function uploadBase64ViaGetChunks(fileName, base64) {
    const CHUNK_LEN = 3800;
    const total = Math.max(1, Math.ceil(base64.length / CHUNK_LEN));
    const uploadId = `${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 9)}`;

    const CONCURRENCY = 4;
    let nextIdx = 0;
    const preCount = total - 1;

    if (preCount > 0) {
      const workers = Array.from({ length: Math.min(CONCURRENCY, preCount) }, async () => {
        while (nextIdx < preCount) {
          const i = nextIdx++;
          const slice = base64.slice(i * CHUNK_LEN, (i + 1) * CHUNK_LEN);
          const qs = new URLSearchParams({
            id: uploadId,
            idx: String(i),
            total: String(total),
            name: fileName,
            chunk: slice,
          });
          const r = await apiGetJson(`/api/upload-chunk-get?${qs.toString()}`, false);
          if (!r?.ok) throw new Error(r?.error || '分片上传失败');
          if (i % 20 === 0) {
            const pct = Math.min(99, Math.round(((i + 1) / total) * 100));
            setLoading(true, `正在导入 ${fileName} (${pct}%)…`);
          }
        }
      });
      await Promise.all(workers);
    }

    const lastIdx = total - 1;
    const lastSlice = base64.slice(lastIdx * CHUNK_LEN);
    const lastQs = new URLSearchParams({
      id: uploadId,
      idx: String(lastIdx),
      total: String(total),
      name: fileName,
      chunk: lastSlice,
    });
    return apiGetJson(`/api/upload-chunk-get?${lastQs.toString()}`, false);
  }

  let dragDepth = 0;
  window.addEventListener('dragenter', (e) => {
    if (!e.dataTransfer?.types?.includes('Files')) return;
    e.preventDefault();
    dragDepth++;
    $('drop-overlay').classList.remove('hidden');
  });

  window.addEventListener('dragover', (e) => {
    if (!e.dataTransfer?.types?.includes('Files')) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = 'copy';
  });

  window.addEventListener('dragleave', (e) => {
    if (!e.dataTransfer?.types?.includes('Files')) return;
    dragDepth = Math.max(0, dragDepth - 1);
    if (dragDepth === 0) $('drop-overlay').classList.add('hidden');
  });

  window.addEventListener('drop', async (e) => {
    e.preventDefault();
    dragDepth = 0;
    $('drop-overlay').classList.add('hidden');

    const file = e.dataTransfer?.files?.[0];
    if (!file) return;

    saveCurrentTabViewState();
    setLoading(true, `正在导入 ${file.name}…`);
    try {
      if (typeof file.path === 'string' && file.path.length > 2) {
        const res = await apiPostJson('/api/upload-drop', { localPath: file.path, name: file.name });
        if (res?.ok) {
          state.etag = '';
          await pollStatus(false);
          showToast(`已打开标签页：${file.name}`);
          return;
        }
      }

      const buf = await file.arrayBuffer();
      const bytes = new Uint8Array(buf);
      let binary = '';
      const chunkSize = 0x8000;
      for (let i = 0; i < bytes.length; i += chunkSize) {
        binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunkSize));
      }
      const base64 = btoa(binary);

      let res = null;
      try {
        res = await apiPostJson('/api/upload-drop', { name: file.name, base64 });
      } catch {
        res = await uploadBase64ViaGetChunks(file.name, base64);
      }

      if (!res?.ok) {
        showToast(res?.error || '不支持此文件类型', 3600);
        return;
      }
      state.etag = '';
      await pollStatus(false);
      showToast(`已载入标签页：${file.name}`);
    } catch (err) {
      showToast(`拖入文件读取失败：${err.message}`, 3600);
    } finally {
      setLoading(false);
    }
  });

  (async () => {
    await checkUrlDocNavigation();
    await pollStatus(false);
  })();
  setInterval(() => {
    if (document.visibilityState === 'hidden') return;
    void checkUrlDocNavigation();
    pollStatus(true);
  }, 1200);
})();
