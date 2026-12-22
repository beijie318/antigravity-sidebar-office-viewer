import { execFile } from 'node:child_process';
import { createHash } from 'node:crypto';
import {
  copyFileSync,
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  renameSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs';
import { homedir } from 'node:os';
import { basename, dirname, extname, isAbsolute, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { SidecarApp, Response } from 'sidecar_sdk';

const __dirname = dirname(fileURLToPath(import.meta.url));
const PLUGIN_ROOT = resolve(__dirname, '..', '..');
const RUNTIME_DIR = join(PLUGIN_ROOT, '.runtime');
const STATE_FILE = join(RUNTIME_DIR, 'state.json');
const CACHE_PDF_DIR = join(RUNTIME_DIR, 'cache', 'pdf');
const CACHE_DROP_DIR = join(RUNTIME_DIR, 'cache', 'drops');
const CONVERT_SCRIPT = join(PLUGIN_ROOT, 'bin', 'convert-to-pdf.ps1');
const PROJECTS_DIR = join(homedir(), '.gemini', 'config', 'projects');

const ALLOWED_EXTS = new Set([
  '.docx', '.doc', '.pdf',
  '.xlsx', '.xls', '.csv',
  '.pptx', '.ppt',
]);

const CONVERTIBLE_EXTS = new Set([
  '.docx', '.doc',
  '.xlsx', '.xls', '.csv',
  '.pptx', '.ppt',
]);

const LEGACY_ONLY_EXTS = new Set(['.doc', '.ppt']);

const MIME_BY_EXT = {
  '.pdf': 'application/pdf',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.doc': 'application/msword',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.xls': 'application/vnd.ms-excel',
  '.csv': 'text/csv; charset=utf-8',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.ppt': 'application/vnd.ms-powerpoint',
};

function ensureDirs() {
  for (const dir of [RUNTIME_DIR, CACHE_PDF_DIR, CACHE_DROP_DIR]) {
    if (!existsSync(dir)) mkdirSync(dir, { recursive: true });
  }
}

function cleanOldCache(maxAgeMs = 24 * 60 * 60 * 1000) {
  const now = Date.now();
  for (const dir of [CACHE_PDF_DIR, CACHE_DROP_DIR]) {
    if (!existsSync(dir)) continue;
    try {
      for (const name of readdirSync(dir)) {
        const full = join(dir, name);
        try {
          const st = statSync(full);
          if (st.isFile() && now - st.mtimeMs > maxAgeMs) {
            unlinkSync(full);
          }
        } catch {}
      }
    } catch {}
  }
}

ensureDirs();
cleanOldCache();

function makeDocId(absPath) {
  return createHash('sha256').update(resolve(absPath).toLowerCase()).digest('hex').slice(0, 10);
}

function safeStatFile(p) {
  if (!p || typeof p !== 'string') return null;
  try {
    const st = statSync(p);
    return st.isFile() ? st : null;
  } catch {
    return null;
  }
}

function isAllowedOfficeFile(p) {
  if (!p || typeof p !== 'string') return false;
  const ext = extname(p).toLowerCase();
  return ALLOWED_EXTS.has(ext) && Boolean(safeStatFile(p));
}

function readState() {
  try {
    if (existsSync(STATE_FILE)) {
      const parsed = JSON.parse(readFileSync(STATE_FILE, 'utf-8'));
      const docs = parsed.docs && typeof parsed.docs === 'object' ? parsed.docs : {};
      let openTabs = Array.isArray(parsed.openTabs) ? parsed.openTabs.filter((id) => typeof id === 'string' && id) : [];
      let activeDocId = typeof parsed.activeDocId === 'string' ? parsed.activeDocId : '';
      let tabsInitialized = Boolean(parsed.tabsInitialized);

      // 兼容旧版 state.json（若未初始化 openTabs 但有 currentFile）
      if (!tabsInitialized && parsed.currentFile && isAllowedOfficeFile(parsed.currentFile)) {
        const abs = resolve(parsed.currentFile);
        const id = makeDocId(abs);
        if (!docs[id]) {
          docs[id] = {
            id,
            path: abs,
            name: basename(abs),
            ext: extname(abs).toLowerCase(),
            dirName: dirname(abs),
            viewMode: parsed.viewMode || 'native',
            updatedAt: Date.now(),
          };
        }
        openTabs = [id];
        activeDocId = id;
        tabsInitialized = true;
      }

      return {
        activeDocId,
        openTabs,
        tabsInitialized,
        workspaceDirs: Array.isArray(parsed.workspaceDirs) ? parsed.workspaceDirs : [],
        recentFiles: Array.isArray(parsed.recentFiles) ? parsed.recentFiles : [],
        docs,
        seq: Number(parsed.seq) || 0,
        updatedAt: Number(parsed.updatedAt) || 0,
      };
    }
  } catch {}
  return {
    activeDocId: '',
    openTabs: [],
    tabsInitialized: false,
    workspaceDirs: [],
    recentFiles: [],
    docs: {},
    seq: 0,
    updatedAt: 0,
  };
}

function writeState(next) {
  ensureDirs();
  const tmp = `${STATE_FILE}.sidecar.${Date.now()}.tmp`;
  writeFileSync(tmp, JSON.stringify(next, null, 2) + '\n', 'utf-8');
  renameSync(tmp, STATE_FILE);
}

function openOrActivateFileInState(absPath, { viewMode = null } = {}) {
  const abs = resolve(absPath);
  const docId = makeDocId(abs);
  const prev = readState();
  const prevDoc = prev.docs[docId] || {};
  const nextMode = viewMode || prevDoc.viewMode || 'native';

  const recent = [abs, ...prev.recentFiles]
    .filter((p, idx, arr) => typeof p === 'string' && p && arr.findIndex((x) => x.toLowerCase() === p.toLowerCase()) === idx)
    .slice(0, 30);

  const nextDocs = {
    ...prev.docs,
    [docId]: {
      ...prevDoc,
      id: docId,
      path: abs,
      name: basename(abs),
      ext: extname(abs).toLowerCase(),
      dirName: dirname(abs),
      viewMode: nextMode,
      updatedAt: Date.now(),
    },
  };

  const nextOpenTabs = prev.openTabs.includes(docId)
    ? prev.openTabs
    : [...prev.openTabs, docId];

  writeState({
    ...prev,
    activeDocId: docId,
    openTabs: nextOpenTabs,
    tabsInitialized: true,
    recentFiles: recent,
    docs: nextDocs,
    seq: (Number(prev.seq) || 0) + 1,
    updatedAt: Date.now(),
  });
  return { docId, currentFile: abs, viewMode: nextMode };
}

function pdfCachePathFor(filePath, st) {
  const key = `${resolve(filePath).toLowerCase()}|${Math.floor(st.mtimeMs)}|${st.size}`;
  const hash = createHash('sha256').update(key).digest('hex').slice(0, 24);
  return join(CACHE_PDF_DIR, `${hash}.pdf`);
}

function discoverRegisteredWorkspaces() {
  const dirs = [];
  if (!existsSync(PROJECTS_DIR)) return dirs;
  try {
    for (const file of readdirSync(PROJECTS_DIR)) {
      if (!file.endsWith('.json')) continue;
      try {
        const raw = JSON.parse(readFileSync(join(PROJECTS_DIR, file), 'utf-8'));
        const candidates = [
          raw?.rootPath,
          raw?.path,
          raw?.workspacePath,
          ...(Array.isArray(raw?.folders) ? raw.folders.map((f) => f?.path || f?.uri || f) : []),
          ...(Array.isArray(raw?.roots) ? raw.roots : []),
          ...(Array.isArray(raw?.workspaceUris) ? raw.workspaceUris : []),
        ];
        for (let c of candidates) {
          if (typeof c !== 'string' || !c) continue;
          if (c.startsWith('file:///')) {
            try { c = fileURLToPath(c); } catch { continue; }
          }
          if (isAbsolute(c) && existsSync(c)) {
            const resolved = resolve(c);
            if (!dirs.some((d) => d.toLowerCase() === resolved.toLowerCase())) {
              dirs.push(resolved);
            }
          }
        }
      } catch {}
    }
  } catch {}
  return dirs;
}

const SKIP_DIRS = new Set(['node_modules', '.git', '.gemini', '.agents', '.agent', '.runtime', 'dist', 'build', '__pycache__', '.venv', 'venv']);

let cachedScan = { at: 0, key: '', list: [] };
function scanOfficeFiles(roots, recentFiles) {
  const key = JSON.stringify({ roots, recentFiles });
  const now = Date.now();
  if (now - cachedScan.at < 3000 && cachedScan.key === key) {
    return cachedScan.list;
  }

  const found = new Map();
  const addFile = (fullPath, groupLabel) => {
    const abs = resolve(fullPath);
    const lowerKey = abs.toLowerCase();
    if (found.has(lowerKey)) return;
    const ext = extname(abs).toLowerCase();
    if (!ALLOWED_EXTS.has(ext)) return;
    const bn = basename(abs);
    if (bn.startsWith('~$')) return;
    const st = safeStatFile(abs);
    if (!st) return;
    found.set(lowerKey, {
      id: makeDocId(abs),
      path: abs,
      name: bn,
      ext,
      group: groupLabel,
      size: st.size,
      mtimeMs: Math.floor(st.mtimeMs),
    });
  };

  for (const r of recentFiles || []) {
    if (typeof r === 'string' && r) {
      const isDrop = resolve(r).toLowerCase().startsWith(resolve(CACHE_DROP_DIR).toLowerCase());
      addFile(r, isDrop ? '拖入文件' : basename(dirname(r)));
    }
  }

  const walk = (dir, rootLabel, depth) => {
    if (depth > 2 || found.size >= 120) return;
    let entries;
    try { entries = readdirSync(dir, { withFileTypes: true }); } catch { return; }
    for (const ent of entries) {
      if (found.size >= 120) break;
      if (ent.name.startsWith('~$') || ent.name.startsWith('.')) continue;
      const full = join(dir, ent.name);
      if (ent.isFile()) {
        const ext = extname(ent.name).toLowerCase();
        if (ALLOWED_EXTS.has(ext)) addFile(full, rootLabel);
      } else if (ent.isDirectory() && depth < 2 && !SKIP_DIRS.has(ent.name)) {
        walk(full, rootLabel, depth + 1);
      }
    }
  };

  for (const root of roots) {
    if (root && existsSync(root)) {
      walk(root, basename(root) || root, 0);
    }
  }

  const list = [...found.values()].sort((a, b) => b.mtimeMs - a.mtimeMs);
  cachedScan = { at: now, key, list };
  return list;
}

function runConvertToPdf(inputPath, outputPath) {
  return new Promise((resolvePromise, rejectPromise) => {
    execFile(
      'powershell.exe',
      [
        '-NoProfile',
        '-NonInteractive',
        '-ExecutionPolicy', 'Bypass',
        '-File', CONVERT_SCRIPT,
        '-InputPath', inputPath,
        '-OutputPath', outputPath,
      ],
      { timeout: 90000, windowsHide: true },
      (err, stdout, stderr) => {
        if (err) {
          const detail = String(stderr || stdout || err.message || '未知转换错误').trim();
          rejectPromise(new Error(detail));
          return;
        }
        if (!existsSync(outputPath)) {
          rejectPromise(new Error('转换脚本未生成目标 PDF 文件'));
          return;
        }
        resolvePromise(outputPath);
      }
    );
  });
}

function openWithSystemDefaultApp(targetPath) {
  return new Promise((resolvePromise, rejectPromise) => {
    const psScript = [
      "$ErrorActionPreference = 'Stop'",
      "$psi = New-Object System.Diagnostics.ProcessStartInfo",
      "$psi.FileName = $env:AGY_OPEN_TARGET",
      "$psi.WorkingDirectory = [System.IO.Path]::GetDirectoryName($env:AGY_OPEN_TARGET)",
      "$psi.UseShellExecute = $true",
      "[void][System.Diagnostics.Process]::Start($psi)",
    ].join('; ');

    execFile(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', psScript],
      {
        timeout: 15000,
        windowsHide: true,
        env: { ...process.env, AGY_OPEN_TARGET: targetPath },
      },
      (err, stdout, stderr) => {
        if (err) {
          const detail = String(stderr || stdout || err.message || '未知错误').trim();
          rejectPromise(new Error(detail));
          return;
        }
        resolvePromise();
      }
    );
  });
}

function activateOrReopenByDocId(rawDocId) {
  const docId = String(rawDocId || '').trim().toLowerCase();
  if (!/^[0-9a-f]{10}$/.test(docId)) {
    return { ok: false, error: '无效的文档 ID' };
  }
  const prev = readState();
  let targetPath = prev.docs?.[docId]?.path || '';
  if (!targetPath || !isAllowedOfficeFile(targetPath)) {
    const regDirs = discoverRegisteredWorkspaces();
    const roots = [...(prev.workspaceDirs || []), ...regDirs];
    const scanned = scanOfficeFiles(roots, prev.recentFiles);
    const hit = scanned.find((f) => f.id === docId);
    if (hit?.path) targetPath = hit.path;
  }
  if (!targetPath || !isAllowedOfficeFile(targetPath)) {
    return { ok: false, error: '未找到对应的本地文档（可能已被移动或删除）' };
  }
  const res = openOrActivateFileInState(targetPath);
  return { ok: true, activeDocId: res.docId, currentFile: res.currentFile };
}

const inFlightConversions = new Map();
const app = new SidecarApp();

app.page('/', (data) => {
  const incomingDoc = typeof data?.doc === 'string' && /^[0-9a-f]{10}$/i.test(data.doc)
    ? data.doc.toLowerCase()
    : '';
  if (incomingDoc) {
    activateOrReopenByDocId(incomingDoc);
  }
  const rawHtml = readFileSync(join(__dirname, 'index.html'), 'utf-8');
  if (!incomingDoc) return rawHtml;
  const inject = `<script>window.__OV_INITIAL_DOC__ = ${JSON.stringify(incomingDoc)};</script>`;
  return rawHtml.replace('<script src="/preload.js"></script>', `<script src="/preload.js"></script>\n  ${inject}`);
});

const STATIC_TEXT = {
  '/styles.css': [join(__dirname, 'styles.css'), 'text/css; charset=utf-8'],
  '/app.js': [join(__dirname, 'app.js'), 'application/javascript; charset=utf-8'],
  '/vendor/jszip.min.js': [join(PLUGIN_ROOT, 'node_modules', 'jszip', 'dist', 'jszip.min.js'), 'application/javascript; charset=utf-8'],
  '/vendor/docx-preview.min.js': [join(PLUGIN_ROOT, 'node_modules', 'docx-preview', 'dist', 'docx-preview.min.js'), 'application/javascript; charset=utf-8'],
  '/vendor/pdf.min.js': [join(PLUGIN_ROOT, 'node_modules', 'pdfjs-dist', 'build', 'pdf.min.js'), 'application/javascript; charset=utf-8'],
  '/vendor/pdf.worker.min.js': [join(PLUGIN_ROOT, 'node_modules', 'pdfjs-dist', 'build', 'pdf.worker.min.js'), 'application/javascript; charset=utf-8'],
  '/vendor/xlsx.full.min.js': [join(PLUGIN_ROOT, 'node_modules', 'xlsx', 'dist', 'xlsx.full.min.js'), 'application/javascript; charset=utf-8'],
  '/vendor/pptx-preview.bundle.js': [join(__dirname, 'vendor', 'pptx-preview.bundle.js'), 'application/javascript; charset=utf-8'],
};

for (const [route, [filePath, contentType]] of Object.entries(STATIC_TEXT)) {
  const cacheHeader = route.startsWith('/vendor/') ? 'private, max-age=3600' : 'no-store';
  app.api(route, () => {
    if (!existsSync(filePath)) return new Response('Not found', { status: 404 });
    return new Response(readFileSync(filePath), {
      contentType,
      headers: { 'Cache-Control': cacheHeader },
    });
  }, 'GET');
}

const CMAP_DIR = resolve(PLUGIN_ROOT, 'node_modules', 'pdfjs-dist', 'cmaps');
app.api('/api/cmap', (data) => {
  const name = String(data?.name || '').replace(/[^a-zA-Z0-9._-]/g, '');
  if (!name) return new Response('Bad cmap name', { status: 400 });
  const target = resolve(CMAP_DIR, name);
  if (!target.startsWith(CMAP_DIR) || !existsSync(target)) {
    return new Response('Not found', { status: 404 });
  }
  return new Response(readFileSync(target), {
    contentType: 'application/octet-stream',
    headers: { 'Cache-Control': 'private, max-age=86400' },
  });
}, 'GET');

app.api('/api/status', (data) => {
  const stObj = readState();
  const regDirs = discoverRegisteredWorkspaces();
  const roots = [
    ...(Array.isArray(stObj.workspaceDirs) ? stObj.workspaceDirs : []),
    ...regDirs,
  ].filter((d, i, arr) => typeof d === 'string' && d && arr.findIndex((x) => x.toLowerCase() === d.toLowerCase()) === i);

  const files = scanOfficeFiles(roots, stObj.recentFiles);

  // 构建当前已打开的内部文档标签页列表（自动过滤磁盘上已不存在的文件）
  const rawTabs = [];
  for (const tabId of stObj.openTabs) {
    const docEntry = stObj.docs[tabId] || files.find((f) => f.id === tabId);
    if (!docEntry?.path) continue;
    const fStat = safeStatFile(docEntry.path);
    if (!fStat) continue;
    rawTabs.push({
      id: tabId,
      path: resolve(docEntry.path),
      name: basename(docEntry.path),
      ext: extname(docEntry.path).toLowerCase(),
      dirLabel: resolve(docEntry.path).toLowerCase().startsWith(resolve(CACHE_DROP_DIR).toLowerCase())
        ? '拖入'
        : basename(dirname(docEntry.path)),
      viewMode: stObj.docs[tabId]?.viewMode || 'native',
      mtimeMs: Math.floor(fStat.mtimeMs),
      size: fStat.size,
    });
  }

  // 如果从未初始化过标签页，且工作区里有文档，首次打开默认展示最新的一份
  if (!stObj.tabsInitialized && rawTabs.length === 0 && files.length > 0) {
    const first = files[0];
    rawTabs.push({
      id: first.id,
      path: first.path,
      name: first.name,
      ext: first.ext,
      dirLabel: first.group,
      viewMode: 'native',
      mtimeMs: first.mtimeMs,
      size: first.size,
    });
  }

  // 检查已打开标签中是否有跨文件夹同名文件，若有则在标签标题上附带目录名加以区分
  const nameCounts = new Map();
  for (const t of rawTabs) {
    nameCounts.set(t.name, (nameCounts.get(t.name) || 0) + 1);
  }

  let activeDocId = stObj.activeDocId;
  if (!rawTabs.some((t) => t.id === activeDocId)) {
    activeDocId = rawTabs.length > 0 ? rawTabs[rawTabs.length - 1].id : '';
  }

  const tabs = rawTabs.map((t) => ({
    id: t.id,
    path: t.path,
    name: t.name,
    label: (nameCounts.get(t.name) || 0) > 1 ? `${t.name} (${t.dirLabel})` : t.name,
    ext: t.ext,
    viewMode: t.viewMode,
    mtimeMs: t.mtimeMs,
    size: t.size,
    active: t.id === activeDocId,
  }));

  const activeTab = tabs.find((t) => t.id === activeDocId) || null;
  const targetFile = activeTab ? activeTab.path : '';
  const fileStat = targetFile ? safeStatFile(targetFile) : null;
  const ext = activeTab ? activeTab.ext : '';
  const isLegacyOnly = LEGACY_ONLY_EXTS.has(ext);
  const canConvertPdf = CONVERTIBLE_EXTS.has(ext);
  const cachedPdf = fileStat && canConvertPdf ? pdfCachePathFor(targetFile, fileStat) : '';
  const hasCachedPdf = Boolean(cachedPdf && safeStatFile(cachedPdf));
  // 旧版二进制 .doc / .ppt 一旦已有缓存 PDF，直接处于 pdf 预览态，打开即秒出画面
  const viewMode = activeTab
    ? (isLegacyOnly && hasCachedPdf ? 'pdf' : activeTab.viewMode)
    : 'native';
  const isTempDrop = Boolean(targetFile && resolve(targetFile).toLowerCase().startsWith(resolve(CACHE_DROP_DIR).toLowerCase()));

  const etagRaw = JSON.stringify({
    activeDocId,
    tabs: tabs.map((t) => `${t.id}:${t.viewMode}:${t.mtimeMs}:${t.size}`),
    hasCachedPdf,
    filesCount: files.length,
    topFile: files[0]?.path || '',
    topMtime: files[0]?.mtimeMs || 0,
  });
  const etag = createHash('sha256').update(etagRaw).digest('hex').slice(0, 24);

  if (data?.etag && data.etag === etag) {
    return { unchanged: true, etag };
  }

  return {
    unchanged: false,
    etag,
    activeDocId,
    tabs,
    currentFile: fileStat ? targetFile : '',
    fileName: targetFile ? basename(targetFile) : '',
    dirName: targetFile ? dirname(targetFile) : '',
    ext,
    size: fileStat ? fileStat.size : 0,
    mtimeMs: fileStat ? Math.floor(fileStat.mtimeMs) : 0,
    viewMode,
    hasCachedPdf,
    canConvertPdf,
    isLegacyOnly,
    isTempDrop,
    files,
  };
}, 'GET');

app.api('/api/raw', (data) => {
  const target = String(data?.path || '').trim();
  const mode = String(data?.mode || 'native');
  if (!target || !isAllowedOfficeFile(target)) {
    return new Response('文件不存在或格式不受支持', { status: 404 });
  }
  const abs = resolve(target);
  const st = safeStatFile(abs);
  if (!st) return new Response('文件读取失败', { status: 404 });

  if (mode === 'pdf') {
    const ext = extname(abs).toLowerCase();
    if (ext === '.pdf') {
      return new Response(readFileSync(abs), {
        contentType: 'application/pdf',
        headers: { 'Cache-Control': 'no-store' },
      });
    }
    const pdfPath = pdfCachePathFor(abs, st);
    if (!safeStatFile(pdfPath)) {
      return new Response('精准 PDF 缓存尚未生成', { status: 404 });
    }
    return new Response(readFileSync(pdfPath), {
      contentType: 'application/pdf',
      headers: { 'Cache-Control': 'no-store' },
    });
  }

  const ext = extname(abs).toLowerCase();
  const mime = MIME_BY_EXT[ext] || 'application/octet-stream';
  return new Response(readFileSync(abs), {
    contentType: mime,
    headers: { 'Cache-Control': 'no-store' },
  });
}, 'GET');

function handleSelect(data) {
  const target = String(data?.path || '').trim();
  const viewMode = data?.viewMode === 'pdf' ? 'pdf' : (data?.viewMode === 'native' ? 'native' : null);
  if (!target || !isAllowedOfficeFile(target)) {
    return { ok: false, error: '目标文件不存在或不支持该后缀格式' };
  }
  const res = openOrActivateFileInState(target, { viewMode });
  cachedScan.at = 0;
  return { ok: true, ...res };
}

app.api('/api/select', handleSelect);
app.api('/api/select-get', handleSelect, 'GET');

function handleTabActivate(data) {
  const docId = String(data?.docId || '').trim().toLowerCase();
  return activateOrReopenByDocId(docId);
}

app.api('/api/tab-activate', handleTabActivate);
app.api('/api/tab-activate-get', handleTabActivate, 'GET');

function handleTabClose(data) {
  const docId = String(data?.docId || '').trim();
  const prev = readState();
  const idx = prev.openTabs.indexOf(docId);
  if (idx === -1) {
    return { ok: true, activeDocId: prev.activeDocId };
  }
  const nextTabs = prev.openTabs.filter((id) => id !== docId);
  let nextActive = prev.activeDocId;
  if (nextActive === docId || !nextTabs.includes(nextActive)) {
    if (nextTabs.length === 0) {
      nextActive = '';
    } else {
      const pickIdx = Math.min(idx, nextTabs.length - 1);
      nextActive = nextTabs[pickIdx];
    }
  }
  writeState({
    ...prev,
    openTabs: nextTabs,
    activeDocId: nextActive,
    tabsInitialized: true,
    seq: (Number(prev.seq) || 0) + 1,
    updatedAt: Date.now(),
  });
  return { ok: true, activeDocId: nextActive, remaining: nextTabs.length };
}

app.api('/api/tab-close', handleTabClose);
app.api('/api/tab-close-get', handleTabClose, 'GET');

function saveDroppedBuffer(fileNameRaw, fileBuffer) {
  const fileName = basename(String(fileNameRaw || 'dropped')).replace(/[<>:"/\\|?*\x00-\x1F]/g, '_');
  const ext = extname(fileName).toLowerCase();
  if (!ALLOWED_EXTS.has(ext)) {
    return { ok: false, error: `不支持预览 "${ext || '未知'}" 格式，支持 Word / PDF / Excel / PPT` };
  }
  ensureDirs();
  const dest = join(CACHE_DROP_DIR, `${Date.now()}_${fileName}`);
  writeFileSync(dest, fileBuffer);
  const res = openOrActivateFileInState(dest, { viewMode: 'native' });
  cachedScan.at = 0;
  return { ok: true, ...res, isTempDrop: true };
}

function handleUploadDrop(rawInput) {
  let data = rawInput;
  if (typeof data === 'string') {
    try { data = JSON.parse(data); } catch { data = {}; }
  }
  const localPath = String(data?.localPath || '').trim();
  if (localPath && isAbsolute(localPath) && isAllowedOfficeFile(localPath)) {
    const res = openOrActivateFileInState(localPath, { viewMode: 'native' });
    cachedScan.at = 0;
    return { ok: true, ...res, isTempDrop: false };
  }

  const base64 = String(data?.base64 || '');
  if (!base64) {
    return { ok: false, error: '未收到文件内容数据' };
  }
  return saveDroppedBuffer(data?.name, Buffer.from(base64, 'base64'));
}

app.api('/api/upload-drop', handleUploadDrop);
app.api('/api/upload-drop-get', handleUploadDrop, 'GET');

const dropChunkSessions = new Map();
function pruneDropChunkSessions() {
  const now = Date.now();
  for (const [id, sess] of dropChunkSessions.entries()) {
    if (now - sess.updatedAt > 60000) dropChunkSessions.delete(id);
  }
}

app.api('/api/upload-chunk-get', (data) => {
  pruneDropChunkSessions();
  const id = String(data?.id || '').trim();
  const idx = Number(data?.idx);
  const total = Number(data?.total);
  const name = String(data?.name || 'dropped');
  const chunk = String(data?.chunk || '');

  if (!id || !Number.isInteger(idx) || !Number.isInteger(total) || idx < 0 || total <= 0 || idx >= total || total > 25000) {
    return { ok: false, error: '无效的分片参数' };
  }

  const ext = extname(name).toLowerCase();
  if (!ALLOWED_EXTS.has(ext)) {
    dropChunkSessions.delete(id);
    return { ok: false, error: `不支持预览 "${ext || '未知'}" 格式，支持 Word / PDF / Excel / PPT` };
  }

  let sess = dropChunkSessions.get(id);
  if (!sess) {
    sess = { name, total, chunks: new Array(total), received: 0, updatedAt: Date.now() };
    dropChunkSessions.set(id, sess);
  }

  if (sess.chunks[idx] === undefined) {
    sess.chunks[idx] = chunk;
    sess.received += 1;
  }
  sess.updatedAt = Date.now();

  if (sess.received < sess.total) {
    return { ok: true, done: false, received: sess.received, total: sess.total };
  }

  const fullBase64 = sess.chunks.join('');
  dropChunkSessions.delete(id);
  const saved = saveDroppedBuffer(sess.name, Buffer.from(fullBase64, 'base64'));
  return { ...saved, done: true };
}, 'GET');

async function handleConvertPdf(data) {
  const prev = readState();
  const fallbackPath = prev.activeDocId && prev.docs[prev.activeDocId]?.path ? prev.docs[prev.activeDocId].path : '';
  const rawTarget = String(data?.path || fallbackPath || '').trim();
  const target = rawTarget ? resolve(rawTarget) : '';
  if (!target || !isAllowedOfficeFile(target)) {
    return { ok: false, error: '当前没有可转换的有效文档' };
  }
  const ext = extname(target).toLowerCase();
  if (!CONVERTIBLE_EXTS.has(ext)) {
    return { ok: false, error: `该文件格式 (${ext}) 无需转换` };
  }
  const st = safeStatFile(target);
  if (!st) return { ok: false, error: '读取源文件失败' };

  const pdfOut = pdfCachePathFor(target, st);
  if (!safeStatFile(pdfOut)) {
    let job = inFlightConversions.get(pdfOut);
    if (!job) {
      job = runConvertToPdf(target, pdfOut).finally(() => inFlightConversions.delete(pdfOut));
      inFlightConversions.set(pdfOut, job);
    }
    try {
      await job;
    } catch (err) {
      return { ok: false, error: `调用本机 Office/WPS 导出 PDF 失败：${err.message}` };
    }
  }

  openOrActivateFileInState(target, { viewMode: 'pdf' });
  return { ok: true, pdfCached: true };
}

app.api('/api/convert-pdf', handleConvertPdf);
app.api('/api/convert-pdf-get', handleConvertPdf, 'GET');

function handleSavePdfAdjacent(data) {
  const prev = readState();
  const fallbackPath = prev.activeDocId && prev.docs[prev.activeDocId]?.path ? prev.docs[prev.activeDocId].path : '';
  const rawTarget = String(data?.path || fallbackPath || '').trim();
  const target = rawTarget ? resolve(rawTarget) : '';
  if (!target || !isAllowedOfficeFile(target)) {
    return { ok: false, error: '未找到源文档' };
  }
  if (resolve(target).toLowerCase().startsWith(resolve(CACHE_DROP_DIR).toLowerCase())) {
    return { ok: false, error: '临时拖入的缓存文件无原始项目目录，请从工作区打开后再另存' };
  }
  const st = safeStatFile(target);
  if (!st) return { ok: false, error: '无法读取源文档状态' };
  const pdfCached = pdfCachePathFor(target, st);
  if (!safeStatFile(pdfCached)) {
    return { ok: false, error: '请先点击「转精准 PDF」生成预览后再另存' };
  }

  const stem = basename(target, extname(target));
  const destPdf = join(dirname(target), `${stem}.pdf`);
  try {
    copyFileSync(pdfCached, destPdf);
    cachedScan.at = 0;
    return { ok: true, savedPath: destPdf, fileName: basename(destPdf) };
  } catch (err) {
    return { ok: false, error: `另存失败（可能同名 PDF 正在被其他程序占用）：${err.message}` };
  }
}

app.api('/api/save-pdf-adjacent', handleSavePdfAdjacent);
app.api('/api/save-pdf-adjacent-get', handleSavePdfAdjacent, 'GET');

async function handleOpenExternal(data) {
  const prev = readState();
  const fallbackPath = prev.activeDocId && prev.docs[prev.activeDocId]?.path ? prev.docs[prev.activeDocId].path : '';
  const rawTarget = String(data?.path || fallbackPath || '').trim();
  const target = rawTarget ? resolve(rawTarget) : '';
  if (!target || !isAllowedOfficeFile(target)) {
    return { ok: false, error: '文件不存在或格式不在允许范围内' };
  }
  try {
    await openWithSystemDefaultApp(target);
    return { ok: true };
  } catch (err) {
    return { ok: false, error: `启动本机软件失败：${err.message}` };
  }
}

app.api('/api/open-external', handleOpenExternal);
app.api('/api/open-external-get', handleOpenExternal, 'GET');

app.run();
