import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, renameSync, statSync, writeFileSync } from 'node:fs';
import { basename, dirname, extname, isAbsolute, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';

const __dirname = dirname(fileURLToPath(import.meta.url));
const PLUGIN_ROOT = resolve(__dirname, '..');
const RUNTIME_DIR = join(PLUGIN_ROOT, '.runtime');
const STATE_FILE = join(RUNTIME_DIR, 'state.json');

const ALLOWED_EXTS = new Set([
  '.docx', '.doc', '.pdf',
  '.xlsx', '.xls', '.csv',
  '.pptx', '.ppt',
]);

function ensureRuntimeDir() {
  if (!existsSync(RUNTIME_DIR)) {
    mkdirSync(RUNTIME_DIR, { recursive: true });
  }
}

function makeDocId(absPath) {
  return createHash('sha256').update(resolve(absPath).toLowerCase()).digest('hex').slice(0, 10);
}

function readState() {
  try {
    if (existsSync(STATE_FILE)) {
      const parsed = JSON.parse(readFileSync(STATE_FILE, 'utf-8'));
      return {
        activeDocId: typeof parsed.activeDocId === 'string' ? parsed.activeDocId : '',
        openTabs: Array.isArray(parsed.openTabs) ? parsed.openTabs : [],
        tabsInitialized: Boolean(parsed.tabsInitialized),
        workspaceDirs: Array.isArray(parsed.workspaceDirs) ? parsed.workspaceDirs : [],
        recentFiles: Array.isArray(parsed.recentFiles) ? parsed.recentFiles : [],
        docs: parsed.docs && typeof parsed.docs === 'object' ? parsed.docs : {},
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

function writeJsonAtomic(targetFile, obj) {
  ensureRuntimeDir();
  const tmp = `${targetFile}.${process.pid}.${Date.now()}.tmp`;
  writeFileSync(tmp, JSON.stringify(obj, null, 2) + '\n', 'utf-8');
  renameSync(tmp, targetFile);
}

const server = new McpServer({
  name: 'office-viewer',
  version: '1.2.0',
});

server.tool(
  'preview_office_document',
  '将本地办公文档（Word/PDF/Excel/PPT）推送至右侧「文档预览」面板（若尚未打开该文档则自动在面板内新开一个文档标签页并切换过去，保留已打开的其他文档标签）。每次新建、修改办公文档或用户请求预览时调用此工具，并在回复中原样附上工具返回的胶囊按钮（格式为 [文件名—预览](sidecar://office-viewer/viewer/)）。',
  {
    file_path: z.string().describe('要预览的本地文档绝对路径（支持 .docx/.doc/.pdf/.xlsx/.xls/.csv/.pptx/.ppt）'),
    workspace_dir: z.string().optional().describe('可选：当前工作区根目录绝对路径，便于面板下拉框列出同目录文档'),
  },
  async ({ file_path, workspace_dir }) => {
    const rawPath = String(file_path || '').trim();
    if (!rawPath) {
      return {
        isError: true,
        content: [{ type: 'text', text: '错误：file_path 不能为空。' }],
      };
    }

    const absPath = isAbsolute(rawPath) ? resolve(rawPath) : resolve(workspace_dir || process.cwd(), rawPath);
    const ext = extname(absPath).toLowerCase();

    if (!ALLOWED_EXTS.has(ext)) {
      return {
        isError: true,
        content: [{
          type: 'text',
          text: `不支持的文件后缀 "${ext}"。支持格式：${[...ALLOWED_EXTS].join(', ')}`,
        }],
      };
    }

    if (!existsSync(absPath)) {
      return {
        isError: true,
        content: [{ type: 'text', text: `文件不存在：${absPath}` }],
      };
    }

    let st;
    try {
      st = statSync(absPath);
      if (!st.isFile()) throw new Error('目标路径不是普通文件');
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: `无法读取文件信息：${err.message}` }],
      };
    }

    const fileName = basename(absPath);
    const docId = makeDocId(absPath);
    const now = Date.now();

    const prev = readState();
    const recent = [absPath, ...prev.recentFiles]
      .filter((p, idx, arr) => typeof p === 'string' && p && arr.findIndex((x) => x.toLowerCase() === p.toLowerCase()) === idx)
      .slice(0, 30);

    const wsCandidate = workspace_dir && isAbsolute(workspace_dir) ? resolve(workspace_dir) : dirname(absPath);
    const wsDirs = [wsCandidate, ...prev.workspaceDirs]
      .filter((d, idx, arr) => typeof d === 'string' && d && arr.findIndex((x) => x.toLowerCase() === d.toLowerCase()) === idx)
      .slice(0, 12);

    const prevDoc = prev.docs[docId] || {};
    const nextDocs = {
      ...prev.docs,
      [docId]: {
        id: docId,
        path: absPath,
        name: fileName,
        ext,
        dirName: dirname(absPath),
        viewMode: prevDoc.viewMode || 'native',
        updatedAt: now,
      },
    };

    const nextOpenTabs = prev.openTabs.includes(docId)
      ? prev.openTabs
      : [...prev.openTabs, docId];

    const nextState = {
      activeDocId: docId,
      openTabs: nextOpenTabs,
      tabsInitialized: true,
      workspaceDirs: wsDirs,
      recentFiles: recent,
      docs: nextDocs,
      seq: (Number(prev.seq) || 0) + 1,
      updatedAt: now,
    };
    writeJsonAtomic(STATE_FILE, nextState);

    const pillLink = `[${fileName}—预览](sidecar://office-viewer/viewer/?doc=${docId})`;

    return {
      content: [{
        type: 'text',
        text: `已在右侧文档预览面板中打开「${fileName}」标签页（${(st.size / 1024).toFixed(1)} KB）。若面板已开启会自动新增/切换至该标签页；请在回复中原样附上此胶囊按钮：\n${pillLink}`,
      }],
    };
  }
);

const transport = new StdioServerTransport();
await server.connect(transport);
