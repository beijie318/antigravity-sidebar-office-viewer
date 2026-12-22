import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(__dirname, '..');
const pptxEntry = join(ROOT, 'node_modules', 'pptx-preview', 'dist', 'pptx-preview.es.js');
const esbuildBin = join(ROOT, 'node_modules', 'esbuild', 'bin', 'esbuild');
const esbuildInstall = join(ROOT, 'node_modules', 'esbuild', 'install.js');
const outDir = join(ROOT, 'sidecars', 'viewer', 'vendor');
const outFile = join(outDir, 'pptx-preview.bundle.js');

if (!existsSync(pptxEntry)) {
  console.error('[build-vendor] 未找到 pptx-preview 依赖，请先执行 npm install');
  process.exit(1);
}

// 若 npm 安全策略跳过了 esbuild 的 postinstall，自动补跑一次以确保二进制可用
try {
  execFileSync(process.execPath, [esbuildBin, '--version'], { stdio: 'ignore' });
} catch {
  if (existsSync(esbuildInstall)) {
    console.log('[build-vendor] 正在初始化 esbuild 平台二进制...');
    execFileSync(process.execPath, [esbuildInstall], { stdio: 'inherit', cwd: join(ROOT, 'node_modules', 'esbuild') });
  }
}

mkdirSync(outDir, { recursive: true });
execFileSync(
  process.execPath,
  [
    esbuildBin,
    pptxEntry,
    '--bundle',
    '--format=iife',
    '--global-name=pptxPreview',
    '--minify',
    `--outfile=${outFile}`,
  ],
  { stdio: 'inherit', cwd: ROOT }
);

console.log(`[build-vendor] 离线 PPT 渲染组件打包完成 -> ${outFile}`);
