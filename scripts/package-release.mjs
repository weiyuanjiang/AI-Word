/** @file package-release.mjs
 *  @brief 纯 Rust 单文件便携版打包脚本：依次编译 WASM 核心、Vite 前端静态包与内嵌资源的 `ai-word.exe`，输出至 `release/`。
 */
import { execFileSync } from 'node:child_process';
import { copyFileSync, mkdirSync, readFileSync, statSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const pkg = JSON.parse(readFileSync(resolve(root, 'package.json'), 'utf8'));

execFileSync(process.execPath, [resolve(root, 'scripts/build-wasm.mjs')], { cwd: root, stdio: 'inherit' });
execFileSync(process.platform === 'win32' ? 'npx.cmd' : 'npx', ['vite', 'build', '--base=./'], {
  cwd: root,
  stdio: 'inherit',
  shell: process.platform === 'win32',
});
execFileSync('cargo', ['build', '-p', 'ai-word-desktop', '--release'], { cwd: root, stdio: 'inherit' });

const srcExe = resolve(root, 'target/release/ai-word.exe');
const releaseDir = resolve(root, 'release');
mkdirSync(releaseDir, { recursive: true });
const outExe = resolve(releaseDir, `AI-Word-${pkg.version}-x64.exe`);
try {
  copyFileSync(srcExe, outExe);
} catch (err) {
  if (err && (err.code === 'EBUSY' || err.code === 'EPERM') && process.platform === 'win32') {
    /// 若旧版发布进程占用目标单文件，优雅通知窗口关闭后再原地覆盖，绝不生成多余副本文件。
    try {
      execFileSync('taskkill', ['/IM', `AI-Word-${pkg.version}-x64.exe`], { stdio: 'ignore' });
    } catch { /* ignore */ }
    Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 600);
    try {
      copyFileSync(srcExe, outExe);
    } catch {
      execFileSync('taskkill', ['/F', '/IM', `AI-Word-${pkg.version}-x64.exe`], { stdio: 'ignore' });
      Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 400);
      copyFileSync(srcExe, outExe);
    }
  } else {
    throw err;
  }
}

const sizeMb = (statSync(outExe).size / (1024 * 1024)).toFixed(2);
console.log(`[AI-Word Rust Release] Standalone portable executable created: ${outExe} (${sizeMb} MB)`);
