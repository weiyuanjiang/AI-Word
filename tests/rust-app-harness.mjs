/** @file rust-app-harness.mjs
 *  @brief 原生 Rust `ai-word.exe` (WebView2 CDP) 端到端自动化测试启动器，彻底替代原 Electron `_electron.launch`。
 */
import { chromium } from 'playwright-core';
import { spawn } from 'node:child_process';
import { existsSync } from 'node:fs';
import { createServer } from 'node:net';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const rootDir = resolve(dirname(fileURLToPath(import.meta.url)), '..');

function findRustBinary() {
  const releaseBin = resolve(rootDir, 'target/release/ai-word.exe');
  if (existsSync(releaseBin)) return releaseBin;
  const debugBin = resolve(rootDir, 'target/debug/ai-word.exe');
  if (existsSync(debugBin)) return debugBin;
  throw new Error('找不到编译后的原生 Rust 可执行文件 target/release/ai-word.exe');
}

function getFreePort() {
  return new Promise((resolvePort, reject) => {
    const srv = createServer();
    srv.listen(0, '127.0.0.1', () => {
      const { port } = srv.address();
      srv.close(() => resolvePort(port));
    });
    srv.on('error', reject);
  });
}

async function waitForCdpReady(port, timeoutMs = 15000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    try {
      const res = await fetch(`http://127.0.0.1:${port}/json/version`);
      if (res.ok) return;
    } catch {
      // 等待 WebView2 初始化完成
    }
    await new Promise(r => setTimeout(r, 120));
  }
  throw new Error(`等待 WebView2 CDP 端口 (${port}) 超时`);
}

export async function launchRustWordApp({ userDataDir, extraArgs = [] } = {}) {
  const binary = findRustBinary();
  const cdpPort = await getFreePort();
  const args = ['--test-mode'];
  if (userDataDir) args.push(`--user-data-dir=${userDataDir}`);
  args.push(...extraArgs);

  const child = spawn(binary, args, {
    cwd: rootDir,
    stdio: ['ignore', 'pipe', 'pipe'],
    env: {
      ...process.env,
      WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS: `--remote-debugging-port=${cdpPort}`,
    },
  });

  let stderrLog = '';
  child.stderr?.on('data', chunk => { stderrLog += chunk.toString(); });
  child.on('exit', (code) => {
    if (code && code !== 0) {
      console.error(`[ai-word.exe exited with ${code}]`, stderrLog);
    }
  });

  try {
    await waitForCdpReady(cdpPort);
  } catch (err) {
    child.kill();
    throw new Error(`${err.message} | stderr: ${stderrLog}`);
  }
  const browser = await chromium.connectOverCDP(`http://127.0.0.1:${cdpPort}`);

  let page = null;
  const deadline = Date.now() + 10000;
  while (Date.now() < deadline && !page) {
    for (const ctx of browser.contexts()) {
      for (const p of ctx.pages()) {
        if (p.url().includes('wordapp.localhost')) {
          page = p;
          break;
        }
      }
      if (page) break;
    }
    if (!page) await new Promise(r => setTimeout(r, 100));
  }
  if (!page) throw new Error('未找到加载 wordapp.localhost 的主页面');

  await page.waitForFunction(
    () => document.readyState === 'complete' && typeof window.desktop?.initial === 'function',
    null,
    { timeout: 10000 },
  );

  return {
    child,
    browser,
    page,
    async controlTest(payload = {}) {
      return page.evaluate(p => window.desktop.__testControl(p), payload);
    },
    async close() {
      await browser.close().catch(() => {});
      if (!child.killed) {
        child.kill();
      }
    },
  };
}
