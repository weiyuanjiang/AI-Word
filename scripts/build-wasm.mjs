/** @file build-wasm.mjs
 *  @brief 编译 `crates/ai-word-wasm` (wasm32-unknown-unknown) 并将产物同步至 `public/ai_word_wasm.wasm`。
 */
import { execFileSync } from 'node:child_process';
import { copyFileSync, mkdirSync, statSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const wasmOut = resolve(root, 'target/wasm32-unknown-unknown/release/ai_word_wasm.wasm');
const publicDest = resolve(root, 'public/ai_word_wasm.wasm');

console.log('[Rust/WASM] Building ai-word-wasm (wasm32-unknown-unknown --release)...');
execFileSync('cargo', ['build', '-p', 'ai-word-wasm', '--target', 'wasm32-unknown-unknown', '--release'], {
  cwd: root,
  stdio: 'inherit',
});

mkdirSync(dirname(publicDest), { recursive: true });
copyFileSync(wasmOut, publicDest);
const sizeKb = (statSync(publicDest).size / 1024).toFixed(1);
console.log(`[Rust/WASM] Ready: public/ai_word_wasm.wasm (${sizeKb} KB)`);
