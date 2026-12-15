/** @file rust-wasm.js
 *  @brief 加载并桥接 `ai-word-wasm` Rust WebAssembly 核心计算加速模块（Diff 分词与 Myers 差异、排版纯黑守卫、全半角折叠与字数统计）。
 */

const encoder = new TextEncoder();
const decoder = new TextDecoder('utf-8');

let wasmExports = null;

async function loadWasmBytes() {
  const response = await fetch('./ai_word_wasm.wasm');
  if (!response.ok) throw new Error(`Failed to load ai_word_wasm.wasm: ${response.status}`);
  if (typeof WebAssembly.instantiateStreaming === 'function') {
    try {
      const cloned = response.clone();
      const { instance } = await WebAssembly.instantiateStreaming(cloned, {});
      return instance.exports;
    } catch {
      // 自定义协议若未携带 application/wasm 头时自动回退至 ArrayBuffer 实例化
    }
  }
  const bytes = await response.arrayBuffer();
  const { instance } = await WebAssembly.instantiate(bytes, {});
  return instance.exports;
}

export const rustWasmReady = loadWasmBytes()
  .then(exports => {
    wasmExports = exports;
    return true;
  })
  .catch(() => {
    wasmExports = null;
    return false;
  });

export function isRustWasmActive() {
  return Boolean(wasmExports);
}

function withUtf8Args(strings, invokeFn) {
  const ex = wasmExports;
  const allocations = [];
  try {
    for (const s of strings) {
      const encoded = encoder.encode(s || '');
      if (encoded.byteLength === 0) {
        allocations.push({ ptr: 0, len: 0 });
      } else {
        const ptr = ex.wasm_alloc(encoded.byteLength);
        new Uint8Array(ex.memory.buffer, ptr, encoded.byteLength).set(encoded);
        allocations.push({ ptr, len: encoded.byteLength });
      }
    }
    return invokeFn(ex, allocations);
  } finally {
    for (const { ptr, len } of allocations) {
      if (ptr && len) ex.wasm_free(ptr, len);
    }
  }
}

function readResultUtf8(ex, byteLen) {
  if (!byteLen) return '';
  const ptr = ex.wasm_result_ptr();
  return decoder.decode(new Uint8Array(ex.memory.buffer, ptr, byteLen));
}

export function wasmTokenizeForDiff(text) {
  if (!wasmExports) return null;
  if (!text) return [];
  return withUtf8Args([text], (ex, [a]) => {
    const outLen = ex.wasm_tokenize_for_diff(a.ptr, a.len);
    return JSON.parse(readResultUtf8(ex, outLen));
  });
}

export function wasmComputeDiffSegments(originalText, newText) {
  if (!wasmExports) return null;
  return withUtf8Args([originalText || '', newText || ''], (ex, [a, b]) => {
    const outLen = ex.wasm_compute_diff_segments(a.ptr, a.len, b.ptr, b.len);
    return JSON.parse(readResultUtf8(ex, outLen));
  });
}

export function wasmHasExplicitColorRequest(userPrompt) {
  if (!wasmExports) return null;
  if (!userPrompt) return false;
  return withUtf8Args([String(userPrompt)], (ex, [a]) => ex.wasm_has_explicit_color(a.ptr, a.len) === 1);
}

export function wasmSanitizeWordColor(color, userPrompt, fallback = '#111827') {
  if (!wasmExports) return null;
  return withUtf8Args([String(color || ''), String(userPrompt || ''), String(fallback || '#111827')], (ex, [c, p, f]) => {
    const outLen = ex.wasm_sanitize_word_color(c.ptr, c.len, p.ptr, p.len, f.ptr, f.len);
    return readResultUtf8(ex, outLen);
  });
}

export function wasmSanitizeBlocksColors(blocks, userPrompt) {
  if (!wasmExports || !Array.isArray(blocks)) return null;
  return withUtf8Args([JSON.stringify(blocks), String(userPrompt || '')], (ex, [b, p]) => {
    const outLen = ex.wasm_sanitize_blocks_colors(b.ptr, b.len, p.ptr, p.len);
    return JSON.parse(readResultUtf8(ex, outLen));
  });
}

export function wasmFoldSearchWidth(text) {
  if (!wasmExports || !text) return null;
  return withUtf8Args([String(text)], (ex, [a]) => {
    const outLen = ex.wasm_fold_search_width(a.ptr, a.len);
    return readResultUtf8(ex, outLen);
  });
}
