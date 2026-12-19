/** @file ipc_bridge.js
 *  @brief Rust WebView2 原生桌面桥接脚本（在文档创建最早期注入，100% 兼容原 preload.cjs 的全部 83 项 window.desktop API，
 *         并提供 47px 原生风格窗口控制按钮、无边框标题栏拖拽/双击最大化与 8 方向边缘缩放热区）。
 */
(() => {
  const WINDOW_ID = __AI_WORD_WINDOW_ID__;
  const IPC_SECRET = __AI_WORD_IPC_SECRET__;
  const PRODUCT_NAME = 'AI-Word';

  const listeners = new Map();
  let isDarkTheme = false;
  let isMaximized = false;

  function addListener(channel, handler) {
    if (typeof handler !== 'function') return () => {};
    let list = listeners.get(channel);
    if (!list) {
      list = [];
      listeners.set(channel, list);
    }
    list.push(handler);
    return () => {
      const idx = list.indexOf(handler);
      if (idx >= 0) list.splice(idx, 1);
    };
  }

  Object.defineProperty(window, '__wordDesktopEmit', {
    configurable: false,
    enumerable: false,
    writable: false,
    value(channel, payload) {
      if (channel === 'window:maximized') {
        isMaximized = Boolean(payload);
        syncCaptionIcons();
        return;
      }
      const list = listeners.get(channel);
      if (!list || !list.length) return;
      for (const fn of [...list]) {
        try {
          fn(payload);
        } catch (err) {
          console.error('[AI-Word IPC listener error]', channel, err);
        }
      }
    },
  });

  function encodeMetaBase64(obj) {
    const bytes = new TextEncoder().encode(JSON.stringify(obj ?? {}));
    let binary = '';
    for (let i = 0; i < bytes.length; i += 0x4000) {
      binary += String.fromCharCode(...bytes.subarray(i, i + 0x4000));
    }
    return btoa(binary);
  }

  function decodeMetaBase64(b64) {
    if (!b64) return {};
    const binary = atob(b64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    return JSON.parse(new TextDecoder('utf-8').decode(bytes));
  }

  async function extractErrorMessage(res) {
    try {
      const data = await res.json();
      return data?.error || `请求失败 (${res.status})`;
    } catch {
      const text = await res.text().catch(() => '');
      return text || `请求失败 (${res.status})`;
    }
  }

  async function invokeJson(command, payload = {}) {
    const res = await fetch(`/__ipc/${encodeURIComponent(command)}`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-Word-Window-Id': String(WINDOW_ID),
        'X-Word-Secret': IPC_SECRET,
      },
      body: JSON.stringify(payload ?? {}),
    });
    if (!res.ok) throw new Error(await extractErrorMessage(res));
    if (res.status === 204) return null;
    return res.json();
  }

  async function invokeBinaryOut(command, payload = {}, withMeta = false) {
    const res = await fetch(`/__ipc/${encodeURIComponent(command)}`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-Word-Window-Id': String(WINDOW_ID),
        'X-Word-Secret': IPC_SECRET,
      },
      body: JSON.stringify(payload ?? {}),
    });
    if (!res.ok) throw new Error(await extractErrorMessage(res));
    if (res.status === 204) return null;
    const bytes = new Uint8Array(await res.arrayBuffer());
    if (!withMeta) return bytes;
    const meta = decodeMetaBase64(res.headers.get('x-word-meta'));
    return { ...meta, bytes };
  }

  async function invokeBinaryIn(command, meta, rawBytes) {
    const view = rawBytes instanceof Uint8Array
      ? rawBytes
      : ArrayBuffer.isView(rawBytes)
        ? new Uint8Array(rawBytes.buffer, rawBytes.byteOffset, rawBytes.byteLength)
        : rawBytes instanceof ArrayBuffer
          ? new Uint8Array(rawBytes)
          : new Uint8Array(0);
    const res = await fetch(`/__ipc/${encodeURIComponent(command)}`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/octet-stream',
        'X-Word-Window-Id': String(WINDOW_ID),
        'X-Word-Secret': IPC_SECRET,
        'X-Word-Meta': encodeMetaBase64(meta),
      },
      body: view,
    });
    if (!res.ok) throw new Error(await extractErrorMessage(res));
    if (res.status === 204) return null;
    return res.json();
  }

  async function performRichPaste() {
    const clip = await invokeJson('app:read-rich-clipboard');
    if (!clip || (!clip.text && !clip.html && !clip.imagePngBase64)) return;
    const active = document.activeElement;
    const target = (active && (active.isContentEditable || /^(?:INPUT|TEXTAREA)$/i.test(active.tagName)))
      ? active
      : (document.querySelector('.ProseMirror') || active || document.body);
    const dt = new DataTransfer();
    if (clip.text) dt.setData('text/plain', clip.text);
    if (clip.html) dt.setData('text/html', clip.html);
    if (clip.imagePngBase64) {
      const bin = atob(clip.imagePngBase64);
      const arr = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
      const file = new File([arr], 'clipboard.png', { type: 'image/png' });
      dt.items.add(file);
    }
    const ev = new ClipboardEvent('paste', {
      clipboardData: dt,
      bubbles: true,
      cancelable: true,
    });
    target.dispatchEvent(ev);
  }

  // ==================== 47px 原生风格窗口控制栏与无边框缩放热区 ====================
  let captionRoot = null;
  let maxBtnIcon = null;

  const SVG_MINIMIZE = '<svg width="10" height="10" viewBox="0 0 10 10" fill="none"><path d="M0 5H10" stroke="currentColor" stroke-width="1"/></svg>';
  const SVG_MAXIMIZE = '<svg width="10" height="10" viewBox="0 0 10 10" fill="none"><rect x="0.5" y="0.5" width="9" height="9" stroke="currentColor" stroke-width="1"/></svg>';
  const SVG_RESTORE = '<svg width="10" height="10" viewBox="0 0 10 10" fill="none"><path d="M2.5 2.5V0.5H9.5V7.5H7.5" stroke="currentColor" stroke-width="1"/><rect x="0.5" y="2.5" width="7" height="7" stroke="currentColor" stroke-width="1"/></svg>';
  const SVG_CLOSE = '<svg width="10" height="10" viewBox="0 0 10 10" fill="none"><path d="M0.5 0.5L9.5 9.5M9.5 0.5L0.5 9.5" stroke="currentColor" stroke-width="1.05"/></svg>';

  function syncCaptionIcons() {
    if (!captionRoot) return;
    captionRoot.dataset.dark = isDarkTheme ? 'true' : 'false';
    if (maxBtnIcon) {
      maxBtnIcon.innerHTML = isMaximized ? SVG_RESTORE : SVG_MAXIMIZE;
      maxBtnIcon.title = isMaximized ? '向下还原' : '最大化';
      maxBtnIcon.setAttribute('aria-label', isMaximized ? '向下还原' : '最大化');
    }
    for (const grip of document.querySelectorAll('.ai-word-resize-grip')) {
      grip.style.display = isMaximized ? 'none' : 'block';
    }
  }

  function mountWindowChrome() {
    if (document.getElementById('ai-word-caption-controls')) return;
    if (location.pathname.startsWith('/print/')) return;
    if (!document.head || !document.body) return;

    const style = document.createElement('style');
    style.textContent = `
      .ai-word-caption-controls {
        position: fixed; top: 0; right: 0; width: 138px; height: 47px;
        display: flex; align-items: stretch; z-index: 99990;
        color: #202020; user-select: none; -webkit-app-region: no-drag;
      }
      .ai-word-caption-controls[data-dark='true'] { color: #eeeeee; }
      .ai-word-caption-btn {
        flex: 1 1 46px; width: 46px; height: 47px; border: 0; padding: 0; margin: 0;
        display: grid; place-items: center; background: transparent; color: inherit;
        cursor: default; outline: none; transition: background-color 80ms linear, color 80ms linear;
      }
      .ai-word-caption-btn:hover { background-color: rgba(0, 0, 0, 0.065) !important; }
      .ai-word-caption-controls[data-dark='true'] .ai-word-caption-btn:hover {
        background-color: rgba(255, 255, 255, 0.09) !important;
      }
      .ai-word-caption-btn.is-close:hover {
        background-color: #e81123 !important; color: #ffffff !important;
      }
      .ai-word-resize-grip {
        position: fixed; z-index: 99995; background: transparent; -webkit-app-region: no-drag;
      }
      .ai-word-resize-grip.n { top: 0; left: 6px; right: 140px; height: 4px; cursor: ns-resize; }
      .ai-word-resize-grip.s { bottom: 0; left: 6px; right: 6px; height: 4px; cursor: ns-resize; }
      .ai-word-resize-grip.w { left: 0; top: 6px; bottom: 6px; width: 4px; cursor: ew-resize; }
      .ai-word-resize-grip.e { right: 0; top: 47px; bottom: 6px; width: 4px; cursor: ew-resize; }
      .ai-word-resize-grip.nw { top: 0; left: 0; width: 6px; height: 6px; cursor: nwse-resize; }
      .ai-word-resize-grip.ne { top: 0; right: 0; width: 6px; height: 6px; cursor: nesw-resize; }
      .ai-word-resize-grip.sw { bottom: 0; left: 0; width: 6px; height: 6px; cursor: nesw-resize; }
      .ai-word-resize-grip.se { bottom: 0; right: 0; width: 6px; height: 6px; cursor: nwse-resize; }
    `;
    document.head.appendChild(style);

    captionRoot = document.createElement('div');
    captionRoot.id = 'ai-word-caption-controls';
    captionRoot.className = 'ai-word-caption-controls';
    captionRoot.setAttribute('aria-label', `${PRODUCT_NAME} 窗口控制`);

    const minBtn = document.createElement('button');
    minBtn.type = 'button';
    minBtn.className = 'ai-word-caption-btn';
    minBtn.title = '最小化';
    minBtn.setAttribute('aria-label', '最小化');
    minBtn.tabIndex = -1;
    minBtn.innerHTML = SVG_MINIMIZE;
    minBtn.addEventListener('click', () => invokeJson('window:minimize').catch(() => {}));

    const maxBtn = document.createElement('button');
    maxBtn.type = 'button';
    maxBtn.className = 'ai-word-caption-btn';
    maxBtn.tabIndex = -1;
    maxBtn.addEventListener('click', () => invokeJson('window:toggle-maximize').catch(() => {}));
    maxBtnIcon = maxBtn;

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'ai-word-caption-btn is-close';
    closeBtn.title = '关闭';
    closeBtn.setAttribute('aria-label', '关闭');
    closeBtn.tabIndex = -1;
    closeBtn.innerHTML = SVG_CLOSE;
    closeBtn.addEventListener('click', () => invokeJson('window:close-button').catch(() => {}));

    captionRoot.append(minBtn, maxBtn, closeBtn);
    document.body.appendChild(captionRoot);

    for (const dir of ['n', 's', 'w', 'e', 'nw', 'ne', 'sw', 'se']) {
      const grip = document.createElement('div');
      grip.className = `ai-word-resize-grip ${dir}`;
      grip.addEventListener('mousedown', ev => {
        if (ev.button !== 0) return;
        ev.preventDefault();
        invokeJson('window:drag-resize', { direction: dir }).catch(() => {});
      });
      document.body.appendChild(grip);
    }

    const titlebar = document.getElementById('titlebar');
    if (titlebar) {
      const isInteractive = el => Boolean(
        el?.closest('button, input, select, textarea, label, a, [role="button"], .title-search, .ai-word-caption-controls')
      );
      titlebar.addEventListener('mousedown', ev => {
        if (ev.button !== 0 || isInteractive(ev.target)) return;
        if (ev.detail === 2) {
          ev.preventDefault();
          invokeJson('window:toggle-maximize').catch(() => {});
          return;
        }
        invokeJson('window:drag').catch(() => {});
      });
    }

    syncCaptionIcons();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', mountWindowChrome, { once: true });
  } else {
    mountWindowChrome();
  }

  const desktopApi = Object.freeze({
    initial: () => invokeJson('app:initial'),
    documentNumber: () => invokeJson('app:document-number'),
    titleTheme: dark => {
      isDarkTheme = Boolean(dark);
      syncCaptionIcons();
      return invokeJson('app:title-theme', { dark: isDarkTheme });
    },
    preferences: value => invokeJson('app:preferences', { preferences: value }),
    chooseFolder: directory => invokeJson('app:choose-folder', { directory }),
    trustSettings: () => invokeJson('app:trust-settings'),
    updateTrustSettings: change => invokeJson('app:trust-update', { change }),
    enableTrustEditing: () => invokeJson('document:trust-editing'),
    onTrustSettings: handler => addListener('app:trust', handler),
    installedFonts: () => invokeJson('app:fonts'),
    storeMacro: macro => invokeJson('app:store-macro', { macro }),
    removeMacro: id => invokeJson('app:remove-macro', { id }),
    onMacroList: handler => addListener('app:macro-list', handler),
    dirty: value => invokeJson('app:dirty', { dirty: Boolean(value) }),
    closeReply: value => invokeJson('app:close-reply', { allow: Boolean(value) }),
    closeDocumentWindow: () => invokeJson('app:close-document-window'),
    activateWindow: id => invokeJson('app:window-activate', { id: Number(id) }),
    arrangeWindows: () => invokeJson('app:window-arrange'),
    compareWindows: id => invokeJson('app:window-compare', { id: Number(id) }),
    resetComparison: () => invokeJson('app:window-compare-reset'),
    syncScroll: () => invokeJson('app:window-sync-scroll'),
    relayScroll: position => invokeJson('app:window-scroll', { position }),
    onCloseRequest: handler => addListener('app:request-close', handler),
    onFileLaunch: handler => addListener('document:launch', handler),
    onWindowList: handler => addListener('app:window-list', handler),
    onRecentList: handler => addListener('app:recent-list', handler),
    onComparison: handler => addListener('app:comparison', handler),
    onScroll: handler => addListener('app:scroll-to', handler),
    attachDocument: document => invokeJson('document:attach', { document }),
    detachDocument: () => invokeJson('document:detach'),
    publishDocument: update => invokeJson('document:publish', { update }),
    newDocumentWindow: (document, options) => invokeJson('document:new-window', { document, options }),
    duplicateView: () => invokeJson('document:duplicate-view'),
    focusOpen: filename => invokeJson('document:focus-open', { filename }),
    onDocumentChange: handler => addListener('document:changed', handler),
    open: directory => invokeBinaryOut('document:open', { directory }, true),
    exportUiPreferences: value => invokeJson('app:export-ui-preferences', { value }),
    comparisonFile: role => invokeBinaryOut('document:comparison-file', { role }, true),
    openRecent: path => invokeBinaryOut('document:recent', { path }, true),
    openStartup: () => invokeBinaryOut('document:startup', {}, true),
    openDrop: file => invokeBinaryOut('document:drop', {
      path: typeof file === 'string' ? file : (file?.path || ''),
      name: file?.name || '',
    }, true),
    remember: path => invokeJson('document:remember', { path }),
    pin: path => invokeJson('document:pin', { path }),
    savePath: (title, format, directory) => invokeJson('document:save-path', { title, format, directory }),
    openInWord: () => invokeJson('document:open-in-word'),
    pickOleWorksheet: () => invokeBinaryOut('ole:pick-worksheet', {}, true),
    beginOleEdit: id => invokeJson('ole:begin', { id }),
    finishOleEdit: token => invokeBinaryOut('ole:finish', { token }, false),
    cancelOleEdit: token => invokeJson('ole:cancel', { token }),
    write: (path, bytes) => invokeBinaryIn('document:write', { path }, bytes),
    recover: document => invokeJson('document:recover', { document }),
    keepDraft: document => invokeJson('document:keep-draft', { document }),
    latestDraft: () => invokeJson('document:latest-draft'),
    resolvedDraft: id => invokeJson('document:resolved-draft', { id }),
    rename: title => invokeJson('document:rename', { title }),
    showFileLocation: () => invokeJson('document:show-location'),
    pickDesignTheme: () => invokeBinaryOut('document:pick-theme', {}, false),
    saveDesignFile: (kind, title, bytes) => invokeBinaryIn('document:save-design', { kind, title }, bytes),
    confirm: title => invokeJson('document:confirm', { title }),
    image: () => invokeBinaryOut('document:image', {}, true),
    model3D: () => invokeBinaryOut('document:model-3d', {}, true),
    screenshotSources: () => invokeJson('document:screenshot-sources'),
    screenshot: id => invokeBinaryOut('document:screenshot', { id }, true),
    csv: () => invokeBinaryOut('document:csv', {}, true),
    thesaurus: (text, language) => invokeJson('document:thesaurus', { text, language }),
    printers: () => invokeJson('document:printers'),
    printerProperties: name => invokeJson('document:printer-properties', { name }),
    preview: (html, css, background) => invokeBinaryOut('document:preview', { html, css, background }, false),
    nativeLayout: () => invokeBinaryOut('document:native-layout', {}, false),
    pdf: (title, html, css, background, native) => invokeJson('document:pdf', { title, html, css, background, native }),
    print: (html, css, options) => invokeJson('document:print', { html, css, options }),
    openLink: url => invokeJson('app:link', { url }),
    clipboard: async action => {
      if (action === 'paste') return performRichPaste();
      if (['cut', 'copy', 'selectAll'].includes(action)) {
        document.execCommand(action);
      }
      return true;
    },
    readText: () => invokeJson('app:read-clipboard-text'),
    readRichClipboard: () => invokeJson('app:read-rich-clipboard'),
    renderSmartArt: model => invokeJson('document:smart-art-render', { model }),
    copyText: text => invokeJson('app:copy-text', { text: String(text ?? '') }),
    aiGetConfig: () => invokeJson('ai:get-config'),
    aiSaveConfig: config => invokeJson('ai:save-config', { config }),
    aiListModels: config => invokeJson('ai:list-models', { config }),
    aiTestConnection: config => invokeJson('ai:test-connection', { config }),
    aiStreamStart: payload => invokeJson('ai:stream-start', { payload }),
    aiStreamAbort: requestId => invokeJson('ai:stream-abort', { requestId }),
    aiGenerateImage: payload => invokeJson('ai:generate-image', { payload }),
    onAiStreamEvent: handler => addListener('ai:stream-event', handler),
    listSystemTemplates: () => invokeJson('template:list'),
    saveSystemTemplate: template => invokeJson('template:save', { template }),
    renameSystemTemplate: (id, name, description) => invokeJson('template:rename', { id, name, description }),
    deleteSystemTemplate: id => invokeJson('template:delete', { id }),
    pickTemplateSource: directory => invokeBinaryOut('template:pick-source', { directory }, true),
    onTemplateList: handler => addListener('app:template-list', handler),
    __testControl: payload => invokeJson('test:control', payload),
  });

  Object.defineProperty(window, 'desktop', {
    configurable: false,
    enumerable: true,
    writable: false,
    value: desktopApi,
  });
})();
