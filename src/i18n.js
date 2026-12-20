/** @file i18n.js
 *  @brief AI-Word 全界面 18 语种实时无损本地化引擎：严格对齐各语种原生 Microsoft Word 功能区命名、快速样式卡片布局、字号列表、UI 字体栈与 RTL 镜像规范。
 */
import {
  CORE_WORD_18_DICT,
  EXTENDED_EN_TW_DICT,
  SUPPORTED_UI_LANGUAGES,
  TARGET_LANG_CODES,
  UI_PATTERNS,
} from './i18n-locales.js';

const STORAGE_KEY = 'ai-word-ui-language';

const LANG_META_MAP = new Map(SUPPORTED_UI_LANGUAGES.map(item => [item.code, item]));
const TARGET_INDEX_MAP = new Map(TARGET_LANG_CODES.map((code, idx) => [code, idx]));

/** @brief 供校对语言与状态栏显示的全部 18 种官方区域语言标签。 */
export const allLanguageLabels = Object.freeze(
  Object.fromEntries(SUPPORTED_UI_LANGUAGES.map(item => [item.code, item.regionName])),
);

// 按词长降序排列的子词条表，用于长复合提示语的兜底子串组合翻译
const SORTED_SUB_PHRASES = Object.keys(CORE_WORD_18_DICT)
  .filter(k => k.length >= 2)
  .sort((a, b) => b.length - a.length);

const translationCache = new Map();
const listeners = new Set();

function detectSystemUiLanguage() {
  const nav = (typeof navigator !== 'undefined' && (navigator.language || navigator.languages?.[0])) || 'zh-CN';
  const lower = String(nav).toLowerCase();
  const exact = SUPPORTED_UI_LANGUAGES.find(l => l.code.toLowerCase() === lower);
  if (exact) return exact.code;
  if (lower.startsWith('zh-hk') || lower.startsWith('zh-tw') || lower.startsWith('zh-hant')) return 'zh-TW';
  if (lower.startsWith('zh')) return 'zh-CN';
  const prefix = lower.split('-')[0];
  const byPrefix = SUPPORTED_UI_LANGUAGES.find(l => l.code.toLowerCase().startsWith(`${prefix}-`));
  return byPrefix ? byPrefix.code : 'en-US';
}

export function normalizeUiLanguageCode(code) {
  if (!code || code === 'system' || code === 'match-system') {
    return detectSystemUiLanguage();
  }
  if (LANG_META_MAP.has(code)) return code;
  const lower = String(code).toLowerCase();
  const hit = SUPPORTED_UI_LANGUAGES.find(l => l.code.toLowerCase() === lower);
  return hit ? hit.code : 'zh-CN';
}

let activePrefCode = (() => {
  try {
    return localStorage.getItem(STORAGE_KEY) || 'zh-CN';
  } catch {
    return 'zh-CN';
  }
})();

let activeLangCode = normalizeUiLanguageCode(activePrefCode);

export function getUiLanguage() {
  return activeLangCode;
}

export function getUiLanguagePreference() {
  return activePrefCode;
}

export function getUiLanguageMeta(code = activeLangCode) {
  return LANG_META_MAP.get(normalizeUiLanguageCode(code)) || SUPPORTED_UI_LANGUAGES[0];
}

export function onUiLanguageChange(fn) {
  listeners.add(fn);
  return () => listeners.delete(fn);
}

function fmt(tpl, ...args) {
  return String(tpl || '').replace(/\{(\d+)\}/g, (_, idx) => String(args[Number(idx)] ?? ''));
}

function lookupDirect(key, lang) {
  if (lang === 'zh-CN') return key;
  const idx = TARGET_INDEX_MAP.get(lang);
  if (idx !== undefined) {
    const row = CORE_WORD_18_DICT[key];
    if (row && row[idx]) return row[idx];
  }
  const ext = EXTENDED_EN_TW_DICT[key];
  if (ext) {
    if (lang === 'zh-TW') return ext[0];
    if (lang === 'en-US') return ext[1];
  }
  return null;
}

function translateCore(core, lang) {
  const direct = lookupDirect(core, lang);
  if (direct) return direct;

  if (core.includes('\n')) {
    const compact = core.replace(/\s*\n\s*/g, '');
    if (compact && compact !== core) {
      const trCompact = translateCore(compact, lang);
      if (trCompact !== compact) return trCompact;
    }
  }

  const pat = UI_PATTERNS[lang] || UI_PATTERNS['en-US'];

  // 1. 剥离尾部快捷键，如 "保存 (Ctrl+S)" / "发送 (Enter)" / "选区行内改写 (Alt+K)"
  const scMatch = core.match(/^(.+?)\s*(\((?:Ctrl|Alt|Shift|Esc|Enter|Win|F\d+)[^)]*\))([….]*)$/);
  if (scMatch) {
    return `${translateUiText(scMatch[1], lang)} ${scMatch[2]}${scMatch[3] || ''}`;
  }

  // 2. 剥离 Office 菜单助记符拆分节点尾部的左括号，如 "其他命令(" + <u>M</u> + ")…"
  const openParenMatch = core.match(/^(.+?)\s*\($/);
  if (openParenMatch && /[\u4e00-\u9fff]/.test(openParenMatch[1])) {
    const baseTr = translateUiText(openParenMatch[1], lang);
    if (baseTr !== openParenMatch[1]) return `${baseTr} (`;
  }

  // 3. 剥离 Office 菜单完整助记符与省略号/冒号，如 "高级查找(A)…" / "下一页(N)" / "中文字体(T):"
  const mnMatch = core.match(/^(.+?)\s*\(([A-Z0-9])\)(…|\.\.\.|:|：)?$/);
  if (mnMatch && /[\u4e00-\u9fff]/.test(mnMatch[1])) {
    const baseTr = translateUiText(mnMatch[1], lang);
    const tail = mnMatch[3] === '：' ? ':' : (mnMatch[3] || '');
    return `${baseTr} (${mnMatch[2]})${tail}`;
  }

  // 4. 剥离尾部省略号或冒号，如 "其他颜色…" / "更多选项..." / "缩进:"
  const puncMatch = core.match(/^(.+?)(…|\.\.\.|:|：)$/);
  if (puncMatch && /[\u4e00-\u9fff]/.test(puncMatch[1])) {
    const baseTr = translateUiText(puncMatch[1], lang);
    if (baseTr !== puncMatch[1]) {
      const punc = puncMatch[2] === '：' ? ':' : puncMatch[2];
      return `${baseTr}${punc}`;
    }
  }

  const cmAbbr = ({
    'zh-TW': '公分',
    'ru-RU': 'см',
    'ar-SA': 'سم',
    'hi-IN': 'सेमी',
    'th-TH': 'ซม.',
  })[lang] || 'cm';

  // 5. 动态参数模式匹配（纸张尺寸、边距描述、打印版式、状态栏页码、字数、未命名文档、AI 状态时间轴）
  let m;
  if ((m = core.match(/^([\d.]+)\s*厘米\s*[x×]\s*([\d.]+)\s*厘米$/i))) {
    return `${m[1]} ${cmAbbr} x ${m[2]} ${cmAbbr}`;
  }
  if ((m = core.match(/^(上|下|左|右|内|外)\s*([\d.]+)\s*厘米\s+(上|下|左|右|内|外)\s*([\d.]+)\s*厘米$/))) {
    return `${translateUiText(m[1], lang)}: ${m[2]} ${cmAbbr}   ${translateUiText(m[3], lang)}: ${m[4]} ${cmAbbr}`;
  }
  if ((m = core.match(/^每版打印\s*(\d+)\s*页$/))) {
    const n = Number(m[1]);
    const ppsMap = {
      'zh-TW': `每張 ${n} 頁`,
      'en-US': n === 1 ? '1 Page Per Sheet' : `${n} Pages Per Sheet`,
      'ja-JP': `${n} ページ/枚`,
      'ko-KR': `용지당 ${n}페이지`,
      'fr-FR': n === 1 ? '1 page par feuille' : `${n} pages par feuille`,
      'de-DE': n === 1 ? '1 Seite pro Blatt' : `${n} Seiten pro Blatt`,
      'es-ES': n === 1 ? '1 página por hoja' : `${n} páginas por hoja`,
      'pt-BR': n === 1 ? '1 Página por Folha' : `${n} Páginas por Folha`,
      'ru-RU': `${n} стр. на листе`,
      'it-IT': n === 1 ? '1 pagina per foglio' : `${n} pagine per foglio`,
      'nl-NL': n === 1 ? '1 pagina per vel' : `${n} pagina\'s per vel`,
      'pl-PL': `${n} str. na arkusz`,
      'tr-TR': `Yaprak Başına ${n} Sayfa`,
      'ar-SA': `${n} صفحة لكل ورقة`,
      'hi-IN': `${n} पृष्ठ प्रति शीट`,
      'vi-VN': `${n} trang mỗi tờ`,
      'th-TH': `${n} หน้าต่อแผ่น`,
    };
    return ppsMap[lang] || ppsMap['en-US'];
  }
  if ((m = core.match(/^共\s*(\d+)\s*页$/))) {
    const ofMap = {
      'zh-TW': `共 ${m[1]} 頁`,
      'en-US': `of ${m[1]}`,
      'ja-JP': `/ ${m[1]} ページ`,
      'ko-KR': `/ ${m[1]}페이지`,
      'fr-FR': `sur ${m[1]}`,
      'de-DE': `von ${m[1]}`,
      'es-ES': `de ${m[1]}`,
      'pt-BR': `de ${m[1]}`,
      'ru-RU': `из ${m[1]}`,
      'it-IT': `di ${m[1]}`,
      'nl-NL': `van ${m[1]}`,
      'pl-PL': `z ${m[1]}`,
      'tr-TR': `/ ${m[1]}`,
      'ar-SA': `من ${m[1]}`,
      'hi-IN': `/ ${m[1]}`,
      'vi-VN': `/ ${m[1]}`,
      'th-TH': `จาก ${m[1]}`,
    };
    return ofMap[lang] || ofMap['en-US'];
  }
  if ((m = core.match(/^键入章标题\(第\s*(\d+)\s*级\)$/))) {
    const tocMap = {
      'zh-TW': `輸入章節標題 (階層 ${m[1]})`,
      'en-US': `Type chapter title (level ${m[1]})`,
      'ja-JP': `章のタイトルを入力 (レベル ${m[1]})`,
      'ko-KR': `장 제목 입력 (수준 ${m[1]})`,
      'fr-FR': `Tapez le titre du chapitre (niveau ${m[1]})`,
      'de-DE': `Kapitelüberschrift eingeben (Ebene ${m[1]})`,
      'es-ES': `Escribir el título del capítulo (nivel ${m[1]})`,
      'pt-BR': `Digitar título do capítulo (nível ${m[1]})`,
      'ru-RU': `Введите название главы (уровень ${m[1]})`,
    };
    return tocMap[lang] || tocMap['en-US'];
  }
  if ((m = core.match(/^修改选中\s*(\d+)\s*字…$/))) {
    return lang === 'zh-TW' ? `修改選取 ${m[1]} 字…` : `Edit selected (${m[1]} chars)…`;
  }
  if ((m = core.match(/^我的系统模版（AI 模版训练(?:\s*·\s*(\d+))?）$/))) {
    const base = translateUiText('我的系统模版（AI 模版训练）', lang);
    return m[1] ? `${base} (${m[1]})` : base;
  }
  if ((m = core.match(/^第\s*(\d+)\s*页[，,\s]*共\s*(\d+)\s*页$/))) {
    return fmt(pat.pageOf, m[1], m[2]);
  }
  if ((m = core.match(/^(\d+)\s*个字$/))) {
    return fmt(pat.words, m[1]);
  }
  if ((m = core.match(/^文档(\d+)(\s*-\s*AI-Word)?$/))) {
    return `${fmt(pat.docNum, m[1])}${m[2] || ''}`;
  }
  if ((m = core.match(/^标题\s*(\d+)$/))) {
    return fmt(pat.headingNum, m[1]);
  }
  if ((m = core.match(/^(\d+)\s*列\s*(\d+)\s*行$/))) {
    return fmt(pat.tableDim, m[1], m[2]);
  }
  if ((m = core.match(/^状态\s*#(\d+)$/))) {
    return fmt(pat.stateStep, m[1]);
  }
  if ((m = core.match(/^状态\s+(.+)$/))) {
    const inner = m[1]
      .replace(/^起点/, translateUiText('起点', lang))
      .replace(/^手动/, translateUiText('手动', lang))
      .replace(/^已编辑$/, lang === 'zh-TW' ? '已編輯' : 'Edited')
      .replace(/^已撤回$/, lang === 'zh-TW' ? '已撤回' : 'Withdrawn');
    return fmt(pat.stateRatio, inner);
  }
  if ((m = core.match(/^第\s*(\d+)\s*步$/))) {
    return fmt(pat.stepN, m[1]);
  }
  if ((m = core.match(/^(\d+)\s*块\s*·\s*(\d+)\s*字(.*)$/))) {
    const rest = m[3] ? translateUiText(m[3], lang) : '';
    return fmt(pat.blocksChars, m[1], m[2], rest);
  }
  if ((m = core.match(/^AI 修改前初始文档\s*·\s*(.+)$/))) {
    const head = translateUiText('初始文档（修改前）', lang);
    return `${head} · ${translateUiText(m[1], lang)}`;
  }
  if ((m = core.match(/^手动修改暂存\s*·\s*(.+)$/))) {
    const head = translateUiText('最新手动修改', lang);
    return `${head} · ${translateUiText(m[1], lang)}`;
  }
  if ((m = core.match(/^(\d+)\s*处修改待确认$/))) {
    return fmt(pat.pendingCount, m[1]);
  }
  if ((m = core.match(/^文档改动\s*·\s*(\d+)\s*(?:处|个变动块)$/))) {
    return fmt(pat.changesCount, m[1]);
  }
  if ((m = core.match(/^已完成\s*(\d+)\s*步\s*Word\s*工作流$/))) {
    return fmt(pat.workflowDone, m[1]);
  }
  if ((m = core.match(/^正在执行工作流（第\s*(\d+)\s*步）…$/))) {
    return fmt(pat.workflowRun, m[1]);
  }
  if ((m = core.match(/^已思考\s*(.+)$/))) {
    const dur = m[1].replace(/\s*秒$/, 's');
    return fmt(pat.thoughtSec, dur);
  }
  if ((m = core.match(/^思考中（(.+)）…$/))) {
    const dur = m[1].replace(/\s*秒$/, 's');
    return fmt(pat.thinkingSec, dur);
  }
  if ((m = core.match(/^选区\s*(\d+)\s*字$/))) {
    return fmt(pat.selChars, m[1]);
  }
  if ((m = core.match(/^已接受\s*(\d+)\s*个改动块$/))) {
    return fmt(pat.acceptedToast, m[1]);
  }
  if ((m = core.match(/^已(?:撤回|还原)\s*(\d+)\s*个改动块.*$/))) {
    return fmt(pat.rejectedToast, m[1]);
  }
  if ((m = core.match(/^文档已切换至「(.+)」状态$/))) {
    return fmt(pat.restoredToast, translateUiText(m[1], lang));
  }
  if ((m = core.match(/^正在连接\s*(.+)…$/))) {
    return fmt(pat.connectingModel, m[1]);
  }

  // 5. 功能区派生词缀，如 "${label}选项" / "${label}设置" / "${label}下拉列表" / "增大${label}" / "${label}（厘米）"
  if ((m = core.match(/^(.+)选项$/)) && m[1].length <= 12) {
    const b = lookupDirect(m[1], lang);
    if (b) return fmt(pat.optionsSuffix, b);
  }
  if ((m = core.match(/^(.+)设置$/)) && m[1].length <= 12) {
    const b = lookupDirect(m[1], lang);
    if (b) return fmt(pat.settingsSuffix, b);
  }
  if ((m = core.match(/^(.+)下拉列表$/)) && m[1].length <= 12) {
    const b = lookupDirect(m[1], lang);
    if (b) return fmt(pat.dropdownSuffix, b);
  }
  if ((m = core.match(/^增大(.+)$/)) && m[1].length <= 10) {
    const b = lookupDirect(m[1], lang);
    if (b) return fmt(pat.increasePrefix, b);
  }
  if ((m = core.match(/^减小(.+)$/)) && m[1].length <= 10) {
    const b = lookupDirect(m[1], lang);
    if (b) return fmt(pat.decreasePrefix, b);
  }
  if ((m = core.match(/^(.+?)[（(]厘米[）)]$/))) {
    return fmt(pat.cmUnit, translateUiText(m[1], lang));
  }

  // 6. 对非中英法德等其他语种，若 EXTENDED_EN_TW_DICT 存在标准 Office 英文术语则优雅回退
  const extFallback = EXTENDED_EN_TW_DICT[core];
  if (extFallback) {
    return lang === 'zh-TW' ? extFallback[0] : extFallback[1];
  }

  // 7. 复合分隔短语拆分翻译（如 "页脚页码 · 页眉矢量Logo" / "原内容：..."）
  if (core.includes(' · ')) {
    return core.split(' · ').map(part => translateUiText(part, lang)).join(' · ');
  }
  if ((m = core.match(/^(原内容|更新为|调整前|调整后)：([\s\S]*)$/))) {
    return `${translateUiText(m[1], lang)}: ${m[2]}`;
  }

  // 8. 短控件标签最长子词组合兜底（仅针对长度 <= 18 的短控件名）
  if (core.length <= 18) {
    const idx = TARGET_INDEX_MAP.get(lang);
    if (idx !== undefined) {
      let out = core;
      let replaced = false;
      for (const phrase of SORTED_SUB_PHRASES) {
        if (out.includes(phrase)) {
          const rep = CORE_WORD_18_DICT[phrase]?.[idx];
          if (rep) {
            out = out.split(phrase).join(lang === 'ja-JP' || lang === 'zh-TW' ? rep : ` ${rep} `);
            replaced = true;
          }
        }
      }
      if (replaced && !/[\u4e00-\u9fff]/.test(out)) {
        return out.replace(/\s+/g, ' ').trim();
      }
    }
  }

  return core;
}

/**
 * @brief 将简体中文基准 UI 文本实时翻译为目标 Microsoft Word 官方显示语言。
 */
export function translateUiText(raw, lang = activeLangCode) {
  if (!raw || typeof raw !== 'string' || lang === 'zh-CN') return raw;
  if (!/[\u4e00-\u9fff]/.test(raw)) return raw;

  const match = raw.match(/^(\s*)([\s\S]*?)(\s*)$/);
  if (!match) return raw;
  const [, lead, core, trail] = match;
  if (!core) return raw;

  let langMap = translationCache.get(lang);
  if (!langMap) {
    langMap = new Map();
    translationCache.set(lang, langMap);
  }
  let res = langMap.get(core);
  if (res === undefined) {
    res = translateCore(core, lang);
    if (langMap.size > 6000) langMap.clear();
    langMap.set(core, res);
  }
  return `${lead}${res}${trail}`;
}

export const t = translateUiText;

// ============================================================================
// 实时可逆 DOM 本地化与文档正文保护层
// ============================================================================
const PROTECTED_DOM_SELECTOR = [
  '.ProseMirror',
  '#editor',
  '#lower-editor',
  '#doc-title-text',
  '#page-header',
  '#page-footer',
  '.word-native-page-story',
  '#watermark',
  '#story-text',
  '#story-right-text',
  '.ai-msg-user-text',
  '.ai-assistant-body',
  '.ai-thought-body',
  '.ai-live-stream-body',
  '.ai-hunk-diff-preview',
  '.recent-line strong',
  '.recent-line small',
  '.word-font-option > span',
  '[data-no-i18n]',
  'script',
  'style',
].join(',');

const TRANSLATABLE_ATTRS = ['title', 'aria-label', 'placeholder'];

let isApplyingDom = false;
let observerStarted = false;

function isProtectedElement(el) {
  if (!el || el.nodeType !== 1) return false;
  return Boolean(el.closest(PROTECTED_DOM_SELECTOR));
}

function shouldProtectTextNode(textNode) {
  const parent = textNode.parentElement;
  if (!parent) return true;
  if (isProtectedElement(parent)) return true;
  // 标题栏真实已保存文件名不翻译，仅翻译默认的 "文档1" / "AI-Word"
  if (parent.id === 'doc-title-text') {
    const base = textNode.__zhOrig !== undefined && textNode.nodeValue === textNode.__lastOut
      ? textNode.__zhOrig
      : textNode.nodeValue;
    if (base && !/^(?:文档\d+|AI-Word)$/.test(base.trim())) {
      return true;
    }
  }
  return false;
}

function localizeElementAttrs(el, lang) {
  if (!el || el.nodeType !== 1 || isProtectedElement(el)) return;
  if (!el.__i18nAttrs) el.__i18nAttrs = {};
  for (const attr of TRANSLATABLE_ATTRS) {
    const val = el.getAttribute(attr);
    if (val == null) continue;
    const rec = el.__i18nAttrs[attr];
    const orig = rec && val === rec.out ? rec.orig : val;
    const next = lang === 'zh-CN' ? orig : translateUiText(orig, lang);
    el.__i18nAttrs[attr] = { orig, out: next };
    if (next !== val) el.setAttribute(attr, next);
  }
}

function localizeTextNode(node, lang) {
  if (!node || node.nodeType !== 3 || shouldProtectTextNode(node)) return;
  const cur = node.nodeValue;
  if (!cur && node.__zhOrig === undefined) return;
  const orig = node.__zhOrig !== undefined && cur === node.__lastOut ? node.__zhOrig : cur;
  if (!orig || !orig.trim()) return;
  const next = lang === 'zh-CN' ? orig : translateUiText(orig, lang);
  node.__zhOrig = orig;
  node.__lastOut = next;
  if (next !== cur) node.nodeValue = next;
}

export function localizeDomSubtree(root = document.getElementById('app') || document.body) {
  if (!root || isApplyingDom) return;
  isApplyingDom = true;
  try {
    const lang = activeLangCode;
    if (root.nodeType === 3) {
      localizeTextNode(root, lang);
      return;
    }
    if (root.nodeType !== 1 || isProtectedElement(root)) return;

    localizeElementAttrs(root, lang);
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT);
    let current = walker.nextNode();
    while (current) {
      if (current.nodeType === 1) {
        localizeElementAttrs(current, lang);
      } else if (current.nodeType === 3) {
        localizeTextNode(current, lang);
      }
      current = walker.nextNode();
    }
  } finally {
    isApplyingDom = false;
  }
}

const RTL_CHROME_SELECTORS = [
  '.tab-strip',
  '#ribbon',
  '#quick-access-below',
  '#protected-view',
  '#word-active-content',
  '#backstage',
  '.status-bar',
  '#ai-sidebar',
  '#dialog',
  '#ai-settings-dialog',
  '#ai-template-dialog',
  '#popup',
  '#command-search',
];

function applyDocumentLangStyling(meta) {
  if (typeof document === 'undefined') return;
  const html = document.documentElement;
  html.lang = meta.code;
  html.dataset.uiLang = meta.code;
  html.dataset.wordTwoRowStyles = String(Boolean(meta.twoRowStyles));
  html.dataset.wordDir = meta.dir;
  html.style.setProperty('--word-ui-font', meta.uiFont);

  // 为阿拉伯语等 RTL 语种镜像 Office 功能区、后台与状态栏布局，同时保持 A4 纸张画布遵循文档自身排版方向
  for (const sel of RTL_CHROME_SELECTORS) {
    for (const el of document.querySelectorAll(sel)) {
      if (meta.dir === 'rtl') el.setAttribute('dir', 'rtl');
      else el.removeAttribute('dir');
    }
  }
}

export function setUiLanguage(prefOrCode, { persist = true, notifyListeners = true } = {}) {
  const nextPref = prefOrCode || 'zh-CN';
  const resolved = normalizeUiLanguageCode(nextPref);
  activePrefCode = nextPref === 'system' || nextPref === 'match-system' ? 'system' : resolved;
  activeLangCode = resolved;

  if (persist) {
    try {
      localStorage.setItem(STORAGE_KEY, activePrefCode);
    } catch {
      // ignore storage errors
    }
  }

  const meta = getUiLanguageMeta(activeLangCode);
  applyDocumentLangStyling(meta);

  if (notifyListeners) {
    for (const fn of listeners) {
      try { fn(activeLangCode, meta, activePrefCode); } catch {}
    }
  }

  if (typeof document !== 'undefined') {
    localizeDomSubtree(document.getElementById('app') || document.body);
  }
  return activeLangCode;
}

export function initUiI18n() {
  const meta = getUiLanguageMeta(activeLangCode);
  applyDocumentLangStyling(meta);
  localizeDomSubtree(document.getElementById('app') || document.body);

  if (!observerStarted && typeof MutationObserver !== 'undefined') {
    observerStarted = true;
    const target = document.getElementById('app') || document.body;
    const obs = new MutationObserver(mutations => {
      if (isApplyingDom) return;
      if (activeLangCode === 'zh-CN') {
        // zh-CN 默认态零额外翻译开销，但若从其他语言切回时已通过 localizeDomSubtree 全量恢复
        return;
      }
      const currentMeta = getUiLanguageMeta(activeLangCode);
      if (currentMeta.dir === 'rtl') {
        applyDocumentLangStyling(currentMeta);
      }
      for (const m of mutations) {
        if (m.type === 'childList') {
          for (const added of m.addedNodes) {
            if (added.nodeType === 1 || added.nodeType === 3) {
              localizeDomSubtree(added);
            }
          }
        } else if (m.type === 'characterData') {
          isApplyingDom = true;
          try { localizeTextNode(m.target, activeLangCode); } finally { isApplyingDom = false; }
        } else if (m.type === 'attributes' && TRANSLATABLE_ATTRS.includes(m.attributeName)) {
          isApplyingDom = true;
          try { localizeElementAttrs(m.target, activeLangCode); } finally { isApplyingDom = false; }
        }
      }
    });
    obs.observe(target, {
      subtree: true,
      childList: true,
      characterData: true,
      attributes: true,
      attributeFilter: TRANSLATABLE_ATTRS,
    });
  }
}
