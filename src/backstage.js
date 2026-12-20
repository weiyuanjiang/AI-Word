import { escapeHtml as h, getStats, templates } from './model.js';
import { getUiLanguage } from './i18n.js';
import { extractStoryRichConfig } from './header-footer-story.js';
import { $, icon, option, paintIcons } from './ui.js';
import { bindPrintPanel, detachPrintPanel, renderPrintPanel } from './backstage-print.js';
import './office-backstage.css';
/** @brief 帐户页产品信息使用发布包名称。 */
import { productName } from '../package.json';

export { readPrintOptions, updatePrintPreview } from './backstage-print.js';

const navItem = (label, glyph, section, current, action = 'openBackstage') =>
  `<button type="button" class="${current === section ? 'current' : ''}" data-action="${action}" data-arg="${section}"${current === section ? ' aria-current="page"' : ''} aria-label="${label}">${icon(glyph)}<span>${label}</span></button>`;

const tile = (label, glyph, action, arg) =>
  `<button type="button" class="office-file-tile" data-action="${action}"${arg == null ? '' : ` data-arg="${h(arg)}"`}>${icon(glyph)}<strong>${h(label)}</strong></button>`;

const filePlace = (label, glyph, action, arg, active = false) =>
  `<button type="button" class="file-place${active ? ' active' : ''}" data-action="${action}"${arg == null ? '' : ` data-arg="${h(arg)}"`}>${icon(glyph)}<span>${h(label)}</span></button>`;

const fileAction = (label, glyph, action, arg, disabled = false) =>
  `<button type="button" class="office-file-action" data-action="${action}"${arg == null ? '' : ` data-arg="${h(arg)}"`}${disabled ? ' disabled' : ''}>${icon(glyph)}${h(label)}</button>`;

function folderPath(path) {
  const index = Math.max(path.lastIndexOf('\\'), path.lastIndexOf('/'));
  if (index < 0) return '';
  const parent = path.slice(0, index);
  return index === 0 || /^[a-z]:$/i.test(parent) ? path.slice(0, index + 1) : parent;
}

function renderSystemTemplateArt(tpl) {
  const bp = tpl?.structureBlueprint || {};
  const sp = tpl?.styleSpec || {};
  const headerRich = extractStoryRichConfig(tpl?.layout || {}, 'header', 'default');
  const titleColor = sp.title?.color || '#111827';
  const hasLogo = Boolean(headerRich.hasLogo && headerRich.logoSrc);
  return `
    <span class="template-art system-tpl-art${bp.hasRedHeaderRule ? ' is-red-header' : ''}" aria-hidden="true">
      <span class="sys-tpl-hdr">
        ${hasLogo ? `<img class="sys-tpl-logo" src="${h(headerRich.logoSrc)}" alt="">` : '<span class="sys-tpl-hdr-dot"></span>'}
        <span class="sys-tpl-hdr-line"></span>
      </span>
      <span class="sys-tpl-title" style="--sys-tpl-title:${h(titleColor)}"></span>
      ${bp.hasRedHeaderRule ? '<span class="sys-tpl-red-rule"></span>' : ''}
      <span class="sys-tpl-lines"><i></i><i></i><i></i></span>
      <span class="sys-tpl-grid"><i></i><i></i><i></i><i></i></span>
      ${tpl?.badge ? `<span class="sys-tpl-badge">${h(tpl.badge)}</span>` : ''}
    </span>
  `;
}

function systemTemplatesSection(state, { compact = false } = {}) {
  const sysList = Array.isArray(state?.systemTemplates) ? state.systemTemplates : [];
  const visibleList = compact ? sysList.slice(0, 4) : sysList;
  const trainCard = `
    <div class="template-card-wrap">
      <button class="template-card is-train-cta" type="button" data-action="openTemplateTrainer" title="导入历史 Word 文档或提取当前文档样式，由 AI 整理保存为系统模版">
        <span class="template-art train-tpl-art" aria-hidden="true">${icon('Sparkles')}</span>
        <strong>+ AI 模版训练</strong>
        <small class="sys-tpl-sub">提取历史文档样式</small>
      </button>
    </div>
  `;
  const cards = visibleList.map(tpl => `
    <div class="template-card-wrap is-system-tpl" data-template-name="${h(tpl.name)} ${h(tpl.badge || '')} ${h(tpl.description || '')}">
      <button class="template-card" type="button" data-action="newFromSystemTemplate" data-arg="${h(tpl.id)}" title="${h(tpl.description || tpl.name)}">
        ${renderSystemTemplateArt(tpl)}
        <strong>${h(tpl.name)}</strong>
        ${tpl.description ? `<small class="sys-tpl-sub">${h(tpl.description)}</small>` : ''}
      </button>
      <div class="sys-tpl-actions">
        <button type="button" class="sys-tpl-act" data-action="renameSystemTemplate" data-arg="${h(tpl.id)}" title="重命名模版" aria-label="重命名 ${h(tpl.name)}">${icon('Pencil')}</button>
        <button type="button" class="sys-tpl-act is-danger" data-action="deleteSystemTemplate" data-arg="${h(tpl.id)}" title="删除模版" aria-label="删除 ${h(tpl.name)}">${icon('Trash2')}</button>
      </div>
    </div>
  `).join('');

  if (compact && !sysList.length) {
    return `<div class="sys-tpl-section is-compact"><div class="sys-tpl-head"><h3>系统模版（AI 模版训练）</h3><button type="button" class="link-button" data-action="openTemplateTrainer">${icon('Sparkles')} 训练历史 Word 模版</button></div></div>`;
  }
  return `
    <div class="sys-tpl-section${compact ? ' is-compact' : ''}">
      <div class="sys-tpl-head">
        <h3>我的系统模版（AI 模版训练${sysList.length ? ` · ${sysList.length}` : ''}）</h3>
        <button type="button" class="link-button" data-action="openTemplateTrainer">${icon('Sparkles')} 训练 / 管理模版</button>
      </div>
      <div class="template-gallery sys-template-gallery">
        ${trainCard}${cards}
      </div>
    </div>
  `;
}

function templateGallery() {
  return `<div class="template-gallery">${templates.map((template, index) => `<button class="template-card" type="button" data-template-name="${h(template.name)}" data-action="new" data-arg="${index}"><span class="template-art ${template.icon}" aria-hidden="true"></span><strong>${h(template.name)}</strong></button>`).join('')}</div>`;
}

function searchBox(placeholder, id) {
  return `<label class="recent-search">${icon('Search')}<input id="${id}" type="search" placeholder="${placeholder}" aria-label="${placeholder}" autocomplete="off"></label>`;
}

function recentList(screen) {
  const detailed = screen === 'open';
  const tabs = detailed ? [['all','文档'],['folders','文件夹']] : [['all','最近'],['pinned','收藏夹']];
  return `<div class="recent-toolbar${detailed ? ' open-recent-toolbar' : ''}">
    <div class="recent-tabs">${tabs.map(([arg,label]) => `<button type="button" data-action="recentFilter" data-arg="${arg}">${label}</button>`).join('')}</div>
    ${searchBox('搜索文件', 'file-filter')}
    </div><div class="recent-label"><span>名称</span><span></span><span>${detailed ? '修改日期' : '已修改日期'}</span></div>
    <div id="recent-documents"></div>`;
}

function recentDate(value) {
  const date = new Date(value);
  if (!Number.isFinite(date.getTime())) return '';
  try {
    return new Intl.DateTimeFormat(getUiLanguage(), { month: 'long', day: 'numeric' }).format(date);
  } catch {
    return new Intl.DateTimeFormat('zh-CN', { month: 'long', day: 'numeric' }).format(date);
  }
}

function recentDocument(entry) {
  const { name, path, date, pinned } = entry;
  return `<div class="recent-line">
    <button class="recent-open" type="button" data-action="openRecent" data-arg="${h(path)}" title="${h(path)}"><span class="doc-mini"></span><span><b>${h(name)}</b><small>${h(folderPath(path))}</small></span></button>
    <button type="button" class="recent-pin${pinned ? ' pinned' : ''}" data-action="pin" data-arg="${h(path)}" aria-label="${pinned ? '取消收藏' : '收藏'}" title="${pinned ? '取消收藏' : '收藏'}">${icon('Star')}</button><span>${h(recentDate(date))}</span>
    </div>`;
}

function recentFolder(entry, action = 'open') {
  const folder = folderPath(entry.path);
  const label = folder.split(/[\\/]/).pop() || folder;
  return `<div class="recent-line recent-folder-line">
    <button class="recent-open" type="button" data-action="${action}" data-arg="${h(folder)}" title="${h(folder)}">${icon('FolderOpen')}<span><b>${h(label)}</b><small>${h(folder)}</small></span></button>
    <span></span><span>${h(recentDate(entry.date))}</span></div>`;
}

function folderEntries(entries) {
  const unique = new Map();
  for (const entry of entries) {
    const folder = folderPath(entry.path).toLocaleLowerCase();
    if (!unique.has(folder)) unique.set(folder, entry);
  }
  return [...unique.values()];
}

export function renderRecent(state, root) {
  const query = ($('#file-filter', root)?.value || '').trim().toLocaleLowerCase();
  const container = $('#recent-documents', root);
  if (!container) return;
  const mode = state.recentFilter || 'all';
  for (const filter of root.querySelectorAll('[data-action="recentFilter"]')) {
    filter.classList.toggle('current', filter.dataset.arg === mode);
  }
  const entries = (state.recent || []).filter(entry => typeof entry.path === 'string' && typeof entry.name === 'string');
  const searchFile = entry => entry.name.toLocaleLowerCase().includes(query) || folderPath(entry.path).toLocaleLowerCase().includes(query);
  /// 最近文档数量限制仅应用于普通列表，收藏项可以单独访问。
  const count=Number.isFinite(Number(state.prefs.recentCount))?Math.max(0,Number(state.prefs.recentCount)):50;
  const candidates=entries.filter(entry=>searchFile(entry)&&(mode!=='pinned'||entry.pinned));
  const recentSet=new Set(candidates.filter(entry=>!entry.pinned).slice(0,count));
  const documents = candidates.filter(entry=>entry.pinned||recentSet.has(entry));
  if (mode === 'folders') {
    const folders = folderEntries(entries).filter(entry => folderPath(entry.path).toLocaleLowerCase().includes(query));
    container.innerHTML = folders.map(entry => recentFolder(entry)).join('');
  } else if (mode === 'shared') container.innerHTML = '';
  else if (state.backstage === 'open' && mode === 'all' && !query) {
    const pinned = documents.filter(item => item.pinned);
    const recent = documents.filter(item => !item.pinned);
    const sections = [['收藏夹', pinned], ['最近', recent]];
    container.innerHTML = sections.filter(([,items]) => items.length).map(([title,items]) =>
      `<div class="office-recent-group"><h3>${title}</h3>${items.map(recentDocument).join('')}</div>`).join('');
  } else container.innerHTML = documents.map(recentDocument).join('');
  if (!container.innerHTML) {
    const empty = query ? '未找到匹配的项目。' : mode === 'shared' ? '当前没有共享文档。' :
      mode === 'pinned' ? '收藏的文档将显示在这里。' : mode === 'folders' ? '最近打开的文件夹将显示在这里。' : '最近打开的文档将显示在这里。';
    container.innerHTML = `<p class="recent-empty">${empty}</p>`;
  }
  paintIcons(container);
}

function homePanel(state) {
  return `<div class="backstage-section-title"><h2>${icon('ChevronDown')}新建</h2><div style="display:flex;gap:14px;align-items:center;"><button type="button" class="link-button" data-action="openTemplateTrainer">${icon('Sparkles')} AI 模版训练</button><button type="button" class="link-button" data-action="openBackstage" data-arg="new">更多模板 ${icon('ArrowRight')}</button></div></div>${templateGallery()}${systemTemplatesSection(state, { compact: true })}${recentList('home')}`;
}

function newPanel(state) {
  return `<h1>新建</h1><div class="office-template-search">${searchBox('搜索模板', 'template-search')}</div>${systemTemplatesSection(state, { compact: false })}<div class="sys-tpl-head is-builtin"><h3>内置基础模板</h3></div>${templateGallery()}<p id="template-empty" class="recent-empty" hidden>未找到匹配的模板。</p>`;
}

function openPanel(state) {
  return `<h1>打开</h1><div class="office-file-split">
    <nav class="office-file-places" aria-label="打开位置">
      ${filePlace('最近', 'Clock3', 'recentFilter', 'all', true)}
      ${filePlace('这台电脑', 'Monitor', 'open')}
      <div class="file-places-rule"></div>
      ${filePlace('浏览', 'FolderOpen', 'open')}
    </nav>
    <div class="office-file-directory">${recentList('open')}${state.recovery ? `<div class="office-recover">${fileAction('恢复未保存的文档', 'History', 'restore')}</div>` : ''}</div>
  </div>`;
}

function savePanel(state) {
  const title = state.document.title;
  /// 已有文档沿用原格式，新文档使用选项中的默认格式。
  const macroEnabled = (state.document.format || state.prefs.defaultSaveFormat) === 'docm';
  const entries = folderEntries(state.recent || []);
  return `<h1>另存为</h1><div class="office-file-split">
    <nav class="office-file-places" aria-label="保存位置">
      ${filePlace('最近', 'Clock3', 'openBackstage', 'saveAs', true)}
      ${filePlace('这台电脑', 'Monitor', 'saveFromBackstage')}
      <div class="file-places-rule"></div>
      ${filePlace('浏览', 'FolderOpen', 'saveFromBackstage')}
    </nav>
    <div class="office-file-directory office-save-directory">
      <div class="office-save-row">
        <div class="office-save-inputs">
          <input id="save-name" type="text" value="${h(title)}" placeholder="在此处输入文件名" aria-label="文件名" autocomplete="off">
          <select id="save-format" aria-label="保存类型">${option('Word 文档 (*.docx)','docx',!macroEnabled)}${option('Word 启用宏的文档 (*.docm)','docm',macroEnabled)}${option('Word 97–2003 文档 (*.doc)','doc')}${option('RTF 格式 (*.rtf)','rtf')}${option('OpenDocument 文本 (*.odt)','odt')}${option('纯文本 (*.txt)','txt')}</select>
        </div>
        ${fileAction('保存', 'Save', 'saveFromBackstage')}
      </div>
      <div class="office-more-save"><button type="button" class="link-button" data-action="saveFromBackstage">更多选项...</button></div>
      <div class="recent-label"><span>名称</span><span></span><span>修改日期</span></div>
      ${entries.length ? entries.map(entry => recentFolder(entry,'saveFromBackstage')).join('') : '<p class="recent-empty">在本机选择保存位置。</p>'}
    </div>
  </div>`;
}

function formatText(node) {
  if (typeof node?.text === 'string') return node.text;
  return node?.content?.map(formatText).join(' ') || '';
}

function infoBlock(label, glyph, name, description, action, arg) {
  return `<article class="office-info-block">${tile(label,glyph,action,arg)}<div><h2>${name}</h2><p>${h(description)}</p></div></article>`;
}

function infoPanel(state) {
  const doc = state.document;
  const filename = doc.path || doc.source || '';
  const properties = [
    ['大小', Number.isFinite(doc.fileSize) ? `${Math.max(1, Math.round(doc.fileSize / 1024))} KB` : ''],
    ['页数', state.pages || 1],
    ['字数', getStats(formatText(doc.content)).words],
    ['标题', doc.title],
    ['纸张', doc.layout.size],
  ].filter(([,value]) => value !== '');
  return `<h1>信息</h1>${filename ? `<div class="office-file-path"><strong>${h(doc.title)}</strong><small>${h(filename)}</small><div>${fileAction('复制路径','Copy','copyPath')}${state.canShowFile ? fileAction('打开文件位置', 'FolderOpen', 'showFileLocation') : ''}</div></div>` : ''}
    <div class="office-info-layout">
      <div class="office-info-commands">
        ${infoBlock('保护文档', 'LockKeyhole', '保护文档', state.restricted ? '编辑限制已启用。' : '控制其他人可以对此文档所做的更改类型。', 'restrict')}
        ${infoBlock('检查问题', 'FileCheck2', '检查文档', '检查文档的辅助功能。', 'accessibility')}
        ${infoBlock('管理文档', 'Files', '管理文档', state.recovery ? '查看可恢复的未保存文档。' : '打开最近使用的文档。', state.recovery ? 'restore' : 'openBackstage', state.recovery ? undefined : 'open')}
      </div>
      <div class="office-info-props">
        <section><h2>属性</h2><dl>${properties.map(([key,value]) => `<dt>${h(key)}</dt><dd>${h(value)}</dd>`).join('')}</dl></section>
        <section><h2>相关人员</h2><dl><dt>作者</dt><dd>${h(doc.author || state.prefs.author || '作者')}</dd></dl></section>
      </div>
    </div>`;
}

function exportPanel() {
  return `<h1>导出</h1><div class="office-file-split">
    <nav class="office-file-places" aria-label="导出类型">${filePlace('创建 PDF/XPS 文档', 'FileText', 'openBackstage', 'export', true)}${filePlace('更改文件类型', 'Save', 'openBackstage', 'saveAs')}</nav>
    <section class="office-file-directory"><h2>创建 PDF/XPS 文档</h2><p>保留页面布局和格式。</p><div class="office-file-tiles">${tile('创建 PDF','FileOutput','exportPdf')}${tile('创建 XPS','FileOutput','exportXps')}</div></section>
  </div>`;
}

function accountPanel(state) {
  const choices = [['system','使用系统设置'], ['light','白色'], ['dark','深灰色']];
  /// 产品信息和关于入口共享应用发布名称。
  return `<h1>帐户</h1><div class="office-info-layout">
    <div><h2>用户信息</h2><div class="office-account-user">${icon('CircleUserRound')}<span>${h(state.prefs.author || '作者')}</span></div>
      <label class="property-field">应用主题<select data-change="theme" aria-label="应用主题">${choices.map(([key,label]) => option(label,key,key===state.prefs.theme)).join('')}</select></label>
    </div><div><h2>产品信息</h2><p>${h(productName)}</p>${tile(`关于 ${productName}`, 'Info', 'about')}</div>
  </div>`;
}

function bindBackstage(state, root) {
  bindPrintPanel(state, root);
  const filter = $('#template-search', root);
  if (filter) {
    filter.oninput = () => {
      const query = filter.value.trim().toLocaleLowerCase();
      const cards = [...root.querySelectorAll('[data-template-name]')];
      for (const card of cards) card.hidden = !(card.dataset.templateName || '').toLocaleLowerCase().includes(query);
      $('#template-empty', root).hidden = !cards.every(card => card.hidden);
    };
  }
  const name = $('#save-name', root);
  if (name) {
    name.onkeydown = event => {
      if (event.key === 'Enter') {
        event.preventDefault();
        $('.office-save-row button', root)?.click();
      }
    };
  }
}

export function renderBackstage(state, root) {
  detachPrintPanel(root);
  const section = state.backstage;
  const filed = state.open;
  const navigation = [
    navItem('开始','House','home',section), navItem('新建','CirclePlus','new',section), navItem('打开','FolderOpen','open',section),
  ];
  if (filed) {
    navigation.push('<div class="rule"></div>',
      navItem('信息','Info','info',section), navItem('保存','Save','save',section,'save'),
      navItem('另存为','SaveAll','saveAs',section), navItem('打印','Printer','print',section),
      navItem('导出','ArrowUpFromLine','export',section), navItem('关闭','FolderClosed','close',section,'closeDocument'));
  }
  const screens = { home: homePanel, new: newPanel, open: openPanel, info: infoPanel, saveAs: savePanel, print: renderPrintPanel,
    export: exportPanel, account: accountPanel };
  root.innerHTML = `<nav class="backstage-nav${filed ? ' filed' : ''}" aria-label="文件"><div>
    ${filed ? navItem('返回','CircleArrowLeft','return',section,'returnEditor') : ''}${navigation.join('')}</div>
    <div><div class="rule"></div>${navItem('帐户','UserRound','account',section)}${navItem('选项','ListChecks','options',section,'options')}</div>
    </nav><section class="backstage-inner office-${h(section || 'home')}-panel">${(screens[section] || screens.home)(state)}</section>`;
  renderRecent(state, root);
  paintIcons(root);
  bindBackstage(state, root);
}
