/** @file ai-ui.js
 *  @brief 极简 Cursor 风格 AI 侧边栏、两栏式多服务商 API 设置、模型下拉菜单与行内编辑浮窗控制器。
 */
import { escapeHtml as h, clamp } from './model.js';
import { $, icon, paintIcons } from './ui.js';
import {
  streamDiffIntoRange,
  streamWordBlocks,
} from './ai-diff.js';
import {
  AI_PROVIDERS,
  activeModelLabel,
  bindAiStreamEvents,
  buildAgentMessages,
  buildFastInlineRewriteMessages,
  classifyModelVendor,
  createDefaultAiConfig,
  getActiveEndpoint,
  getConfiguredModelGroups,
  getConfiguredVendorGroups,
  groupModelsByVendor,
  normalizeAiConfig,
  parseMarkdownToWordBlocks,
  parseStructuredEditResponse,
  providerById,
  runApiStream,
} from './ai-engine.js';
import { createAiStageStore } from './ai-stage.js';
import { WORD_SKILLS, getAllAvailableSkills, getSkillById, resolvePromptSkill } from './ai-skills.js';
import {
  buildTemplateStarterContent,
  compileTemplateAiRules,
  extractTemplateFromDocument,
  refineTemplateWithAi,
} from './ai-template-trainer.js';
import { extractStoryRichConfig } from './header-footer-story.js';
import { runWordAgentTask } from './ai-agent.js';
import { listTopLevelBlocks } from './ai-word-tools.js';

const QUICK_ACTIONS = [
  { icon: 'PenLine', label: '起草文稿', prefill: '请帮我起草一份' },
  { icon: 'WandSparkles', label: '润色全文', skillId: 'word-pro', prompt: '请对当前文档内容进行专业润色，使表达更流畅准确' },
  { icon: 'Sparkles', label: '优化排版', skillId: 'format-only', prompt: '请保持原文内容不变，对当前文档进行规范美观的 Word 排版优化' },
  { icon: 'ListChecks', label: '总结要点', mode: 'ask', prompt: '请提炼并总结当前文档的核心要点' },
];

const ATTACHED_IMAGE_ACTIONS = [
  { label: '插入到文档', prompt: '请将我发送的图片插入到当前文档合适位置，保持原图清晰宽高比，并附上规范的居中图题。' },
  { label: '四周环绕混排', prompt: '请将我发送的图片以四周型文字环绕（wrapMode:"square", 右侧停靠左文右图）方式插入到当前段落旁。' },
  { label: '设为页眉 Logo', prompt: '请将我发送的图片直接嵌入文档页眉作为左侧 Logo 图标，并开启精致页眉分隔横线。' },
  { label: '识图还原为 Word', prompt: '请仔细识别这张图片中的标题层级、正文段落与表格数据，1:1 还原为原生可编辑的 Word 文档结构。' },
];

const INLINE_PRESETS = [
  { label: '润色', prompt: '润色这段文字，使表达更专业流畅' },
  { label: '正式', prompt: '改写为更正式的商务书面语' },
  { label: '精简', prompt: '精简这段文字，保留核心意思' },
  { label: '扩写', prompt: '适度扩写这段文字，补充细节' },
  { label: '英文', prompt: '将这段文字翻译为地道英文' },
];

function renderMarkdown(raw) {
  const src = String(raw || '').replace(/\r\n?/g, '\n').trim();
  if (!src) return '';
  const inline = text => h(text)
    .replace(/`([^`]+)`/g, '<code>$1</code>')
    .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
    .replace(/\*([^*\n]+)\*/g, '<em>$1</em>');

  const isTableSep = line => /^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)+\|?\s*$/.test(line);
  const splitTableRow = line => line.trim().replace(/^\|/, '').replace(/\|$/, '').split('|').map(c => c.trim());

  const lines = src.split('\n');
  const html = [];
  let i = 0;

  while (i < lines.length) {
    const trimmed = lines[i].trim();
    if (!trimmed) {
      i++;
      continue;
    }

    if (trimmed.startsWith('```')) {
      const codeLines = [];
      i++;
      while (i < lines.length && !lines[i].trim().startsWith('```')) {
        codeLines.push(lines[i]);
        i++;
      }
      if (i < lines.length) i++;
      html.push(`<pre class="ai-md-pre"><code>${h(codeLines.join('\n'))}</code></pre>`);
      continue;
    }

    if (trimmed.includes('|') && i + 1 < lines.length && isTableSep(lines[i + 1])) {
      const headers = splitTableRow(trimmed);
      i += 2;
      const bodyRows = [];
      while (i < lines.length && lines[i].trim().includes('|') && !isTableSep(lines[i])) {
        const cells = splitTableRow(lines[i]);
        if (cells.some(Boolean)) bodyRows.push(cells);
        i++;
      }
      const thead = `<thead><tr>${headers.map(c => `<th>${inline(c)}</th>`).join('')}</tr></thead>`;
      const tbody = bodyRows.length
        ? `<tbody>${bodyRows.map(r => `<tr>${headers.map((_, idx) => `<td>${inline(r[idx] ?? '')}</td>`).join('')}</tr>`).join('')}</tbody>`
        : '';
      html.push(`<div class="ai-md-table-wrap"><table class="ai-md-table">${thead}${tbody}</table></div>`);
      continue;
    }

    const headingMatch = trimmed.match(/^(#{1,4})\s+(.+)$/);
    if (headingMatch) {
      const lvl = Math.min(4, headingMatch[1].length + 2);
      html.push(`<h${lvl} class="ai-md-heading">${inline(headingMatch[2].trim())}</h${lvl}>`);
      i++;
      continue;
    }

    if (/^>\s?/.test(trimmed)) {
      const qLines = [];
      while (i < lines.length && /^>\s?/.test(lines[i].trim())) {
        qLines.push(inline(lines[i].trim().replace(/^>\s?/, '')));
        i++;
      }
      html.push(`<blockquote class="ai-md-quote">${qLines.join('<br>')}</blockquote>`);
      continue;
    }

    if (/^[-*•]\s+/.test(trimmed)) {
      const items = [];
      while (i < lines.length && /^[-*•]\s+/.test(lines[i].trim())) {
        items.push(`<li>${inline(lines[i].trim().replace(/^[-*•]\s+/, ''))}</li>`);
        i++;
      }
      html.push(`<ul>${items.join('')}</ul>`);
      continue;
    }

    if (/^\d+[.)、]\s+/.test(trimmed)) {
      const items = [];
      while (i < lines.length && /^\d+[.)、]\s+/.test(lines[i].trim())) {
        items.push(`<li>${inline(lines[i].trim().replace(/^\d+[.)、]\s+/, ''))}</li>`);
        i++;
      }
      html.push(`<ol>${items.join('')}</ol>`);
      continue;
    }

    const pLines = [];
    while (
      i < lines.length
      && lines[i].trim()
      && !lines[i].trim().startsWith('```')
      && !(lines[i].trim().includes('|') && i + 1 < lines.length && isTableSep(lines[i + 1]))
      && !/^(#{1,4})\s+/.test(lines[i].trim())
      && !/^>\s?/.test(lines[i].trim())
      && !/^[-*•]\s+/.test(lines[i].trim())
      && !/^\d+[.)、]\s+/.test(lines[i].trim())
    ) {
      pLines.push(inline(lines[i].trim()));
      i++;
    }
    if (pLines.length) {
      html.push(`<p>${pLines.join('<br>')}</p>`);
    }
  }

  return html.join('');
}

function formatTime(ts) {
  const date = new Date(ts);
  return `${String(date.getHours()).padStart(2, '0')}:${String(date.getMinutes()).padStart(2, '0')}`;
}

export function createAiWorkspace(host) {
  const { desktop, getEditor, isEditable, isOpen, notify, hideMiniToolbar } = host;
  bindAiStreamEvents(desktop);
  const stage = createAiStageStore(host);

  const toggleBtn = $('#ai-toggle-btn');
  const toggleBadge = $('#ai-toggle-badge');
  const resizer = $('#ai-resizer');
  const sidebar = $('#ai-sidebar');
  const reviewBar = $('#ai-canvas-review-bar');
  const inlineBar = $('#ai-inline-bar');
  const settingsDialog = $('#ai-settings-dialog');
  const templateDialog = $('#ai-template-dialog');

  const uiState = {
    open: true,
    width: 368,
    mode: 'agent', // 'agent' | 'ask'
    activeSkillId: 'word-pro',
    skillMenuOpen: false,
    skillQuery: '',
    config: createDefaultAiConfig(),
    sessions: [],
    currentSessionId: '',
    historyOpen: false,
    checkpointsOpen: false,
    modelMenuOpen: false,
    modelSearch: '',
    modelVendorTab: '',
    refreshingProvider: '',
    streaming: false,
    abortController: null,
    useSelection: true,
    capturedSelection: null,
    pendingImages: [],
    activeHunkId: '',
    inline: {
      open: false,
      from: 0,
      to: 0,
      text: '',
      hunkId: '',
      lastPrompt: '',
      status: 'idle',
      streaming: false,
    },
    trainer: {
      draft: null,
      editingId: '',
      organizing: false,
      saving: false,
      statusMsg: '',
      errorMsg: '',
      renamingId: '',
    },
    hunkRecords: new Map(),
  };

  let internalDocSyncDepth = 0;
  const getSystemTemplates = () => host.getSystemTemplates?.() || [];

  function createSession() {
    const id = crypto.randomUUID();
    const session = {
      id,
      title: '新对话',
      createdAt: Date.now(),
      messages: [],
      initialCheckpoint: null,
      manualCheckpoint: null,
      activeCheckpointId: '',
      divergedFromActive: false,
      hasGenuineManualEdit: false,
    };
    uiState.sessions.unshift(session);
    if (uiState.sessions.length > 20) uiState.sessions.length = 20;
    uiState.currentSessionId = id;
    return session;
  }

  function currentSession() {
    return uiState.sessions.find(s => s.id === uiState.currentSessionId) || createSession();
  }

  function captureTurnCheckpoint({ kind = 'turn', stepNum = 1, msgId = '', parentCheckpointId = '', label = '', promptSummary = '' } = {}) {
    const settled = stage.buildSettledDocumentSnapshot?.();
    if (!settled) return null;
    return Object.freeze({
      id: crypto.randomUUID(),
      kind,
      stepNum,
      msgId,
      parentCheckpointId,
      label,
      promptSummary,
      blockCount: settled.blockCount,
      charCount: settled.charCount,
      fingerprint: settled.fingerprint,
      snapshot: settled.snapshot,
      ts: Date.now(),
    });
  }

  function ensureSessionInitialCheckpoint(session = currentSession()) {
    if (!session || session.initialCheckpoint) return;
    const initCkpt = captureTurnCheckpoint({
      kind: 'initial',
      stepNum: 0,
      parentCheckpointId: '',
      label: '初始文档（修改前）',
      promptSummary: '首次 AI 修改前的原始状态',
    });
    if (initCkpt) {
      session.initialCheckpoint = initCkpt;
      if (!session.activeCheckpointId) session.activeCheckpointId = initCkpt.id;
    }
  }

  function getTurnCheckpoints(session = currentSession()) {
    if (!session?.messages?.length) return [];
    return session.messages
      .filter(m => m.role === 'assistant' && m.checkpoint?.snapshot)
      .map(m => m.checkpoint);
  }

  function getAllSessionCheckpoints(session = currentSession()) {
    const turnCkpts = getTurnCheckpoints(session);
    if (!turnCkpts.length) return [];
    const list = [];
    if (session.initialCheckpoint?.snapshot) list.push(session.initialCheckpoint);
    list.push(...turnCkpts);
    if (session.manualCheckpoint?.snapshot) list.push(session.manualCheckpoint);
    return list;
  }

  function findSessionCheckpoint(session, checkpointId) {
    if (!session || !checkpointId) return null;
    return getAllSessionCheckpoints(session).find(c => c.id === checkpointId) || null;
  }

  function collectAppliedCheckpointIds(session, activeCkpt) {
    const applied = new Set();
    if (!session || !activeCkpt) return applied;
    const byId = new Map(getAllSessionCheckpoints(session).map(c => [c.id, c]));
    let cur = activeCkpt;
    let guard = 0;
    while (cur && guard++ < 200) {
      applied.add(cur.id);
      cur = cur.parentCheckpointId ? byId.get(cur.parentCheckpointId) : null;
    }
    return applied;
  }

  function recordAssistantTurnCheckpoint(session, assistantMsg, promptSummary = '', parentCheckpointId = '') {
    if (!session || !assistantMsg) return null;
    const existingTurns = session.messages.filter(m => m.role === 'assistant' && m.checkpoint && m.id !== assistantMsg.id).length;
    const stepNum = existingTurns + 1;
    const cleanSum = String(promptSummary || '').replace(/\s+/g, ' ').trim().slice(0, 34) || `第 ${stepNum} 次 AI 修改`;
    const effectiveParentId = parentCheckpointId || session.activeCheckpointId || session.initialCheckpoint?.id || '';
    const ckpt = captureTurnCheckpoint({
      kind: 'turn',
      stepNum,
      msgId: assistantMsg.id,
      parentCheckpointId: effectiveParentId,
      label: `第 ${stepNum} 步`,
      promptSummary: cleanSum,
    });
    if (!ckpt) return null;
    assistantMsg.checkpoint = ckpt;
    session.activeCheckpointId = ckpt.id;
    session.divergedFromActive = false;
    session.hasGenuineManualEdit = false;
    session.manualCheckpoint = null;
    return ckpt;
  }

  /**
   * @brief 将当前实时画布状态与会话中的所有不可变检查点比对同步（绝不覆盖任何已生成的 AI 步骤快照）。
   * 当用户点击「拒绝」、单块「✕」、对比原样「⇄」或按 Ctrl+Z 撤回改动后，自动定位到匹配的早期节点或标记已偏离，使最新的「还原到此」立即激活可点并支持随时 100% 重新应用后续改动。
   */
  function syncActiveCheckpointWithLiveCanvas(session = currentSession(), { markGenuineManualEdit = false } = {}) {
    const turnCkpts = getTurnCheckpoints(session);
    if (!session || !turnCkpts.length) return false;

    const hasPreview = Boolean(stage.hasPreviewOriginal?.());
    const live = hasPreview
      ? stage.buildActualLiveSnapshot?.()
      : stage.buildSettledDocumentSnapshot?.();
    if (!live) return false;

    const prevActiveId = session.activeCheckpointId;
    const prevDiverged = session.divergedFromActive;

    const currentActive = findSessionCheckpoint(session, session.activeCheckpointId);
    if (currentActive && currentActive.fingerprint === live.fingerprint) {
      session.divergedFromActive = false;
      session.hasGenuineManualEdit = false;
      return prevDiverged !== session.divergedFromActive;
    }

    const candidates = [
      ...[...turnCkpts].reverse(),
      ...(session.manualCheckpoint?.snapshot ? [session.manualCheckpoint] : []),
      ...(session.initialCheckpoint?.snapshot ? [session.initialCheckpoint] : []),
    ];
    const matched = candidates.find(c => c.fingerprint === live.fingerprint) || null;
    if (matched) {
      session.activeCheckpointId = matched.id;
      session.divergedFromActive = false;
      session.hasGenuineManualEdit = false;
    } else {
      session.divergedFromActive = true;
      if (markGenuineManualEdit) {
        session.hasGenuineManualEdit = true;
      }
    }

    return prevActiveId !== session.activeCheckpointId || prevDiverged !== session.divergedFromActive;
  }

  function restoreToCheckpoint(checkpointId) {
    if (uiState.streaming || uiState.inline.streaming) {
      notify('请先等待当前 AI 处理完成');
      return false;
    }
    if (!isOpen() || !isEditable()) {
      notify('当前文档为只读状态，无法切换版本状态');
      return false;
    }
    const session = currentSession();
    const target = findSessionCheckpoint(session, checkpointId);
    if (!target?.snapshot) return false;

    // 仅当用户在检查点之上真正手动键入/修改了新内容（而非点击拒绝或 Ctrl+Z 撤回）时，才自动暂存「最新手动修改」防丢
    if (session.hasGenuineManualEdit && session.divergedFromActive && !stage.hasPending()) {
      const live = stage.buildActualLiveSnapshot?.() || stage.buildSettledDocumentSnapshot?.();
      if (live && !getAllSessionCheckpoints(session).some(c => c.fingerprint === live.fingerprint)) {
        session.manualCheckpoint = Object.freeze({
          id: session.manualCheckpoint?.id || crypto.randomUUID(),
          kind: 'manual',
          stepNum: 'M',
          msgId: '',
          parentCheckpointId: session.activeCheckpointId || '',
          label: '最新手动修改',
          promptSummary: '还原前自动暂存的手动编辑内容',
          blockCount: live.blockCount,
          charCount: live.charCount,
          fingerprint: live.fingerprint,
          snapshot: live.snapshot,
          ts: Date.now(),
        });
      }
    }

    internalDocSyncDepth++;
    try {
      if (uiState.inline.open) closeInlineBar();
      for (const rec of uiState.hunkRecords.values()) {
        if (rec.status === 'pending') rec.status = 'accepted';
      }
      stage.resetForNewDocument();
      const ok = host.restoreDocumentSnapshot?.(target.snapshot);
      if (!ok) return false;
      session.activeCheckpointId = target.id;
      session.divergedFromActive = false;
      session.hasGenuineManualEdit = false;
    } finally {
      internalDocSyncDepth--;
    }

    uiState.checkpointsOpen = false;
    syncHunks();
    renderCheckpointsTrigger();
    renderCheckpointsPopover();
    renderThread(false);
    notify(`文档已切换至「${target.label}」状态`);
    return true;
  }

  createSession();

  async function persistAiConfig() {
    try {
      await desktop?.aiSaveConfig?.(uiState.config);
    } catch {
      /// 忽略本地持久化失败。
    }
  }

  async function loadConfig() {
    try {
      const saved = await desktop?.aiGetConfig?.();
      uiState.config = normalizeAiConfig(saved);
    } catch {
      uiState.config = createDefaultAiConfig();
    }
    renderComposerModel();
    if (uiState.open) renderThread(false);
  }

  function readCurrentSelection() {
    const ed = getEditor();
    if (!ed?.state) return null;
    const { from, to, empty } = ed.state.selection;
    if (empty || to <= from) return null;
    const text = ed.state.doc.textBetween(from, to, '\n');
    if (!text.trim()) return null;
    return { from, to, text };
  }

  function syncHunks() {
    const units = stage.listPendingUnits();
    const liveIds = new Set(units.map(item => item.id));
    const liveAtomToCluster = new Map();

    for (const unit of units) {
      const prev = uiState.hunkRecords.get(unit.id);
      uiState.hunkRecords.set(unit.id, {
        id: unit.id,
        unitIds: unit.unitIds || [unit.id],
        kind: unit.kind || 'content',
        objectType: unit.objectType || '',
        summary: unit.summary || prev?.summary || '文档修改',
        detail: unit.detail || prev?.detail || '',
        beforeDesc: unit.beforeDesc || prev?.beforeDesc || '',
        afterDesc: unit.afterDesc || prev?.afterDesc || '',
        canCompare: Boolean(unit.canCompare),
        previewOriginal: Boolean(unit.previewOriginal),
        deletedText: unit.deletedText || '',
        insertedText: unit.insertedText || '',
        added: unit.added || 0,
        removed: unit.removed || 0,
        status: 'pending',
      });
      for (const atomId of (unit.unitIds || [unit.id])) {
        liveAtomToCluster.set(atomId, unit.id);
      }
    }
    for (const [id, rec] of uiState.hunkRecords.entries()) {
      if (rec.status === 'pending' && !liveIds.has(id)) {
        /// 若旧的单条 ID 已被并入更大的连续合并块，从旧 pending 集合移除；否则标记为已接受。
        const mergedIntoLive = (rec.unitIds || [id]).some(a => liveAtomToCluster.has(a));
        if (mergedIntoLive) uiState.hunkRecords.delete(id);
        else rec.status = 'accepted';
      }
    }

    /// 同步会话中每条消息关联的展示 hunkIds，使其与文档中的连续合并块 1-to-1 对应。
    const session = currentSession();
    for (const msg of session.messages) {
      if (msg.role !== 'assistant' || !msg.rawUnitIds?.length) continue;
      const mapped = [];
      const seen = new Set();
      for (const atomId of msg.rawUnitIds) {
        const liveClusterId = liveAtomToCluster.get(atomId);
        const key = liveClusterId || atomId;
        if (!seen.has(key) && uiState.hunkRecords.has(key)) {
          seen.add(key);
          mapped.push(key);
        }
      }
      /// 保留已结算（已接受/已拒绝）的合并块历史记录
      for (const existingId of (msg.hunkIds || [])) {
        const rec = uiState.hunkRecords.get(existingId);
        if (rec && rec.status !== 'pending' && !seen.has(existingId)) {
          seen.add(existingId);
          mapped.push(existingId);
        }
      }
      msg.hunkIds = mapped;
    }

    const pendingCount = units.length;
    const totalAdded = units.reduce((sum, item) => sum + (item.added || 0), 0);
    const totalRemoved = units.reduce((sum, item) => sum + (item.removed || 0), 0);

    if (toggleBadge) {
      toggleBadge.hidden = pendingCount === 0;
      toggleBadge.textContent = String(pendingCount);
    }
    if (toggleBtn) {
      toggleBtn.classList.toggle('is-active', uiState.open);
      toggleBtn.setAttribute('aria-pressed', String(uiState.open));
    }

    renderPendingBanner(pendingCount, totalAdded, totalRemoved);
    renderCanvasReviewBar(pendingCount, totalAdded, totalRemoved, units);
    if (uiState.open) renderThread(false);

    if (uiState.inline.open && uiState.inline.status === 'review' && uiState.inline.hunkId && !liveAtomToCluster.has(uiState.inline.hunkId) && !liveIds.has(uiState.inline.hunkId)) {
      closeInlineBar();
    }
  }

  function renderPendingBanner(count) {
    const banner = $('#ai-pending-banner', sidebar);
    if (!banner) return;
    if (!count) { banner.hidden = true; return; }
    banner.hidden = false;
    banner.innerHTML = `
      <div class="ai-pending-info">
        <span class="ai-review-dot"></span>
        <span>${count} 处修改待确认</span>
      </div>
      <div class="ai-pending-actions">
        <button type="button" class="ai-mini-btn is-reject" data-ai-cmd="rejectAll">拒绝</button>
        <button type="button" class="ai-mini-btn is-accept" data-ai-cmd="acceptAll">全部接受</button>
      </div>
    `;
  }

  function renderCanvasReviewBar(count, _added, _removed, units) {
    if (!reviewBar) return;
    if (!count || !isOpen()) { reviewBar.hidden = true; return; }
    const streamingAny = units.some(item => item.streaming);
    reviewBar.hidden = false;
    reviewBar.innerHTML = `
      <div class="ai-review-summary">
        <span class="ai-review-dot"></span>
        <span>${streamingAny ? '正在写入…' : `${count} 处修改待确认`}</span>
      </div>
      <span class="ai-review-divider" aria-hidden="true"></span>
      <div class="ai-review-nav">
        <button type="button" class="ai-icon-btn" data-ai-cmd="prevHunk" title="上一处" aria-label="上一处">${icon('ChevronUp')}</button>
        <button type="button" class="ai-icon-btn" data-ai-cmd="nextHunk" title="下一处" aria-label="下一处">${icon('ChevronDown')}</button>
      </div>
      <div class="ai-review-actions">
        <button type="button" class="ai-btn-reject-all" data-ai-cmd="rejectAll" ${streamingAny ? 'disabled' : ''}>${icon('X')}<span>拒绝</span></button>
        <button type="button" class="ai-btn-accept-all" data-ai-cmd="acceptAll" ${streamingAny ? 'disabled' : ''}>${icon('Check')}<span>全部接受</span></button>
      </div>
    `;
    paintIcons(reviewBar);
  }

  function handleAcceptHunk(id) {
    internalDocSyncDepth++;
    try {
      const rec = uiState.hunkRecords.get(id);
      if (rec) rec.status = 'accepted';
      stage.acceptUnit(id);
    } finally {
      internalDocSyncDepth--;
    }
    syncActiveCheckpointWithLiveCanvas(currentSession(), { markGenuineManualEdit: false });
    syncHunks();
  }

  function handleRejectHunk(id) {
    internalDocSyncDepth++;
    try {
      const rec = uiState.hunkRecords.get(id);
      if (rec) rec.status = 'rejected';
      stage.rejectUnit(id);
    } finally {
      internalDocSyncDepth--;
    }
    const session = currentSession();
    session.hasGenuineManualEdit = false;
    syncActiveCheckpointWithLiveCanvas(session, { markGenuineManualEdit: false });
    syncHunks();
  }

  function handleCompareHunk(id) {
    internalDocSyncDepth++;
    try {
      stage.toggleCompareUnit(id);
    } finally {
      internalDocSyncDepth--;
    }
    syncActiveCheckpointWithLiveCanvas(currentSession(), { markGenuineManualEdit: false });
    syncHunks();
  }

  function handleAcceptAll() {
    const units = stage.listPendingUnits();
    if (!units.length) return;
    internalDocSyncDepth++;
    try {
      for (const item of units) {
        const rec = uiState.hunkRecords.get(item.id);
        if (rec) rec.status = 'accepted';
      }
      stage.acceptAll();
    } finally {
      internalDocSyncDepth--;
    }
    syncActiveCheckpointWithLiveCanvas(currentSession(), { markGenuineManualEdit: false });
    syncHunks();
    notify(`已接受 ${units.length} 个改动块`);
  }

  function handleRejectAll() {
    const units = stage.listPendingUnits();
    if (!units.length) return;
    internalDocSyncDepth++;
    try {
      for (const item of units) {
        const rec = uiState.hunkRecords.get(item.id);
        if (rec) rec.status = 'rejected';
      }
      stage.rejectAll();
    } finally {
      internalDocSyncDepth--;
    }
    const session = currentSession();
    session.hasGenuineManualEdit = false;
    syncActiveCheckpointWithLiveCanvas(session, { markGenuineManualEdit: false });
    syncHunks();
    notify(`已撤回 ${units.length} 个改动块（可随时点击「还原到此」重新应用）`);
  }

  function jumpHunk(step) {
    const units = stage.listPendingUnits().filter(u => u.kind !== 'layout');
    if (!units.length) return;
    const idx = units.findIndex(item => item.id === uiState.activeHunkId);
    const nextIdx = idx < 0 ? (step > 0 ? 0 : units.length - 1) : (idx + step + units.length) % units.length;
    uiState.activeHunkId = units[nextIdx].id;
    stage.focusUnit(uiState.activeHunkId, true);
  }

  function focusHunk(id, scroll = true) {
    uiState.activeHunkId = id;
    stage.focusUnit(id, scroll);
  }

  /* ---------------------------------------------------------------- */
  /* 侧边栏骨架与底部模型下拉选择器                                       */
  /* ---------------------------------------------------------------- */
  function initSidebarDom() {
    if (!sidebar) return;
    sidebar.innerHTML = `
      <header class="ai-sidebar-header">
        <div class="ai-mode-switch" role="tablist" aria-label="AI 模式">
          <button type="button" class="ai-mode-tab is-active" data-ai-mode="agent" role="tab" aria-selected="true">编辑</button>
          <button type="button" class="ai-mode-tab" data-ai-mode="ask" role="tab" aria-selected="false">问答</button>
        </div>
        <div class="ai-header-actions">
          <button type="button" id="ai-checkpoints-trigger" class="ai-checkpoints-trigger" data-ai-cmd="toggleCheckpoints" title="切换文档历史状态节点" aria-label="文档状态时间轴" hidden></button>
          <button type="button" class="ai-icon-btn" data-ai-cmd="openTemplateTrainer" title="Word 模版训练与系统模版库" aria-label="Word 模版训练与系统模版库">${icon('LayoutTemplate')}</button>
          <button type="button" class="ai-icon-btn" data-ai-cmd="newChat" title="新对话" aria-label="新对话">${icon('Plus')}</button>
          <button type="button" class="ai-icon-btn" data-ai-cmd="toggleHistory" title="历史记录" aria-label="历史记录">${icon('History')}</button>
          <button type="button" class="ai-icon-btn" data-ai-cmd="openSettings" title="API 与模型设置" aria-label="API 与模型设置">${icon('Settings')}</button>
          <button type="button" class="ai-icon-btn" data-ai-cmd="closeSidebar" title="关闭 (Alt+L)" aria-label="关闭">${icon('X')}</button>
        </div>
      </header>
      <div id="ai-checkpoints-popover" class="ai-checkpoints-popover" hidden></div>
      <div id="ai-history-popover" class="ai-history-popover" hidden></div>
      <div id="ai-pending-banner" class="ai-pending-banner" hidden></div>
      <div id="ai-thread" class="ai-thread" aria-live="polite"></div>
      <div class="ai-composer-wrap">
        <div id="ai-skill-popover" class="ai-skill-popover" hidden></div>
        <div id="ai-model-popover" class="ai-model-popover" hidden></div>
        <div class="ai-composer-box" id="ai-composer-box">
          <div id="ai-composer-context" class="ai-composer-context"></div>
          <div id="ai-composer-attachments" class="ai-composer-attachments" hidden></div>
          <textarea id="ai-composer-input" class="ai-composer-input" rows="2" placeholder="输入指令、粘贴/拖入图片，或输入 / 选择排版技能…" aria-label="输入 AI 指令"></textarea>
          <input id="ai-image-file-input" type="file" accept="image/*" multiple hidden>
          <div class="ai-composer-footer">
            <div class="ai-composer-footer-left">
              <button type="button" id="ai-model-trigger" class="ai-model-trigger is-empty" data-ai-cmd="toggleModelMenu" aria-haspopup="listbox" aria-expanded="false">
                <span class="ai-model-dot"></span>
                <span id="ai-model-label">配置模型</span>
                ${icon('ChevronDown', 'chevron')}
              </button>
              <button type="button" id="ai-attach-image-btn" class="ai-attach-btn" data-ai-cmd="pickImage" title="发送图片（也支持在输入框直接 Ctrl+V 粘贴截图或拖入图片）" aria-label="发送图片">
                ${icon('ImagePlus')}
              </button>
            </div>
            <button type="button" id="ai-send-btn" class="ai-send-btn" data-ai-cmd="submit" title="发送 (Enter)" aria-label="发送">
              ${icon('ArrowUp')}
            </button>
          </div>
        </div>
      </div>
    `;
    paintIcons(sidebar);
    renderComposerContext();
    renderComposerAttachments();
    renderComposerModel();
    renderThread(false);
  }

  /**
   * @brief 将用户上传、粘贴或拖入的任意图片规范化为高清 PNG/JPEG 附件（兼容 Word <pic:pic> 与多模态视觉接口）。
   */
  async function normalizeImageFileToAttachment(fileOrBlob, fallbackName = '粘贴图片.png') {
    const rawDataUrl = await new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result || ''));
      reader.onerror = () => reject(new Error('读取图片文件失败'));
      reader.readAsDataURL(fileOrBlob);
    });
    return normalizeDataUrlToAttachment(rawDataUrl, fileOrBlob?.name || fallbackName);
  }

  async function normalizeDataUrlToAttachment(rawDataUrl, fileName = '粘贴图片.png') {
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.onload = () => {
        const natW = Math.max(1, img.naturalWidth || img.width || 320);
        const natH = Math.max(1, img.naturalHeight || img.height || 240);
        const maxEdge = 1920;
        const scale = Math.max(natW, natH) > maxEdge ? (maxEdge / Math.max(natW, natH)) : 1;
        const outW = Math.max(1, Math.round(natW * scale));
        const outH = Math.max(1, Math.round(natH * scale));
        const cvs = document.createElement('canvas');
        cvs.width = outW;
        cvs.height = outH;
        const ctx2d = cvs.getContext('2d');
        ctx2d.drawImage(img, 0, 0, outW, outH);
        const preferJpeg = /^data:image\/jpe?g/i.test(rawDataUrl) && (outW * outH > 480000);
        const outMime = preferJpeg ? 'image/jpeg' : 'image/png';
        const dataUrl = preferJpeg ? cvs.toDataURL('image/jpeg', 0.92) : cvs.toDataURL('image/png');
        const dataBase64 = dataUrl.split(';base64,')[1] || '';
        resolve({
          id: crypto.randomUUID(),
          name: String(fileName || '图片.png').slice(0, 80),
          mimeType: outMime,
          dataUrl,
          dataBase64,
          width: outW,
          height: outH,
        });
      };
      img.onerror = () => reject(new Error('无法解码该图片格式'));
      img.src = rawDataUrl;
    });
  }

  async function appendPendingImageFiles(filesLike) {
    const list = [...(filesLike || [])].filter(f => f && (/^image\//i.test(f.type) || /\.(?:png|jpe?g|gif|bmp|webp|svg)$/i.test(f.name || '')));
    if (!list.length) return false;
    let added = 0;
    for (const file of list) {
      if (uiState.pendingImages.length >= 6) {
        notify('单次最多附带 6 张图片');
        break;
      }
      try {
        const item = await normalizeImageFileToAttachment(file);
        uiState.pendingImages.push(item);
        added++;
      } catch (err) {
        notify(err?.message || '图片读取失败');
      }
    }
    if (added > 0) {
      renderComposerAttachments();
      $('#ai-composer-input', sidebar)?.focus();
    }
    return added > 0;
  }

  function renderComposerAttachments() {
    const box = $('#ai-composer-attachments', sidebar);
    const btn = $('#ai-attach-image-btn', sidebar);
    if (btn) btn.classList.toggle('has-items', uiState.pendingImages.length > 0);
    if (!box) return;
    if (!uiState.pendingImages.length) {
      box.hidden = true;
      box.innerHTML = '';
      return;
    }
    box.hidden = false;
    box.innerHTML = `
      <div class="ai-attach-thumbs">
        ${uiState.pendingImages.map((img, idx) => `
          <div class="ai-attach-thumb" title="${h(img.name)} (${img.width}×${img.height}px)">
            <img src="${h(img.dataUrl)}" alt="${h(img.name)}">
            <span class="ai-attach-index">#${idx + 1}</span>
            <button type="button" class="ai-attach-remove" data-ai-remove-img="${h(img.id)}" title="移除图片" aria-label="移除图片">×</button>
          </div>
        `).join('')}
      </div>
      ${uiState.mode === 'agent' ? `
        <div class="ai-attach-quick-chips">
          ${ATTACHED_IMAGE_ACTIONS.map((act, idx) => `
            <button type="button" class="ai-attach-chip" data-ai-img-act="${idx}">${h(act.label)}</button>
          `).join('')}
        </div>
      ` : ''}
    `;
  }

  function renderComposerModel() {
    const label = $('#ai-model-label', sidebar);
    const dot = $('.ai-model-dot', sidebar);
    const trigger = $('#ai-model-trigger', sidebar);
    const active = activeModelLabel(uiState.config);
    if (label) label.textContent = active || '配置模型';
    if (dot) dot.classList.toggle('is-ready', Boolean(active));
    if (trigger) {
      trigger.classList.toggle('is-empty', !active);
      trigger.setAttribute('aria-expanded', String(uiState.modelMenuOpen));
      trigger.title = active ? `当前模型：${active}（点击下拉切换）` : '点击配置 API Key 与模型';
    }
  }

  async function refreshProviderModels(providerId, { silent = false } = {}) {
    const entry = uiState.config.providers?.[providerId];
    if (!entry?.apiKey || !desktop?.aiListModels) return;
    uiState.refreshingProvider = providerId;
    if (uiState.modelMenuOpen) renderModelPopover();
    try {
      const res = await desktop.aiListModels({ ...entry, providerId });
      if (Array.isArray(res?.models) && res.models.length) {
        entry.models = res.models;
        if (uiState.config.activeProvider === providerId && !entry.models.includes(uiState.config.activeModel)) {
          uiState.config.activeModel = res.models[0];
        }
        await persistAiConfig();
        renderComposerModel();
        if (!silent) notify(`${providerById(providerId).name} 已同步 ${res.models.length} 个模型`);
      } else if (!silent) {
        notify('未获取到模型列表');
      }
    } catch (err) {
      if (!silent) notify(`刷新失败：${err?.message || String(err)}`);
    } finally {
      uiState.refreshingProvider = '';
      if (uiState.modelMenuOpen) renderModelPopover();
    }
  }

  function renderModelPopover() {
    const pop = $('#ai-model-popover', sidebar);
    const trigger = $('#ai-model-trigger', sidebar);
    if (!pop) return;
    pop.hidden = !uiState.modelMenuOpen;
    trigger?.setAttribute('aria-expanded', String(uiState.modelMenuOpen));
    if (!uiState.modelMenuOpen) return;

    const vendorGroups = getConfiguredVendorGroups(uiState.config);
    const providerGroups = getConfiguredModelGroups(uiState.config);
    const multiProvider = providerGroups.length > 1;
    const totalCount = vendorGroups.reduce((s, g) => s + g.items.length, 0);
    const q = uiState.modelSearch.trim().toLowerCase();

    let effectiveVendorTab = uiState.modelVendorTab;
    if (effectiveVendorTab !== 'all' && !vendorGroups.some(v => v.vendorId === effectiveVendorTab)) {
      const currentVendor = uiState.config.activeModel
        ? classifyModelVendor(uiState.config.activeModel, uiState.config.activeProvider).id
        : '';
      effectiveVendorTab = vendorGroups.some(v => v.vendorId === currentVendor)
        ? currentVendor
        : (vendorGroups[0]?.vendorId || 'all');
      uiState.modelVendorTab = effectiveVendorTab;
    }

    const displayGroups = q
      ? vendorGroups
          .map(vg => ({
            ...vg,
            items: vg.items.filter(it =>
              it.modelId.toLowerCase().includes(q)
              || vg.vendorName.toLowerCase().includes(q)
              || it.providerName.toLowerCase().includes(q),
            ),
          }))
          .filter(vg => vg.items.length > 0)
      : (effectiveVendorTab === 'all'
          ? vendorGroups
          : vendorGroups.filter(vg => vg.vendorId === effectiveVendorTab));

    pop.innerHTML = `
      ${totalCount > 6 ? `
        <div class="ai-model-search-wrap">
          ${icon('Search')}
          <input id="ai-model-search" class="ai-model-search" type="search" value="${h(uiState.modelSearch)}" placeholder="搜索厂商或模型名称…" autocomplete="off">
        </div>
      ` : ''}
      ${!q && vendorGroups.length >= 1 ? `
        <div class="ai-model-vendor-bar" role="tablist" aria-label="先选哪家模型厂商">
          ${vendorGroups.map(vg => {
            const activeTab = effectiveVendorTab === vg.vendorId;
            return `
              <button type="button" class="ai-vendor-pill${activeTab ? ' is-active' : ''}" role="tab" aria-selected="${activeTab}" data-ai-vendor-tab="${h(vg.vendorId)}">
                <span>${h(vg.shortName)}</span>
                <small>${vg.items.length}</small>
              </button>
            `;
          }).join('')}
          ${vendorGroups.length > 1 ? `
            <button type="button" class="ai-vendor-pill${effectiveVendorTab === 'all' ? ' is-active' : ''}" role="tab" aria-selected="${effectiveVendorTab === 'all'}" data-ai-vendor-tab="all">
              <span>全部</span>
              <small>${totalCount}</small>
            </button>
          ` : ''}
        </div>
      ` : ''}
      <div class="ai-model-popover-body" role="listbox" aria-label="再选具体哪一款模型">
        ${displayGroups.length ? displayGroups.map(vg => {
          const groupProviders = [...new Set(vg.items.map(it => it.providerId))];
          const refreshPid = groupProviders[0] || '';
          return `
            <div class="ai-model-group-head">
              <span>${h(vg.vendorName)} · 选择款式</span>
              ${refreshPid ? `
                <button type="button" class="ai-model-refresh-link${uiState.refreshingProvider === refreshPid ? ' is-loading' : ''}" title="刷新模型列表" data-ai-refresh-provider="${h(refreshPid)}" ${uiState.refreshingProvider === refreshPid ? 'disabled' : ''}>
                  ${icon('RefreshCw')}
                </button>
              ` : ''}
            </div>
            ${vg.items.map(it => {
              const active = uiState.config.activeProvider === it.providerId && uiState.config.activeModel === it.modelId;
              return `
                <button type="button" class="ai-model-option${active ? ' is-active' : ''}" role="option" aria-selected="${active}" data-ai-pick-provider="${h(it.providerId)}" data-ai-pick-model="${h(it.modelId)}">
                  <span class="ai-model-option-name" title="${h(it.modelId)}">${h(it.modelId)}</span>
                  <span class="ai-model-option-right">
                    ${multiProvider ? `<span class="ai-model-source-tag">${h(it.providerName)}</span>` : ''}
                    ${active ? icon('Check', 'ai-model-option-check') : ''}
                  </span>
                </button>
              `;
            }).join('')}
          `;
        }).join('') : `<div class="ai-models-empty">无匹配模型</div>`}
      </div>
      <div class="ai-model-popover-footer">
        <button type="button" class="ai-model-settings-btn" data-ai-cmd="openSettings">
          ${icon('Settings')}<span>API 与模型分类设置</span>
        </button>
      </div>
    `;
    paintIcons(pop);
  }

  function renderSkillPopover() {
    const pop = $('#ai-skill-popover', sidebar);
    const trigger = $('#ai-skill-trigger', sidebar);
    if (!pop) return;
    pop.hidden = !uiState.skillMenuOpen;
    trigger?.setAttribute('aria-expanded', String(uiState.skillMenuOpen));
    if (!uiState.skillMenuOpen) return;

    const sysTemplates = getSystemTemplates();
    const allSkills = getAllAvailableSkills(sysTemplates);
    const q = uiState.skillQuery.trim().toLowerCase();
    const list = q
      ? allSkills.filter(s => s.slash.toLowerCase().includes(q) || s.name.toLowerCase().includes(q) || s.description.toLowerCase().includes(q))
      : allSkills;
    const customSkills = list.filter(s => s.isSystemTemplate);
    const builtinSkills = list.filter(s => !s.isSystemTemplate);

    const renderSkillRow = s => {
      const active = s.id === uiState.activeSkillId;
      return `
        <button type="button" class="ai-skill-option${active ? ' is-active' : ''}" role="option" aria-selected="${active}" data-ai-pick-skill="${h(s.id)}">
          <div class="ai-skill-option-top">
            <span class="ai-skill-option-name">${h(s.name)}</span>
            <span class="ai-skill-slash">${h(s.slash)}</span>
            ${s.badge ? `<span class="ai-skill-badge">${h(s.badge)}</span>` : ''}
            ${active ? icon('Check', 'ai-model-option-check') : ''}
          </div>
          <div class="ai-skill-option-desc">${h(s.description)}</div>
        </button>
      `;
    };

    pop.innerHTML = `
      <div class="ai-skill-pop-head ai-skill-pop-head-flex">
        <span>Word 排版技能与系统模版</span>
        <button type="button" class="ai-skill-train-link" data-ai-cmd="openTemplateTrainer">${icon('Sparkles')}<span>+ 模版训练</span></button>
      </div>
      <div class="ai-skill-pop-list" role="listbox" aria-label="选择 Word 技能或系统模版">
        ${customSkills.length ? `
          <div class="ai-skill-group-label">已训练系统模版（${customSkills.length}）</div>
          ${customSkills.map(renderSkillRow).join('')}
          <div class="ai-skill-group-label">内置排版技能</div>
        ` : ''}
        ${builtinSkills.length ? builtinSkills.map(renderSkillRow).join('') : (!customSkills.length ? '<div class="ai-models-empty">无匹配技能或模版</div>' : '')}
      </div>
    `;
    paintIcons(pop);
  }

  function renderComposerContext() {
    const wrap = $('#ai-composer-context', sidebar);
    if (!wrap) return;
    const sel = uiState.capturedSelection;
    const selActive = Boolean(sel && uiState.useSelection);
    const skill = getSkillById(uiState.activeSkillId, getSystemTemplates());
    const isCustomSkill = skill.id !== 'word-pro';

    wrap.innerHTML = `
      <div class="ai-composer-context-left">
        <button type="button" id="ai-skill-trigger" class="ai-ctx-chip ai-skill-chip${isCustomSkill ? ' is-active' : ''}" data-ai-cmd="toggleSkillMenu" aria-haspopup="listbox" aria-expanded="${uiState.skillMenuOpen}" title="切换 Word 排版技能 (${h(skill.slash)})">
          ${icon('SlidersHorizontal')}<span>${h(skill.name)}</span>${icon('ChevronDown', 'ai-chip-caret')}
        </button>
        <button type="button" class="ai-ctx-chip${!selActive ? ' is-active' : ''}" data-ai-cmd="scopeDoc" title="编辑整篇文档">
          ${icon('FileText')}<span>全文</span>
        </button>
        ${sel ? `
          <button type="button" class="ai-ctx-chip${selActive ? ' is-active' : ''}" data-ai-cmd="scopeSel" title="仅编辑选中文本">
            ${icon('TextCursorInput')}<span>选区 ${sel.text.length}字</span>
          </button>
        ` : ''}
      </div>
      <button type="button" class="ai-ctx-chip" data-ai-cmd="openInline" title="选区行内改写 (Alt+K)">
        ${icon('Sparkles')}<span>Alt+K</span>
      </button>
    `;
    paintIcons(wrap);
  }

  function updateSendButton() {
    const btn = $('#ai-send-btn', sidebar);
    if (!btn) return;
    if (uiState.streaming) {
      btn.classList.add('is-stop');
      btn.dataset.aiCmd = 'stop';
      btn.title = '停止';
      btn.innerHTML = icon('Square');
    } else {
      btn.classList.remove('is-stop');
      btn.dataset.aiCmd = 'submit';
      btn.title = '发送 (Enter)';
      btn.innerHTML = icon('ArrowUp');
    }
    paintIcons(btn);
  }

  function renderToolSteps(msg) {
    if (!Array.isArray(msg.toolSteps) || !msg.toolSteps.length) return '';
    const running = msg.toolSteps.some(s => s.status === 'running');
    const actionCount = msg.toolSteps.filter(s => s.kind !== 'note').length;
    const items = msg.toolSteps.map(step => {
      if (step.kind === 'note') {
        const phaseBadge = step.phase ? `<span class="ai-step-phase is-note">${h(step.phase)}</span>` : '';
        return `
          <div class="ai-tool-step is-note">
            <span class="ai-step-dot is-note">●</span>
            <div class="ai-step-note-wrap">
              <div class="ai-step-note-head">${phaseBadge}<span class="ai-step-label">${h(step.label)}</span></div>
              ${step.summary ? `<div class="ai-step-note-text">${h(step.summary)}</div>` : ''}
            </div>
          </div>
        `;
      }
      const iconHtml = step.status === 'running'
        ? '<span class="ai-spinner ai-step-spinner"></span>'
        : step.status === 'error'
          ? '<span class="ai-step-dot is-err">!</span>'
          : '<span class="ai-step-dot is-ok">✓</span>';
      const phaseBadge = step.phase ? `<span class="ai-step-phase">${h(step.phase)}</span>` : '';
      const jumpAttr = step.unitId ? ` data-ai-jump="${h(step.unitId)}"` : '';
      const sum = step.summary ? `<span class="ai-step-summary">${h(step.summary)}</span>` : '';
      return `
        <div class="ai-tool-step is-${step.status}${step.unitId ? ' is-clickable' : ''}"${jumpAttr}>
          ${iconHtml}
          ${phaseBadge}
          <span class="ai-step-label">${h(step.label)}</span>
          ${sum}
        </div>
      `;
    }).join('');
    const headText = running
      ? `正在执行工作流（第 ${Math.max(1, actionCount)} 步）…`
      : `已完成 ${actionCount} 步 Word 工作流`;
    return `
      <details class="ai-tool-steps" ${running || msg.toolSteps.length <= 7 ? 'open' : ''}>
        <summary class="ai-tool-steps-head">
          ${icon('Wrench')}
          <span>${headText}</span>
          ${icon('ChevronDown', 'ai-steps-chevron')}
        </summary>
        <div class="ai-tool-steps-body">${items}</div>
      </details>
    `;
  }

  function unitKindLabel(rec) {
    if (rec.kind === 'layout') return '版式';
    if (rec.kind === 'delete_block') return '删除';
    if (rec.kind === 'object') {
      if (rec.objectType === 'wordChart') return '图表';
      if (rec.objectType === 'tableOfContents') return '目录';
      if (rec.objectType === 'image') return /流程图|架构图|框架图/.test(rec.summary || '') ? '流程图' : '配图';
      if (rec.objectType === 'wordGroup') return '流程图';
      return '对象';
    }
    if (rec.kind === 'format') return '格式';
    return '';
  }

  function renderHunksCard(msg, session = currentSession(), appliedCkptIds = null) {
    if (!msg.hunkIds?.length) return '';
    const uniqueIds = [...new Set(msg.hunkIds)];
    const records = uniqueIds.map(id => uiState.hunkRecords.get(id)).filter(Boolean);
    if (!records.length) return '';

    const hasCheckpointState = Boolean(msg.checkpoint && appliedCkptIds && !session?.divergedFromActive);
    const ckptApplied = hasCheckpointState ? appliedCkptIds.has(msg.checkpoint.id) : null;

    const rows = records.map(rec => {
      let statusCls = rec.status;
      let statusLabel = rec.status === 'accepted' ? '已接受' : rec.status === 'rejected' ? '已拒绝' : (rec.previewOriginal ? '查看原样' : '待确认');
      if (rec.status !== 'pending' && ckptApplied !== null) {
        statusCls = ckptApplied ? 'accepted' : 'rejected';
        statusLabel = ckptApplied ? '已应用' : '未应用';
      }
      const kindTag = unitKindLabel(rec);
      const delLine = rec.deletedText
        ? `<div class="ai-diff-line is-del">原内容：${h(rec.deletedText.slice(0, 56))}</div>`
        : rec.beforeDesc
          ? `<div class="ai-diff-line is-del">调整前：${h(rec.beforeDesc)}</div>`
          : '';
      const addLine = rec.insertedText
        ? `<div class="ai-diff-line is-add">更新为：${h(rec.insertedText.slice(0, 56))}</div>`
        : rec.afterDesc
          ? `<div class="ai-diff-line is-add">调整后：${h(rec.afterDesc)}</div>`
          : '';
      const detailLine = !delLine && !addLine && rec.detail ? `<div class="ai-diff-line is-meta">${h(rec.detail)}</div>` : '';
      return `
        <div class="ai-hunk-row" data-ai-jump="${h(rec.id)}">
          <div class="ai-hunk-row-top">
            <span class="ai-hunk-title-wrap">
              ${kindTag ? `<span class="ai-unit-kind-badge is-${h(rec.kind)}">${h(kindTag)}</span>` : ''}
              <span class="ai-hunk-title">${h(rec.summary)}</span>
              <span class="ai-status-pill is-${statusCls}">${statusLabel}</span>
            </span>
            ${rec.status === 'pending' ? `
              <span class="ai-hunk-row-btns">
                ${rec.canCompare ? `<button type="button" class="ai-hunk-mini is-compare${rec.previewOriginal ? ' is-active' : ''}" data-ai-card-compare="${h(rec.id)}" title="${rec.previewOriginal ? '切回修改后效果' : '对比修改前原样'}">⇄</button>` : ''}
                <button type="button" class="ai-hunk-mini is-accept" data-ai-card-accept="${h(rec.id)}" title="接受">✓</button>
                <button type="button" class="ai-hunk-mini is-reject" data-ai-card-reject="${h(rec.id)}" title="拒绝">✕</button>
              </span>
            ` : ''}
          </div>
          ${delLine || addLine || detailLine ? `<div class="ai-hunk-diff-preview">${delLine}${addLine}${detailLine}</div>` : ''}
        </div>
      `;
    }).join('');

    return `
      <div class="ai-changes-card">
        <div class="ai-changes-header">
          <span>文档改动 · ${records.length} 处</span>
        </div>
        ${rows}
      </div>
    `;
  }

  function formatThoughtDuration(ms) {
    if (!ms || ms < 150) return '';
    const sec = ms / 1000;
    return sec >= 10 ? `${Math.round(sec)} 秒` : `${sec.toFixed(1)} 秒`;
  }

  function thoughtSummaryLabel(msg) {
    const dur = formatThoughtDuration(msg.thoughtDurationMs);
    if (msg.thoughtActive) {
      return dur ? `思考中（${dur}）…` : '思考中…';
    }
    return dur ? `已思考 ${dur}` : '已思考';
  }

  function renderThoughtCard(msg) {
    if (!msg.thoughtText) return '';
    const isOpen = msg.thoughtActive ? true : Boolean(msg.thoughtExpanded);
    const activeCls = msg.thoughtActive ? ' is-active' : '';
    const leadHtml = msg.thoughtActive
      ? '<span class="ai-spinner ai-thought-spinner"></span>'
      : icon('Sparkles', 'ai-thought-icon');
    return `
      <details class="ai-thought-card${activeCls}" data-ai-thought="${h(msg.id)}" ${isOpen ? 'open' : ''}>
        <summary class="ai-thought-head">
          ${leadHtml}
          <span class="ai-thought-title">${h(thoughtSummaryLabel(msg))}</span>
          ${icon('ChevronDown', 'ai-steps-chevron')}
        </summary>
        <div class="ai-thought-body">${h(msg.thoughtText)}</div>
      </details>
    `;
  }

  /**
   * @brief 高频流式增量更新可折叠思考卡片内容，保留完整头部不截断，彻底消除整段重排抖动。
   */
  function updateThoughtDom(msg) {
    const thread = $('#ai-thread', sidebar);
    if (!thread) return;
    const card = thread.querySelector(`[data-ai-thought="${CSS.escape(msg.id)}"]`);
    if (!card) {
      renderThread(true);
      const mounted = thread.querySelector(`[data-ai-thought="${CSS.escape(msg.id)}"] .ai-thought-body`);
      if (mounted) mounted.scrollTop = mounted.scrollHeight;
      return;
    }
    card.classList.toggle('is-active', Boolean(msg.thoughtActive));
    if (msg.thoughtActive) {
      if (!card.open) card.open = true;
    } else if (!msg.thoughtExpanded) {
      card.open = false;
    }
    const titleEl = card.querySelector('.ai-thought-title');
    if (titleEl) titleEl.textContent = thoughtSummaryLabel(msg);
    const bodyEl = card.querySelector('.ai-thought-body');
    if (bodyEl) {
      bodyEl.textContent = msg.thoughtText || '';
      if (card.open) bodyEl.scrollTop = bodyEl.scrollHeight;
    }
    thread.scrollTop = thread.scrollHeight;
  }

  function formatLiveElapsed(startedAt) {
    if (!startedAt) return '0.0s';
    const sec = Math.max(0, Date.now() - startedAt) / 1000;
    return sec >= 60 ? `${Math.floor(sec / 60)}m${Math.round(sec % 60)}s` : `${sec.toFixed(1)}s`;
  }

  function livePhaseBadgeText(phase) {
    if (phase === 'connecting') return '连接';
    if (phase === 'retrying') return '适配';
    if (phase === 'connected' || phase === 'reasoning') return '推理';
    if (phase === 'streaming_tool') return '构建';
    if (phase === 'verifying') return '核验';
    return '处理';
  }

  function computeLiveReassuranceHint(msg) {
    const ls = msg.liveStream;
    if (!ls?.active || ls.lines) return '';
    if (ls.phase !== 'connected' && ls.phase !== 'reasoning' && ls.phase !== 'verifying') return '';
    const elapsedMs = Date.now() - (msg.startedAt || msg.ts || Date.now());
    if (elapsedMs >= 8000) return '正在输出完整结构化文档参数，云端连接保持正常…';
    if (elapsedMs >= 3200) return '模型正在深度推演版面层级与内容排版，首字即将返回…';
    return '';
  }

  function renderLiveStreamBox(msg) {
    if (!msg.liveStream?.active) return '';
    const ls = msg.liveStream;
    const title = ls.title || msg.statusText || '正在规划 Word 操作…';
    const lines = ls.lines || '';
    const showCtxRow = Boolean(ls.contextMeta) && (!Array.isArray(msg.toolSteps) || msg.toolSteps.length === 0);
    const phaseTag = livePhaseBadgeText(ls.phase);
    const elapsed = formatLiveElapsed(msg.startedAt || msg.ts);
    const hint = computeLiveReassuranceHint(msg);
    return `
      <div class="ai-live-stream is-phase-${h(ls.phase || 'connecting')}" data-ai-live-stream="${h(msg.id)}">
        ${showCtxRow ? `
          <div class="ai-live-context-row">
            <span class="ai-step-dot is-ok">✓</span>
            <span class="ai-live-context-text">${h(ls.contextMeta)}</span>
          </div>
        ` : ''}
        <div class="ai-live-stream-head">
          <span class="ai-spinner"></span>
          <span class="ai-live-phase-tag">${h(phaseTag)}</span>
          <span class="ai-live-stream-title">${h(title)}</span>
          <span class="ai-live-elapsed">${h(elapsed)}</span>
        </div>
        <div class="ai-live-progress-track" aria-hidden="true"><div class="ai-live-progress-bar"></div></div>
        ${hint ? `<div class="ai-live-hint">${h(hint)}</div>` : ''}
        ${lines ? `<div class="ai-live-stream-body">${h(lines)}</div>` : ''}
      </div>
    `;
  }

  /**
   * @brief 高频流式增量原地更新正在思考/构思的多阶段活动预览卡，避免整条消息列表重绘闪烁。
   */
  function updateLiveStreamDom(msg) {
    const thread = $('#ai-thread', sidebar);
    if (!thread) return;
    const box = thread.querySelector(`[data-ai-live-stream="${CSS.escape(msg.id)}"]`);
    if (!box) {
      renderThread(true);
      const mounted = thread.querySelector(`[data-ai-live-stream="${CSS.escape(msg.id)}"] .ai-live-stream-body`);
      if (mounted) mounted.scrollTop = mounted.scrollHeight;
      return;
    }
    const ls = msg.liveStream || {};
    box.className = `ai-live-stream is-phase-${ls.phase || 'connecting'}`;
    const phaseEl = box.querySelector('.ai-live-phase-tag');
    if (phaseEl) phaseEl.textContent = livePhaseBadgeText(ls.phase);
    const titleEl = box.querySelector('.ai-live-stream-title');
    if (titleEl) titleEl.textContent = ls.title || msg.statusText || '正在规划 Word 操作…';
    const elapsedEl = box.querySelector('.ai-live-elapsed');
    if (elapsedEl) elapsedEl.textContent = formatLiveElapsed(msg.startedAt || msg.ts);

    const showCtxRow = Boolean(ls.contextMeta) && (!Array.isArray(msg.toolSteps) || msg.toolSteps.length === 0);
    let ctxRow = box.querySelector('.ai-live-context-row');
    if (showCtxRow) {
      if (!ctxRow) {
        ctxRow = document.createElement('div');
        ctxRow.className = 'ai-live-context-row';
        ctxRow.innerHTML = `<span class="ai-step-dot is-ok">✓</span><span class="ai-live-context-text"></span>`;
        box.prepend(ctxRow);
      }
      const ctxTxt = ctxRow.querySelector('.ai-live-context-text');
      if (ctxTxt) ctxTxt.textContent = ls.contextMeta;
    } else if (ctxRow) {
      ctxRow.remove();
    }

    const hint = computeLiveReassuranceHint(msg);
    let hintEl = box.querySelector('.ai-live-hint');
    if (hint) {
      if (!hintEl) {
        hintEl = document.createElement('div');
        hintEl.className = 'ai-live-hint';
        const track = box.querySelector('.ai-live-progress-track');
        if (track && track.nextSibling) box.insertBefore(hintEl, track.nextSibling);
        else box.append(hintEl);
      }
      hintEl.textContent = hint;
    } else if (hintEl) {
      hintEl.remove();
    }

    const lines = ls.lines || '';
    let bodyEl = box.querySelector('.ai-live-stream-body');
    if (lines) {
      if (!bodyEl) {
        bodyEl = document.createElement('div');
        bodyEl.className = 'ai-live-stream-body';
        box.append(bodyEl);
      }
      bodyEl.textContent = lines;
      bodyEl.scrollTop = bodyEl.scrollHeight;
    } else if (bodyEl) {
      bodyEl.remove();
    }
    thread.scrollTop = thread.scrollHeight;
  }

  /**
   * @brief 流式增量更新助手文本回复节点，消除每字重绘整条对话线程的开销。
   */
  function updateAssistantTextDom(msg) {
    const thread = $('#ai-thread', sidebar);
    if (!thread) return;
    if (!msg.text) {
      renderThread(true);
      return;
    }
    const existing = thread.querySelector(`[data-ai-assistant-body="${CSS.escape(msg.id)}"]`);
    const liveBox = thread.querySelector(`[data-ai-live-stream="${CSS.escape(msg.id)}"]`);
    if (existing && (!liveBox || msg.liveStream?.active)) {
      existing.innerHTML = renderMarkdown(msg.text);
      thread.scrollTop = thread.scrollHeight;
      return;
    }
    renderThread(true);
  }

  let liveTickerId = null;
  function stopLiveTicker() {
    if (liveTickerId !== null) {
      clearInterval(liveTickerId);
      liveTickerId = null;
    }
  }

  function startLiveTicker(msg) {
    stopLiveTicker();
    liveTickerId = window.setInterval(() => {
      if (!uiState.streaming) {
        stopLiveTicker();
        return;
      }
      const thread = $('#ai-thread', sidebar);
      if (!thread) return;
      const box = thread.querySelector(`[data-ai-live-stream="${CSS.escape(msg.id)}"]`);
      if (box) {
        const elapsedEl = box.querySelector('.ai-live-elapsed');
        if (elapsedEl) elapsedEl.textContent = formatLiveElapsed(msg.startedAt || msg.ts);
        const hint = computeLiveReassuranceHint(msg);
        let hintEl = box.querySelector('.ai-live-hint');
        if (hint) {
          if (!hintEl) {
            hintEl = document.createElement('div');
            hintEl.className = 'ai-live-hint';
            const track = box.querySelector('.ai-live-progress-track');
            if (track && track.nextSibling) box.insertBefore(hintEl, track.nextSibling);
            else box.append(hintEl);
          }
          if (hintEl.textContent !== hint) hintEl.textContent = hint;
        } else if (hintEl) {
          hintEl.remove();
        }
      }
      if (msg.thoughtActive && msg.thoughtStartedAt) {
        msg.thoughtDurationMs = Math.max(msg.thoughtDurationMs || 0, Date.now() - msg.thoughtStartedAt);
        const thoughtTitle = thread.querySelector(`[data-ai-thought="${CSS.escape(msg.id)}"] .ai-thought-title`);
        if (thoughtTitle) thoughtTitle.textContent = thoughtSummaryLabel(msg);
      }
    }, 120);
  }

  function renderCheckpointBar(ckpt, session) {
    if (!ckpt?.snapshot) return '';
    const isCurrent = session.activeCheckpointId === ckpt.id && !session.divergedFromActive;
    const badgeCls = ckpt.kind === 'initial' ? ' is-initial' : ckpt.kind === 'manual' ? ' is-manual' : '';
    const badgeText = ckpt.kind === 'initial' ? '起点' : ckpt.kind === 'manual' ? '手动' : `状态 #${ckpt.stepNum}`;
    const metaText = ckpt.kind === 'initial'
      ? `AI 修改前初始文档 · ${ckpt.blockCount} 块 · ${ckpt.charCount} 字`
      : ckpt.kind === 'manual'
        ? `手动修改暂存 · ${ckpt.blockCount} 块 · ${ckpt.charCount} 字 · ${formatTime(ckpt.ts)}`
        : `${ckpt.blockCount} 块 · ${ckpt.charCount} 字 · ${formatTime(ckpt.ts)}`;
    return `
      <div class="ai-checkpoint-bar${isCurrent ? ' is-current' : ''}${badgeCls}" data-ai-checkpoint-card="${h(ckpt.id)}">
        <div class="ai-checkpoint-info">
          <span class="ai-checkpoint-badge${badgeCls}">${h(badgeText)}</span>
          <span class="ai-checkpoint-meta" title="${h(ckpt.promptSummary || metaText)}">${h(metaText)}</span>
        </div>
        ${isCurrent
          ? `<span class="ai-checkpoint-current-pill" title="当前文档正处于此节点状态">${icon('Check')}<span>当前状态</span></span>`
          : `<button type="button" class="ai-checkpoint-btn" data-ai-restore-checkpoint="${h(ckpt.id)}" title="将整个文档还原切换到「${h(ckpt.label)}」（后续状态仍保留，可随时来回切换）" ${uiState.streaming ? 'disabled' : ''}>${icon('RotateCcw')}<span>还原到此</span></button>`}
      </div>
    `;
  }

  function renderCheckpointsTrigger() {
    const btn = $('#ai-checkpoints-trigger', sidebar);
    if (!btn) return;
    const session = currentSession();
    const turnCkpts = getTurnCheckpoints(session);
    if (!turnCkpts.length) {
      btn.hidden = true;
      return;
    }
    btn.hidden = false;
    const active = findSessionCheckpoint(session, session.activeCheckpointId);
    let tag = `${turnCkpts.length}/${turnCkpts.length}`;
    if (session.divergedFromActive) {
      tag = session.hasGenuineManualEdit ? '已编辑' : '已撤回';
    } else if (active?.kind === 'initial') {
      tag = `起点/${turnCkpts.length}`;
    } else if (active?.kind === 'manual') {
      tag = `手动/${turnCkpts.length}`;
    } else if (active?.stepNum) {
      tag = `${active.stepNum}/${turnCkpts.length}`;
    }
    btn.classList.toggle('is-open', Boolean(uiState.checkpointsOpen));
    btn.classList.toggle('is-rolled-back', Boolean(session.divergedFromActive || (active && active.id !== turnCkpts.at(-1)?.id)));
    btn.innerHTML = `${icon('RotateCcw')}<span>状态 ${h(tag)}</span>`;
    paintIcons(btn);
  }

  function renderCheckpointsPopover() {
    const pop = $('#ai-checkpoints-popover', sidebar);
    if (!pop) return;
    const session = currentSession();
    const allCkpts = getAllSessionCheckpoints(session);
    if (!uiState.checkpointsOpen || !allCkpts.length) {
      pop.hidden = true;
      return;
    }
    pop.hidden = false;
    const rows = allCkpts.map(ckpt => {
      const isCurrent = session.activeCheckpointId === ckpt.id && !session.divergedFromActive;
      const badgeText = ckpt.kind === 'initial' ? '起点' : ckpt.kind === 'manual' ? '手动' : `#${ckpt.stepNum}`;
      const badgeCls = ckpt.kind === 'initial' ? ' is-initial' : ckpt.kind === 'manual' ? ' is-manual' : '';
      return `
        <div class="ai-ckpt-pop-item${isCurrent ? ' is-current' : ''}">
          <div class="ai-ckpt-pop-main">
            <div class="ai-ckpt-pop-top">
              <span class="ai-checkpoint-badge${badgeCls}">${h(badgeText)}</span>
              <span class="ai-ckpt-pop-title">${h(ckpt.label)}</span>
              <span class="ai-ckpt-pop-time">${h(formatTime(ckpt.ts))}</span>
            </div>
            <div class="ai-ckpt-pop-desc" title="${h(ckpt.promptSummary)}">${h(ckpt.promptSummary || '')}</div>
            <div class="ai-ckpt-pop-stats">${ckpt.blockCount} 块 · ${ckpt.charCount} 字</div>
          </div>
          <div class="ai-ckpt-pop-action">
            ${isCurrent
              ? `<span class="ai-checkpoint-current-pill">${icon('Check')}<span>当前</span></span>`
              : `<button type="button" class="ai-checkpoint-btn" data-ai-restore-checkpoint="${h(ckpt.id)}" ${uiState.streaming ? 'disabled' : ''}>${icon('RotateCcw')}<span>还原到此</span></button>`}
          </div>
        </div>
      `;
    }).join('');
    pop.innerHTML = `
      <div class="ai-ckpt-pop-head">
        <span>文档状态节点（可自由前后来回切换）</span>
      </div>
      <div class="ai-ckpt-pop-list">${rows}</div>
    `;
    paintIcons(pop);
  }

  function renderThread(scrollToBottom = true) {
    const thread = $('#ai-thread', sidebar);
    if (!thread) return;
    const session = currentSession();
    const ready = Boolean(getActiveEndpoint(uiState.config));
    renderCheckpointsTrigger();
    if (uiState.checkpointsOpen) renderCheckpointsPopover();

    if (!session.messages.length) {
      thread.innerHTML = `
        <div class="ai-welcome">
          <div class="ai-welcome-logo"><img src="./ai-word-logo.png" alt="AI-Word"></div>
          <h3>AI 助手</h3>
          <p class="ai-welcome-sub">起草、润色与排版 Word 文档</p>
          ${!ready ? `
            <button type="button" class="ai-setup-cta" data-ai-cmd="openSettings">
              ${icon('KeyRound')}<span>配置 API Key 开始使用</span>
            </button>
          ` : ''}
          <div class="ai-quick-pills">
            ${QUICK_ACTIONS.map((item, idx) => `
              <button type="button" class="ai-quick-pill" data-ai-quick="${idx}">
                ${icon(item.icon)}<span>${h(item.label)}</span>
              </button>
            `).join('')}
          </div>
        </div>
      `;
      paintIcons(thread);
      return;
    }

    const turnCkpts = getTurnCheckpoints(session);
    const activeCkpt = turnCkpts.length > 0 ? findSessionCheckpoint(session, session.activeCheckpointId) : null;
    const appliedCkptIds = activeCkpt && !session.divergedFromActive
      ? collectAppliedCheckpointIds(session, activeCkpt)
      : null;
    const prevScrollTop = thread.scrollTop;
    const initialBarHtml = (turnCkpts.length > 0 && session.initialCheckpoint)
      ? renderCheckpointBar(session.initialCheckpoint, session)
      : '';
    const manualBarHtml = (turnCkpts.length > 0 && session.manualCheckpoint)
      ? renderCheckpointBar(session.manualCheckpoint, session)
      : '';

    const messagesHtml = session.messages.map(msg => {
      if (msg.role === 'user') {
        const metaTags = [
          msg.skillLabel ? `<span class="ai-context-tag is-skill">${h(msg.skillLabel)}</span>` : '',
          msg.scopeLabel ? `<span class="ai-context-tag">${h(msg.scopeLabel)}</span>` : '',
          msg.images?.length ? `<span class="ai-context-tag">${msg.images.length} 张图片</span>` : '',
        ].filter(Boolean).join('');
        const tag = metaTags ? `<div class="ai-msg-user-meta">${metaTags}</div>` : '';
        const imgsHtml = Array.isArray(msg.images) && msg.images.length
          ? `<div class="ai-msg-user-images">${msg.images.map(img => `<img src="${h(img.dataUrl)}" alt="${h(img.name || '附图')}" title="${h(img.name || '附图')} (${img.width || ''}×${img.height || ''})">`).join('')}</div>`
          : '';
        const txtHtml = msg.text ? `<div class="ai-msg-user-text">${h(msg.text)}</div>` : '';
        return `<div class="ai-msg"><div class="ai-msg-user">${tag}${imgsHtml}${txtHtml}</div></div>`;
      }
      const thoughtHtml = renderThoughtCard(msg);
      const stepsHtml = renderToolSteps(msg);
      const liveHtml = renderLiveStreamBox(msg);
      const thinking = !liveHtml && !msg.thoughtActive && msg.statusText
        ? `<div class="ai-thinking-bar"><span class="ai-spinner"></span><span>${h(msg.statusText)}</span></div>`
        : '';
      const body = msg.text ? `<div class="ai-assistant-body" data-ai-assistant-body="${h(msg.id)}">${renderMarkdown(msg.text)}</div>` : '';
      const card = renderHunksCard(msg, session, appliedCkptIds);
      const err = msg.error
        ? `<div class="ai-msg-error"><span>${h(msg.error)}</span>${msg.needSetup ? `<button type="button" class="ai-mini-btn" data-ai-cmd="openSettings">前往设置 API Key</button>` : ''}</div>`
        : '';
      const applyBtn = msg.suggestionText && !msg.statusText
        ? `<div><button type="button" class="ai-mini-btn is-accept" data-ai-apply-suggestion="${h(msg.id)}">${icon('Plus')}写入文档</button></div>`
        : '';
      const ckptHtml = msg.checkpoint ? renderCheckpointBar(msg.checkpoint, session) : '';
      return `<div class="ai-msg ai-msg-assistant">${thoughtHtml}${stepsHtml}${liveHtml}${thinking}${body}${card}${applyBtn}${err}${ckptHtml}</div>`;
    }).join('');

    thread.innerHTML = `${initialBarHtml}${messagesHtml}${manualBarHtml}`;

    paintIcons(thread);
    for (const liveBody of thread.querySelectorAll('.ai-live-stream-body, .ai-thought-card[open] .ai-thought-body')) {
      liveBody.scrollTop = liveBody.scrollHeight;
    }
    if (scrollToBottom) thread.scrollTop = thread.scrollHeight;
    else thread.scrollTop = prevScrollTop;
  }

  function renderHistoryPopover() {
    const pop = $('#ai-history-popover', sidebar);
    if (!pop) return;
    pop.hidden = !uiState.historyOpen;
    if (!uiState.historyOpen) return;
    pop.innerHTML = uiState.sessions.map(s => `
      <button type="button" class="ai-history-item${s.id === uiState.currentSessionId ? ' is-current' : ''}" data-ai-session="${h(s.id)}">
        <strong>${h(s.title)}</strong>
        <small>${formatTime(s.createdAt)}</small>
      </button>
    `).join('');
  }

  /* ---------------------------------------------------------------- */
  /* 真实多协议 Word-Native Agent 多轮执行                              */
  /* ---------------------------------------------------------------- */
  async function runSidebarPrompt(promptText, overrideSkillId = null) {
    const rawPrompt = String(promptText || '').trim();
    const hasPendingImgs = uiState.pendingImages.length > 0;
    if ((!rawPrompt && !hasPendingImgs) || uiState.streaming) return;
    const ed = getEditor();
    if (!ed) { notify('请先打开或新建文档'); return; }

    const endpoint = getActiveEndpoint(uiState.config);
    if (!endpoint) {
      notify('请先配置 API Key 并选择模型');
      openSettingsDialog();
      return;
    }

    const attachedImages = uiState.pendingImages.splice(0, uiState.pendingImages.length);
    renderComposerAttachments();

    const defaultImgPrompt = uiState.mode === 'ask'
      ? '请识别并详细解读这张图片的内容。'
      : '请将我发送的图片合理排版插入到当前文档中，保持清晰宽高比。';
    const effectiveRaw = rawPrompt || defaultImgPrompt;

    const { skill, cleanPrompt, switchedBySlash } = resolvePromptSkill(effectiveRaw, overrideSkillId || uiState.activeSkillId, getSystemTemplates());
    if (switchedBySlash || overrideSkillId) {
      uiState.activeSkillId = skill.id;
      renderComposerContext();
    }

    const session = currentSession();
    if (!session.messages.length) {
      session.title = cleanPrompt.slice(0, 16) + (cleanPrompt.length > 16 ? '…' : '');
    }

    const liveSel = readCurrentSelection() || uiState.capturedSelection;
    const selection = uiState.useSelection && liveSel ? liveSel : null;
    const scopeLabel = selection ? `选区 ${selection.text.length}字` : '';
    const skillLabel = uiState.mode === 'agent' && skill.id !== 'word-pro' ? `${skill.slash} ${skill.name}` : '';
    const bubbleImages = attachedImages.map(img => ({
      name: img.name,
      dataUrl: img.dataUrl,
      width: img.width,
      height: img.height,
    }));

    const nowTs = Date.now();
    const initBlockCount = listTopLevelBlocks(ed).length;
    const initPageCount = host.getPageCount?.() || 1;
    const modelShort = String(endpoint?.model || '模型').split('/').pop();
    const initContextMeta = uiState.mode === 'ask'
      ? `已就绪文档上下文（${initBlockCount} 块 · ${initPageCount} 页 · 只读问答）`
      : `已解析文档快照（${initBlockCount} 块 · ${initPageCount} 页${selection ? ` · 选区 ${selection.text.length} 字` : ''}）`;

    session.messages.push({ id: crypto.randomUUID(), role: 'user', text: cleanPrompt, images: bubbleImages, scopeLabel, skillLabel, ts: nowTs });
    const assistantMsg = {
      id: crypto.randomUUID(),
      role: 'assistant',
      text: '',
      thoughtText: '',
      thoughtActive: false,
      thoughtStartedAt: 0,
      thoughtDurationMs: 0,
      thoughtExpanded: false,
      statusText: '',
      liveStream: {
        active: true,
        phase: 'connecting',
        contextMeta: initContextMeta,
        title: `正在连接 ${modelShort}…`,
        lines: '',
      },
      toolSteps: [],
      rawUnitIds: [],
      hunkIds: [],
      suggestionText: '',
      error: '',
      needSetup: false,
      startedAt: nowTs,
      ts: nowTs,
    };
    session.messages.push(assistantMsg);

    let beforeTurnFingerprint = '';
    let beforeTurnParentCkptId = '';
    let mutatedThisTurn = false;
    if (uiState.mode === 'agent') {
      ensureSessionInitialCheckpoint(session);
      beforeTurnParentCkptId = session.activeCheckpointId || session.initialCheckpoint?.id || '';
      beforeTurnFingerprint = stage.buildSettledDocumentSnapshot?.()?.fingerprint || '';
    }

    uiState.streaming = true;
    uiState.skillMenuOpen = false;
    uiState.checkpointsOpen = false;
    renderSkillPopover();
    renderCheckpointsPopover();
    uiState.abortController = new AbortController();
    const signal = uiState.abortController.signal;
    updateSendButton();
    renderThread(true);
    startLiveTicker(assistantMsg);

    try {
      if (uiState.mode === 'ask') {
        const res = await runWordAgentTask({
          desktop,
          endpoint,
          host,
          stage,
          prompt: cleanPrompt,
          images: attachedImages,
          selection,
          history: session.messages.slice(0, -2),
          readOnlyMode: true,
          signal,
          onThoughtUpdate: thought => {
            const wasActive = assistantMsg.thoughtActive;
            assistantMsg.thoughtText = thought?.text || assistantMsg.thoughtText;
            assistantMsg.thoughtActive = Boolean(thought?.active);
            if (assistantMsg.thoughtActive && !assistantMsg.thoughtStartedAt) {
              assistantMsg.thoughtStartedAt = Date.now();
            } else if (!assistantMsg.thoughtActive) {
              assistantMsg.thoughtStartedAt = 0;
            }
            if (typeof thought?.durationMs === 'number') {
              assistantMsg.thoughtDurationMs = thought.durationMs;
            }
            if (assistantMsg.thoughtActive) {
              assistantMsg.liveStream = null;
              assistantMsg.statusText = '';
              updateThoughtDom(assistantMsg);
            } else if (wasActive) {
              renderThread(true);
            }
          },
          onStreamUpdate: info => {
            assistantMsg.liveStream = info?.active ? info : null;
            if (info?.active) updateLiveStreamDom(assistantMsg);
            else renderThread(true);
          },
          onAssistantText: full => {
            assistantMsg.statusText = '';
            assistantMsg.liveStream = null;
            assistantMsg.text = full;
            updateAssistantTextDom(assistantMsg);
          },
          onToolStep: steps => {
            assistantMsg.toolSteps = steps;
            const running = steps.find(s => s.status === 'running');
            assistantMsg.statusText = running ? `${running.label}…` : '';
            renderThread(true);
          },
        });
        assistantMsg.liveStream = null;
        assistantMsg.toolSteps = res.toolSteps || assistantMsg.toolSteps;
        assistantMsg.text = res.text || assistantMsg.text;
        if (assistantMsg.text && (assistantMsg.text.length >= 48 || assistantMsg.text.includes('\n'))) {
          assistantMsg.suggestionText = assistantMsg.text;
        }
      } else {
        if (!isEditable()) throw new Error('当前文档为只读状态，请先启用编辑');
        const beforeAtoms = new Set(stage.listPendingUnits().flatMap(u => u.unitIds || [u.id]));
        const captureNewAtoms = () => {
          for (const u of stage.listPendingUnits()) {
            for (const atomId of (u.unitIds || [u.id])) {
              if (!beforeAtoms.has(atomId) && !assistantMsg.rawUnitIds.includes(atomId)) {
                assistantMsg.rawUnitIds.push(atomId);
              }
            }
          }
        };
        const res = await runWordAgentTask({
          desktop,
          endpoint,
          host,
          stage,
          prompt: cleanPrompt,
          images: attachedImages,
          skillId: skill.id,
          selection,
          history: session.messages.slice(0, -2),
          signal,
          onThoughtUpdate: thought => {
            const wasActive = assistantMsg.thoughtActive;
            assistantMsg.thoughtText = thought?.text || assistantMsg.thoughtText;
            assistantMsg.thoughtActive = Boolean(thought?.active);
            if (assistantMsg.thoughtActive && !assistantMsg.thoughtStartedAt) {
              assistantMsg.thoughtStartedAt = Date.now();
            } else if (!assistantMsg.thoughtActive) {
              assistantMsg.thoughtStartedAt = 0;
            }
            if (typeof thought?.durationMs === 'number') {
              assistantMsg.thoughtDurationMs = thought.durationMs;
            }
            if (assistantMsg.thoughtActive) {
              assistantMsg.liveStream = null;
              assistantMsg.statusText = '';
              updateThoughtDom(assistantMsg);
            } else if (wasActive) {
              renderThread(true);
            }
          },
          onStreamUpdate: info => {
            assistantMsg.liveStream = info?.active ? info : null;
            if (info?.active) updateLiveStreamDom(assistantMsg);
            else renderThread(true);
          },
          onAssistantText: full => {
            assistantMsg.text = full;
            if (full) assistantMsg.liveStream = null;
            updateAssistantTextDom(assistantMsg);
          },
          onToolStep: steps => {
            assistantMsg.toolSteps = steps;
            const running = steps.find(s => s.status === 'running');
            assistantMsg.statusText = running ? `${running.label}…` : '正在分析下一步…';
            for (const st of steps) {
              if (st.unitId && !assistantMsg.rawUnitIds.includes(st.unitId)) {
                assistantMsg.rawUnitIds.push(st.unitId);
              }
            }
            renderThread(true);
          },
          onSync: () => {
            captureNewAtoms();
            syncHunks();
          },
        });
        assistantMsg.liveStream = null;
        assistantMsg.toolSteps = res.toolSteps || assistantMsg.toolSteps;
        assistantMsg.text = res.text || assistantMsg.text;
        mutatedThisTurn = Boolean(res?.mutatedCount > 0);
        captureNewAtoms();
      }
    } catch (error) {
      assistantMsg.liveStream = null;
      if (error?.name === 'AbortError') {
        assistantMsg.statusText = '';
        if (!assistantMsg.text) assistantMsg.text = '已停止。';
      } else {
        assistantMsg.statusText = '';
        assistantMsg.error = error?.message || String(error);
        assistantMsg.needSetup = /API Key|401|403|未配置/i.test(assistantMsg.error);
      }
    } finally {
      stopLiveTicker();
      assistantMsg.thoughtActive = false;
      assistantMsg.thoughtStartedAt = 0;
      assistantMsg.liveStream = null;
      assistantMsg.statusText = '';
      uiState.streaming = false;
      uiState.abortController = null;
      if (uiState.mode === 'agent') {
        const afterSnap = stage.buildSettledDocumentSnapshot?.();
        const docChanged = Boolean(afterSnap && beforeTurnFingerprint && afterSnap.fingerprint !== beforeTurnFingerprint);
        if (mutatedThisTurn || assistantMsg.rawUnitIds.length > 0 || docChanged) {
          recordAssistantTurnCheckpoint(session, assistantMsg, cleanPrompt, beforeTurnParentCkptId);
        }
      }
      updateSendButton();
      syncHunks();
      renderCheckpointsTrigger();
      renderCheckpointsPopover();
      renderThread(true);
    }
  }

  /* ---------------------------------------------------------------- */
  /* 行内 AI 改写浮窗（Alt+K，极简两行胶囊）                              */
  /* ---------------------------------------------------------------- */
  function openInlineBar() {
    if (!isOpen() || !isEditable()) { notify('当前文档不可编辑'); return; }
    hideMiniToolbar?.();
    const ed = getEditor();
    if (!ed?.view) return;
    const { from, to } = ed.state.selection;
    const text = to > from ? ed.state.doc.textBetween(from, to, '\n') : '';

    uiState.inline = { open: true, from, to, text, hunkId: '', lastPrompt: '', status: 'idle', streaming: false };
    renderInlineBar();
    positionInlineBar(ed, from, to);
    requestAnimationFrame(() => $('#ai-inline-input', inlineBar)?.focus());
  }

  function positionInlineBar(ed, from, to) {
    if (!inlineBar) return;
    let anchor = { left: innerWidth / 2 - 205, top: 180, bottom: 200 };
    try {
      const s = ed.view.coordsAtPos(from);
      const e = ed.view.coordsAtPos(to);
      anchor = { left: Math.min(s.left, e.left), top: Math.min(s.top, e.top), bottom: Math.max(s.bottom, e.bottom) };
    } catch { /* fallback */ }
    inlineBar.hidden = false;
    const barW = inlineBar.offsetWidth || 410;
    const barH = inlineBar.offsetHeight || 86;
    const left = clamp(anchor.left, 14, innerWidth - barW - 14);
    const preferTop = anchor.top - barH - 10;
    const top = preferTop >= 86 ? preferTop : clamp(anchor.bottom + 10, 86, innerHeight - barH - 36);
    inlineBar.style.left = `${left}px`;
    inlineBar.style.top = `${top}px`;
  }

  function closeInlineBar() {
    if (!uiState.inline.open) return;
    if (uiState.inline.streaming) uiState.abortController?.abort();
    uiState.inline.open = false;
    if (inlineBar) { inlineBar.hidden = true; inlineBar.replaceChildren(); }
  }

  function renderInlineBar() {
    if (!inlineBar || !uiState.inline.open) return;
    const { text, status, streaming, lastPrompt } = uiState.inline;
    inlineBar.innerHTML = `
      <form class="ai-inline-form" id="ai-inline-form">
        <input id="ai-inline-input" class="ai-inline-input" type="text" value="${h(lastPrompt)}" placeholder="${text.trim() ? `修改选中 ${text.length} 字…` : '在此处生成内容…'}" ${streaming ? 'disabled' : ''}>
        <button type="submit" class="ai-send-btn${streaming ? ' is-stop' : ''}" data-ai-inline="${streaming ? 'stop' : 'run'}" aria-label="生成">
          ${streaming ? icon('Square') : icon('ArrowUp')}
        </button>
        <button type="button" class="ai-icon-btn" data-ai-inline="close" title="关闭 (Esc)" aria-label="关闭">${icon('X')}</button>
      </form>
      <div class="ai-inline-sub">
        ${status === 'streaming' ? `
          <span class="ai-pending-info"><span class="ai-spinner"></span><span>正在写入…</span></span>
          <button type="button" class="ai-mini-btn" data-ai-inline="stop">停止</button>
        ` : status === 'review' ? `
          <span>审阅修改</span>
          <div class="ai-pending-actions">
            <button type="button" class="ai-mini-btn is-reject" data-ai-inline="reject">拒绝</button>
            <button type="button" class="ai-mini-btn is-accept" data-ai-inline="accept">接受</button>
          </div>
        ` : `
          <div class="ai-inline-presets">
            ${INLINE_PRESETS.map((p, idx) => `<button type="button" class="ai-preset-chip" data-ai-inline-preset="${idx}">${h(p.label)}</button>`).join('')}
          </div>
        `}
      </div>
    `;
    paintIcons(inlineBar);
  }

  async function runInlineEdit(promptText) {
    const prompt = String(promptText || '').trim();
    const ed = getEditor();
    if (!prompt || !ed || uiState.inline.streaming) return;

    const endpoint = getActiveEndpoint(uiState.config);
    if (!endpoint) {
      closeInlineBar();
      notify('请先配置 API Key 并选择模型');
      openSettingsDialog();
      return;
    }

    if (uiState.inline.hunkId) {
      stage.rejectUnit(uiState.inline.hunkId);
      uiState.inline.hunkId = '';
    }
    ensureSessionInitialCheckpoint(currentSession());

    uiState.inline.lastPrompt = prompt;
    uiState.inline.status = 'streaming';
    uiState.inline.streaming = true;
    uiState.abortController = new AbortController();
    const signal = uiState.abortController.signal;
    renderInlineBar();

    try {
      const hasSel = Boolean(uiState.inline.text.trim());
      const topBlocks = listTopLevelBlocks(ed);
      let anchorIdx = topBlocks.findIndex(b => uiState.inline.from >= b.from && uiState.inline.from <= b.to);
      if (anchorIdx < 0) anchorIdx = Math.max(0, topBlocks.length - 1);
      const ctxStart = Math.max(0, anchorIdx - 3);
      const ctxEnd = Math.min(topBlocks.length - 1, anchorIdx + 3);
      const surroundingContext = topBlocks
        .slice(ctxStart, ctxEnd + 1)
        .filter(b => b.text?.trim())
        .map(b => `[${b.index}] ${b.text.replace(/\s+/g, ' ').slice(0, 260)}`)
        .join('\n');

      const needsStructuredInline = !hasSel || /(?:表格|列表|分点|拆成多段|标题|字号|字体|居中|居右|缩进|代码块)/.test(prompt);
      if (hasSel && !needsStructuredInline) {
        const fastMsgs = buildFastInlineRewriteMessages({
          prompt,
          selectedText: uiState.inline.text,
          surroundingContext,
          customSystemPrompt: endpoint.systemPrompt,
        });
        const raw = await runApiStream(desktop, endpoint, fastMsgs, { fastMode: true, signal });
        const cleanText = String(raw || '')
          .trim()
          .replace(/^```(?:\w+)?\s*([\s\S]*?)\s*```$/, '$1')
          .trim();
        const res = await streamDiffIntoRange(ed, {
          from: uiState.inline.from,
          to: uiState.inline.to,
          newText: cleanText || uiState.inline.text,
          summary: '行内改写',
          speedMs: 0,
          signal,
        });
        uiState.inline.hunkId = res.hunkId;
      } else {
        const messages = buildAgentMessages({
          prompt,
          blocks: [],
          selection: hasSel ? { text: uiState.inline.text } : null,
          surroundingContext,
          customSystemPrompt: endpoint.systemPrompt,
        });
        const raw = await runApiStream(desktop, endpoint, messages, { fastMode: true, signal });
        const parsed = parseStructuredEditResponse(raw);
        const firstEdit = parsed?.edits?.[0];

        if (hasSel) {
          const newText = firstEdit?.newText
            || (Array.isArray(parsed?.blocks) ? parsed.blocks.map(b => b.text || b.runs?.map(r => r.text).join('') || '').filter(Boolean).join('\n') : raw.trim());
          const res = await streamDiffIntoRange(ed, {
            from: uiState.inline.from,
            to: uiState.inline.to,
            newText,
            style: firstEdit?.style || null,
            summary: firstEdit?.summary || '行内改写',
            speedMs: 0,
            signal,
          });
          uiState.inline.hunkId = res.hunkId;
        } else {
          const blocks = Array.isArray(parsed?.blocks) && parsed.blocks.length
            ? parsed.blocks
            : parseMarkdownToWordBlocks(firstEdit?.newText || raw.trim());
          const created = await streamWordBlocks(ed, {
            blocks,
            atPos: uiState.inline.from,
            summary: '行内生成',
            speedMs: 0,
            signal,
          });
          uiState.inline.hunkId = created[0]?.hunkId || '';
        }
      }
      uiState.inline.status = 'review';
    } catch (error) {
      if (error?.name !== 'AbortError') notify(error?.message || '生成失败');
      uiState.inline.status = 'idle';
    } finally {
      uiState.inline.streaming = false;
      uiState.abortController = null;
      syncHunks();
      if (uiState.inline.open) renderInlineBar();
    }
  }

  /* ---------------------------------------------------------------- */
  /* 全新两栏式 API 与模型设置弹窗（无 SK 绝不显示假模型列表）              */
  /* ---------------------------------------------------------------- */
  function openSettingsDialog() {
    if (!settingsDialog) return;
    uiState.modelMenuOpen = false;
    renderModelPopover();

    const draft = structuredClone(uiState.config);
    let selectedId = draft.activeProvider || AI_PROVIDERS[0].id;
    let selectedVendorId = '';
    let showKey = false;
    let loadingModels = false;
    let testing = false;
    let statusMsg = null; // { ok: boolean, text: string }

    const currentEntry = () => draft.providers[selectedId];

    const resolveActiveVendor = (vendorGroups, currentModel) => {
      if (!vendorGroups.length) return 'all';
      if (selectedVendorId === 'all' && vendorGroups.length > 1) return 'all';
      if (selectedVendorId && vendorGroups.some(g => g.vendorId === selectedVendorId)) return selectedVendorId;
      if (currentModel) {
        const vid = classifyModelVendor(currentModel, selectedId).id;
        if (vendorGroups.some(g => g.vendorId === vid)) return vid;
      }
      return vendorGroups[0].vendorId;
    };

    const syncInputsToDraft = () => {
      const entry = currentEntry();
      const keyEl = $('#ai-cfg-key', settingsDialog);
      const urlEl = $('#ai-cfg-url', settingsDialog);
      if (keyEl) {
        const nextKey = keyEl.value.trim();
        if (!nextKey && entry.apiKey) entry.models = [];
        entry.apiKey = nextKey;
      }
      if (urlEl) entry.baseUrl = urlEl.value.trim();
      const protoEl = $('#ai-cfg-protocol', settingsDialog);
      if (protoEl) entry.protocol = protoEl.value;
      const modelSel = $('#ai-cfg-model-select', settingsDialog);
      if (modelSel && modelSel.value) {
        draft.activeProvider = selectedId;
        draft.activeModel = modelSel.value;
      }
      const tempEl = $('#ai-cfg-temp', settingsDialog);
      if (tempEl) draft.temperature = Number(tempEl.value ?? 0.4);
      const imgModelEl = $('#ai-cfg-image-model', settingsDialog);
      if (imgModelEl) draft.imageModel = imgModelEl.value.trim();
      const sysEl = $('#ai-cfg-sys', settingsDialog);
      if (sysEl) draft.systemPrompt = sysEl.value || '';
    };

    const renderModal = () => {
      const provider = providerById(selectedId);
      const entry = currentEntry();
      const hasKey = Boolean(entry.apiKey);
      const models = hasKey ? entry.models : [];
      const vendorGroups = hasKey ? groupModelsByVendor(models, selectedId) : [];
      const candidateActive = draft.activeProvider === selectedId && models.includes(draft.activeModel)
        ? draft.activeModel
        : (models[0] || '');
      const effVendorId = resolveActiveVendor(vendorGroups, candidateActive);
      selectedVendorId = effVendorId;
      const filteredModels = effVendorId === 'all'
        ? models
        : (vendorGroups.find(g => g.vendorId === effVendorId)?.models || models);
      const activeForThis = filteredModels.includes(candidateActive)
        ? candidateActive
        : (filteredModels[0] || '');

      const directProviders = AI_PROVIDERS.filter(p => p.group !== 'aggregator');
      const aggProviders = AI_PROVIDERS.filter(p => p.group === 'aggregator');
      const renderProviderNavItem = item => {
        const pEntry = draft.providers[item.id];
        const configured = Boolean(pEntry?.apiKey);
        const count = configured ? (pEntry.models?.length || 0) : 0;
        return `
          <button type="button" class="ai-provider-nav-item${selectedId === item.id ? ' is-selected' : ''}" data-ai-provider="${h(item.id)}">
            <span class="ai-provider-nav-left">
              <span class="ai-model-dot${configured ? ' is-ready' : ''}"></span>
              <span>${h(item.name)}</span>
            </span>
            ${count ? `<span class="ai-provider-count">${count}</span>` : ''}
          </button>
        `;
      };

      settingsDialog.innerHTML = `
        <div class="ai-settings-shell">
          <aside class="ai-settings-nav">
            <div class="ai-settings-nav-title">模型厂商直连</div>
            <div class="ai-provider-list">
              ${directProviders.map(renderProviderNavItem).join('')}
            </div>
            <div class="ai-settings-nav-title is-sub">聚合与自定义中转</div>
            <div class="ai-provider-list">
              ${aggProviders.map(renderProviderNavItem).join('')}
            </div>
          </aside>

          <section class="ai-settings-main">
            <header class="ai-settings-head">
              <div class="ai-settings-head-left">
                <h2>${h(provider.name)}</h2>
                <span class="ai-conn-badge${hasKey && models.length ? ' is-ok' : ''}">
                  ${hasKey ? (models.length ? `已加载 ${vendorGroups.length} 家厂商 · 共 ${models.length} 款模型` : '已填 SK · 待获取模型') : '未配置'}
                </span>
              </div>
              <button type="button" class="ai-icon-btn" data-ai-modal="close" aria-label="关闭">${icon('X')}</button>
            </header>

            <div class="ai-settings-body">
              <div class="ai-field">
                <label for="ai-cfg-key">API Key</label>
                <div class="ai-input-row">
                  <input id="ai-cfg-key" type="${showKey ? 'text' : 'password'}" value="${h(entry.apiKey)}" placeholder="${h(provider.keyPlaceholder)}" autocomplete="off">
                  <button type="button" class="ai-icon-btn" data-ai-modal="toggleKey" title="${showKey ? '隐藏' : '显示'}" aria-label="${showKey ? '隐藏' : '显示'}">${icon(showKey ? 'EyeOff' : 'Eye')}</button>
                  <button type="button" class="ai-btn-primary" data-ai-modal="fetchModels" ${loadingModels ? 'disabled' : ''}>
                    ${icon('RefreshCw')}<span>${loadingModels ? '获取中…' : '获取模型'}</span>
                  </button>
                </div>
              </div>

              ${selectedId === 'custom' ? `
                <div class="ai-field-two">
                  <div class="ai-field">
                    <label for="ai-cfg-url">API Base URL</label>
                    <input id="ai-cfg-url" type="url" value="${h(entry.baseUrl)}" placeholder="https://api.example.com/v1">
                  </div>
                  <div class="ai-field">
                    <label for="ai-cfg-protocol">接口协议</label>
                    <select id="ai-cfg-protocol">
                      <option value="openai"${entry.protocol === 'openai' ? ' selected' : ''}>OpenAI 兼容</option>
                      <option value="anthropic"${entry.protocol === 'anthropic' ? ' selected' : ''}>Claude 原生</option>
                      <option value="gemini"${entry.protocol === 'gemini' ? ' selected' : ''}>Gemini 原生</option>
                    </select>
                  </div>
                </div>
              ` : `
                <div class="ai-field">
                  <label for="ai-cfg-url">API Base URL</label>
                  <input id="ai-cfg-url" type="url" value="${h(entry.baseUrl || provider.baseUrl)}" placeholder="${h(provider.baseUrl)}">
                </div>
              `}

              <div class="ai-field">
                <div class="ai-field-head">
                  <label for="ai-cfg-model-select">模型分类与款式选择（先选哪家，再选哪一款）</label>
                  ${hasKey && models.length ? `<span class="ai-field-meta">左下角模型菜单同样支持按厂商分类切换</span>` : ''}
                </div>
                ${!hasKey ? `
                  <div class="ai-models-empty">请先填写 API Key，再点击「获取模型」加载可用模型列表</div>
                ` : models.length ? `
                  ${vendorGroups.length > 1 ? `
                    <div class="ai-cfg-vendor-pills" role="tablist" aria-label="快捷切换模型厂商">
                      ${vendorGroups.map(vg => `
                        <button type="button" class="ai-vendor-pill${effVendorId === vg.vendorId ? ' is-active' : ''}" data-ai-cfg-vendor="${h(vg.vendorId)}">
                          <span>${h(vg.shortName)}</span>
                          <small>${vg.models.length}</small>
                        </button>
                      `).join('')}
                      <button type="button" class="ai-vendor-pill${effVendorId === 'all' ? ' is-active' : ''}" data-ai-cfg-vendor="all">
                        <span>全部</span>
                        <small>${models.length}</small>
                      </button>
                    </div>
                  ` : ''}
                  <div class="ai-model-cascade-grid">
                    <div class="ai-cascade-col">
                      <span class="ai-cascade-sublabel">1. 选择哪家模型（品牌分类）</span>
                      <select id="ai-cfg-vendor-select" aria-label="选择模型所属厂商">
                        ${vendorGroups.map(vg => `
                          <option value="${h(vg.vendorId)}"${effVendorId === vg.vendorId ? ' selected' : ''}>${h(vg.name)}（${vg.models.length} 款）</option>
                        `).join('')}
                        ${vendorGroups.length > 1 ? `<option value="all"${effVendorId === 'all' ? ' selected' : ''}>全部厂商（${models.length} 款）</option>` : ''}
                      </select>
                    </div>
                    <div class="ai-cascade-col">
                      <span class="ai-cascade-sublabel">2. 选择哪一款模型（共 ${filteredModels.length} 款）</span>
                      <select id="ai-cfg-model-select" aria-label="选择具体模型款式">
                        ${filteredModels.map(id => `<option value="${h(id)}"${activeForThis === id ? ' selected' : ''}>${h(id)}</option>`).join('')}
                      </select>
                    </div>
                  </div>
                  <div class="ai-input-row">
                    <input id="ai-cfg-add-model" type="text" placeholder="或手动补充模型 ID（自动归入对应厂商分类）">
                    <button type="button" class="ai-btn-secondary" data-ai-modal="addModel">${icon('Plus')}<span>添加</span></button>
                  </div>
                ` : `
                  <div class="ai-models-empty">点击上方「获取模型」自动拉取，或在下方手动添加模型 ID</div>
                  <div class="ai-input-row">
                    <input id="ai-cfg-add-model" type="text" placeholder="手动输入模型 ID，如 deepseek-chat / claude-sonnet-4-5">
                    <button type="button" class="ai-btn-secondary" data-ai-modal="addModel">${icon('Plus')}<span>添加</span></button>
                  </div>
                `}
              </div>

              ${statusMsg ? `<div class="ai-status-msg ${statusMsg.ok ? 'is-ok' : 'is-err'}">${h(statusMsg.text)}</div>` : ''}

              <details class="ai-advanced-details">
                <summary>${icon('SlidersHorizontal')}<span>高级参数（生图模型 / 温度 / 写作偏好）</span></summary>
                <div class="ai-advanced-grid">
                  <div class="ai-field">
                    <label for="ai-cfg-image-model">点阵生图模型 ID（可选，留空自动使用内置 3× 高清矢量插画引擎）</label>
                    <input id="ai-cfg-image-model" type="text" value="${h(draft.imageModel || '')}" placeholder="如 dall-e-3 / gpt-image-1 / Kwai-Kolors/Kolors / imagen-3.0-generate-002">
                  </div>
                  <div class="ai-field">
                    <label for="ai-cfg-temp">温度 (0 – 2)</label>
                    <input id="ai-cfg-temp" type="number" min="0" max="2" step="0.1" value="${h(String(draft.temperature ?? 0.4))}">
                  </div>
                  <div class="ai-field">
                    <label for="ai-cfg-sys">全局写作偏好</label>
                    <textarea id="ai-cfg-sys" rows="2" placeholder="例如：语言简洁正式，保留原有专业术语与数据…">${h(draft.systemPrompt || '')}</textarea>
                  </div>
                </div>
              </details>
            </div>

            <footer class="ai-settings-footer">
              <div class="ai-settings-footer-left">
                ${hasKey && models.length ? `<button type="button" class="ai-btn-secondary" data-ai-modal="test" ${testing ? 'disabled' : ''}>${icon('Wifi')}<span>${testing ? '测试中…' : '测试连接'}</span></button>` : ''}
                ${hasKey ? `<button type="button" class="ai-btn-ghost" data-ai-modal="clearProvider">清除此 SK</button>` : ''}
              </div>
              <div class="ai-settings-footer-right">
                <button type="button" class="ai-btn-secondary" data-ai-modal="close">取消</button>
                <button type="button" class="ai-btn-primary" data-ai-modal="save">${icon('Check')}<span>保存</span></button>
              </div>
            </footer>
          </section>
        </div>
      `;
      paintIcons(settingsDialog);
    };

    settingsDialog.oninput = event => {
      if (event.target.id === 'ai-cfg-key') {
        const entry = currentEntry();
        const prevHas = Boolean(entry.apiKey);
        syncInputsToDraft();
        const nextHas = Boolean(entry.apiKey);
        if (prevHas !== nextHas) {
          const pos = event.target.selectionStart;
          renderModal();
          const el = $('#ai-cfg-key', settingsDialog);
          if (el) { el.focus(); if (typeof pos === 'number') el.setSelectionRange(pos, pos); }
        }
      }
    };

    const switchModalVendor = nextVendorId => {
      syncInputsToDraft();
      selectedVendorId = nextVendorId;
      const entry = currentEntry();
      const vGroups = groupModelsByVendor(entry.models || [], selectedId);
      const bucket = nextVendorId === 'all'
        ? (entry.models || [])
        : (vGroups.find(g => g.vendorId === nextVendorId)?.models || []);
      if (bucket.length) {
        draft.activeProvider = selectedId;
        if (!bucket.includes(draft.activeModel)) {
          draft.activeModel = bucket[0];
        }
      }
      renderModal();
    };

    settingsDialog.onchange = event => {
      if (event.target.id === 'ai-cfg-vendor-select') {
        switchModalVendor(event.target.value);
      } else if (event.target.id === 'ai-cfg-model-select') {
        draft.activeProvider = selectedId;
        draft.activeModel = event.target.value;
      }
    };

    settingsDialog.onclick = async event => {
      const vendorBtn = event.target.closest('[data-ai-cfg-vendor]');
      if (vendorBtn) {
        switchModalVendor(vendorBtn.dataset.aiCfgVendor);
        return;
      }

      const navBtn = event.target.closest('[data-ai-provider]');
      if (navBtn) {
        syncInputsToDraft();
        selectedId = navBtn.dataset.aiProvider;
        selectedVendorId = '';
        showKey = false;
        statusMsg = null;
        renderModal();
        return;
      }

      const btn = event.target.closest('[data-ai-modal]');
      if (!btn) return;
      const action = btn.dataset.aiModal;

      if (action === 'close') {
        settingsDialog.close();
      } else if (action === 'toggleKey') {
        syncInputsToDraft();
        showKey = !showKey;
        renderModal();
      } else if (action === 'clearProvider') {
        const entry = currentEntry();
        entry.apiKey = '';
        entry.models = [];
        if (draft.activeProvider === selectedId) {
          draft.activeProvider = '';
          draft.activeModel = '';
        }
        statusMsg = null;
        renderModal();
      } else if (action === 'addModel') {
        syncInputsToDraft();
        const entry = currentEntry();
        const customId = $('#ai-cfg-add-model', settingsDialog)?.value.trim();
        if (!entry.apiKey) {
          statusMsg = { ok: false, text: '请先填写 API Key' };
          renderModal();
          return;
        }
        if (!customId) return;
        if (!entry.models.includes(customId)) entry.models.unshift(customId);
        draft.activeProvider = selectedId;
        draft.activeModel = customId;
        selectedVendorId = classifyModelVendor(customId, selectedId).id;
        statusMsg = { ok: true, text: `已添加模型：${customId}` };
        renderModal();
      } else if (action === 'fetchModels') {
        syncInputsToDraft();
        const entry = currentEntry();
        if (!entry.apiKey) {
          statusMsg = { ok: false, text: '请先填写 API Key' };
          renderModal();
          return;
        }
        loadingModels = true;
        statusMsg = { ok: true, text: '正在连接接口获取模型列表…' };
        renderModal();
        try {
          const res = await desktop.aiListModels({ ...entry, providerId: selectedId });
          if (Array.isArray(res?.models) && res.models.length) {
            entry.models = res.models;
            draft.activeProvider = selectedId;
            if (!res.models.includes(draft.activeModel)) draft.activeModel = res.models[0];
            selectedVendorId = classifyModelVendor(draft.activeModel, selectedId).id;
            const vCount = groupModelsByVendor(res.models, selectedId).length;
            statusMsg = { ok: true, text: `成功获取 ${vCount} 家厂商 · 共 ${res.models.length} 款可用模型` };
          } else {
            statusMsg = { ok: false, text: '接口未返回模型列表，可在下方手动添加模型 ID' };
          }
        } catch (err) {
          statusMsg = { ok: false, text: `获取失败：${err?.message || String(err)}` };
        } finally {
          loadingModels = false;
          renderModal();
        }
      } else if (action === 'test') {
        syncInputsToDraft();
        const entry = currentEntry();
        const targetModel = (draft.activeProvider === selectedId && draft.activeModel) || entry.models[0];
        if (!entry.apiKey || !targetModel) return;
        testing = true;
        statusMsg = { ok: true, text: `正在测试 ${targetModel}…` };
        renderModal();
        try {
          await desktop.aiTestConnection({ ...entry, model: targetModel });
          statusMsg = { ok: true, text: `连接成功：${targetModel} 响应正常` };
        } catch (err) {
          statusMsg = { ok: false, text: `测试失败：${err?.message || String(err)}` };
        } finally {
          testing = false;
          renderModal();
        }
      } else if (action === 'save') {
        syncInputsToDraft();
        const entry = currentEntry();
        /// 若当前服务商填了 SK 但还没有拉取模型，保存时先尝试自动拉取一次真实模型列表。
        if (entry.apiKey && !entry.models.length && desktop?.aiListModels) {
          loadingModels = true;
          statusMsg = { ok: true, text: '正在验证 SK 并同步模型列表…' };
          renderModal();
          try {
            const res = await desktop.aiListModels({ ...entry, providerId: selectedId });
            if (Array.isArray(res?.models) && res.models.length) {
              entry.models = res.models;
            }
          } catch {
            /// 接口不可达时仍保存 SK，用户稍后可点「获取模型」或手动添加。
          } finally {
            loadingModels = false;
          }
        }
        if (entry.apiKey && entry.models.length) {
          draft.activeProvider = selectedId;
          if (!entry.models.includes(draft.activeModel)) draft.activeModel = entry.models[0];
        }
        uiState.config = normalizeAiConfig(draft);
        await persistAiConfig();
        renderComposerModel();
        renderThread(false);
        settingsDialog.close();
        const label = activeModelLabel(uiState.config);
        notify(label ? `已启用模型：${label}` : '配置已保存');
      }
    };

    renderModal();
    if (!settingsDialog.open) settingsDialog.showModal();
  }

  /* ---------------------------------------------------------------- */
  /* 侧边栏开关、拖拽宽度与事件绑定                                       */
  /* ---------------------------------------------------------------- */
  function setSidebarOpen(nextOpen, { focusInput = true } = {}) {
    uiState.open = Boolean(nextOpen);
    document.body.classList.toggle('ai-sidebar-open', uiState.open);
    document.documentElement.style.setProperty('--ai-sidebar-width', `${uiState.width}px`);
    if (sidebar) sidebar.hidden = !uiState.open;
    if (resizer) resizer.hidden = !uiState.open;
    if (uiState.open) {
      const sel = readCurrentSelection();
      if (sel) { uiState.capturedSelection = sel; uiState.useSelection = true; }
      renderComposerContext();
      renderComposerModel();
      renderThread(true);
      if (focusInput && isOpen()) {
        requestAnimationFrame(() => $('#ai-composer-input', sidebar)?.focus());
      }
    } else {
      uiState.historyOpen = false;
      uiState.modelMenuOpen = false;
      uiState.skillMenuOpen = false;
      renderHistoryPopover();
      renderModelPopover();
      renderSkillPopover();
    }
    syncHunks();
  }

  function toggleSidebar() {
    if (!isOpen()) { notify('请先新建或打开文档'); return; }
    setSidebarOpen(!uiState.open);
  }

  function initResizer() {
    if (!resizer || !sidebar) return;
    resizer.addEventListener('pointerdown', event => {
      resizer.setPointerCapture(event.pointerId);
      resizer.classList.add('is-dragging');
      event.preventDefault();
    });
    resizer.addEventListener('pointermove', event => {
      if (!resizer.hasPointerCapture(event.pointerId)) return;
      const nextWidth = clamp(window.innerWidth - event.clientX, 310, Math.min(580, Math.floor(window.innerWidth * 0.5)));
      uiState.width = nextWidth;
      document.documentElement.style.setProperty('--ai-sidebar-width', `${nextWidth}px`);
      sidebar.style.setProperty('--ai-sidebar-width', `${nextWidth}px`);
    });
    const endDrag = () => resizer.classList.remove('is-dragging');
    resizer.addEventListener('pointerup', endDrag);
    resizer.addEventListener('pointercancel', endDrag);
  }

  function bindEvents() {
    toggleBtn?.addEventListener('click', () => toggleSidebar());

    sidebar?.addEventListener('click', event => {
      const modeBtn = event.target.closest('[data-ai-mode]');
      if (modeBtn) {
        uiState.mode = modeBtn.dataset.aiMode === 'ask' ? 'ask' : 'agent';
        for (const tab of sidebar.querySelectorAll('[data-ai-mode]')) {
          const active = tab.dataset.aiMode === uiState.mode;
          tab.classList.toggle('is-active', active);
          tab.setAttribute('aria-selected', String(active));
        }
        const input = $('#ai-composer-input', sidebar);
        if (input) input.placeholder = uiState.mode === 'agent' ? '输入指令、粘贴/拖入图片，或输入 / 选择排版技能…' : '向文档或附图提问…';
        renderComposerAttachments();
        return;
      }

      const removeImgBtn = event.target.closest('[data-ai-remove-img]');
      if (removeImgBtn) {
        const id = removeImgBtn.dataset.aiRemoveImg;
        uiState.pendingImages = uiState.pendingImages.filter(img => img.id !== id);
        renderComposerAttachments();
        return;
      }

      const imgActBtn = event.target.closest('[data-ai-img-act]');
      if (imgActBtn) {
        const act = ATTACHED_IMAGE_ACTIONS[Number(imgActBtn.dataset.aiImgAct)];
        if (act && !uiState.streaming) {
          const input = $('#ai-composer-input', sidebar);
          const custom = input?.value?.trim();
          if (input) { input.value = ''; input.style.height = 'auto'; }
          void runSidebarPrompt(custom || act.prompt);
        }
        return;
      }

      const quickBtn = event.target.closest('[data-ai-quick]');
      if (quickBtn) {
        const item = QUICK_ACTIONS[Number(quickBtn.dataset.aiQuick)];
        if (item) {
          const targetMode = item.mode === 'ask' ? 'ask' : 'agent';
          uiState.mode = targetMode;
          for (const tab of sidebar.querySelectorAll('[data-ai-mode]')) {
            const active = tab.dataset.aiMode === targetMode;
            tab.classList.toggle('is-active', active);
            tab.setAttribute('aria-selected', String(active));
          }
          if (item.prefill) {
            const input = $('#ai-composer-input', sidebar);
            if (input) {
              input.value = item.prefill;
              input.focus();
              input.setSelectionRange(input.value.length, input.value.length);
            }
            return;
          }
          void runSidebarPrompt(item.prompt, item.skillId || null);
        }
        return;
      }

      const pickSkill = event.target.closest('[data-ai-pick-skill]');
      if (pickSkill) {
        uiState.activeSkillId = pickSkill.dataset.aiPickSkill;
        uiState.skillMenuOpen = false;
        uiState.skillQuery = '';
        renderSkillPopover();
        renderComposerContext();
        const input = $('#ai-composer-input', sidebar);
        if (input && input.value.startsWith('/')) {
          input.value = input.value.replace(/^\/[^\s]*\s*/, '');
        }
        input?.focus();
        return;
      }

      const cardCompare = event.target.closest('[data-ai-card-compare]');
      if (cardCompare) { event.stopPropagation(); handleCompareHunk(cardCompare.dataset.aiCardCompare); return; }
      const cardAccept = event.target.closest('[data-ai-card-accept]');
      if (cardAccept) { event.stopPropagation(); handleAcceptHunk(cardAccept.dataset.aiCardAccept); return; }
      const cardReject = event.target.closest('[data-ai-card-reject]');
      if (cardReject) { event.stopPropagation(); handleRejectHunk(cardReject.dataset.aiCardReject); return; }
      const jumpRow = event.target.closest('[data-ai-jump]');
      if (jumpRow) { focusHunk(jumpRow.dataset.aiJump, true); return; }

      const applySuggestion = event.target.closest('[data-ai-apply-suggestion]');
      const restoreBtn = event.target.closest('[data-ai-restore-checkpoint]');
      if (restoreBtn) {
        event.stopPropagation();
        restoreToCheckpoint(restoreBtn.dataset.aiRestoreCheckpoint);
        return;
      }

      if (applySuggestion) {
        const session = currentSession();
        const msg = session.messages.find(m => m.id === applySuggestion.dataset.aiApplySuggestion);
        const ed = getEditor();
        if (msg?.suggestionText && ed && isEditable()) {
          ensureSessionInitialCheckpoint(session);
          internalDocSyncDepth++;
          void streamWordBlocks(ed, {
            blocks: parseMarkdownToWordBlocks(msg.suggestionText),
            summary: 'AI 写入',
            speedMs: 0,
          }).then(created => {
            for (const c of (created || [])) {
              if (c?.hunkId && !msg.rawUnitIds.includes(c.hunkId)) msg.rawUnitIds.push(c.hunkId);
            }
            recordAssistantTurnCheckpoint(session, msg, '问答建议写入文档');
            syncHunks();
            renderCheckpointsTrigger();
            renderThread(true);
          }).finally(() => {
            internalDocSyncDepth--;
          });
        }
        return;
      }

      const sessionBtn = event.target.closest('[data-ai-session]');
      if (sessionBtn) {
        uiState.currentSessionId = sessionBtn.dataset.aiSession;
        uiState.historyOpen = false;
        renderHistoryPopover();
        renderThread(true);
        return;
      }

      const refreshBtn = event.target.closest('[data-ai-refresh-provider]');
      if (refreshBtn) {
        event.stopPropagation();
        void refreshProviderModels(refreshBtn.dataset.aiRefreshProvider, { silent: false });
        return;
      }

      const vendorTabBtn = event.target.closest('[data-ai-vendor-tab]');
      if (vendorTabBtn) {
        event.stopPropagation();
        uiState.modelVendorTab = vendorTabBtn.dataset.aiVendorTab;
        renderModelPopover();
        return;
      }

      const pickModel = event.target.closest('[data-ai-pick-model]');
      if (pickModel) {
        uiState.config.activeProvider = pickModel.dataset.aiPickProvider;
        uiState.config.activeModel = pickModel.dataset.aiPickModel;
        uiState.modelVendorTab = classifyModelVendor(uiState.config.activeModel, uiState.config.activeProvider).id;
        uiState.modelMenuOpen = false;
        uiState.modelSearch = '';
        renderModelPopover();
        renderComposerModel();
        void persistAiConfig();
        notify(`已切换模型：${uiState.config.activeModel}`);
        return;
      }

      const cmdBtn = event.target.closest('[data-ai-cmd]');
      if (!cmdBtn) return;
      const cmd = cmdBtn.dataset.aiCmd;
      if (cmd === 'submit') {
        const input = $('#ai-composer-input', sidebar);
        const val = input?.value || '';
        if (val.trim() || uiState.pendingImages.length > 0) {
          if (input) { input.value = ''; input.style.height = 'auto'; }
          void runSidebarPrompt(val);
        }
      } else if (cmd === 'pickImage') {
        $('#ai-image-file-input', sidebar)?.click();
      } else if (cmd === 'stop') {
        uiState.abortController?.abort();
      } else if (cmd === 'newChat') {
        createSession();
        uiState.historyOpen = false;
        uiState.checkpointsOpen = false;
        renderHistoryPopover();
        renderCheckpointsPopover();
        renderThread(false);
        $('#ai-composer-input', sidebar)?.focus();
      } else if (cmd === 'toggleCheckpoints') {
        uiState.checkpointsOpen = !uiState.checkpointsOpen;
        if (uiState.checkpointsOpen) {
          uiState.historyOpen = false;
          uiState.modelMenuOpen = false;
          uiState.skillMenuOpen = false;
          renderHistoryPopover();
          renderModelPopover();
          renderSkillPopover();
        }
        renderCheckpointsTrigger();
        renderCheckpointsPopover();
      } else if (cmd === 'toggleHistory') {
        uiState.historyOpen = !uiState.historyOpen;
        if (uiState.historyOpen) {
          uiState.checkpointsOpen = false;
          uiState.modelMenuOpen = false;
          uiState.skillMenuOpen = false;
          renderCheckpointsPopover();
          renderCheckpointsTrigger();
          renderModelPopover();
          renderSkillPopover();
        }
        renderHistoryPopover();
      } else if (cmd === 'toggleSkillMenu') {
        uiState.skillMenuOpen = !uiState.skillMenuOpen;
        uiState.skillQuery = '';
        if (uiState.skillMenuOpen) {
          uiState.modelMenuOpen = false;
          uiState.historyOpen = false;
          renderModelPopover();
          renderHistoryPopover();
        }
        renderSkillPopover();
      } else if (cmd === 'toggleModelMenu') {
        const groups = getConfiguredModelGroups(uiState.config);
        /// 尚未配置任何 SK 时直接打开 API 设置弹窗，免去多点一次。
        if (!groups.length) {
          openSettingsDialog();
          return;
        }
        uiState.modelMenuOpen = !uiState.modelMenuOpen;
        uiState.modelSearch = '';
        if (uiState.modelMenuOpen) {
          uiState.modelVendorTab = uiState.config.activeModel
            ? classifyModelVendor(uiState.config.activeModel, uiState.config.activeProvider).id
            : '';
          uiState.historyOpen = false;
          uiState.skillMenuOpen = false;
          renderHistoryPopover();
          renderSkillPopover();
        }
        renderModelPopover();
        if (uiState.modelMenuOpen) requestAnimationFrame(() => $('#ai-model-search', sidebar)?.focus());
      } else if (cmd === 'openSettings') {
        uiState.modelMenuOpen = false;
        uiState.skillMenuOpen = false;
        renderModelPopover();
        renderSkillPopover();
        openSettingsDialog();
      } else if (cmd === 'openTemplateTrainer') {
        uiState.modelMenuOpen = false;
        uiState.skillMenuOpen = false;
        renderModelPopover();
        renderSkillPopover();
        openTemplateTrainer();
      } else if (cmd === 'closeSidebar') {
        setSidebarOpen(false);
      } else if (cmd === 'acceptAll') {
        handleAcceptAll();
      } else if (cmd === 'rejectAll') {
        handleRejectAll();
      } else if (cmd === 'scopeDoc') {
        uiState.useSelection = false;
        renderComposerContext();
      } else if (cmd === 'scopeSel') {
        uiState.useSelection = true;
        renderComposerContext();
      } else if (cmd === 'openInline') {
        openInlineBar();
      }
    });

    sidebar?.addEventListener('toggle', event => {
      const card = event.target;
      if (card instanceof HTMLDetailsElement && card.dataset.aiThought) {
        const msg = currentSession().messages.find(m => m.id === card.dataset.aiThought);
        if (msg && !msg.thoughtActive) {
          msg.thoughtExpanded = card.open;
        }
      }
    }, true);

    sidebar?.addEventListener('input', event => {
      if (event.target.id === 'ai-composer-input') {
        event.target.style.height = 'auto';
        event.target.style.height = `${Math.min(150, Math.max(46, event.target.scrollHeight))}px`;
        const val = event.target.value;
        /// 在输入框开头键入 / 时自动弹出 Word 排版技能快捷面板。
        const slashMatch = val.match(/^\/([^\s]*)$/);
        if (slashMatch && uiState.mode === 'agent') {
          uiState.skillMenuOpen = true;
          uiState.skillQuery = slashMatch[1] || '';
          uiState.modelMenuOpen = false;
          renderModelPopover();
          renderSkillPopover();
        } else if (uiState.skillMenuOpen && uiState.skillQuery !== '' || (uiState.skillMenuOpen && !val.startsWith('/'))) {
          uiState.skillMenuOpen = false;
          uiState.skillQuery = '';
          renderSkillPopover();
        }
      } else if (event.target.id === 'ai-model-search') {
        uiState.modelSearch = event.target.value;
        const caret = event.target.selectionStart;
        renderModelPopover();
        const searchEl = $('#ai-model-search', sidebar);
        if (searchEl) { searchEl.focus(); if (typeof caret === 'number') searchEl.setSelectionRange(caret, caret); }
      }
    });

    sidebar?.addEventListener('keydown', event => {
      if (event.target.id === 'ai-composer-input' && event.key === 'Escape' && uiState.skillMenuOpen) {
        event.preventDefault();
        uiState.skillMenuOpen = false;
        uiState.skillQuery = '';
        renderSkillPopover();
        return;
      }
      if (event.target.id === 'ai-composer-input' && event.key === 'Enter' && !event.shiftKey && !event.isComposing) {
        event.preventDefault();
        const val = event.target.value;
        if ((val.trim() || uiState.pendingImages.length > 0) && !uiState.streaming) {
          event.target.value = '';
          event.target.style.height = 'auto';
          void runSidebarPrompt(val);
        }
      }
    });

    sidebar?.addEventListener('change', event => {
      if (event.target.id === 'ai-image-file-input') {
        const files = event.target.files;
        if (files?.length) void appendPendingImageFiles(files);
        event.target.value = '';
      }
    });

    sidebar?.addEventListener('paste', event => {
      if (event.target.id !== 'ai-composer-input') return;
      const items = [...(event.clipboardData?.items || [])];
      const imgFiles = items
        .filter(it => it.kind === 'file' && it.type.startsWith('image/'))
        .map(it => it.getAsFile())
        .filter(Boolean);
      if (imgFiles.length) {
        event.preventDefault();
        void appendPendingImageFiles(imgFiles);
        return;
      }
      const plainText = event.clipboardData?.getData('text/plain') || '';
      if (!plainText && desktop?.readRichClipboard) {
        // 兼容 Windows 原生截图工具 (Win+Shift+S / CF_DIB 位图) 直接在输入框 Ctrl+V 粘贴
        void desktop.readRichClipboard().then(clip => {
          if (clip?.imagePngBase64) {
            return normalizeDataUrlToAttachment(`data:image/png;base64,${clip.imagePngBase64}`, '截图粘贴.png')
              .then(att => {
                if (uiState.pendingImages.length < 6) {
                  uiState.pendingImages.push(att);
                  renderComposerAttachments();
                }
              });
          }
        }).catch(() => {});
      }
    });

    sidebar?.addEventListener('dragover', event => {
      const hasFiles = [...(event.dataTransfer?.items || [])].some(it => it.kind === 'file');
      if (!hasFiles) return;
      event.preventDefault();
      $('#ai-composer-box', sidebar)?.classList.add('is-dragover');
    });

    sidebar?.addEventListener('dragleave', event => {
      if (!sidebar.contains(event.relatedTarget)) {
        $('#ai-composer-box', sidebar)?.classList.remove('is-dragover');
      }
    });

    sidebar?.addEventListener('drop', event => {
      $('#ai-composer-box', sidebar)?.classList.remove('is-dragover');
      const files = [...(event.dataTransfer?.files || [])].filter(f => /^image\//i.test(f.type) || /\.(?:png|jpe?g|gif|bmp|webp|svg)$/i.test(f.name || ''));
      if (!files.length) return;
      event.preventDefault();
      event.stopPropagation();
      void appendPendingImageFiles(files);
    });

    document.addEventListener('pointerdown', event => {
      if (uiState.modelMenuOpen && !event.target.closest('#ai-model-popover, #ai-model-trigger')) {
        uiState.modelMenuOpen = false;
        renderModelPopover();
      }
      if (uiState.skillMenuOpen && !event.target.closest('#ai-skill-popover, #ai-skill-trigger, #ai-composer-input')) {
        uiState.skillMenuOpen = false;
        uiState.skillQuery = '';
        renderSkillPopover();
      }
      if (uiState.historyOpen && !event.target.closest('#ai-history-popover, [data-ai-cmd="toggleHistory"]')) {
        uiState.historyOpen = false;
        renderHistoryPopover();
      }
      if (uiState.checkpointsOpen && !event.target.closest('#ai-checkpoints-popover, #ai-checkpoints-trigger')) {
        uiState.checkpointsOpen = false;
        renderCheckpointsTrigger();
        renderCheckpointsPopover();
      }
    });

    reviewBar?.addEventListener('click', event => {
      const btn = event.target.closest('[data-ai-cmd]');
      if (!btn) return;
      const cmd = btn.dataset.aiCmd;
      if (cmd === 'acceptAll') handleAcceptAll();
      else if (cmd === 'rejectAll') handleRejectAll();
      else if (cmd === 'prevHunk') jumpHunk(-1);
      else if (cmd === 'nextHunk') jumpHunk(1);
    });

    inlineBar?.addEventListener('click', event => {
      const preset = event.target.closest('[data-ai-inline-preset]');
      if (preset) {
        const item = INLINE_PRESETS[Number(preset.dataset.aiInlinePreset)];
        if (item) void runInlineEdit(item.prompt);
        return;
      }
      const btn = event.target.closest('[data-ai-inline]');
      if (!btn) return;
      const action = btn.dataset.aiInline;
      if (action === 'close') closeInlineBar();
      else if (action === 'stop') uiState.abortController?.abort();
      else if (action === 'accept') { if (uiState.inline.hunkId) handleAcceptHunk(uiState.inline.hunkId); closeInlineBar(); }
      else if (action === 'reject') { if (uiState.inline.hunkId) handleRejectHunk(uiState.inline.hunkId); closeInlineBar(); }
    });

    inlineBar?.addEventListener('submit', event => {
      event.preventDefault();
      const input = $('#ai-inline-input', inlineBar);
      if (input?.value.trim()) void runInlineEdit(input.value);
    });

    inlineBar?.addEventListener('keydown', event => {
      if (event.key === 'Escape') {
        event.preventDefault();
        if (uiState.inline.status === 'review' && uiState.inline.hunkId) handleRejectHunk(uiState.inline.hunkId);
        closeInlineBar();
      } else if ((event.ctrlKey || event.metaKey) && event.key === 'Enter' && uiState.inline.status === 'review') {
        event.preventDefault();
        if (uiState.inline.hunkId) handleAcceptHunk(uiState.inline.hunkId);
        closeInlineBar();
      }
    });

    bindTemplateTrainerEvents();
  }

  /* ---------------------------------------------------------------- */
  /* AI Word 模版训练与系统模版管理对话框                                 */
  /* ---------------------------------------------------------------- */
  function captureTrainerFormFields() {
    if (!templateDialog?.open || !uiState.trainer.draft) return;
    const d = uiState.trainer.draft;
    const nameEl = $('#ai-tpl-name', templateDialog);
    const badgeEl = $('#ai-tpl-badge', templateDialog);
    const descEl = $('#ai-tpl-desc', templateDialog);
    const modeEl = $('#ai-tpl-open-mode', templateDialog);
    const guideEl = $('#ai-tpl-guidance', templateDialog);
    if (nameEl) d.name = nameEl.value.trim() || d.name;
    if (badgeEl) d.badge = badgeEl.value.trim();
    if (descEl) d.description = descEl.value.trim();
    if (modeEl) d.defaultOpenMode = modeEl.value === 'with_skeleton' ? 'with_skeleton' : 'blank_styled';
    if (guideEl) d.aiCustomGuidance = guideEl.value.trim();
    d.starterContent = buildTemplateStarterContent(d);
    d.aiRules = compileTemplateAiRules(d);
  }

  function extractFromCurrentOpenDocument() {
    const ed = getEditor();
    const docMeta = host.getDocument?.();
    if (!ed || !docMeta || !isOpen()) {
      uiState.trainer.errorMsg = '当前未打开可提取的文档，请先打开一份文档或点击右侧「选择历史 Word 文件」';
      renderTemplateTrainerDialog();
      return;
    }
    const liveDoc = { ...docMeta, content: ed.getJSON() };
    uiState.trainer.draft = extractTemplateFromDocument(liveDoc, { sourceName: docMeta.title || '当前文档' });
    uiState.trainer.editingId = '';
    uiState.trainer.errorMsg = '';
    uiState.trainer.statusMsg = `已从当前文档「${docMeta.title || '文档1'}」提取版式、样式与结构特征`;
    renderTemplateTrainerDialog();
  }

  async function pickAndExtractHistoricalDoc() {
    if (typeof host.pickTemplateSourceDoc !== 'function') return;
    uiState.trainer.errorMsg = '';
    uiState.trainer.statusMsg = '正在读取并解析历史 Word 文档…';
    renderTemplateTrainerDialog();
    try {
      const picked = await host.pickTemplateSourceDoc();
      if (!picked?.doc) {
        uiState.trainer.statusMsg = '';
        renderTemplateTrainerDialog();
        return;
      }
      uiState.trainer.draft = extractTemplateFromDocument(picked.doc, { sourceName: picked.name || '' });
      uiState.trainer.editingId = '';
      uiState.trainer.statusMsg = `已解析「${picked.name}」，可点击「AI 智能整理优化」或命名后直接保存到系统模版`;
      renderTemplateTrainerDialog();
    } catch (err) {
      uiState.trainer.statusMsg = '';
      uiState.trainer.errorMsg = `解析文档失败：${err?.message || String(err)}`;
      renderTemplateTrainerDialog();
    }
  }

  async function runAiOrganizeDraft() {
    if (!uiState.trainer.draft || uiState.trainer.organizing) return;
    captureTrainerFormFields();
    const endpoint = getActiveEndpoint(uiState.config);
    if (!endpoint) {
      uiState.trainer.errorMsg = '尚未配置可用 AI 模型；您仍可直接保存当前已统计归一的模版，或先配置 API Key 后再执行 AI 深度整理';
      renderTemplateTrainerDialog();
      return;
    }
    uiState.trainer.organizing = true;
    uiState.trainer.errorMsg = '';
    uiState.trainer.statusMsg = 'AI 正在审查原文档样式层级、收敛少量不一致格式并提炼结构规范…';
    renderTemplateTrainerDialog();
    try {
      const hintInput = $('#ai-tpl-guidance', templateDialog)?.value?.trim() || '';
      const refined = await refineTemplateWithAi({
        desktop,
        endpoint,
        draft: uiState.trainer.draft,
        userInstruction: hintInput,
      });
      if (uiState.trainer.editingId) refined.id = uiState.trainer.editingId;
      uiState.trainer.draft = refined;
      uiState.trainer.statusMsg = 'AI 已完成模版样式归一整理与生成规范提炼，确认名称后即可保存';
    } catch (err) {
      uiState.trainer.errorMsg = `AI 整理异常（已保留本地提取结果，可直接保存）：${err?.message || String(err)}`;
      uiState.trainer.statusMsg = '';
    } finally {
      uiState.trainer.organizing = false;
      renderTemplateTrainerDialog();
    }
  }

  async function saveDraftToSystemTemplates() {
    if (!uiState.trainer.draft || uiState.trainer.saving) return;
    captureTrainerFormFields();
    const draft = structuredClone(uiState.trainer.draft);
    if (!draft.name?.trim()) {
      uiState.trainer.errorMsg = '请输入模版名称';
      renderTemplateTrainerDialog();
      $('#ai-tpl-name', templateDialog)?.focus();
      return;
    }
    if (uiState.trainer.editingId) draft.id = uiState.trainer.editingId;
    uiState.trainer.saving = true;
    uiState.trainer.errorMsg = '';
    renderTemplateTrainerDialog();
    try {
      const saved = await host.saveSystemTemplate(draft);
      uiState.trainer.editingId = saved.id;
      uiState.trainer.draft = structuredClone(saved);
      uiState.trainer.statusMsg = `已成功保存到系统模版库：「${saved.name}」（可在「文件 → 新建」或 AI 技能下拉中随时选用）`;
      uiState.activeSkillId = `tpl:${saved.id}`;
      renderComposerContext();
      if (uiState.skillMenuOpen) renderSkillPopover();
      notify(`系统模版「${saved.name}」已保存并激活`);
    } catch (err) {
      uiState.trainer.errorMsg = `保存失败：${err?.message || String(err)}`;
    } finally {
      uiState.trainer.saving = false;
      renderTemplateTrainerDialog();
    }
  }

  function openTemplateTrainer(preloadTemplateId = '') {
    if (!templateDialog) return;
    uiState.trainer.errorMsg = '';
    uiState.trainer.statusMsg = '';
    const sysList = getSystemTemplates();
    if (preloadTemplateId) {
      const hit = sysList.find(t => t.id === preloadTemplateId);
      if (hit) {
        uiState.trainer.draft = structuredClone(hit);
        uiState.trainer.editingId = hit.id;
      }
    } else if (!uiState.trainer.draft && isOpen() && getEditor()) {
      const ed = getEditor();
      const docMeta = host.getDocument?.();
      const textLen = (ed.state.doc.textContent || '').trim().length;
      if (docMeta && textLen > 0) {
        uiState.trainer.draft = extractTemplateFromDocument({ ...docMeta, content: ed.getJSON() }, { sourceName: docMeta.title || '当前文档' });
        uiState.trainer.editingId = '';
        uiState.trainer.statusMsg = `已自动载入当前文档「${docMeta.title || '文档1'}」的样式特征（也可导入任意历史 Word 文件）`;
      }
    }
    renderTemplateTrainerDialog();
    if (!templateDialog.open) templateDialog.showModal();
  }

  function renderTemplateTrainerDialog() {
    if (!templateDialog) return;
    const sysList = getSystemTemplates();
    const { draft, editingId, organizing, saving, statusMsg, errorMsg } = uiState.trainer;
    const sp = draft?.styleSpec || {};
    const bp = draft?.structureBlueprint || {};
    const m = draft?.layout?.margins || {};
    const headerRich = draft?.layout ? extractStoryRichConfig(draft.layout, 'header', 'default') : { hasLogo: false };
    const hasEndpoint = Boolean(getActiveEndpoint(uiState.config));

    templateDialog.innerHTML = `
      <div class="ai-tpl-shell">
        <aside class="ai-tpl-rail">
          <div class="ai-tpl-rail-head">
            <strong>系统模版库</strong>
            <span class="ai-tpl-count">${sysList.length}</span>
          </div>
          <div class="ai-tpl-source-btns">
            <button type="button" class="ai-tpl-src-btn" data-ai-tpl-cmd="pickFile" ${organizing || saving ? 'disabled' : ''}>
              ${icon('FolderOpen')}<span>导入历史 Word 训练…</span>
            </button>
            <button type="button" class="ai-tpl-src-btn is-secondary" data-ai-tpl-cmd="fromCurrent" ${!isOpen() || organizing || saving ? 'disabled' : ''}>
              ${icon('FileText')}<span>提取当前打开文档</span>
            </button>
          </div>
          <div class="ai-tpl-saved-list">
            ${sysList.length ? sysList.map(tpl => `
              <div class="ai-tpl-saved-item${editingId === tpl.id ? ' is-selected' : ''}">
                <button type="button" class="ai-tpl-saved-main" data-ai-tpl-select="${h(tpl.id)}">
                  <span class="ai-tpl-saved-title">${h(tpl.name)}</span>
                  <small>${h(tpl.badge || '系统模版')} · ${h((tpl.description || '').slice(0, 26))}</small>
                </button>
                <div class="ai-tpl-saved-acts">
                  <button type="button" class="ai-icon-btn" data-ai-tpl-newdoc="${h(tpl.id)}" title="以此模版新建文档">${icon('FilePlus2')}</button>
                  <button type="button" class="ai-icon-btn" data-ai-tpl-delete="${h(tpl.id)}" title="删除模版">${icon('Trash2')}</button>
                </div>
              </div>
            `).join('') : '<div class="ai-tpl-empty-rail">暂无已训练模版。<br>导入历史 Word 文件或从当前文档提取，即可一键保存为专属系统模版。</div>'}
          </div>
        </aside>

        <section class="ai-tpl-main">
          <header class="ai-tpl-header">
            <div>
              <h3>Word 模版训练与保存</h3>
              <p>提取原文档页面版式、页眉徽标、分节页码与各级样式，自动优化少量不一致格式并保存到系统模版库</p>
            </div>
            <button type="button" class="ai-icon-btn" data-ai-tpl-cmd="close" aria-label="关闭">${icon('X')}</button>
          </header>

          ${statusMsg ? `<div class="ai-tpl-banner is-info">${icon('Sparkles')}<span>${h(statusMsg)}</span></div>` : ''}
          ${errorMsg ? `<div class="ai-tpl-banner is-error">${icon('CircleAlert')}<span>${h(errorMsg)}</span></div>` : ''}

          ${draft ? `
            <div class="ai-tpl-body">
              <div class="ai-tpl-form-grid">
                <label class="ai-tpl-field is-wide">
                  <span>模版名称（可随时自定义命名）</span>
                  <input id="ai-tpl-name" type="text" value="${h(draft.name || '')}" maxlength="60" placeholder="输入自定义模版名称">
                </label>
                <label class="ai-tpl-field">
                  <span>分类标签</span>
                  <input id="ai-tpl-badge" type="text" value="${h(draft.badge || '')}" maxlength="12" placeholder="如：测试报告">
                </label>
                <label class="ai-tpl-field">
                  <span>新建文档初始内容</span>
                  <select id="ai-tpl-open-mode">
                    <option value="blank_styled" ${draft.defaultOpenMode !== 'with_skeleton' ? 'selected' : ''}>空白正文（保留完整版式、页眉Logo与样式）</option>
                    <option value="with_skeleton" ${draft.defaultOpenMode === 'with_skeleton' ? 'selected' : ''}>带封面/目录/首章结构骨架</option>
                  </select>
                </label>
                <label class="ai-tpl-field is-full">
                  <span>版式说明摘要</span>
                  <input id="ai-tpl-desc" type="text" value="${h(draft.description || '')}" maxlength="160">
                </label>
              </div>

              <div class="ai-tpl-spec-card">
                <div class="ai-tpl-spec-head">
                  <strong>已提取并归一化的原版样式基因</strong>
                  <button type="button" class="ai-tpl-organize-btn" data-ai-tpl-cmd="aiOrganize" ${organizing || saving ? 'disabled' : ''} title="${hasEndpoint ? '调用当前配置的 AI 模型深度审查优化样式并提炼结构规范' : '请先在设置中配置 API Key 以使用 AI 深度整理'}">
                    ${organizing ? '<span class="ai-spinner"></span><span>正在 AI 整理…</span>' : `${icon('WandSparkles')}<span>AI 智能整理优化</span>`}
                  </button>
                </div>
                <div class="ai-tpl-chips">
                  <span class="ai-tpl-chip">纸张：${h(draft.layout?.size || 'A4')} ${draft.layout?.orientation === 'landscape' ? '横向' : '纵向'}（上${m.top ?? 25.4}/下${m.bottom ?? 25.4}/左${m.left ?? 31.8}/右${m.right ?? 31.8}mm）</span>
                  <span class="ai-tpl-chip">分节与页码：${bp.sectionCount || 1} 节 · ${bp.pageNumber ? `${bp.pageNumber === 'header' ? '页眉' : '页脚'}页码 (${bp.pageNumberFormat || 'decimal'})` : '无页码'}${bp.differentFirstPage ? ' · 首页不同' : ''}</span>
                  ${headerRich.hasLogo ? `<span class="ai-tpl-chip is-highlight"><img src="${h(headerRich.logoSrc)}" alt="Logo" class="ai-tpl-inline-logo">已完整保留页眉原版 Logo</span>` : (bp.headerText ? `<span class="ai-tpl-chip">页眉：「${h(bp.headerText.slice(0, 20))}」</span>` : '')}
                  <span class="ai-tpl-chip">主标题：${h(sp.title?.fontFamily || '黑体')} ${sp.title?.fontSizePt || 22}pt${bp.hasRedHeaderRule ? ' · 双红线' : ''}</span>
                  <span class="ai-tpl-chip">一级标题：${h(sp.h1?.fontFamily || '黑体')} ${sp.h1?.fontSizePt || 16}pt${sp.numberingScheme?.h1 ? ` (${h(sp.numberingScheme.h1)})` : ''}</span>
                  <span class="ai-tpl-chip">二级标题：${h(sp.h2?.fontFamily || '黑体')} ${sp.h2?.fontSizePt || 14}pt</span>
                  <span class="ai-tpl-chip">正文：${h(sp.body?.fontFamily || '宋体')} ${sp.body?.fontSizePt || 12}pt · ${sp.body?.firstLine ? `首行缩进 ${sp.body.firstLine}pt` : '无缩进'} · ${sp.body?.lineSpacingPoints ? `固定 ${sp.body.lineSpacingPoints}pt` : `${sp.body?.lineHeight || 1.5}倍行距`}</span>
                  <span class="ai-tpl-chip">表格风格：${h(sp.table?.style || 'clean_classic')}（${h(sp.table?.fontFamily || '宋体')} ${sp.table?.fontSizePt || 10.5}pt）</span>
                </div>

                <div class="ai-tpl-opt-box">
                  <div class="ai-tpl-opt-title">${icon('Check')}<span>一致性归一与格式优化记录（${draft.inconsistenciesOptimized?.length || 0} 项偏差已修正）</span></div>
                  ${draft.inconsistenciesOptimized?.length
                    ? `<ul>${draft.inconsistenciesOptimized.map(item => `<li>${h(item)}</li>`).join('')}</ul>`
                    : '<p class="ai-tpl-opt-clean">原文档各级字体、字号、缩进与行距高度统一，已按原样 100% 锁定保存。</p>'}
                </div>

                <label class="ai-tpl-field is-full">
                  <span>AI 生成文档时的专属结构与写作约定（可由 AI 自动提炼或手动补充）</span>
                  <textarea id="ai-tpl-guidance" rows="3" placeholder="例如：封面需保留双列版本与编写人信息表，各章开头先写一段本章导读，测试结论使用三线表汇总…">${h(draft.aiCustomGuidance || '')}</textarea>
                </label>
              </div>
            </div>

            <footer class="ai-tpl-footer">
              ${editingId ? `
                <button type="button" class="ai-tpl-btn is-secondary" data-ai-tpl-newdoc="${h(editingId)}">${icon('FilePlus2')}<span>以此模版新建文档</span></button>
              ` : '<span></span>'}
              <div class="ai-tpl-footer-right">
                <button type="button" class="ai-tpl-btn is-ghost" data-ai-tpl-cmd="close">取消</button>
                <button type="button" class="ai-tpl-btn is-primary" data-ai-tpl-cmd="save" ${organizing || saving ? 'disabled' : ''}>
                  ${icon('Check')}<span>${editingId ? '更新保存系统模版' : '保存到系统模版库'}</span>
                </button>
              </div>
            </footer>
          ` : `
            <div class="ai-tpl-empty-state">
              <div class="ai-tpl-empty-icon">${icon('LayoutTemplate')}</div>
              <h4>导入历史 Word 文档，一键训练为系统模版</h4>
              <p>系统将深度提取原文档的纸张边距、页眉徽标 Logo、分节页码、原生样式表与各级标题/正文/表格参数，自动归一修复少量格式不一致，后续 AI 生成新文档时将与原模版高度一致。</p>
              <div class="ai-tpl-empty-actions">
                <button type="button" class="ai-tpl-btn is-primary" data-ai-tpl-cmd="pickFile">${icon('FolderOpen')}<span>选择历史 Word 文件 (.docx/.doc)…</span></button>
                ${isOpen() ? `<button type="button" class="ai-tpl-btn is-secondary" data-ai-tpl-cmd="fromCurrent">${icon('FileText')}<span>从当前打开文档提取</span></button>` : ''}
              </div>
            </div>
          `}
        </section>
      </div>
    `;
    paintIcons(templateDialog);
  }

  function bindTemplateTrainerEvents() {
    if (!templateDialog) return;
    templateDialog.addEventListener('click', event => {
      const selectBtn = event.target.closest('[data-ai-tpl-select]');
      if (selectBtn) {
        const hit = getSystemTemplates().find(t => t.id === selectBtn.dataset.aiTplSelect);
        if (hit) {
          uiState.trainer.draft = structuredClone(hit);
          uiState.trainer.editingId = hit.id;
          uiState.trainer.errorMsg = '';
          uiState.trainer.statusMsg = `正在查看/编辑系统模版「${hit.name}」，可直接修改名称或重新整理保存`;
          renderTemplateTrainerDialog();
        }
        return;
      }

      const newDocBtn = event.target.closest('[data-ai-tpl-newdoc]');
      if (newDocBtn) {
        const tplId = newDocBtn.dataset.aiTplNewdoc;
        templateDialog.close();
        void host.openFromSystemTemplate?.(tplId).then(ok => {
          if (ok) {
            uiState.activeSkillId = `tpl:${tplId}`;
            setSidebarOpen(true);
            renderComposerContext();
          }
        });
        return;
      }

      const delBtn = event.target.closest('[data-ai-tpl-delete]');
      if (delBtn) {
        const tplId = delBtn.dataset.aiTplDelete;
        void host.deleteSystemTemplate?.(tplId).then(() => {
          if (uiState.trainer.editingId === tplId) {
            uiState.trainer.editingId = '';
            uiState.trainer.draft = null;
          }
          if (uiState.activeSkillId === `tpl:${tplId}`) {
            uiState.activeSkillId = 'word-pro';
            renderComposerContext();
          }
          renderTemplateTrainerDialog();
        });
        return;
      }

      const cmdBtn = event.target.closest('[data-ai-tpl-cmd]');
      if (!cmdBtn) return;
      const cmd = cmdBtn.dataset.aiTplCmd;
      if (cmd === 'close') templateDialog.close();
      else if (cmd === 'pickFile') void pickAndExtractHistoricalDoc();
      else if (cmd === 'fromCurrent') extractFromCurrentOpenDocument();
      else if (cmd === 'aiOrganize') void runAiOrganizeDraft();
      else if (cmd === 'save') void saveDraftToSystemTemplates();
    });
  }

  initSidebarDom();
  initResizer();
  bindEvents();
  // 软件启动默认展开右侧 AI 助手侧边栏（不抢夺 Word 正文初始编辑焦点）
  setSidebarOpen(true, { focusInput: false });
  void loadConfig();

  return {
    toggleSidebar,
    setSidebarOpen,
    openInlineBar,
    closeInlineBar,
    openSettingsDialog,
    openTemplateTrainer,
    activateSystemTemplate(tplId) {
      if (!tplId) return;
      uiState.activeSkillId = `tpl:${tplId}`;
      setSidebarOpen(true);
      renderComposerContext();
      if (uiState.skillMenuOpen) renderSkillPopover();
    },
    syncSystemTemplates() {
      const validIds = new Set(getSystemTemplates().map(t => `tpl:${t.id}`));
      if (uiState.activeSkillId.startsWith('tpl:') && !validIds.has(uiState.activeSkillId)) {
        uiState.activeSkillId = 'word-pro';
      }
      renderComposerContext();
      if (uiState.skillMenuOpen) renderSkillPopover();
      if (templateDialog?.open) renderTemplateTrainerDialog();
    },
    acceptHunk: handleAcceptHunk,
    rejectHunk: handleRejectHunk,
    compareHunk: handleCompareHunk,
    acceptAll: handleAcceptAll,
    rejectAll: handleRejectAll,
    focusHunk,
    resetStage(isNewDocument = false) {
      stage.resetForNewDocument();
      uiState.hunkRecords.clear();
      uiState.checkpointsOpen = false;
      if (isNewDocument) {
        const cur = currentSession();
        if (cur?.messages?.length || cur?.initialCheckpoint) {
          createSession();
        }
      }
      syncHunks();
      renderCheckpointsTrigger();
      renderCheckpointsPopover();
    },
    isInlineOpen: () => uiState.inline.open,
    isSettingsOpen: () => Boolean(settingsDialog?.open),
    syncSelection() {
      const sel = readCurrentSelection();
      if (sel) { uiState.capturedSelection = sel; uiState.useSelection = true; }
      else if (!uiState.streaming) uiState.capturedSelection = null;
      if (uiState.open) renderComposerContext();
    },
    syncDocument({ hasGenuineUserEdit = false } = {}) {
      if (!uiState.streaming && !uiState.inline.streaming && internalDocSyncDepth === 0) {
        const session = currentSession();
        if (getTurnCheckpoints(session).length > 0) {
          const changed = syncActiveCheckpointWithLiveCanvas(session, { markGenuineManualEdit: Boolean(hasGenuineUserEdit) });
          if (changed) {
            renderCheckpointsTrigger();
            if (uiState.checkpointsOpen) renderCheckpointsPopover();
          }
        }
      }
      syncHunks();
      if (uiState.open) renderComposerContext();
    },
    handleShortcut(event) {
      if (!isOpen()) return false;
      const mod = event.ctrlKey || event.metaKey;
      const key = event.key.toLowerCase();
      /// 仅绑定 Alt+L / Alt+K / Alt+Shift+Enter / Alt+Shift+Backspace，绝不抢占标准 Word 的 Ctrl+Shift+L（项目符号）、Ctrl+Shift+K（小型大写字母）与 Ctrl+Shift+Enter（分栏符）。
      if (event.altKey && !mod && !event.shiftKey && key === 'l') {
        toggleSidebar();
        return true;
      }
      if (event.altKey && !mod && !event.shiftKey && key === 'k') {
        openInlineBar();
        return true;
      }
      if (event.altKey && event.shiftKey && !mod && event.key === 'Enter') {
        if (stage.hasPending()) { handleAcceptAll(); return true; }
      }
      if (event.altKey && event.shiftKey && !mod && event.key === 'Backspace') {
        if (stage.hasPending()) { handleRejectAll(); return true; }
      }
      return false;
    },
  };
}
