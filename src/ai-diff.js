/** @file ai-diff.js
 *  @brief Cursor 风格的 Word 文档块级 AI Diff 标记、连续块合并、块级审阅栏装饰与流式写入引擎。
 */
import { Extension, Mark } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { diffArrays } from 'diff';
import { parseInlineRuns } from './ai-engine.js';
import { nativeTableLook } from './word-table-styles.js';
import { wasmComputeDiffSegments, wasmTokenizeForDiff } from './rust-wasm.js';

export const aiDiffPluginKey = new PluginKey('aiWordDiffDecorations');

/**
 * @brief 将中英文文本切分为适合词/字级 Diff 的颗粒度（优先走 Rust/WASM 引擎）。
 */
export function tokenizeForDiff(text) {
  if (!text) return [];
  const wasmTokens = wasmTokenizeForDiff(text);
  if (wasmTokens) return wasmTokens;
  const matches = text.match(/[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]|[A-Za-z0-9_]+(?:['’-][A-Za-z0-9_]+)*|\s+|[^\s]/g);
  return matches || [...text];
}

/**
 * @brief 计算两段文本之间的精细差异片段（优先走 Rust/WASM Myers Diff 引擎）。
 */
export function computeDiffSegments(originalText, newText) {
  const wasmSegs = wasmComputeDiffSegments(originalText, newText);
  if (wasmSegs) return wasmSegs;
  const raw = diffArrays(tokenizeForDiff(originalText), tokenizeForDiff(newText));
  const merged = [];
  for (const part of raw) {
    const kind = part.added ? 'insert' : part.removed ? 'delete' : 'equal';
    const text = part.value.join('');
    if (!text) continue;
    const prev = merged.at(-1);
    if (prev && prev.kind === kind) prev.text += text;
    else merged.push({ kind, text });
  }
  return merged;
}

/**
 * @brief TipTap AI 变更标记：同一块内的多段/多处变动共享同一个 id，按块统一接受或拒绝。
 */
export const AiChange = Mark.create({
  name: 'aiChange',
  inclusive: false,
  excludes: 'aiChange',
  addAttributes() {
    return {
      id: {
        default: '',
        parseHTML: el => el.dataset.aiChange || '',
        renderHTML: attrs => ({ 'data-ai-change': attrs.id }),
      },
      kind: {
        default: 'insert',
        parseHTML: el => el.dataset.aiKind || 'insert',
        renderHTML: attrs => ({ 'data-ai-kind': attrs.kind }),
      },
      streaming: {
        default: false,
        parseHTML: el => el.dataset.aiStreaming === 'true',
        renderHTML: attrs => (attrs.streaming ? { 'data-ai-streaming': 'true' } : {}),
      },
      summary: {
        default: '',
        parseHTML: el => el.dataset.aiSummary || '',
        renderHTML: attrs => (attrs.summary ? { 'data-ai-summary': attrs.summary } : {}),
      },
    };
  },
  parseHTML() {
    return [{ tag: 'span[data-ai-change]' }];
  },
  renderHTML({ HTMLAttributes }) {
    return ['span', HTMLAttributes, 0];
  },
});

/**
 * @brief 扫描文档中所有待审阅的 AI 变动块（按共享 id 聚合跨段落的完整变动块）。
 */
export function collectAiHunks(editor) {
  if (!editor?.state?.doc) return [];
  const doc = editor.state.doc;
  const groups = new Map();
  const order = [];

  doc.descendants((node, pos) => {
    if (!node.isInline) return;
    const mark = node.marks.find(m => m.type.name === 'aiChange');
    if (!mark) return;
    const { id, kind, streaming, summary } = mark.attrs;
    if (!id) return;

    const end = pos + node.nodeSize;
    const $pos = doc.resolve(pos);
    const blockPos = $pos.depth >= 1 ? $pos.before(1) : 0;
    const blockEnd = $pos.depth >= 1 ? $pos.after(1) : doc.content.size;

    let entry = groups.get(id);
    if (!entry) {
      entry = {
        id,
        from: pos,
        to: end,
        firstBlockPos: blockPos,
        lastBlockPos: blockPos,
        lastBlockEnd: blockEnd,
        blockMap: new Map(),
        deletedText: '',
        insertedText: '',
        streaming: Boolean(streaming),
        summary: summary || '',
        ranges: [],
      };
      groups.set(id, entry);
      order.push(entry);
    }

    entry.from = Math.min(entry.from, pos);
    entry.to = Math.max(entry.to, end);
    if (blockPos < entry.firstBlockPos) entry.firstBlockPos = blockPos;
    if (blockPos >= entry.lastBlockPos) {
      entry.lastBlockPos = blockPos;
      entry.lastBlockEnd = blockEnd;
    }
    if (!entry.blockMap.has(blockPos)) {
      entry.blockMap.set(blockPos, { from: blockPos, to: blockEnd });
    }
    entry.streaming = entry.streaming || Boolean(streaming);
    if (summary && !entry.summary) entry.summary = summary;
    entry.ranges.push({ from: pos, to: end, kind });
    if (kind === 'delete') entry.deletedText += node.textContent;
    else entry.insertedText += node.textContent;
  });

  return order.map(entry => {
    const blocks = [...entry.blockMap.values()].sort((a, b) => a.from - b.from);
    return {
      ...entry,
      blocks,
      blockCount: blocks.length,
    };
  });
}

export function hasPendingAiChanges(editor) {
  return collectAiHunks(editor).length > 0;
}

/**
 * @brief 随 ProseMirror 事务坐标映射同步更新非文本暂存单元（object / format）的位置。
 */
function mapStageUnits(units, tr) {
  if (!units.length || !tr.docChanged) return units;
  const maxPos = tr.doc.content.size;
  return units.map(unit => {
    if (unit.kind === 'object') {
      const from = Math.max(0, Math.min(tr.mapping.map(unit.from, 1), maxPos));
      const to = Math.max(from, Math.min(tr.mapping.map(unit.to, -1), maxPos));
      return { ...unit, from, to };
    }
    if ((unit.kind === 'format' || unit.kind === 'delete_block') && Array.isArray(unit.blocks)) {
      const blocks = unit.blocks.map(b => {
        const from = Math.max(0, Math.min(tr.mapping.map(b.from, 1), maxPos));
        const to = Math.max(from, Math.min(tr.mapping.map(b.to, -1), maxPos));
        return { ...b, from, to };
      });
      return { ...unit, blocks };
    }
    return unit;
  });
}

/**
 * @brief 创建块级审阅操作栏 DOM（统一用于 content / object / format 三类变动块；格式/表格修改额外提供「对比原样 ↔ 查看新效果」实时切换）。
 */
function createBlockReviewWidget({ id, label, statsHtml = '', streaming = false, isActive = false, kind = 'content', canCompare = false, previewOriginal = false, options }) {
  const bar = document.createElement('div');
  bar.className = `ai-block-bar ai-block-kind-${kind}${streaming ? ' is-streaming' : ''}${isActive ? ' is-active' : ''}${previewOriginal ? ' is-comparing' : ''}`;
  bar.contentEditable = 'false';
  bar.dataset.aiHunkPill = id;

  const pill = document.createElement('div');
  pill.className = 'ai-block-bar-inner';

  if (streaming) {
    pill.innerHTML = '<span class="ai-stream-caret" aria-hidden="true"></span><span class="ai-block-meta">AI 正在写入此块…</span>';
    bar.append(pill);
    return bar;
  }

  const info = document.createElement('span');
  info.className = 'ai-block-meta';
  info.innerHTML = `<span class="ai-block-label"></span>${statsHtml ? `<span class="ai-diff-stats">${statsHtml}</span>` : ''}`;
  info.querySelector('.ai-block-label').textContent = label;

  const bind = (btn, handler) => {
    btn.addEventListener('mousedown', event => {
      event.preventDefault();
      event.stopPropagation();
    });
    btn.addEventListener('click', event => {
      event.preventDefault();
      event.stopPropagation();
      handler?.(id);
    });
  };

  let compareBtn = null;
  if (canCompare) {
    compareBtn = document.createElement('button');
    compareBtn.type = 'button';
    compareBtn.className = `ai-hunk-btn ai-hunk-compare${previewOriginal ? ' is-active' : ''}`;
    compareBtn.title = previewOriginal ? '切回修改后的新效果' : '临时切换查看修改前的原样进行对比';
    compareBtn.dataset.aiCompareHunk = id;
    compareBtn.innerHTML = previewOriginal ? '<span>⇄</span><span>查看新效果</span>' : '<span>⇄</span><span>对比原样</span>';
    bind(compareBtn, options.onCompareHunk);
  }

  const acceptBtn = document.createElement('button');
  acceptBtn.type = 'button';
  acceptBtn.className = 'ai-hunk-btn ai-hunk-accept';
  acceptBtn.title = '接受整块修改';
  acceptBtn.dataset.aiAcceptHunk = id;
  acceptBtn.innerHTML = '<span>✓</span><span>接受</span>';

  const rejectBtn = document.createElement('button');
  rejectBtn.type = 'button';
  rejectBtn.className = 'ai-hunk-btn ai-hunk-reject';
  rejectBtn.title = '拒绝并还原整块修改';
  rejectBtn.dataset.aiRejectHunk = id;
  rejectBtn.innerHTML = '<span>✕</span><span>拒绝</span>';

  bind(acceptBtn, options.onAcceptHunk);
  bind(rejectBtn, options.onRejectHunk);

  pill.addEventListener('mouseenter', () => options.onFocusHunk?.(id, false));
  if (compareBtn) pill.append(info, compareBtn, rejectBtn, acceptBtn);
  else pill.append(info, rejectBtn, acceptBtn);
  bar.append(pill);
  return bar;
}

/**
 * @brief 将文档中所有相邻/连贯的待审阅 AI 变动（内容块、对象块、纯格式块）聚合成 Cursor 风格的【连续变动区】：
 *  - 只要修改在文档里是连在一起的（中间没有未改动的已有正文隔开），就只合并为 1 个连续块，仅在块尾渲染 1 条「✕ 拒绝 | ✓ 接受」栏；
 *  - 只有被未修改的已有正文隔开的多处修改，才各自呈现独立的审阅栏。
 */
export function collectContiguousAiClusters(state) {
  if (!state?.doc) return [];
  const doc = state.doc;
  const pluginState = aiDiffPluginKey.getState(state) || {};
  const stageUnits = pluginState.stageUnits || [];
  const hunks = collectAiHunks({ state });
  if (!hunks.length && !stageUnits.length) return [];

  const topBlocks = [];
  doc.forEach((node, offset) => {
    const isSpacer = node.type.name === 'horizontalRule'
      || (node.type.name === 'paragraph' && node.content.size === 0);
    topBlocks.push({
      from: offset,
      to: offset + node.nodeSize,
      node,
      isSpacer,
      unitIds: new Set(),
      kinds: new Set(),
      summaries: [],
      streaming: false,
      added: 0,
      removed: 0,
      insertedText: '',
      deletedText: '',
      inlineRanges: [],
      objectTypes: new Set(),
      canCompare: false,
      previewOriginal: false,
      beforeDesc: '',
      afterDesc: '',
    });
  });

  const blockByFrom = new Map(topBlocks.map(b => [b.from, b]));

  /// 1. 映射 content hunks 到顶层块
  for (const hunk of hunks) {
    let firstTagged = false;
    for (const blk of hunk.blocks) {
      const target = blockByFrom.get(blk.from);
      if (!target) continue;
      target.unitIds.add(hunk.id);
      target.kinds.add('content');
      if (hunk.streaming) target.streaming = true;
      if (!firstTagged) {
        firstTagged = true;
        if (hunk.summary) target.summaries.push(hunk.summary);
        target.added += hunk.insertedText.length;
        target.removed += hunk.deletedText.length;
        target.insertedText += hunk.insertedText;
        target.deletedText += hunk.deletedText;
      }
    }
    for (const range of hunk.ranges) {
      const $p = doc.resolve(Math.min(range.from, doc.content.size));
      const bFrom = $p.depth >= 1 ? $p.before(1) : 0;
      const target = blockByFrom.get(bFrom);
      if (target) target.inlineRanges.push(range);
    }
  }

  /// 2. 映射 object / format stageUnits 到顶层块
  for (const unit of stageUnits) {
    if (unit.kind === 'object') {
      let targetFrom = null;
      if (unit.objectId) {
        doc.descendants((node, pos) => {
          if (targetFrom != null) return false;
          if (node.attrs?.objectId === unit.objectId) {
            const $p = doc.resolve(pos);
            targetFrom = $p.depth >= 1 ? $p.before(1) : pos;
            return false;
          }
        });
      }
      if (targetFrom == null && Number.isInteger(unit.from)) {
        if (blockByFrom.has(unit.from)) targetFrom = unit.from;
        else {
          const hit = topBlocks.find(b => unit.from >= b.from && unit.from < b.to);
          if (hit) targetFrom = hit.from;
        }
      }
      const target = targetFrom != null ? blockByFrom.get(targetFrom) : null;
      if (target) {
        target.unitIds.add(unit.id);
        target.kinds.add('object');
        if (unit.objectType) target.objectTypes.add(unit.objectType);
        if (unit.summary) target.summaries.push(unit.summary);
      }
    } else if (unit.kind === 'format' && Array.isArray(unit.blocks)) {
      let firstTagged = false;
      const supportsCompare = unit.blocks.some(b => Boolean(b.afterNodeJSON || b.afterAttrs));
      for (const blk of unit.blocks) {
        const target = blockByFrom.get(blk.from) || topBlocks.find(b => blk.from >= b.from && blk.from < b.to);
        if (!target) continue;
        target.unitIds.add(unit.id);
        target.kinds.add('format');
        if (supportsCompare) target.canCompare = true;
        if (unit.previewOriginal) target.previewOriginal = true;
        if (!firstTagged) {
          firstTagged = true;
          if (unit.summary) target.summaries.push(unit.summary);
          if (unit.beforeDesc) target.beforeDesc = unit.beforeDesc;
          if (unit.afterDesc) target.afterDesc = unit.afterDesc;
        }
      }
    } else if (unit.kind === 'delete_block' && Array.isArray(unit.blocks)) {
      let firstTagged = false;
      for (const blk of unit.blocks) {
        const target = blockByFrom.get(blk.from) || topBlocks.find(b => blk.from >= b.from && blk.from < b.to);
        if (!target) continue;
        target.unitIds.add(unit.id);
        target.kinds.add('delete_block');
        if (!firstTagged) {
          firstTagged = true;
          if (unit.summary) target.summaries.push(unit.summary);
          if (unit.beforeDesc) target.beforeDesc = unit.beforeDesc;
        }
      }
    }
  }

  /// 3. 按连续性聚类（中间若仅隔着分隔线或空段落且两侧均有改动，自动桥接为同一连续区）
  const clusters = [];
  let current = null;

  for (let i = 0; i < topBlocks.length; i++) {
    const blk = topBlocks[i];
    const isDirty = blk.unitIds.size > 0;
    const isBridge = !isDirty && blk.isSpacer && current && (() => {
      for (let j = i + 1; j < topBlocks.length; j++) {
        if (topBlocks[j].unitIds.size > 0) return true;
        if (!topBlocks[j].isSpacer) return false;
      }
      return false;
    })();

    if (isDirty || isBridge) {
      if (!current) {
        current = {
          blocks: [],
          unitIds: [],
          unitIdSet: new Set(),
          kinds: new Set(),
          objectTypes: new Set(),
          summaries: [],
          streaming: false,
          added: 0,
          removed: 0,
          insertedText: '',
          deletedText: '',
          inlineRanges: [],
          canCompare: false,
          previewOriginal: false,
          beforeDesc: '',
          afterDesc: '',
        };
        clusters.push(current);
      }
      current.blocks.push({ from: blk.from, to: blk.to, kinds: blk.kinds });
      for (const id of blk.unitIds) {
        if (!current.unitIdSet.has(id)) {
          current.unitIdSet.add(id);
          current.unitIds.push(id);
        }
      }
      for (const k of blk.kinds) current.kinds.add(k);
      for (const ot of blk.objectTypes) current.objectTypes.add(ot);
      for (const s of blk.summaries) if (s && !current.summaries.includes(s)) current.summaries.push(s);
      if (blk.streaming) current.streaming = true;
      if (blk.canCompare) current.canCompare = true;
      if (blk.previewOriginal) current.previewOriginal = true;
      if (blk.beforeDesc && !current.beforeDesc) current.beforeDesc = blk.beforeDesc;
      if (blk.afterDesc && !current.afterDesc) current.afterDesc = blk.afterDesc;
      current.added += blk.added;
      current.removed += blk.removed;
      if (blk.insertedText) current.insertedText += (current.insertedText ? ' ' : '') + blk.insertedText;
      if (blk.deletedText) current.deletedText += (current.deletedText ? ' ' : '') + blk.deletedText;
      if (blk.inlineRanges.length) current.inlineRanges.push(...blk.inlineRanges);
    } else {
      current = null;
    }
  }

  /// 4. 若同一批全局格式/批量编辑单元（如 all_headings / all_paragraphs）分散在多个非相邻位置，
  ///    合并它们的 blocks 归属于同 1 个逻辑审阅项，避免同一份改动沿多页重复出现 6-8 条完全相同的审阅栏。
  const mergedByKey = new Map();
  const ordered = [];
  for (const c of clusters) {
    const id = c.unitIds.join('|');
    const existing = mergedByKey.get(id);
    if (existing) {
      existing.segments.push(c.blocks);
      existing.blocks.push(...c.blocks);
      existing.added += c.added;
      existing.removed += c.removed;
      if (c.insertedText) existing.insertedText += (existing.insertedText ? ' ' : '') + c.insertedText;
      if (c.deletedText) existing.deletedText += (existing.deletedText ? ' ' : '') + c.deletedText;
      if (c.inlineRanges.length) existing.inlineRanges.push(...c.inlineRanges);
      if (c.streaming) existing.streaming = true;
      if (c.canCompare) existing.canCompare = true;
      if (c.previewOriginal) existing.previewOriginal = true;
      if (c.beforeDesc && !existing.beforeDesc) existing.beforeDesc = c.beforeDesc;
      if (c.afterDesc && !existing.afterDesc) existing.afterDesc = c.afterDesc;
    } else {
      const entry = {
        ...c,
        id,
        segments: [c.blocks],
        blocks: [...c.blocks],
      };
      mergedByKey.set(id, entry);
      ordered.push(entry);
    }
  }

  return ordered.map(c => {
    const primaryKind = c.kinds.has('content')
      ? 'content'
      : c.kinds.has('delete_block')
        ? 'delete_block'
        : c.kinds.has('object')
          ? 'object'
          : 'format';
    const summary = c.summaries.length > 1
      ? `${c.summaries[0]} 等 ${c.summaries.length} 项改动`
      : (c.summaries[0] || (primaryKind === 'delete_block' ? '删除空白/对象区块' : primaryKind === 'format' ? '格式精排' : primaryKind === 'object' ? '原生 Word 对象' : '文档修改'));
    return {
      id: c.id,
      unitIds: c.unitIds,
      kind: primaryKind,
      kinds: [...c.kinds],
      objectType: [...c.objectTypes][0] || '',
      segments: c.segments,
      blocks: c.blocks,
      blockCount: c.blocks.length,
      from: c.blocks[0].from,
      to: c.segments[0].at(-1).to,
      summary,
      streaming: c.streaming,
      canCompare: c.canCompare,
      previewOriginal: c.previewOriginal,
      beforeDesc: c.beforeDesc,
      afterDesc: c.afterDesc,
      added: c.added,
      removed: c.removed,
      insertedText: c.insertedText,
      deletedText: c.deletedText,
      inlineRanges: c.inlineRanges,
    };
  });
}

/**
 * @brief Cursor 风格块级 Diff 装饰：
 *  - 连在一起的所有变动（标题、目录、章节、表格、图表、格式）自动聚为 1 个连续区域，仅在区域底部渲染 1 条「✕ 拒绝 | ✓ 接受」栏（格式/表格改动附带「⇄ 对比原样」切换）。
 */
export const AiDiffDecorations = Extension.create({
  name: 'aiDiffDecorations',
  addOptions() {
    return {
      onAcceptHunk: null,
      onRejectHunk: null,
      onCompareHunk: null,
      onFocusHunk: null,
    };
  },
  addProseMirrorPlugins() {
    const options = this.options;
    return [
      new Plugin({
        key: aiDiffPluginKey,
        state: {
          init() {
            return { activeId: '', stageUnits: [] };
          },
          apply(tr, value) {
            let activeId = value.activeId || '';
            let stageUnits = mapStageUnits(value.stageUnits || [], tr);
            const meta = tr.getMeta(aiDiffPluginKey);
            if (meta) {
              if (Object.hasOwn(meta, 'activeId')) activeId = meta.activeId || '';
              if (meta.clearStageUnits) stageUnits = [];
              if (meta.addStageUnit) stageUnits = [...stageUnits.filter(u => u.id !== meta.addStageUnit.id), meta.addStageUnit];
              if (meta.updateStageUnit) {
                stageUnits = stageUnits.map(u => (u.id === meta.updateStageUnit.id ? { ...u, ...meta.updateStageUnit.patch } : u));
              }
              if (meta.removeStageUnitId) stageUnits = stageUnits.filter(u => u.id !== meta.removeStageUnitId);
            }
            return { activeId, stageUnits };
          },
        },
        props: {
          decorations(state) {
            const pluginState = aiDiffPluginKey.getState(state) || {};
            const activeId = pluginState.activeId || '';
            const clusters = collectContiguousAiClusters(state);
            if (!clusters.length) return DecorationSet.empty;

            const decorations = [];

            for (const cluster of clusters) {
              const isActive = Boolean(activeId && (cluster.id === activeId || cluster.unitIds.includes(activeId)));
              const segs = Array.isArray(cluster.segments) ? cluster.segments : [cluster.blocks];

              for (const seg of segs) {
                const segLen = seg.length;
                seg.forEach((blk, idx) => {
                  if (blk.from < 0 || blk.to > state.doc.content.size || blk.to <= blk.from) return;
                  const posClass = segLen === 1
                    ? 'ai-diff-block-single'
                    : idx === 0
                      ? 'ai-diff-block-start'
                      : idx === segLen - 1
                        ? 'ai-diff-block-end'
                        : 'ai-diff-block-mid';
                  const classes = ['ai-diff-block', posClass];
                  if (cluster.previewOriginal) classes.push('ai-diff-comparing-original');
                  else if (blk.kinds.has('delete_block')) classes.push('ai-diff-delete-block');
                  else if (blk.kinds.has('object') && !blk.kinds.has('content')) classes.push('ai-diff-object');
                  else if (blk.kinds.has('format') && !blk.kinds.has('content')) classes.push('ai-diff-format');
                  if (isActive) classes.push('ai-diff-block-active');
                  if (cluster.streaming) classes.push('ai-diff-block-streaming');
                  decorations.push(Decoration.node(blk.from, blk.to, { class: classes.join(' ') }));
                });
              }

              if (isActive) {
                for (const range of cluster.inlineRanges) {
                  decorations.push(Decoration.inline(range.from, range.to, { class: 'ai-diff-active' }));
                }
              }

              const widgetPos = Math.min(cluster.to, state.doc.content.size);
              const metaText = cluster.previewOriginal
                ? '正在查看修改前原样'
                : (cluster.blockCount > 1 ? `${cluster.summary} · ${cluster.blockCount} 块` : cluster.summary);
              const statParts = [];
              if (cluster.previewOriginal) {
                statParts.push('<span class="ai-stat-tag is-orig">原样</span>');
              } else {
                if (cluster.added) statParts.push(`<span class="ai-stat-add">+${cluster.added}</span>`);
                if (cluster.removed) statParts.push(`<span class="ai-stat-del">-${cluster.removed}</span>`);
                if (!statParts.length && cluster.kind === 'delete_block') statParts.push('<span class="ai-stat-tag is-orig">待删除</span>');
                else if (!statParts.length && cluster.kind === 'object') statParts.push('<span class="ai-stat-tag">对象</span>');
                else if (!statParts.length && cluster.kind === 'format') statParts.push('<span class="ai-stat-tag is-fmt">格式</span>');
              }

              decorations.push(Decoration.widget(
                widgetPos,
                () => createBlockReviewWidget({
                  id: cluster.id,
                  label: metaText,
                  statsHtml: statParts.join(''),
                  streaming: cluster.streaming,
                  isActive,
                  kind: cluster.kind,
                  canCompare: cluster.canCompare,
                  previewOriginal: cluster.previewOriginal,
                  options,
                }),
                { side: 1, key: `ai-cluster-${cluster.id}-${cluster.streaming ? 's' : 'r'}-${isActive ? 'a' : 'i'}-${cluster.previewOriginal ? 'o' : 'n'}-${cluster.blockCount}-${cluster.added}-${cluster.removed}` }
              ));
            }

            return DecorationSet.create(state.doc, decorations);
          },
        },
      }),
    ];
  },
});

export function setActiveAiHunk(editor, id, scroll = true) {
  if (!editor?.view) return;
  const tr = editor.state.tr.setMeta(aiDiffPluginKey, { activeId: id || '' }).setMeta('addToHistory', false);
  editor.view.dispatch(tr);
  if (scroll && id) {
    requestAnimationFrame(() => {
      const firstId = String(id).split('|')[0];
      const target = editor.view.dom.querySelector(
        `[data-ai-hunk-pill="${CSS.escape(id)}"], [data-ai-change="${CSS.escape(firstId)}"], [data-ai-hunk-pill*="${CSS.escape(firstId)}"]`
      );
      target?.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
    });
  }
}

/**
 * @brief 接受或拒绝单个/连续合并块/全部 AI 变动块；接受整块删除（含整张表格）或拒绝整块新增时完整移除顶层节点，不残留空段落或空表。
 */
export function resolveAiHunks(editor, accept, onlyId = null) {
  if (!editor?.state?.doc) return 0;
  const doc = editor.state.doc;
  const idSet = onlyId
    ? new Set(Array.isArray(onlyId) ? onlyId : String(onlyId).split('|').filter(Boolean))
    : null;
  const matchesId = id => !idSet || idSet.has(id);

  const spans = [];
  const targetBlocksToDelete = [];
  const removedKind = accept ? 'delete' : 'insert';

  /// 1. 识别完全由本次将被丢弃内容（拒绝时的纯 insert 块，或接受时的纯 delete 块/表格）构成的顶层块。
  doc.forEach((node, offset) => {
    if (!node.isBlock) return;
    let hasMatchingRemoved = false;
    let hasOtherContent = false;
    node.descendants(child => {
      if (!child.isInline) return;
      const mark = child.marks.find(m => m.type.name === 'aiChange');
      if (mark && mark.attrs.kind === removedKind && matchesId(mark.attrs.id)) {
        hasMatchingRemoved = true;
      } else if (child.isText ? child.text.length > 0 : child.type.name !== 'hardBreak') {
        hasOtherContent = true;
      }
    });
    if (hasMatchingRemoved && !hasOtherContent) {
      targetBlocksToDelete.push({ from: offset, to: offset + node.nodeSize });
    }
  });

  /// 2. 收集需要处理的行内标记范围（排除即将整块移除的顶层块，避免重复操作）。
  const deletedRanges = new Set(targetBlocksToDelete.map(b => b.from));
  doc.descendants((node, pos) => {
    if (!node.isInline) return;
    const mark = node.marks.find(m => m.type.name === 'aiChange');
    if (!mark || !matchesId(mark.attrs.id)) return;
    const $pos = doc.resolve(pos);
    const blockStart = $pos.depth >= 1 ? $pos.before(1) : -1;
    if (deletedRanges.has(blockStart)) return;
    spans.push({ from: pos, to: pos + node.nodeSize, mark, kind: mark.attrs.kind });
  });

  if (!spans.length && !targetBlocksToDelete.length) return 0;

  const tr = editor.state.tr.setMeta('skipRevision', true);

  /// 3. 混合按从后往前的顺序执行行内替换与整段移除，保证坐标严格有效。
  const ops = [
    ...spans.map(s => ({ type: 'inline', pos: s.from, ...s })),
    ...targetBlocksToDelete.map(b => ({ type: 'block', pos: b.from, ...b })),
  ].sort((a, b) => b.pos - a.pos);

  for (const op of ops) {
    if (op.type === 'block') {
      if (tr.doc.childCount > 1) {
        tr.delete(op.from, op.to);
      } else {
        /// 若整篇文档都将被清空，保留一个干净空段落。
        tr.replaceWith(0, tr.doc.content.size, editor.schema.nodes.paragraph.create());
      }
    } else {
      const keepText = accept ? op.kind === 'insert' : op.kind === 'delete';
      if (!keepText) tr.delete(op.from, op.to);
      else tr.removeMark(op.from, op.to, op.mark);
    }
  }

  if (onlyId) tr.setMeta(aiDiffPluginKey, { activeId: '' });
  if (tr.docChanged) editor.view.dispatch(tr);
  return spans.length + targetBlocksToDelete.length;
}

export const acceptAiHunk = (editor, id) => resolveAiHunks(editor, true, id);
export const rejectAiHunk = (editor, id) => resolveAiHunks(editor, false, id);
export const acceptAllAiHunks = editor => resolveAiHunks(editor, true, null);
export const rejectAllAiHunks = editor => resolveAiHunks(editor, false, null);

function sleep(ms, signal) {
  if (ms <= 0) return Promise.resolve();
  return new Promise((resolve, reject) => {
    if (signal?.aborted) { reject(new DOMException('已停止生成', 'AbortError')); return; }
    const timer = setTimeout(() => { signal?.removeEventListener('abort', onAbort); resolve(); }, ms);
    const onAbort = () => { clearTimeout(timer); reject(new DOMException('已停止生成', 'AbortError')); };
    signal?.addEventListener('abort', onAbort, { once: true });
  });
}

export function finalizeAiHunkStreaming(editor, hunkId) {
  if (!editor?.state?.doc) return;
  const markType = editor.schema.marks.aiChange;
  if (!markType) return;
  const spans = [];
  editor.state.doc.descendants((node, pos) => {
    if (!node.isInline) return;
    const mark = node.marks.find(m => m.type.name === 'aiChange' && m.attrs.id === hunkId && m.attrs.streaming);
    if (mark) spans.push({ from: pos, to: pos + node.nodeSize, attrs: mark.attrs });
  });
  if (!spans.length) return;
  const tr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', false);
  for (const { from, to, attrs } of spans) {
    tr.removeMark(from, to, markType);
    tr.addMark(from, to, markType.create({ ...attrs, streaming: false }));
  }
  editor.view.dispatch(tr);
}

export function extractEditableBlocks(editor) {
  if (!editor?.state?.doc) return [];
  const blocks = [];
  let index = 0;
  editor.state.doc.forEach((node, offset) => {
    if (node.isTextblock) {
      blocks.push({
        index,
        from: offset + 1,
        to: offset + node.nodeSize - 1,
        text: node.textContent,
        type: node.type.name,
        level: node.attrs?.level || null,
      });
      index++;
    }
  });
  return blocks;
}

/**
 * @brief 将相邻的段落编辑自动合并为连续的“变动块”（如同 Cursor 中的连续代码块 Diff）。
 */
export function groupContiguousEdits(edits, allBlocks = []) {
  const valid = [...(edits || [])]
    .filter(e => e && typeof e.newText === 'string' && Number.isFinite(Number(e.index)))
    .map(e => ({ ...e, index: Number(e.index) }))
    .sort((a, b) => a.index - b.index);
  if (!valid.length) return [];

  const nonEmptyBetween = (prevIdx, nextIdx) => {
    for (let i = prevIdx + 1; i < nextIdx; i++) {
      const blk = allBlocks.find(b => b.index === i);
      if (blk && blk.text.trim()) return true;
    }
    return false;
  };

  const groups = [];
  for (const item of valid) {
    const lastGroup = groups.at(-1);
    const prevItem = lastGroup?.items.at(-1);
    if (lastGroup && prevItem && (item.index === prevItem.index + 1 || !nonEmptyBetween(prevItem.index, item.index))) {
      lastGroup.items.push(item);
    } else {
      groups.push({ hunkId: crypto.randomUUID(), items: [item] });
    }
  }

  return groups.map((g, idx) => ({
    hunkId: g.hunkId,
    summary: g.items.length === 1
      ? (g.items[0].summary || `第 ${idx + 1} 处修改`)
      : (g.items[0].summary ? `${g.items[0].summary.replace(/（.*）$/, '')}` : `连续修改块 ${idx + 1}`),
    items: g.items,
  }));
}

/**
 * @brief 将多段新生成内容按章节/逻辑块自动分组（例如“一、… / 二、… / ## …”），避免每行出现独立接受拒绝按钮。
 */
export function groupParagraphsIntoBlocks(paragraphs, defaultSummary = 'AI 生成内容') {
  const clean = (paragraphs || [])
    .flatMap(p => String(p || '').split(/\r?\n/))
    .map(line => line.trim())
    .filter(Boolean);
  if (!clean.length) return [];

  const isSectionHeader = line =>
    /^#{1,3}\s+\S/.test(line)
    || /^[一二三四五六七八九十百]+[、.．]\s*\S/.test(line)
    || /^第[一二三四五六七八九十\d]+[章节部分]\s*\S/.test(line);

  const headerIndices = clean.map((line, i) => (isSectionHeader(line) ? i : -1)).filter(i => i >= 0);

  /// 若少于 2 个明显章节标题，或总行数不超过 6 行，整体作为 1 个完整变动块。
  if (headerIndices.length < 2 || clean.length <= 6) {
    return [{
      hunkId: crypto.randomUUID(),
      summary: defaultSummary,
      lines: clean,
    }];
  }

  const blocks = [];
  let current = [];
  let currentTitle = defaultSummary;

  for (let i = 0; i < clean.length; i++) {
    const line = clean[i];
    if (isSectionHeader(line) && current.length > 0) {
      /// 若前面只有 1 行总标题（如“WSL 系统安装指南”），合并到第一个章节块里，避免孤立单行块。
      if (blocks.length === 0 && current.length === 1 && !isSectionHeader(current[0])) {
        currentTitle = line.replace(/^#{1,3}\s+/, '').slice(0, 18);
        current.push(line);
        continue;
      }
      blocks.push({ hunkId: crypto.randomUUID(), summary: currentTitle, lines: current });
      current = [line];
      currentTitle = line.replace(/^#{1,3}\s+/, '').slice(0, 18);
    } else {
      if (isSectionHeader(line) && current.length === 0) {
        currentTitle = line.replace(/^#{1,3}\s+/, '').slice(0, 18);
      }
      current.push(line);
    }
  }
  if (current.length) {
    blocks.push({ hunkId: crypto.randomUUID(), summary: currentTitle, lines: current });
  }
  return blocks;
}

/**
 * @brief 在指定文档范围 [from, to] 内实时流式渲染 AI Diff（支持传入共享 hunkId，与相邻段落合为同一变动块）。
 */
export async function streamDiffIntoRange(editor, { from, to, newText, summary = 'AI 修改', style = null, hunkId = crypto.randomUUID(), finalize = true, signal, speedMs = 14, onProgress }) {
  let safeFrom = Math.max(0, Math.min(from, editor.state.doc.content.size));
  let safeTo = Math.max(safeFrom, Math.min(to, editor.state.doc.content.size));

  /// 若目标段落含尚未确认的上一轮 AI 暂存标记，先无损归一到原始基线文本再重算 Diff，避免多轮追问产生红绿叠压。
  {
    const markTypePre = editor.schema.marks.aiChange;
    const preOps = [];
    editor.state.doc.nodesBetween(safeFrom, safeTo, (node, pos) => {
      if (!node.isInline) return;
      const fromPos = Math.max(pos, safeFrom);
      const toPos = Math.min(pos + node.nodeSize, safeTo);
      if (toPos <= fromPos) return;
      const aiMark = node.marks.find(m => m.type.name === 'aiChange');
      if (!aiMark) return;
      if (aiMark.attrs?.kind === 'insert') {
        preOps.push({ type: 'delete', from: fromPos, to: toPos });
      } else if (aiMark.attrs?.kind === 'delete') {
        preOps.push({ type: 'unmark', from: fromPos, to: toPos, mark: aiMark });
      }
    });
    if (preOps.length) {
      const cleanTr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', false);
      let delta = 0;
      for (const op of preOps.sort((a, b) => b.from - a.from)) {
        if (op.type === 'delete') {
          cleanTr.delete(op.from, op.to);
          delta -= (op.to - op.from);
        } else if (markTypePre) {
          cleanTr.removeMark(op.from, op.to, op.mark);
        }
      }
      if (cleanTr.docChanged) {
        editor.view.dispatch(cleanTr);
        safeTo = Math.max(safeFrom, safeTo + delta);
      }
    }
  }

  const doc = editor.state.doc;
  const originalText = doc.textBetween(safeFrom, safeTo, '\n', '\n');

  /// 若附带段落排版指令（居中、首行缩进、标题级别、行距），同步应用到所在段落。
  if (style && typeof style === 'object') {
    const $start = editor.state.doc.resolve(safeFrom);
    if ($start.depth >= 1) {
      const blkPos = $start.before(1);
      const blkNode = editor.state.doc.nodeAt(blkPos);
      if (blkNode?.isTextblock) {
        const nextAttrs = { ...blkNode.attrs };
        if (['left', 'center', 'right', 'justify'].includes(style.align)) nextAttrs.textAlign = style.align;
        if (Number.isFinite(Number(style.firstLine))) nextAttrs.firstLine = Number(style.firstLine);
        if (Number.isFinite(Number(style.lineHeight))) nextAttrs.lineHeight = Number(style.lineHeight);
        if (style.paragraphStyle) nextAttrs.paragraphStyle = style.paragraphStyle;
        if (style.shade) nextAttrs.shade = style.shade;
        const targetType = Number(style.headingLevel) >= 1 && Number(style.headingLevel) <= 4 && editor.schema.nodes.heading
          ? editor.schema.nodes.heading
          : blkNode.type;
        if (targetType === editor.schema.nodes.heading) nextAttrs.level = Number(style.headingLevel);
        const tr = editor.state.tr.setMeta('skipRevision', true).setNodeMarkup(blkPos, targetType, nextAttrs);
        if (tr.docChanged) editor.view.dispatch(tr);
      }
    }
  }

  /// 清理模型可能夹带的纯 Markdown 加粗/反引号符号。
  const cleanNewText = String(newText || '').replace(/\*\*([^*]+)\*\*/g, '$1').replace(/`([^`]+)`/g, '$1');
  if (originalText === cleanNewText) {
    return { hunkId, changed: Boolean(style), added: 0, removed: 0 };
  }

  const markType = editor.schema.marks.aiChange;
  const segments = computeDiffSegments(originalText, cleanNewText);
  const resolved = editor.state.doc.resolve(Math.min(safeFrom, editor.state.doc.content.size));
  const parentBlock = resolved.depth >= 1 ? resolved.node(1) : null;
  const isHeadingTarget = parentBlock?.type.name === 'heading'
    || (Number(style?.headingLevel) >= 1 && Number(style?.headingLevel) <= 6);

  /// 提取段落内首个有效文本节点的样式（含原有黑色 #111827），防止首位置为空或局部替换时丢失原有颜色回退为标题默认蓝色。
  let rawSampleMarks = resolved.nodeAfter?.marks || resolved.marks() || [];
  let existingBlockColor = '';
  editor.state.doc.nodesBetween(safeFrom, safeTo, node => {
    if (!node.isText) return;
    if (!rawSampleMarks.length && node.marks?.length) rawSampleMarks = node.marks;
    const c = node.marks?.find(m => m.type.name === 'textStyle')?.attrs?.color;
    if (c && !existingBlockColor) existingBlockColor = c;
  });
  const sampleMarks = rawSampleMarks.filter(m => !['aiChange', 'revision', 'commentAnchor'].includes(m.type.name));
  const effectiveStyle = { ...(style || {}) };
  if (isHeadingTarget && !effectiveStyle.color) {
    effectiveStyle.color = existingBlockColor || '#111827';
  }
  const styledSampleMarks = buildRunMarks(editor.schema, effectiveStyle, sampleMarks);
  const hasRunStylePatch = Boolean(
    effectiveStyle.fontFamily
    || effectiveStyle.fontSize
    || effectiveStyle.color
    || typeof effectiveStyle.bold === 'boolean'
    || typeof effectiveStyle.italic === 'boolean'
    || typeof effectiveStyle.underline === 'boolean'
  );

  const deleteMark = markType.create({ id: hunkId, kind: 'delete', streaming: true, summary });
  const insertMark = markType.create({ id: hunkId, kind: 'insert', streaming: true, summary });

  let cursor = safeFrom;
  const insertOps = [];
  const initTr = editor.state.tr.setMeta('skipRevision', true);

  for (const seg of segments) {
    if (seg.kind === 'equal') {
      const segEnd = Math.min(cursor + seg.text.length, safeTo);
      /// 当改写同步附带字体/字号/颜色/加粗或针对标题块时，同步更新保留片段样式，确保新序号「2. 」与原标题文字「安装前的准备」颜色字号 100% 一致。
      if (hasRunStylePatch && segEnd > cursor) {
        editor.state.doc.nodesBetween(cursor, segEnd, (node, pos) => {
          if (!node.isText) return;
          const fromPos = Math.max(pos, cursor);
          const toPos = Math.min(pos + node.nodeSize, segEnd);
          if (toPos <= fromPos) return;
          const base = node.marks.filter(m => !['aiChange', 'revision', 'commentAnchor'].includes(m.type.name));
          const mergedMarks = buildRunMarks(editor.schema, effectiveStyle, base);
          if (effectiveStyle.bold === false && editor.schema.marks.bold) initTr.removeMark(fromPos, toPos, editor.schema.marks.bold);
          if (effectiveStyle.italic === false && editor.schema.marks.italic) initTr.removeMark(fromPos, toPos, editor.schema.marks.italic);
          for (const m of mergedMarks) initTr.addMark(fromPos, toPos, m);
        });
      }
      cursor = segEnd;
    } else if (seg.kind === 'delete') {
      const segEnd = Math.min(cursor + seg.text.length, safeTo);
      if (segEnd > cursor) initTr.addMark(cursor, segEnd, deleteMark);
      cursor = segEnd;
    } else if (seg.kind === 'insert') {
      insertOps.push({ anchor: cursor, text: seg.text });
    }
  }

  if (initTr.docChanged) editor.view.dispatch(initTr);
  setActiveAiHunk(editor, hunkId, true);

  let insertedOffset = 0;
  let totalAdded = 0;
  const totalRemoved = segments.filter(s => s.kind === 'delete').reduce((sum, s) => sum + s.text.length, 0);
  const totalToAdd = insertOps.reduce((sum, op) => sum + op.text.length, 0);

  try {
    const hbType = editor.schema.nodes.hardBreak;
    for (const op of insertOps) {
      const parts = hbType && op.text.includes('\n') ? op.text.split('\n') : [op.text];
      for (let pIdx = 0; pIdx < parts.length; pIdx++) {
        if (pIdx > 0 && hbType) {
          if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');
          const pos = Math.min(op.anchor + insertedOffset, editor.state.doc.content.size);
          const hbMarks = hbType.allowsMarkType?.(markType) ? [insertMark] : [];
          const hbNode = hbType.create(null, null, hbMarks);
          const tr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', false).insert(pos, hbNode);
          editor.view.dispatch(tr);
          insertedOffset += hbNode.nodeSize;
          totalAdded += 1;
        }
        const segText = parts[pIdx];
        if (!segText) continue;
        const chars = [...segText];
        const stepSize = chars.length > 80 ? 5 : chars.length > 30 ? 3 : 2;
        for (let i = 0; i < chars.length; i += stepSize) {
          if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');
          const chunk = chars.slice(i, i + stepSize).join('');
          const pos = Math.min(op.anchor + insertedOffset, editor.state.doc.content.size);
          const textNode = editor.schema.text(chunk, insertMark.addToSet(styledSampleMarks));
          const tr = editor.state.tr
            .setMeta('skipRevision', true)
            .setMeta('addToHistory', i === 0 && pIdx === 0 && insertedOffset === 0)
            .insert(pos, textNode);
          editor.view.dispatch(tr);
          insertedOffset += chunk.length;
          totalAdded += chunk.length;
          onProgress?.({ hunkId, added: totalAdded, totalToAdd });
          await sleep(speedMs, signal);
        }
      }
    }
  } finally {
    if (finalize) finalizeAiHunkStreaming(editor, hunkId);
  }

  return { hunkId, changed: true, added: totalAdded, removed: totalRemoved };
}

/**
 * @brief 根据 run 样式配置生成 TipTap 原生字符标记数组（加粗、斜体、字体、字号、颜色、高亮）。
 */
export function buildRunMarks(schema, spec = {}, baseMarks = []) {
  let marks = [...baseMarks];
  const add = mark => { if (mark) marks = mark.addToSet(marks); };
  if (spec.bold && schema.marks.bold) add(schema.marks.bold.create());
  if (spec.italic && schema.marks.italic) add(schema.marks.italic.create());
  if (spec.strike && schema.marks.strike) add(schema.marks.strike.create());
  if (spec.underline && (schema.marks.wordUnderline || schema.marks.underline)) {
    const u = schema.marks.wordUnderline || schema.marks.underline;
    add(u.create());
  }
  if (spec.highlight && schema.marks.highlight) {
    add(schema.marks.highlight.create({ color: typeof spec.highlight === 'string' ? spec.highlight : '#fff3bf' }));
  }
  /// 继承 baseMarks 中已有的 textStyle 属性（尤其是原有的黑色 color: #111827），防止仅改字号/字体时覆盖丢失颜色而回退为标题默认蓝色！
  const existingTs = marks.find(m => m.type.name === 'textStyle')?.attrs || {};
  const tsAttrs = { ...existingTs };
  if (spec.fontFamily) tsAttrs.fontFamily = spec.fontFamily;
  if (spec.fontSize) tsAttrs.fontSize = /^\d+(\.\d+)?$/.test(String(spec.fontSize)) ? `${spec.fontSize}pt` : String(spec.fontSize);
  if (spec.color && /^#[0-9a-f]{3,8}$/i.test(String(spec.color))) tsAttrs.color = spec.color;
  for (const key of Object.keys(tsAttrs)) {
    if (tsAttrs[key] == null || tsAttrs[key] === '') delete tsAttrs[key];
  }
  if (Object.keys(tsAttrs).length && schema.marks.textStyle) {
    add(schema.marks.textStyle.create(tsAttrs));
  }
  return marks;
}

/**
 * @brief 将一个块内的 text / runs / boldPrefix 规范化为带样式的 run 数组，同时清除残留 Markdown 符号。
 */
function normalizeBlockRuns(block, defaultStyle = {}) {
  if (Array.isArray(block.runs) && block.runs.length) {
    const out = [];
    for (const r of block.runs) {
      if (!r || !r.text) continue;
      const parsed = parseInlineRuns(r.text);
      for (const p of parsed) {
        out.push({ ...defaultStyle, ...r, ...p, bold: Boolean(defaultStyle.bold || r.bold || p.bold), italic: Boolean(defaultStyle.italic || r.italic || p.italic) });
      }
    }
    return out;
  }
  const out = [];
  if (block.boldPrefix) {
    out.push({ ...defaultStyle, text: String(block.boldPrefix), bold: true });
  }
  const text = String(block.text ?? '').trim();
  if (text) {
    for (const p of parseInlineRuns(text)) {
      out.push({ ...defaultStyle, ...p, bold: Boolean(defaultStyle.bold || p.bold), italic: Boolean(defaultStyle.italic || p.italic) });
    }
  }
  return out;
}

/**
 * @brief 将结构化 Word 块列表按一级章节分组为 Cursor 风格的逻辑变动块。
 */
export function groupWordBlocksIntoSections(blocks, defaultSummary = 'Word 文档内容') {
  const valid = (blocks || []).filter(b => b && typeof b === 'object' && b.type);
  if (!valid.length) return [];

  const isMajorHeading = b =>
    (b.type === 'heading' && Number(b.level || 1) === 1)
    || (b.type === 'paragraph' && /^[一二三四五六七八九十百]+[、.．]\s*\S/.test(String(b.text || '').trim()));

  const majorCount = valid.filter(isMajorHeading).length;
  if (majorCount < 2 || valid.length <= 4) {
    const titleBlock = valid.find(b => b.type === 'title' || b.type === 'heading');
    return [{
      hunkId: crypto.randomUUID(),
      summary: (titleBlock?.text || defaultSummary).slice(0, 18),
      items: valid,
    }];
  }

  const sections = [];
  let current = [];
  let currentTitle = defaultSummary;

  for (const blk of valid) {
    if (isMajorHeading(blk) && current.length > 0) {
      /// 若开头仅有主标题/副标题/分隔线，则归入第一个章节块中，避免孤立单行块。
      const onlyFrontMatter = sections.length === 0 && current.every(x => ['title', 'subtitle', 'divider'].includes(x.type));
      if (onlyFrontMatter) {
        currentTitle = String(blk.text || defaultSummary).slice(0, 18);
        current.push(blk);
        continue;
      }
      sections.push({ hunkId: crypto.randomUUID(), summary: currentTitle, items: current });
      current = [blk];
      currentTitle = String(blk.text || defaultSummary).slice(0, 18);
    } else {
      if (isMajorHeading(blk) && current.length === 0) {
        currentTitle = String(blk.text || defaultSummary).slice(0, 18);
      }
      current.push(blk);
    }
  }
  if (current.length) sections.push({ hunkId: crypto.randomUUID(), summary: currentTitle, items: current });
  return sections;
}

/**
 * @brief 计算字符串的视觉排版宽度（中文/全角按 2 计，英文/数字按 1 计）。
 */
function visualTextWidth(str) {
  let w = 0;
  for (const ch of String(str || '').trim()) {
    w += /[\u2e80-\u9fff\uff00-\uffef]/.test(ch) ? 2 : 1;
  }
  return w;
}

/**
 * @brief 为原生 Word 表格自动计算合理的列宽（按内容比例分配，避免窄列过宽、长文列被迫单字换行）与每列最佳水平对齐方式。
 */
export function computeSmartTableLayout(headers = [], rows = [], { columnWidths = null, columnAligns = null, headerAlign = null, totalWidthPx = 560 } = {}) {
  const colCount = Math.max(headers.length, ...rows.map(r => (Array.isArray(r) ? r.length : 0)), 0);
  if (!colCount) return { colWidths: [], colAligns: [], headerAligns: [] };

  let weights;
  if (Array.isArray(columnWidths) && columnWidths.length === colCount && columnWidths.every(n => Number(n) > 0)) {
    weights = columnWidths.map(Number);
  } else {
    weights = Array.from({ length: colCount }, (_, c) => {
      const hLen = Math.max(4, visualTextWidth(headers[c] || ''));
      const cellLens = rows.map(r => visualTextWidth(Array.isArray(r) ? r[c] : '')).sort((a, b) => a - b);
      const p85 = cellLens.length ? cellLens[Math.min(cellLens.length - 1, Math.floor(cellLens.length * 0.85))] : hLen;
      const representative = Math.max(hLen, p85, 6);
      /// 幂次压缩确保短列紧凑、说明列舒展，不出现极端窄列或极端宽列。
      return Math.pow(Math.min(representative, 64), 0.72);
    });
  }

  const sum = weights.reduce((a, b) => a + b, 0) || 1;
  const minPx = Math.min(72, Math.floor(totalWidthPx / colCount));
  let colWidths = weights.map(w => Math.max(minPx, Math.round((w / sum) * totalWidthPx)));
  const diff = totalWidthPx - colWidths.reduce((a, b) => a + b, 0);
  if (diff !== 0) {
    const widestIdx = colWidths.indexOf(Math.max(...colWidths));
    colWidths[widestIdx] = Math.max(minPx, colWidths[widestIdx] + diff);
  }

  const isMetricOrShortTag = val => {
    const t = String(val || '').trim();
    if (!t) return true;
    return /^[\d,.%+\-¥$€£★☆✓✕×/:\s~—–-]+$/.test(t)
      || /^Q[1-4]$/i.test(t)
      || /^\d{4}\s*Q[1-4]$/i.test(t)
      || /^(是|否|高|中|低|支持|不支持|推荐|可选|必选|优秀|良好)$/.test(t);
  };

  const colAligns = Array.from({ length: colCount }, (_, c) => {
    const explicit = Array.isArray(columnAligns) ? columnAligns[c] : null;
    if (['left', 'center', 'right'].includes(explicit)) return explicit;
    const vals = rows.map(r => String(Array.isArray(r) ? (r[c] ?? '') : '').trim()).filter(Boolean);
    if (!vals.length) return 'left';
    if (vals.every(isMetricOrShortTag)) return 'center';
    const maxW = Math.max(...vals.map(visualTextWidth));
    if (c === 0 && maxW <= 12 && colCount >= 3) return 'center';
    return 'left';
  });

  const headerAligns = colAligns.map(a => (['left', 'center', 'right'].includes(headerAlign) ? headerAlign : a));
  return { colWidths, colAligns, headerAligns };
}

/**
 * @brief 将单个 WordBlock 构建为完整的原生 TipTap/ProseMirror 节点（支持原生 Word 样式、比例列宽、对齐、单元格内边距与行高等）。
 */
export function buildWordBlockNode(schema, block, insertMark) {
  const makeInlineNodes = (runs, defaultStyle = {}) => {
    const nodes = [];
    const hbType = schema.nodes.hardBreak;
    for (const run of runs) {
      if (!run.text) continue;
      const base = buildRunMarks(schema, { ...defaultStyle, ...run });
      const marks = insertMark ? insertMark.addToSet(base) : base;
      if (hbType && String(run.text).includes('\n')) {
        const lines = String(run.text).split('\n');
        const hbMarks = insertMark && hbType.allowsMarkType?.(insertMark.type) ? [insertMark] : [];
        lines.forEach((line, idx) => {
          if (idx > 0) nodes.push(hbType.create(null, null, hbMarks));
          if (line) nodes.push(schema.text(line, marks));
        });
      } else {
        nodes.push(schema.text(run.text, marks));
      }
    }
    return nodes;
  };

  const paraAttrs = (extra = {}) => {
    const attrs = { ...extra };
    if (['left', 'center', 'right', 'justify'].includes(block.align)) attrs.textAlign = block.align;
    if (Number.isFinite(Number(block.firstLine)) && Number(block.firstLine) > 0) attrs.firstLine = Number(block.firstLine);
    if (Number.isFinite(Number(block.indentLeft)) && Number(block.indentLeft) > 0) attrs.indentLeft = Number(block.indentLeft);
    if (Number.isFinite(Number(block.lineHeight)) && Number(block.lineHeight) >= 0.8) attrs.lineHeight = Number(block.lineHeight);
    if (Number.isFinite(Number(block.spaceBefore))) attrs.spaceBefore = Number(block.spaceBefore);
    if (Number.isFinite(Number(block.spaceAfter))) attrs.spaceAfter = Number(block.spaceAfter);
    if (block.shade || block.shading) attrs.shade = block.shade || block.shading;
    if (block.paragraphBorders) attrs.paragraphBorders = block.paragraphBorders;
    if (block.wordStyleId) attrs.wordStyleId = block.wordStyleId;
    if (block.paragraphStyle) attrs.paragraphStyle = block.paragraphStyle;
    if (block.keepNext) attrs.keepNext = true;
    return attrs;
  };

  if (block.type === 'title') {
    const style = { bold: true, fontFamily: block.fontFamily || '黑体', fontSize: block.fontSize || '22pt', color: block.color || '#111827' };
    const content = makeInlineNodes(normalizeBlockRuns(block, style));
    return schema.nodes.paragraph.create(paraAttrs({
      paragraphStyle: 'title',
      wordStyleId: 'Title',
      textAlign: block.align || 'center',
      spaceBefore: 4,
      spaceAfter: 10,
    }), content);
  }

  if (block.type === 'subtitle') {
    const style = { fontFamily: block.fontFamily || '微软雅黑', fontSize: block.fontSize || '11pt', color: block.color || '#4b5563' };
    const content = makeInlineNodes(normalizeBlockRuns(block, style));
    return schema.nodes.paragraph.create(paraAttrs({
      paragraphStyle: 'subtitle',
      wordStyleId: 'Subtitle',
      textAlign: block.align || 'center',
      spaceAfter: 12,
    }), content);
  }

  if (block.type === 'heading' && schema.nodes.heading) {
    const level = Math.min(4, Math.max(1, Number(block.level) || 1));
    const style = {
      bold: block.bold !== false,
      color: block.color || '#111827',
      ...(block.fontFamily ? { fontFamily: block.fontFamily } : {}),
      ...(block.fontSize ? { fontSize: block.fontSize } : {}),
    };
    const content = makeInlineNodes(normalizeBlockRuns(block, style));
    return schema.nodes.heading.create(paraAttrs({
      level,
      wordStyleId: `Heading${level}`,
      keepNext: true,
      spaceBefore: level === 1 ? 14 : 10,
      spaceAfter: 6,
    }), content);
  }

  if (block.type === 'code' || block.type === 'codeBlock') {
    const isDarkCode = block.theme === 'dark' || /^#(1|2|0)[0-9a-f]{5}$/i.test(String(block.shade || ''));
    const bgShade = block.shade || (isDarkCode ? '#1e1e1e' : '#f4f6f8');
    const fgColor = block.color || (isDarkCode ? '#f8fafc' : '#111827');
    const borderHex = isDarkCode ? '334155' : 'cbd5e1';
    const runs = normalizeBlockRuns(block, {
      fontFamily: block.fontFamily || 'Consolas',
      fontSize: block.fontSize || '10.5pt',
      color: fgColor,
    });
    if (!runs.length) return null;
    const content = makeInlineNodes(runs);
    return schema.nodes.paragraph.create({
      textAlign: 'left',
      lineHeight: 1.45,
      shade: bgShade,
      indentLeft: Number.isFinite(Number(block.indentLeft)) ? Number(block.indentLeft) : 8,
      indentRight: Number.isFinite(Number(block.indentRight)) ? Number(block.indentRight) : 8,
      spaceBefore: 6,
      spaceAfter: 8,
      paragraphBorders: {
        top: { style: 'single', size: 4, space: 6, color: borderHex },
        right: { style: 'single', size: 4, space: 10, color: borderHex },
        bottom: { style: 'single', size: 4, space: 6, color: borderHex },
        left: { style: 'single', size: 12, space: 10, color: isDarkCode ? '475569' : '64748b' },
      },
    }, content);
  }

  if (block.type === 'quote' || block.type === 'callout') {
    const toneMap = {
      note: { shade: '#f6f7f9', border: '4b5563', titleColor: '#111827' },
      info: { shade: '#f4f6f8', border: '334155', titleColor: '#1e293b' },
      tip: { shade: '#f3f8f5', border: '2f6f4e', titleColor: '#1f4d36' },
      warning: { shade: '#fbf7ee', border: 'a16207', titleColor: '#854d0e' },
    };
    const tone = toneMap[block.tone] || toneMap.note;
    const runs = [];
    if (block.title) runs.push({ text: `${block.title}：`, bold: true, color: tone.titleColor });
    runs.push(...normalizeBlockRuns(block, { color: '#1f2937' }));
    const content = makeInlineNodes(runs);
    const shadeColor = block.shade || tone.shade;
    const shadeHex = String(shadeColor).replace(/^#/, '').slice(0, 6) || 'f6f7f9';
    return schema.nodes.paragraph.create({
      lineHeight: 1.5,
      shade: shadeColor,
      indentLeft: 12,
      spaceBefore: 6,
      spaceAfter: 8,
      paragraphBorders: {
        top: { style: 'single', size: 2, space: 6, color: shadeHex },
        right: { style: 'single', size: 2, space: 8, color: shadeHex },
        bottom: { style: 'single', size: 2, space: 6, color: shadeHex },
        left: { style: 'single', size: 18, space: 8, color: tone.border },
      },
    }, content);
  }

  if (block.type === 'divider' && schema.nodes.horizontalRule) {
    return schema.nodes.horizontalRule.create();
  }

  if ((block.type === 'bulletList' || block.type === 'orderedList') && schema.nodes[block.type] && schema.nodes.listItem) {
    const items = (Array.isArray(block.items) ? block.items : [])
      .map(item => (typeof item === 'string' ? { text: item } : item))
      .filter(item => item && (item.text || item.boldPrefix || item.runs?.length));
    if (!items.length) return null;
    const listItems = items.map(item => {
      const content = makeInlineNodes(normalizeBlockRuns(item));
      const p = schema.nodes.paragraph.create({ lineHeight: block.lineHeight || 1.5, spaceAfter: 3 }, content);
      return schema.nodes.listItem.create(null, [p]);
    });
    const listAttrs = block.type === 'orderedList' && block.numberStyle ? { numberStyle: block.numberStyle } : null;
    return schema.nodes[block.type].create(listAttrs, listItems);
  }

  if (block.type === 'table' && schema.nodes.table && schema.nodes.tableRow && schema.nodes.tableCell) {
    const headers = Array.isArray(block.headers) ? block.headers : [];
    const rows = Array.isArray(block.rows) ? block.rows : [];
    const colCount = Math.max(headers.length, ...rows.map(r => (Array.isArray(r) ? r.length : 0)), 0);
    if (!colCount) return null;

    const { colWidths, colAligns, headerAligns } = computeSmartTableLayout(headers, rows, {
      columnWidths: block.columnWidths,
      columnAligns: block.columnAligns,
      headerAlign: block.headerAlign,
    });
    const vAlign = ['top', 'center', 'bottom'].includes(block.verticalAlign) ? block.verticalAlign : 'center';
    const cellFont = {
      ...(block.fontFamily ? { fontFamily: block.fontFamily } : {}),
      fontSize: block.fontSize || '10.5pt',
    };

    const stylePreset = block.tableStyle || 'clean_classic';
    const isClassicNeutral = stylePreset === 'clean_classic' || stylePreset === 'TableGrid' || stylePreset === 'PlainTable1';
    const isThreeLine = stylePreset === 'three_line' || stylePreset === 'PlainTable3';
    const resolvedStyleId = isThreeLine
      ? 'PlainTable3'
      : isClassicNeutral
        ? 'TableGrid'
        : stylePreset;

    const cleanBorder = { style: 'single', size: 4, space: 0, color: 'd1d5db' };
    const threeLineHeavy = { style: 'single', size: 12, space: 0, color: '1f2937' };
    const threeLineLight = { style: 'single', size: 6, space: 0, color: '6b7280' };
    const noBorder = { style: 'nil', size: 0, space: 0, color: 'auto' };

    const wordBorders = isThreeLine
      ? { top: threeLineHeavy, bottom: threeLineHeavy, left: noBorder, right: noBorder, insideH: noBorder, insideV: noBorder }
      : isClassicNeutral
        ? { top: cleanBorder, bottom: cleanBorder, left: cleanBorder, right: cleanBorder, insideH: cleanBorder, insideV: cleanBorder }
        : null;

    const pmRows = [];
    if (headers.length) {
      const thType = schema.nodes.tableHeader || schema.nodes.tableCell;
      const cells = Array.from({ length: colCount }, (_, idx) => {
        const text = String(headers[idx] ?? '').trim();
        const headerRunStyle = isClassicNeutral || isThreeLine
          ? { ...cellFont, bold: true, color: '#111827' }
          : { ...cellFont, bold: true };
        const content = text ? makeInlineNodes(parseInlineRuns(text), headerRunStyle) : [];
        return thType.create(
          {
            verticalAlign: vAlign,
            colwidth: [colWidths[idx]],
            ...(isClassicNeutral ? { backgroundColor: '#f4f5f7' } : {}),
            ...(isThreeLine ? { wordBorders: { bottom: threeLineLight } } : {}),
          },
          [schema.nodes.paragraph.create({ lineHeight: 1.4, textAlign: headerAligns[idx], spaceBefore: 0, spaceAfter: 0 }, content)]
        );
      });
      pmRows.push(schema.nodes.tableRow.create({ repeatHeader: true, cantSplit: true, rowHeight: block.headerRowHeight || 34, heightRule: 'atLeast' }, cells));
    }
    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const row = rows[rIdx];
      if (!Array.isArray(row)) continue;
      const cells = Array.from({ length: colCount }, (_, idx) => {
        const text = String(row[idx] ?? '').trim();
        const content = text ? makeInlineNodes(parseInlineRuns(text), { ...cellFont, color: '#1f2937' }) : [];
        return schema.nodes.tableCell.create(
          {
            verticalAlign: vAlign,
            colwidth: [colWidths[idx]],
            ...(isClassicNeutral && block.bandedRows === true && rIdx % 2 === 1 ? { backgroundColor: '#fafbfc' } : {}),
          },
          [schema.nodes.paragraph.create({ lineHeight: 1.45, textAlign: colAligns[idx], spaceBefore: 0, spaceAfter: 0 }, content)]
        );
      });
      pmRows.push(schema.nodes.tableRow.create({ cantSplit: true, rowHeight: block.rowHeight || 30, heightRule: 'atLeast' }, cells));
    }
    const cellMargins = block.cellMargins || { top: 8, right: 12, bottom: 8, left: 12 };
    const tableAttrs = {
      nativeTable: true,
      layout: 'fixed',
      explicitLayout: 'fixed',
      cellMargins,
      ...(wordBorders ? { wordBorders } : {}),
      wordTableStyleId: resolvedStyleId,
      wordTableLook: nativeTableLook({
        firstRow: headers.length > 0,
        lastRow: Boolean(block.totalRow),
        bandH: isClassicNeutral || isThreeLine ? false : block.bandedRows !== false,
        firstColumn: Boolean(block.firstColumn),
        lastColumn: false,
        bandV: false,
      }),
      preferredWidth: { value: 100, unit: 'pct' },
      alignment: block.align || 'center',
    };
    return pmRows.length ? schema.nodes.table.create(tableAttrs, pmRows) : null;
  }

  /// 默认正文段落（支持首行缩进、行距、字体字号与行内加粗 runs）
  const baseStyle = {
    ...(block.bold ? { bold: true } : {}),
    ...(block.italic ? { italic: true } : {}),
    ...(block.fontFamily ? { fontFamily: block.fontFamily } : {}),
    ...(block.fontSize ? { fontSize: block.fontSize } : {}),
    ...(block.color ? { color: block.color } : {}),
  };
  const runs = normalizeBlockRuns(block, baseStyle);
  if (!runs.length) return null;
  const content = makeInlineNodes(runs);
  return schema.nodes.paragraph.create(paraAttrs({ lineHeight: block.lineHeight || 1.5 }), content);
}

/**
 * @brief 将任意游标坐标解析为合法的顶层块间插入点（depth === 0 时直接保留该顶层边界，严禁错误回退到文末导致第 2..N 块跳到文档末尾）。
 */
function resolveTopLevelInsertPos(doc, cursorPos) {
  if (cursorPos == null) return doc.content.size;
  const clamped = Math.max(0, Math.min(cursorPos, doc.content.size));
  const $pos = doc.resolve(clamped);
  return $pos.depth === 0 ? clamped : $pos.after(1);
}

/**
 * @brief 将单次 MCP 工具调用产出的若干 Word 节点作为【一个完整逻辑变动块】流式写入文档，块尾仅显示一条「✕ 拒绝 | ✓ 接受」栏。
 */
export async function streamSingleHunkBlocks(editor, { blocks, hunkId = crypto.randomUUID(), summary = 'Word 章节', atPos = null, signal, speedMs = 8 }) {
  const valid = (blocks || []).filter(b => b && typeof b === 'object' && b.type);
  if (!valid.length) return { hunkId, summary, added: 0, removed: 0 };

  const markType = editor.schema.marks.aiChange;
  const insertMark = markType.create({ id: hunkId, kind: 'insert', streaming: true, summary });
  let firstUseEmptyDoc = !editor.state.doc.textContent.trim() && editor.state.doc.childCount === 1;
  let insertCursorPos = atPos;
  let blockAdded = 0;

  const trailingEmptyRange = () => {
    if (insertCursorPos != null) return null;
    const doc = editor.state.doc;
    const last = doc.lastChild;
    if (last && last.type.name === 'paragraph' && last.content.size === 0 && doc.childCount > 1) {
      return { from: doc.content.size - last.nodeSize, to: doc.content.size };
    }
    return null;
  };

  try {
    for (let idx = 0; idx < valid.length; idx++) {
      if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');
      const block = valid[idx];
      const isStreamableTextBlock = ['title', 'subtitle', 'heading', 'paragraph', 'code', 'codeBlock', 'callout', 'quote'].includes(block.type);

      if (!isStreamableTextBlock) {
        const pmNode = buildWordBlockNode(editor.schema, block, insertMark);
        if (!pmNode) continue;
        const tr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', idx === 0);
        const trailing = trailingEmptyRange();
        if (firstUseEmptyDoc) {
          firstUseEmptyDoc = false;
          tr.replaceWith(0, editor.state.doc.content.size, pmNode);
        } else if (trailing) {
          tr.replaceWith(trailing.from, trailing.to, pmNode);
        } else {
          const insertPos = insertCursorPos != null
            ? resolveTopLevelInsertPos(editor.state.doc, insertCursorPos)
            : editor.state.doc.content.size;
          tr.insert(insertPos, pmNode);
          if (insertCursorPos != null) insertCursorPos = insertPos + pmNode.nodeSize;
        }
        editor.view.dispatch(tr);
        blockAdded += pmNode.textContent.length;
        if (idx === 0) setActiveAiHunk(editor, hunkId, true);
        await sleep(speedMs * 2, signal);
        continue;
      }

      const built = buildWordBlockNode(editor.schema, block, insertMark);
      if (!built || !built.textContent) continue;
      const emptyShell = built.type.create(built.attrs);
      const inlineChildren = [];
      built.content.forEach(child => inlineChildren.push(child));

      let writePos;
      const trailing = trailingEmptyRange();
      if (firstUseEmptyDoc) {
        firstUseEmptyDoc = false;
        const tr = editor.state.tr.setMeta('skipRevision', true).replaceWith(0, editor.state.doc.content.size, emptyShell);
        editor.view.dispatch(tr);
        writePos = 1;
        insertCursorPos = null;
      } else if (trailing) {
        const tr = editor.state.tr.setMeta('skipRevision', true).replaceWith(trailing.from, trailing.to, emptyShell);
        editor.view.dispatch(tr);
        writePos = trailing.from + 1;
      } else if (insertCursorPos != null) {
        const afterBlock = resolveTopLevelInsertPos(editor.state.doc, insertCursorPos);
        const tr = editor.state.tr.setMeta('skipRevision', true).insert(afterBlock, emptyShell);
        editor.view.dispatch(tr);
        writePos = afterBlock + 1;
        insertCursorPos = afterBlock + emptyShell.nodeSize;
      } else {
        const endPos = editor.state.doc.content.size;
        const tr = editor.state.tr.setMeta('skipRevision', true).insert(endPos, emptyShell);
        editor.view.dispatch(tr);
        writePos = endPos + 1;
      }

      if (idx === 0) setActiveAiHunk(editor, hunkId, true);

      let offsetInBlock = 0;
      for (const child of inlineChildren) {
        if (!child.isText) {
          const pos = Math.min(writePos + offsetInBlock, editor.state.doc.content.size);
          const tr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', false).insert(pos, child);
          editor.view.dispatch(tr);
          offsetInBlock += child.nodeSize;
          if (insertCursorPos != null) insertCursorPos += child.nodeSize;
          continue;
        }
        const chars = [...child.text];
        const stepSize = chars.length > 90 ? 8 : chars.length > 40 ? 5 : 4;
        for (let i = 0; i < chars.length; i += stepSize) {
          if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');
          const chunk = chars.slice(i, i + stepSize).join('');
          const pos = Math.min(writePos + offsetInBlock, editor.state.doc.content.size);
          const node = editor.schema.text(chunk, child.marks);
          const tr = editor.state.tr
            .setMeta('skipRevision', true)
            .setMeta('addToHistory', i === 0 && offsetInBlock === 0 && idx === 0)
            .insert(pos, node);
          editor.view.dispatch(tr);
          offsetInBlock += chunk.length;
          blockAdded += chunk.length;
          if (insertCursorPos != null) insertCursorPos += chunk.length;
          await sleep(speedMs, signal);
        }
      }
    }
  } finally {
    finalizeAiHunkStreaming(editor, hunkId);
  }

  return { hunkId, summary, added: blockAdded, removed: 0 };
}

/**
 * @brief 将结构化专业 Word 块（标题、缩进正文、列表、表格、引用块）按章节块流式写入 Word 文档。
 * @note 若 replaceDoc=true 且原文档有内容，则先将原有正文标红待删，再流式写入新 Word 结构，拒绝可 100% 还原原稿！
 */
export async function streamWordBlocks(editor, { blocks, replaceDoc = false, atPos = null, summary = 'AI 文档生成', signal, speedMs = 10, onHunkReady }) {
  const markType = editor.schema.marks.aiChange;
  const sections = groupWordBlocksIntoSections(blocks, summary);
  if (!sections.length) return [];

  let firstUseEmptyDoc = !editor.state.doc.textContent.trim();
  /// 全文重构模式：将现有正文全部标记为第一块的待删除内容，确保用户仍可手动接受或拒绝并完整回滚！
  if (replaceDoc && !firstUseEmptyDoc) {
    const deleteMark = markType.create({ id: sections[0].hunkId, kind: 'delete', streaming: true, summary: sections[0].summary });
    const tr = editor.state.tr.setMeta('skipRevision', true);
    editor.state.doc.descendants((node, pos) => {
      if (node.isInline && !node.marks.some(m => m.type.name === 'aiChange')) {
        tr.addMark(pos, pos + node.nodeSize, deleteMark);
      }
    });
    if (tr.docChanged) editor.view.dispatch(tr);
  }

  const results = [];
  let insertCursorPos = replaceDoc ? null : atPos;

  for (const section of sections) {
    if (signal?.aborted) break;
    const { hunkId, summary: secSummary, items } = section;
    const insertMark = markType.create({ id: hunkId, kind: 'insert', streaming: true, summary: secSummary });
    let blockAdded = 0;

    try {
      for (let idx = 0; idx < items.length; idx++) {
        if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');
        const block = items[idx];
        const isStreamableTextBlock = ['title', 'subtitle', 'heading', 'paragraph', 'code', 'codeBlock', 'callout', 'quote'].includes(block.type);

        /// 识别 TipTap TrailingNode 自动追加在文末的空白段落，直接原地替换避免产生多余空行。
        const trailingEmptyRange = () => {
          if (insertCursorPos != null) return null;
          const doc = editor.state.doc;
          const last = doc.lastChild;
          if (last && last.type.name === 'paragraph' && last.content.size === 0 && doc.childCount > 1) {
            return { from: doc.content.size - last.nodeSize, to: doc.content.size };
          }
          return null;
        };

        if (!isStreamableTextBlock) {
          /// 列表、表格、引用块、分隔线直接以完整原生 Word 节点流式落盘（保留完整结构与样式）。
          const pmNode = buildWordBlockNode(editor.schema, block, insertMark);
          if (!pmNode) continue;
          const tr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', idx === 0);
          const trailing = trailingEmptyRange();
          if (firstUseEmptyDoc) {
            firstUseEmptyDoc = false;
            tr.replaceWith(0, editor.state.doc.content.size, pmNode);
          } else if (trailing) {
            tr.replaceWith(trailing.from, trailing.to, pmNode);
          } else {
            const insertPos = insertCursorPos != null
              ? resolveTopLevelInsertPos(editor.state.doc, insertCursorPos)
              : editor.state.doc.content.size;
            tr.insert(insertPos, pmNode);
            if (insertCursorPos != null) insertCursorPos = insertPos + pmNode.nodeSize;
          }
          editor.view.dispatch(tr);
          blockAdded += pmNode.textContent.length;
          if (idx === 0) setActiveAiHunk(editor, hunkId, true);
          await sleep(speedMs * 3, signal);
          continue;
        }

        /// 标题与段落：先以对应原生 Word 样式/属性建块，再逐字流式写入带格式的 runs！
        const built = buildWordBlockNode(editor.schema, block, insertMark);
        if (!built || !built.textContent) continue;
        const emptyShell = built.type.create(built.attrs);
        const inlineChildren = [];
        built.content.forEach(child => inlineChildren.push(child));

        let writePos;
        const trailing = trailingEmptyRange();
        if (firstUseEmptyDoc) {
          firstUseEmptyDoc = false;
          const tr = editor.state.tr.setMeta('skipRevision', true).replaceWith(0, editor.state.doc.content.size, emptyShell);
          editor.view.dispatch(tr);
          writePos = 1;
          insertCursorPos = null;
        } else if (trailing) {
          const tr = editor.state.tr.setMeta('skipRevision', true).replaceWith(trailing.from, trailing.to, emptyShell);
          editor.view.dispatch(tr);
          writePos = trailing.from + 1;
        } else if (insertCursorPos != null) {
          const afterBlock = resolveTopLevelInsertPos(editor.state.doc, insertCursorPos);
          const tr = editor.state.tr.setMeta('skipRevision', true).insert(afterBlock, emptyShell);
          editor.view.dispatch(tr);
          writePos = afterBlock + 1;
          insertCursorPos = afterBlock + emptyShell.nodeSize;
        } else {
          const endPos = editor.state.doc.content.size;
          const tr = editor.state.tr.setMeta('skipRevision', true).insert(endPos, emptyShell);
          editor.view.dispatch(tr);
          writePos = endPos + 1;
        }

        if (idx === 0) setActiveAiHunk(editor, hunkId, true);

        let offsetInBlock = 0;
        for (const child of inlineChildren) {
          if (!child.isText) {
            const pos = Math.min(writePos + offsetInBlock, editor.state.doc.content.size);
            const tr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', false).insert(pos, child);
            editor.view.dispatch(tr);
            offsetInBlock += child.nodeSize;
            if (insertCursorPos != null) insertCursorPos += child.nodeSize;
            continue;
          }
          const chars = [...child.text];
          const stepSize = chars.length > 90 ? 6 : chars.length > 40 ? 4 : 3;
          for (let i = 0; i < chars.length; i += stepSize) {
            if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');
            const chunk = chars.slice(i, i + stepSize).join('');
            const pos = Math.min(writePos + offsetInBlock, editor.state.doc.content.size);
            const node = editor.schema.text(chunk, child.marks);
            const tr = editor.state.tr
              .setMeta('skipRevision', true)
              .setMeta('addToHistory', i === 0 && offsetInBlock === 0 && idx === 0)
              .insert(pos, node);
            editor.view.dispatch(tr);
            offsetInBlock += chunk.length;
            blockAdded += chunk.length;
            if (insertCursorPos != null) insertCursorPos += chunk.length;
            await sleep(speedMs, signal);
          }
        }
      }
    } finally {
      finalizeAiHunkStreaming(editor, hunkId);
    }

    const item = { hunkId, summary: secSummary, added: blockAdded, removed: 0 };
    results.push(item);
    onHunkReady?.(item);
  }

  return results;
}

/**
 * @brief 将整块新生成内容按章节/逻辑块流式插入文档：同块内多行共享 1 个 hunkId 与 1 条块级接受/拒绝操作栏。
 */
export async function streamInsertParagraphs(editor, { paragraphs, atPos = null, summary = 'AI 生成内容', signal, speedMs = 12, onHunkReady }) {
  const markType = editor.schema.marks.aiChange;
  const blocks = groupParagraphsIntoBlocks(paragraphs, summary);
  if (!blocks.length) return [];

  const results = [];
  let firstUseEmptyDoc = !editor.state.doc.textContent.trim();
  let insertCursorPos = atPos;

  for (const block of blocks) {
    if (signal?.aborted) break;
    const { hunkId, summary: blockSummary, lines } = block;
    const insertMark = markType.create({ id: hunkId, kind: 'insert', streaming: true, summary: blockSummary });
    let blockAdded = 0;

    try {
      for (let idx = 0; idx < lines.length; idx++) {
        if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');
        const rawLine = lines[idx];
        const headingMatch = rawLine.match(/^(#{1,3})\s+(.+)$/);
        const headingLevel = headingMatch ? headingMatch[1].length : 0;
        const cleanText = (headingMatch ? headingMatch[2] : rawLine).replace(/\*\*([^*]+)\*\*/g, '$1').trim();
        if (!cleanText) continue;

        let writePos;
        if (firstUseEmptyDoc) {
          firstUseEmptyDoc = false;
          if (headingLevel && editor.schema.nodes.heading) {
            const tr = editor.state.tr.setMeta('skipRevision', true).setBlockType(0, editor.state.doc.content.size, editor.schema.nodes.heading, { level: headingLevel });
            editor.view.dispatch(tr);
          }
          writePos = 1;
          insertCursorPos = null;
        } else if (insertCursorPos != null) {
          const afterBlock = resolveTopLevelInsertPos(editor.state.doc, insertCursorPos);
          const node = headingLevel && editor.schema.nodes.heading
            ? editor.schema.nodes.heading.create({ level: headingLevel })
            : editor.schema.nodes.paragraph.create();
          const tr = editor.state.tr.setMeta('skipRevision', true).insert(afterBlock, node);
          editor.view.dispatch(tr);
          writePos = afterBlock + 1;
          insertCursorPos = afterBlock + node.nodeSize;
        } else {
          const endPos = editor.state.doc.content.size;
          const node = headingLevel && editor.schema.nodes.heading
            ? editor.schema.nodes.heading.create({ level: headingLevel })
            : editor.schema.nodes.paragraph.create();
          const tr = editor.state.tr.setMeta('skipRevision', true).insert(endPos, node);
          editor.view.dispatch(tr);
          writePos = endPos + 1;
        }

        if (idx === 0) setActiveAiHunk(editor, hunkId, true);

        const chars = [...cleanText];
        const stepSize = chars.length > 90 ? 6 : chars.length > 40 ? 4 : 3;
        let written = 0;
        for (let i = 0; i < chars.length; i += stepSize) {
          if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');
          const chunk = chars.slice(i, i + stepSize).join('');
          const pos = Math.min(writePos + written, editor.state.doc.content.size);
          const fallbackMarks = headingLevel && editor.schema.marks.textStyle
            ? [insertMark, editor.schema.marks.textStyle.create({ color: '#111827' })]
            : [insertMark];
          const textNode = editor.schema.text(chunk, fallbackMarks);
          const tr = editor.state.tr
            .setMeta('skipRevision', true)
            .setMeta('addToHistory', i === 0 && idx === 0)
            .insert(pos, textNode);
          editor.view.dispatch(tr);
          written += chunk.length;
          blockAdded += chunk.length;
          if (insertCursorPos != null) insertCursorPos += chunk.length;
          await sleep(speedMs, signal);
        }
      }
    } finally {
      finalizeAiHunkStreaming(editor, hunkId);
    }

    const item = { hunkId, summary: blockSummary, added: blockAdded, removed: 0 };
    results.push(item);
    onHunkReady?.(item);
  }

  return results;
}
