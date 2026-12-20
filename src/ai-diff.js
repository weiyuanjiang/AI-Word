/** @file ai-diff.js
 *  @brief Cursor 风格的 Word 文档块级 AI Diff 标记、连续块合并、块级审阅栏装饰与流式写入引擎。
 */
import { Extension, Mark } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { diffArrays } from 'diff';
import { parseInlineRuns } from './ai-engine.js';
import { nativeTableLook } from './word-table-styles.js';
import { createOfficeMath } from './word-equations.js';
import { normalizeContentControl } from './word-content-controls.js';
import { objectFloating } from './object-layout.js';
import { wordTextEffect } from './word-text-effects.js';
import { wordUnderlineColor, wordUnderlineStyle } from './word-underline.js';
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
  if (!editor?.state) return false;
  const stageUnits = aiDiffPluginKey.getState(editor.state)?.stageUnits || [];
  return stageUnits.length > 0 || collectAiHunks(editor).length > 0;
}

/**
 * @brief 递归剥离节点 JSON 上残留的临时 aiChange 标记，确保基线快照纯净无污染。
 */
export function stripAiMarksFromNodeJSON(nodeJson) {
  if (!nodeJson || typeof nodeJson !== 'object') return nodeJson;
  const copy = { ...nodeJson };
  if (Array.isArray(copy.marks)) {
    copy.marks = copy.marks.filter(m => m?.type !== 'aiChange');
    if (!copy.marks.length) delete copy.marks;
  }
  if (Array.isArray(copy.content)) {
    copy.content = copy.content.map(stripAiMarksFromNodeJSON);
  }
  return copy;
}

/**
 * @brief 判断某个顶层节点是否完全由未确认的 AI 新增（aiChange kind="insert"）构成。
 */
function isPurePendingInsertBlock(node) {
  if (!node) return false;
  let hasInsert = false;
  let hasOriginal = false;
  node.descendants(ch => {
    if (!ch.isInline) return;
    const m = ch.marks?.find(mk => mk.type.name === 'aiChange');
    if (m?.attrs?.kind === 'insert') hasInsert = true;
    else if (ch.isText ? ch.text.length > 0 : ch.type.name !== 'hardBreak') hasOriginal = true;
  });
  return hasInsert && !hasOriginal;
}

/**
 * @brief 在对区间 [sliceFrom, sliceTo] 执行原地替换/删除前，提取真实的修改前原始基线节点 JSON 数组，
 *        并自动清理被本次新修改覆盖的旧未确认暂存单元，彻底杜绝多轮连续追问产生重复块叠压！
 */
export function extractBaselineBeforeSlice(editor, sliceFrom, sliceTo, { ignoreUnitId = '' } = {}) {
  const doc = editor.state.doc;
  const pluginUnits = aiDiffPluginKey.getState(editor.state)?.stageUnits || [];
  const topBlocks = [];
  doc.forEach((node, offset) => {
    const end = offset + node.nodeSize;
    if (end > sliceFrom && offset < sliceTo) {
      topBlocks.push({ from: offset, to: end, node });
    }
  });

  const beforeNodesJSON = [];
  const consumedReplaceSlices = new Set();
  const removeUnitIds = new Set();
  const shrinkUnitPatches = new Map();

  for (const blk of topBlocks) {
    let handled = false;

    for (const u of pluginUnits) {
      if (u.id === ignoreUnitId) continue;
      if (u.kind === 'replace_slice' && Array.isArray(u.slices)) {
        const hitIdx = u.slices.findIndex(sl => sl.to > sl.from && blk.from >= sl.from && blk.to <= sl.to);
        if (hitIdx >= 0) {
          const key = `${u.id}:${hitIdx}`;
          if (!consumedReplaceSlices.has(key)) {
            consumedReplaceSlices.add(key);
            const sl = u.slices[hitIdx];
            const baseArr = u.previewOriginal ? (sl.afterNodesJSON || []) : (sl.beforeNodesJSON || []);
            beforeNodesJSON.push(...baseArr.map(stripAiMarksFromNodeJSON));
            const remaining = (shrinkUnitPatches.get(u.id) || u.slices).filter((s, idx) => s !== sl && !(u.slices[idx] === sl));
            if (!remaining.length) removeUnitIds.add(u.id);
            else shrinkUnitPatches.set(u.id, remaining);
          }
          handled = true;
          break;
        }
      } else if (u.kind === 'format' && Array.isArray(u.blocks)) {
        const hitBlk = u.blocks.find(fb => fb.from === blk.from);
        if (hitBlk) {
          if (hitBlk.beforeNodeJSON) {
            beforeNodesJSON.push(stripAiMarksFromNodeJSON(hitBlk.beforeNodeJSON));
          } else {
            beforeNodesJSON.push(stripAiMarksFromNodeJSON(blk.node.toJSON()));
          }
          const remaining = u.blocks.filter(fb => fb !== hitBlk);
          if (!remaining.length) removeUnitIds.add(u.id);
          handled = true;
          break;
        }
      } else if (u.kind === 'object') {
        const matchesObj = Array.isArray(u.blocks)
          ? u.blocks.some(ob => ob.from === blk.from)
          : (u.from === blk.from);
        if (matchesObj) {
          removeUnitIds.add(u.id);
          handled = true;
          break;
        }
      }
    }

    if (handled) continue;
    if (isPurePendingInsertBlock(blk.node)) continue;
    beforeNodesJSON.push(stripAiMarksFromNodeJSON(blk.node.toJSON()));
  }

  // 同时捕获恰好锚定在 [sliceFrom, sliceTo] 边界内的纯删除点位（sl.from === sl.to）
  for (const u of pluginUnits) {
    if (u.id === ignoreUnitId || u.kind !== 'replace_slice' || !Array.isArray(u.slices)) continue;
    for (const sl of u.slices) {
      if (sl.from === sl.to && sl.from >= sliceFrom && sl.from <= sliceTo && sl.beforeNodesJSON?.length) {
        const key = `${u.id}:pt:${sl.from}`;
        if (!consumedReplaceSlices.has(key)) {
          consumedReplaceSlices.add(key);
          removeUnitIds.add(u.id);
        }
      }
    }
  }

  if (removeUnitIds.size || shrinkUnitPatches.size) {
    const cleanTr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', false);
    cleanTr.setMeta(aiDiffPluginKey, {
      pruneStageUnitIds: [...removeUnitIds],
      shrinkReplaceSlices: [...shrinkUnitPatches.entries()].map(([id, slices]) => ({ id, slices })),
    });
    editor.view.dispatch(cleanTr);
  }

  return {
    beforeNodesJSON,
    alignedFrom: topBlocks.length ? topBlocks[0].from : sliceFrom,
    alignedTo: topBlocks.length ? topBlocks.at(-1).to : sliceTo,
  };
}

/**
 * @brief 随 ProseMirror 事务坐标映射同步更新非文本与原地快照暂存单元（object / format / replace_slice）的位置。
 */
function mapStageUnits(units, tr) {
  if (!units.length || !tr.docChanged) return units;
  const maxPos = tr.doc.content.size;
  return units.map(unit => {
    if (unit.kind === 'replace_slice' && Array.isArray(unit.slices)) {
      const slices = unit.slices.map(sl => {
        if (sl.to > sl.from) {
          const from = Math.max(0, Math.min(tr.mapping.map(sl.from, 1), maxPos));
          const to = Math.max(from, Math.min(tr.mapping.map(sl.to, -1), maxPos));
          return { ...sl, from, to };
        }
        const pt = Math.max(0, Math.min(tr.mapping.map(sl.from, 1), maxPos));
        return { ...sl, from: pt, to: pt };
      });
      return { ...unit, slices, from: slices[0]?.from ?? 0, to: slices.at(-1)?.to ?? 0 };
    }
    if (unit.kind === 'object') {
      const from = Number.isInteger(unit.from) ? Math.max(0, Math.min(tr.mapping.map(unit.from, 1), maxPos)) : unit.from;
      const to = Number.isInteger(unit.to) ? Math.max(from, Math.min(tr.mapping.map(unit.to, -1), maxPos)) : unit.to;
      const blocks = Array.isArray(unit.blocks)
        ? unit.blocks.map(b => {
            const bf = Math.max(0, Math.min(tr.mapping.map(b.from, 1), maxPos));
            const bt = Math.max(bf, Math.min(tr.mapping.map(b.to, -1), maxPos));
            return { ...b, from: bf, to: bt };
          })
        : undefined;
      return { ...unit, from, to, ...(blocks ? { blocks } : {}) };
    }
    if ((unit.kind === 'format' || unit.kind === 'delete_block' || unit.kind === 'note') && Array.isArray(unit.blocks)) {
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
 * @brief 当用户通过 Ctrl+Z / 撤销按钮回退了尚未确认的 AI 修改事务时，自动清理其已被撤销回原样的暂存审阅单元，避免残留幽灵底纹。
 */
function pruneHistoryRevertedStageUnits(units, tr) {
  if (!units.length || !tr.docChanged || !tr.getMeta('history$')) return units;
  const doc = tr.doc;
  const maxSize = doc.content.size;
  return units.filter(unit => {
    if (unit.kind === 'replace_slice' && Array.isArray(unit.slices) && !unit.previewOriginal) {
      const allReverted = unit.slices.every(sl => {
        const beforeList = sl.beforeNodesJSON || [];
        if (sl.to <= sl.from) return beforeList.length === 0;
        if (!beforeList.length) return false;
        const liveNodes = [];
        const s = Math.max(0, Math.min(sl.from, maxSize));
        const e = Math.max(s, Math.min(sl.to, maxSize));
        doc.nodesBetween(s, e, (node, pos) => {
          if (pos >= s && pos + node.nodeSize <= e) {
            liveNodes.push(stripAiMarksFromNodeJSON(node.toJSON()));
            return false;
          }
          return true;
        });
        return liveNodes.length === beforeList.length && JSON.stringify(liveNodes) === JSON.stringify(beforeList);
      });
      if (allReverted) return false;
    }
    if (unit.kind === 'object') {
      if (Array.isArray(unit.blocks) && unit.blocks.length) {
        if (unit.blocks.every(b => b.to <= b.from)) return false;
      } else if (Number.isInteger(unit.from) && Number.isInteger(unit.to) && unit.to <= unit.from) {
        return false;
      }
    }
    if ((unit.kind === 'format' || unit.kind === 'delete_block') && Array.isArray(unit.blocks) && unit.blocks.length) {
      if (unit.blocks.every(b => b.to <= b.from)) return false;
      if (unit.kind === 'format' && !unit.previewOriginal) {
        const allFormatReverted = unit.blocks.every(b => {
          const pos = Math.max(0, Math.min(b.from, maxSize - 1));
          const node = maxSize > 0 ? doc.nodeAt(pos) : null;
          if (!node) return false;
          if (b.beforeNodeJSON) {
            return JSON.stringify(stripAiMarksFromNodeJSON(node.toJSON())) === JSON.stringify(b.beforeNodeJSON);
          }
          if (b.beforeTypeName && b.beforeAttrs) {
            return node.type.name === b.beforeTypeName && JSON.stringify(node.attrs) === JSON.stringify(b.beforeAttrs);
          }
          return false;
        });
        if (allFormatReverted) return false;
      }
    }
    return true;
  });
}

/**
 * @brief 计算顶层块的有效段前/段后间距（磅），与 editor.js blockMarginPoints 保持 1:1 一致，确保相邻块连续底纹在任意大段距（如论文封面 48pt~72pt 留白）下都严丝合缝无断层。
 */
function getEffectiveBlockMarginsPt(pmNode) {
  if (!pmNode) return { before: 0, after: 0 };
  const type = pmNode.type.name;
  if (type === 'paragraph' || type === 'heading') {
    const before = pmNode.attrs?.spaceBefore != null
      ? (Number(pmNode.attrs.spaceBefore) || 0)
      : (type === 'heading' ? 12 : 0);
    const after = pmNode.attrs?.spaceAfter != null
      ? (Number(pmNode.attrs.spaceAfter) || 0)
      : (type === 'heading' ? 5 : 8);
    return { before: Math.max(0, before), after: Math.max(0, after) };
  }
  if (type === 'bulletList' || type === 'orderedList') {
    return { before: 4, after: 6 };
  }
  return { before: 0, after: 0 };
}

/**
 * @brief 创建外置于 A4 右页边距空白区的轻量审阅胶囊 DOM（绝不遮挡正文任何一行文字）。
 */
function createBlockReviewWidget({ id, label, barTopPx = 0, isPointDelete = false, isSecondary = false, streaming = false, isActive = false, kind = 'content', canCompare = false, previewOriginal = false, options }) {
  const bar = document.createElement('div');
  bar.className = `ai-block-bar ai-block-kind-${kind}${isPointDelete ? ' is-point-delete' : ''}${isSecondary ? ' is-secondary' : ''}${streaming ? ' is-streaming' : ''}${isActive ? ' is-active' : ''}${previewOriginal ? ' is-comparing' : ''}`;
  bar.style.setProperty('--ai-bar-top', `${barTopPx}px`);
  bar.contentEditable = 'false';
  if (!isSecondary) bar.dataset.aiHunkPill = id;
  else bar.dataset.aiHunkSecondaryPill = id;

  const pill = document.createElement('div');
  pill.className = 'ai-block-bar-inner';
  pill.title = label || '待确认修改';

  if (streaming) {
    pill.innerHTML = '<span class="ai-stream-caret" aria-hidden="true"></span><span style="font-size:11px;font-weight:600">写入中…</span>';
    bar.append(pill);
    return bar;
  }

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
    compareBtn.title = previewOriginal ? '切回修改后的新效果' : `对比修改前原样（${label}）`;
    compareBtn.dataset.aiCompareHunk = id;
    compareBtn.innerHTML = previewOriginal ? '<span>⇄</span><span>新稿</span>' : '<span>⇄</span>';
    bind(compareBtn, options.onCompareHunk);
  }

  const rejectBtn = document.createElement('button');
  rejectBtn.type = 'button';
  rejectBtn.className = 'ai-hunk-btn ai-hunk-reject';
  rejectBtn.title = `拒绝并还原（${label}）`;
  rejectBtn.dataset.aiRejectHunk = id;
  rejectBtn.innerHTML = '<span>✕</span>';

  const acceptBtn = document.createElement('button');
  acceptBtn.type = 'button';
  acceptBtn.className = 'ai-hunk-btn ai-hunk-accept';
  acceptBtn.title = `接受确认（${label}）`;
  acceptBtn.dataset.aiAcceptHunk = id;
  acceptBtn.innerHTML = '<span>✓</span><span>接受</span>';

  bind(acceptBtn, options.onAcceptHunk);
  bind(rejectBtn, options.onRejectHunk);

  pill.addEventListener('mouseenter', () => options.onFocusHunk?.(id, false));
  if (compareBtn) pill.append(compareBtn, rejectBtn, acceptBtn);
  else pill.append(rejectBtn, acceptBtn);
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

  const pointDeleteClusters = [];

  /// 2. 映射 replace_slice / object / format stageUnits 到顶层块
  for (const unit of stageUnits) {
    if (unit.kind === 'replace_slice' && Array.isArray(unit.slices)) {
      let firstTagged = false;
      let matchedAnyBlock = false;
      for (const sl of unit.slices) {
        if (sl.to > sl.from) {
          const hits = topBlocks.filter(tb => tb.to > sl.from && tb.from < sl.to);
          for (const target of hits) {
            matchedAnyBlock = true;
            target.unitIds.add(unit.id);
            target.kinds.add('content');
            target.canCompare = true;
            if (unit.previewOriginal) target.previewOriginal = true;
            if (!firstTagged) {
              firstTagged = true;
              if (unit.summary) target.summaries.push(unit.summary);
              if (unit.beforeDesc) target.beforeDesc = unit.beforeDesc;
              if (unit.afterDesc) target.afterDesc = unit.afterDesc;
              target.added += unit.added || 0;
              target.removed += unit.removed || 0;
              if (unit.insertedText) target.insertedText += unit.insertedText;
              if (unit.deletedText) target.deletedText += unit.deletedText;
            }
          }
        }
      }
      if (!matchedAnyBlock) {
        const anchorPos = Math.max(0, Math.min(unit.slices[0]?.from ?? 0, doc.content.size));
        pointDeleteClusters.push({
          id: unit.id,
          unitIds: [unit.id],
          kind: 'delete_block',
          kinds: ['delete_block'],
          objectType: '',
          segments: [[]],
          blocks: [],
          blockCount: unit.slices.reduce((s, sl) => s + (sl.beforeNodesJSON?.length || 1), 0),
          from: anchorPos,
          to: anchorPos,
          summary: unit.summary || '已移除区块',
          streaming: false,
          canCompare: true,
          previewOriginal: Boolean(unit.previewOriginal),
          beforeDesc: unit.beforeDesc || '',
          afterDesc: unit.afterDesc || '已移除',
          added: 0,
          removed: unit.removed || 0,
          insertedText: '',
          deletedText: unit.deletedText || '',
          inlineRanges: [],
        });
      }
    } else if (unit.kind === 'object') {
      if (Array.isArray(unit.blocks) && unit.blocks.length) {
        let firstTagged = false;
        for (const b of unit.blocks) {
          const target = blockByFrom.get(b.from) || topBlocks.find(tb => b.from >= tb.from && b.from < tb.to);
          if (!target) continue;
          target.unitIds.add(unit.id);
          target.kinds.add('object');
          if (b.objectType || unit.objectType) target.objectTypes.add(b.objectType || unit.objectType);
          if (!firstTagged) {
            firstTagged = true;
            if (unit.summary) target.summaries.push(unit.summary);
          }
        }
      } else {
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
    } else if (unit.kind === 'note' && Array.isArray(unit.blocks)) {
      let firstTagged = false;
      for (const blk of unit.blocks) {
        const target = blockByFrom.get(blk.from) || topBlocks.find(b => blk.from >= b.from && blk.from < b.to);
        if (!target) continue;
        target.unitIds.add(unit.id);
        target.kinds.add('format');
        if (!firstTagged) {
          firstTagged = true;
          if (unit.summary) target.summaries.push(unit.summary);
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

  const mappedOrdered = ordered.map(c => {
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
  return [...mappedOrdered, ...pointDeleteClusters].sort((a, b) => a.from - b.from);
}

/**
 * @brief 为跨页拆分的待审阅块（跨页表格、跨页列表、跨页长段落）按每一页的正文区分别绘制独立圆角柔和底纹切片，
 *        彻底杜绝单块底纹越过页脚页码、灰色页间缝隙与下一页页眉。
 */
export function syncSplitAiDiffOverlay(editorView) {
  const proseDom = editorView?.dom;
  const sheet = proseDom?.closest?.('.page');
  if (!proseDom || !sheet) return;
  let overlay = sheet.querySelector(':scope > .ai-split-diff-overlay');
  const inPagedFlow = Boolean(sheet.closest('.canvas.page-flow'));
  if (!inPagedFlow) {
    overlay?.remove();
    return;
  }

  const splitBlocks = [...proseDom.querySelectorAll('.ai-diff-block')].filter(el =>
    el.querySelector('.word-table-page-gap, .word-cell-page-gap, .word-list-page-gap, .word-inline-page-spacer')
  );
  if (!splitBlocks.length) {
    overlay?.remove();
    return;
  }

  if (!overlay) {
    overlay = sheet.ownerDocument.createElement('div');
    overlay.className = 'ai-split-diff-overlay';
    overlay.setAttribute('aria-hidden', 'true');
    sheet.prepend(overlay);
  }

  const sheetRect = sheet.getBoundingClientRect();
  const scale = sheet.offsetWidth > 0 ? (sheetRect.width / sheet.offsetWidth) : 1;
  const overlayRect = overlay.getBoundingClientRect();
  const frag = sheet.ownerDocument.createDocumentFragment();

  for (const blockEl of splitBlocks) {
    const blockRect = blockEl.getBoundingClientRect();
    if (blockRect.height < 4 || blockRect.width < 4) continue;
    const bleedTop = parseFloat(blockEl.style.getPropertyValue('--ai-bleed-top')) || 4;
    const bleedBottom = parseFloat(blockEl.style.getPropertyValue('--ai-bleed-bottom')) || 4;
    const x = (blockRect.left - overlayRect.left) / scale - 10;
    const w = (blockRect.width / scale) + 20;
    const yStart = (blockRect.top - overlayRect.top) / scale - bleedTop;
    const yEnd = (blockRect.bottom - overlayRect.top) / scale + bleedBottom;

    const rawGaps = [];
    for (const gEl of blockEl.querySelectorAll('.word-table-page-gap, .word-cell-page-gap, .word-list-page-gap, .word-inline-page-spacer')) {
      const target = gEl.classList.contains('word-cell-page-gap')
        ? (gEl.querySelector('.word-cell-page-gap-mask') || gEl)
        : gEl;
      const r = target.getBoundingClientRect();
      if (r.height < 6) continue;
      const gTop = (r.top - overlayRect.top) / scale;
      const gBottom = (r.bottom - overlayRect.top) / scale;
      if (gBottom > gTop + 6) rawGaps.push([gTop, gBottom]);
    }
    if (!rawGaps.length) continue;

    rawGaps.sort((a, b) => a[0] - b[0]);
    const mergedGaps = [rawGaps[0]];
    for (let i = 1; i < rawGaps.length; i++) {
      const prev = mergedGaps.at(-1);
      if (rawGaps[i][0] <= prev[1] + 4) {
        prev[1] = Math.max(prev[1], rawGaps[i][1]);
      } else {
        mergedGaps.push(rawGaps[i]);
      }
    }

    const slices = [];
    let cursor = yStart;
    for (const [gTop, gBottom] of mergedGaps) {
      const cutStart = gBottom - gTop > 16 ? gTop + 4 : gTop;
      const cutEnd = gBottom - gTop > 16 ? gBottom - 4 : gBottom;
      if (cutStart - cursor >= 6) {
        slices.push([cursor, cutStart]);
      }
      cursor = Math.max(cursor, cutEnd);
    }
    if (yEnd - cursor >= 6) {
      slices.push([cursor, yEnd]);
    }

    const isOuterStart = blockEl.classList.contains('ai-diff-block-start') || blockEl.classList.contains('ai-diff-block-single');
    const isOuterEnd = blockEl.classList.contains('ai-diff-block-end') || blockEl.classList.contains('ai-diff-block-single');
    const stateMods = [
      blockEl.classList.contains('ai-diff-block-active') ? 'is-active' : '',
      blockEl.classList.contains('ai-diff-comparing-original') ? 'is-comparing' : '',
      blockEl.classList.contains('ai-diff-delete-block') ? 'is-delete' : '',
    ].filter(Boolean).join(' ');

    slices.forEach(([sTop, sBottom], idx) => {
      const roundTop = idx > 0 || isOuterStart;
      const roundBottom = idx < slices.length - 1 || isOuterEnd;
      const sliceEl = sheet.ownerDocument.createElement('div');
      sliceEl.className = `ai-split-diff-slice${stateMods ? ` ${stateMods}` : ''}`;
      sliceEl.style.left = `${Math.round(x * 10) / 10}px`;
      sliceEl.style.top = `${Math.round(sTop * 10) / 10}px`;
      sliceEl.style.width = `${Math.round(w * 10) / 10}px`;
      sliceEl.style.height = `${Math.round((sBottom - sTop) * 10) / 10}px`;
      sliceEl.style.borderRadius = `${roundTop ? '5px 5px' : '0 0'} ${roundBottom ? '5px 5px' : '0 0'}`;
      frag.append(sliceEl);
    });
  }

  if (!frag.childNodes.length) {
    overlay.remove();
  } else {
    overlay.replaceChildren(frag);
  }
}

/**
 * @brief Cursor 风格块级 Diff 装饰：
 *  - 连在一起的所有变动（标题、目录、章节、表格、图表、格式）自动聚为 1 个连续区域，仅在区域呈现轻量审阅胶囊（格式/表格改动附带「⇄ 对比原样」切换）。
 */
export const AiDiffDecorations = Extension.create({
  name: 'aiDiffDecorations',
  addOptions() {
    return {
      onAcceptHunk: null,
      onRejectHunk: null,
      onCompareHunk: null,
      onFocusHunk: null,
      pagePluginKey: null,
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
            let stageUnits = pruneHistoryRevertedStageUnits(mapStageUnits(value.stageUnits || [], tr), tr);
            const meta = tr.getMeta(aiDiffPluginKey);
            if (meta) {
              if (Object.hasOwn(meta, 'activeId')) activeId = meta.activeId || '';
              if (meta.clearStageUnits) stageUnits = [];
              if (Array.isArray(meta.pruneStageUnitIds) && meta.pruneStageUnitIds.length) {
                const drop = new Set(meta.pruneStageUnitIds);
                stageUnits = stageUnits.filter(u => !drop.has(u.id));
              }
              if (Array.isArray(meta.shrinkReplaceSlices) && meta.shrinkReplaceSlices.length) {
                const patchMap = new Map(meta.shrinkReplaceSlices.map(p => [p.id, p.slices]));
                stageUnits = stageUnits.map(u => (patchMap.has(u.id) ? { ...u, slices: patchMap.get(u.id) } : u));
              }
              if (meta.addStageUnit) {
                const incoming = meta.addStageUnit;
                const existing = stageUnits.find(u => u.id === incoming.id);
                if (existing && existing.kind === 'replace_slice' && incoming.kind === 'replace_slice') {
                  const mergedSlices = [...(existing.slices || [])];
                  for (const sl of (incoming.slices || [])) {
                    const overlapIdx = mergedSlices.findIndex(e => e.from === sl.from || (sl.to > sl.from && e.to > e.from && sl.from < e.to && sl.to > e.from));
                    if (overlapIdx >= 0) {
                      mergedSlices[overlapIdx] = {
                        ...mergedSlices[overlapIdx],
                        from: Math.min(mergedSlices[overlapIdx].from, sl.from),
                        to: sl.to,
                        afterNodesJSON: sl.afterNodesJSON,
                      };
                    } else {
                      mergedSlices.push(sl);
                    }
                  }
                  mergedSlices.sort((a, b) => a.from - b.from);
                  const mergedUnit = {
                    ...existing,
                    slices: mergedSlices,
                    from: mergedSlices[0]?.from ?? 0,
                    to: mergedSlices.at(-1)?.to ?? 0,
                    added: (existing.added || 0) + (incoming.added || 0),
                    removed: (existing.removed || 0) + (incoming.removed || 0),
                    insertedText: [existing.insertedText, incoming.insertedText].filter(Boolean).join(' ').slice(0, 240),
                    deletedText: [existing.deletedText, incoming.deletedText].filter(Boolean).join(' ').slice(0, 240),
                  };
                  stageUnits = stageUnits.map(u => (u.id === incoming.id ? mergedUnit : u));
                } else {
                  stageUnits = [...stageUnits.filter(u => u.id !== incoming.id), incoming];
                }
              }
              if (meta.updateStageUnit) {
                stageUnits = stageUnits.map(u => (u.id === meta.updateStageUnit.id ? { ...u, ...meta.updateStageUnit.patch } : u));
              }
              if (meta.removeStageUnitId) stageUnits = stageUnits.filter(u => u.id !== meta.removeStageUnitId);
            }
            return { activeId, stageUnits };
          },
        },
        view(editorView) {
          let rafId = 0;
          const schedule = () => {
            if (rafId) return;
            rafId = requestAnimationFrame(() => {
              rafId = 0;
              syncSplitAiDiffOverlay(editorView);
            });
          };
          window.addEventListener('word-pagination-updated', schedule);
          schedule();
          return {
            update() {
              schedule();
            },
            destroy() {
              if (rafId) cancelAnimationFrame(rafId);
              window.removeEventListener('word-pagination-updated', schedule);
              editorView?.dom?.closest?.('.page')?.querySelector(':scope > .ai-split-diff-overlay')?.remove();
            },
          };
        },
        props: {
          decorations(state) {
            const pluginState = aiDiffPluginKey.getState(state) || {};
            const activeId = pluginState.activeId || '';
            const softBreakFroms = options.pagePluginKey?.getState(state)?.blockBreakFroms || null;
            const clusters = collectContiguousAiClusters(state);
            if (!clusters.length) return DecorationSet.empty;

            const decorations = [];

            for (const cluster of clusters) {
              const isActive = Boolean(activeId && (cluster.id === activeId || cluster.unitIds.includes(activeId)));
              const segs = Array.isArray(cluster.segments) ? cluster.segments : [cluster.blocks];

              for (const seg of segs) {
                if (!seg.length) continue;
                // 在跨页分页边界（显式分页符、段前/段后分页属性及软分页 .page-spacer）处断开视觉底纹段，避免底纹跨过灰色的页间缝隙，而在同页内相邻块间无缝桥接段落间距
                const visualSubSegs = [];
                let curSub = [];
                for (let sIdx = 0; sIdx < seg.length; sIdx++) {
                  const item = seg[sIdx];
                  const pmNode = state.doc.nodeAt(item.from);
                  if (pmNode?.type.name === 'pageBreak') {
                    if (curSub.length) { visualSubSegs.push(curSub); curSub = []; }
                    continue;
                  }
                  const hasSoftBreakBefore = Boolean(softBreakFroms?.has(item.from));
                  // 首字下沉拆出的 0px 高首字浮动框由紧随其后的全宽正文段统一承载柔和底纹，避免在首字上方出现 1 字宽窄条
                  if (pmNode?.attrs?.wordDropCap && sIdx + 1 < seg.length) {
                    if (curSub.length && (pmNode?.attrs?.pageBreakBefore || hasSoftBreakBefore)) {
                      visualSubSegs.push(curSub);
                      curSub = [];
                    }
                    continue;
                  }
                  if (curSub.length && (pmNode?.attrs?.pageBreakBefore || hasSoftBreakBefore)) {
                    visualSubSegs.push(curSub);
                    curSub = [];
                  }
                  curSub.push({ ...item, pmNode });
                  if (pmNode?.attrs?.pageBreakAfter) {
                    visualSubSegs.push(curSub);
                    curSub = [];
                  }
                }
                if (curSub.length) visualSubSegs.push(curSub);

                for (const vSeg of visualSubSegs) {
                  const segLen = vSeg.length;
                  const segMargins = vSeg.map(b => getEffectiveBlockMarginsPt(b.pmNode));
                  vSeg.forEach((blk, idx) => {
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

                    // 精确取相邻两块折叠段间距的一半 (+2px 亚像素无缝闭合)，在任意大段距（如论文封面 72pt 留白）下均 100% 连续无白缝且绝不越界
                    const prevGapPx = idx === 0
                      ? 0
                      : Math.max(segMargins[idx - 1].after, segMargins[idx].before) * (96 / 72);
                    const nextGapPx = idx === segLen - 1
                      ? 0
                      : Math.max(segMargins[idx].after, segMargins[idx + 1].before) * (96 / 72);
                    const bleedTop = idx === 0 ? 4 : Math.ceil(prevGapPx / 2) + 2;
                    const bleedBottom = idx === segLen - 1 ? 4 : Math.ceil(nextGapPx / 2) + 2;

                    decorations.push(Decoration.node(blk.from, blk.to, {
                      class: classes.join(' '),
                      style: `--ai-bleed-top:${bleedTop}px;--ai-bleed-bottom:${bleedBottom}px`,
                    }));
                  });
                }
              }

              const dropCapFrameCount = (cluster.blocks || []).filter(b => state.doc.nodeAt(b.from)?.attrs?.wordDropCap).length;
              const effectiveBlockCount = Math.max(1, (cluster.blockCount || 1) - dropCapFrameCount);
              const metaText = cluster.previewOriginal
                ? `正在查看修改前原样 · ${cluster.summary}`
                : (effectiveBlockCount > 1 ? `${cluster.summary} · ${effectiveBlockCount} 块` : cluster.summary);

              const firstBlk = cluster.blocks?.[0] || null;
              if (!firstBlk) {
                const anchorPos = Math.max(0, Math.min(cluster.from, state.doc.content.size));
                decorations.push(Decoration.widget(
                  anchorPos,
                  () => createBlockReviewWidget({
                    id: cluster.id,
                    label: metaText,
                    barTopPx: -11,
                    isPointDelete: true,
                    streaming: cluster.streaming,
                    isActive,
                    kind: cluster.kind,
                    canCompare: cluster.canCompare,
                    previewOriginal: cluster.previewOriginal,
                    options,
                  }),
                  { side: 0, key: `ai-cluster-${cluster.id}-pt-${isActive ? 'a' : 'i'}-${cluster.previewOriginal ? 'o' : 'n'}` }
                ));
              } else {
                segs.forEach((seg, segIdx) => {
                  const segFirst = seg?.[0];
                  if (!segFirst) return;
                  const segPmNode = state.doc.nodeAt(segFirst.from);
                  const anchorPos = Math.max(0, Math.min(segFirst.from, state.doc.content.size));
                  const isAtPageStart = anchorPos === 0 || Boolean(softBreakFroms?.has(anchorPos));
                  const firstTopPt = (!isAtPageStart && segPmNode) ? getEffectiveBlockMarginsPt(segPmNode).before : 0;
                  const barTopPx = Math.max(-2, Math.round(firstTopPt * (96 / 72)) - 2);
                  decorations.push(Decoration.widget(
                    anchorPos,
                    () => createBlockReviewWidget({
                      id: cluster.id,
                      label: metaText,
                      barTopPx,
                      isPointDelete: false,
                      isSecondary: segIdx > 0,
                      streaming: cluster.streaming,
                      isActive,
                      kind: cluster.kind,
                      canCompare: cluster.canCompare,
                      previewOriginal: cluster.previewOriginal,
                      options,
                    }),
                    { side: 0, key: `ai-cluster-${cluster.id}-seg${segIdx}-${cluster.streaming ? 's' : 'r'}-${isActive ? 'a' : 'i'}-${cluster.previewOriginal ? 'o' : 'n'}-${cluster.blockCount}-${barTopPx}` }
                  ));
                });
              }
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
  const safeFrom = Math.max(0, Math.min(from, editor.state.doc.content.size));
  const safeTo = Math.max(safeFrom, Math.min(to, editor.state.doc.content.size));

  const docBefore = editor.state.doc;
  const originalText = docBefore.textBetween(safeFrom, safeTo, '\n', '\n');

  const hasBlockStyle = Boolean(
    style && typeof style === 'object' && (
      style.align !== undefined
      || style.firstLine !== undefined
      || style.lineHeight !== undefined
      || style.paragraphStyle !== undefined
      || style.shade !== undefined
      || style.headingLevel !== undefined
    )
  );

  const resolvedPre = docBefore.resolve(Math.min(safeFrom, docBefore.content.size));
  const parentPre = resolvedPre.depth >= 1 ? resolvedPre.node(1) : null;
  const isHeadingPre = parentPre?.type.name === 'heading'
    || (Number(style?.headingLevel) >= 1 && Number(style?.headingLevel) <= 6);

  /// 清理模型可能夹带的纯 Markdown 加粗/反引号符号及标题节点内的多余 # 前缀。
  let cleanNewText = String(newText || '').replace(/\*\*([^*]+)\*\*/g, '$1').replace(/`([^`]+)`/g, '$1');
  if (isHeadingPre) {
    cleanNewText = cleanNewText.replace(/^\s*#{1,6}\s+/, '');
  }
  if (originalText === cleanNewText && !hasBlockStyle) {
    return { hunkId, changed: false, added: 0, removed: 0 };
  }

  /// 捕获被修改区间所在顶层块的真实原始基线快照（原地干净替换，绝不在页面保留红色删除线残影占用版面！）
  const $s = docBefore.resolve(Math.min(safeFrom, docBefore.content.size));
  const $e = docBefore.resolve(Math.min(safeTo, docBefore.content.size));
  const blockStartPos = $s.depth >= 1 ? $s.before(1) : 0;
  const blockEndPos = $e.depth >= 1 ? $e.after(1) : docBefore.content.size;
  const { beforeNodesJSON } = extractBaselineBeforeSlice(editor, blockStartPos, blockEndPos, { ignoreUnitId: hunkId });

  /// 提取段落内首个有效文本节点的样式（含原有黑色 #111827），防止首位置为空或局部替换时丢失原有颜色回退为标题默认蓝色。
  const resolved = editor.state.doc.resolve(Math.min(safeFrom, editor.state.doc.content.size));
  const parentBlock = resolved.depth >= 1 ? resolved.node(1) : null;
  const isHeadingTarget = parentBlock?.type.name === 'heading'
    || (Number(style?.headingLevel) >= 1 && Number(style?.headingLevel) <= 6);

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

  if (hasBlockStyle) {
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
        let targetType = blkNode.type;
        const hLvl = Number(style.headingLevel);
        if (hLvl === 0 && editor.schema.nodes.paragraph) {
          targetType = editor.schema.nodes.paragraph;
          delete nextAttrs.level;
          nextAttrs.wordStyleId = 'Normal';
        } else if (hLvl >= 1 && hLvl <= 6 && editor.schema.nodes.heading) {
          targetType = editor.schema.nodes.heading;
          nextAttrs.level = hLvl;
          nextAttrs.wordStyleId = `Heading${hLvl}`;
        }
        const tr = editor.state.tr.setMeta('skipRevision', true).setNodeMarkup(blkPos, targetType, nextAttrs);
        if (tr.docChanged) editor.view.dispatch(tr);
      }
    }
  }

  const segments = computeDiffSegments(originalText, cleanNewText);
  const totalAdded = segments.filter(s => s.kind === 'insert').reduce((sum, s) => sum + s.text.length, 0);
  const totalRemoved = segments.filter(s => s.kind === 'delete').reduce((sum, s) => sum + s.text.length, 0);

  const hbType = editor.schema.nodes.hardBreak;
  const parts = hbType && cleanNewText.includes('\n') ? cleanNewText.split('\n') : [cleanNewText];
  const replacementInline = [];
  for (let pIdx = 0; pIdx < parts.length; pIdx++) {
    if (pIdx > 0 && hbType) replacementInline.push(hbType.create());
    if (parts[pIdx]) replacementInline.push(editor.schema.text(parts[pIdx], styledSampleMarks));
  }

  if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');
  const replaceTr = editor.state.tr.setMeta('skipRevision', true);
  if (replacementInline.length) {
    replaceTr.replaceWith(safeFrom, safeTo, replacementInline);
  } else if (safeTo > safeFrom) {
    replaceTr.delete(safeFrom, safeTo);
  }
  if (replaceTr.docChanged) editor.view.dispatch(replaceTr);

  // 计算替换后的顶层块精确范围，并注册原地快照审阅块（支持「⇄ 对比原样」、一键接受消隐底色与一键拒绝无损回滚）
  const afterDoc = editor.state.doc;
  const afterEndMapped = replaceTr.mapping.map(blockEndPos, -1);
  const afterStartPos = Math.max(0, Math.min(blockStartPos, afterDoc.content.size));
  const afterEndPos = Math.max(afterStartPos, Math.min(afterEndMapped, afterDoc.content.size));
  const afterNodesJSON = [];
  afterDoc.forEach((node, offset) => {
    const end = offset + node.nodeSize;
    if (end > afterStartPos && offset < afterEndPos) {
      afterNodesJSON.push(stripAiMarksFromNodeJSON(node.toJSON()));
    }
  });

  const stageTr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', false);
  stageTr.setMeta(aiDiffPluginKey, {
    addStageUnit: {
      id: hunkId,
      kind: 'replace_slice',
      from: afterStartPos,
      to: afterEndPos,
      slices: [{
        from: afterStartPos,
        to: afterEndPos,
        beforeNodesJSON,
        afterNodesJSON,
      }],
      summary,
      detail: '内容改写',
      beforeDesc: originalText.trim().slice(0, 80),
      afterDesc: cleanNewText.trim().slice(0, 80),
      added: totalAdded,
      removed: totalRemoved,
      insertedText: cleanNewText.trim().slice(0, 160),
      deletedText: originalText.trim().slice(0, 160),
      previewOriginal: false,
      createdAt: Date.now(),
    },
  });
  editor.view.dispatch(stageTr);
  if (finalize) setActiveAiHunk(editor, hunkId, true);
  onProgress?.({ hunkId, added: totalAdded, totalToAdd: totalAdded });

  return { hunkId, changed: true, added: totalAdded, removed: totalRemoved };
}

/**
 * @brief 将 wrapMode（inline/square/tight/through/topAndBottom/behind/inFront）与对齐转换为原生 Word wp:anchor 浮动配置。
 */
export function buildWordFloatingAttr(spec = {}) {
  const mode = String(spec.wrapMode || spec.wrap || 'inline').trim();
  if (!mode || mode === 'inline') return null;
  const hAlign = ['left', 'center', 'right', 'inside', 'outside'].includes(spec.floatAlign || spec.align)
    ? (spec.floatAlign || spec.align)
    : 'right';
  const hRel = ['character', 'column', 'margin', 'page', 'leftMargin', 'rightMargin'].includes(spec.horizontalRelative)
    ? spec.horizontalRelative
    : 'column';
  const vRel = ['paragraph', 'line', 'margin', 'page', 'topMargin', 'bottomMargin'].includes(spec.verticalRelative)
    ? spec.verticalRelative
    : 'paragraph';
  const horizontal = Number.isFinite(Number(spec.offsetX))
    ? { relative: hRel, offset: Number(spec.offsetX) }
    : { relative: hRel, align: hAlign };
  const vertical = Number.isFinite(Number(spec.offsetY))
    ? { relative: vRel, offset: Number(spec.offsetY) }
    : (['top', 'center', 'bottom'].includes(spec.verticalPosition)
        ? { relative: vRel, align: spec.verticalPosition }
        : { relative: vRel, offset: 4 });
  const isNoneWrap = mode === 'behind' || mode === 'inFront' || mode === 'none';
  return objectFloating({
    horizontal,
    vertical,
    wrap: isNoneWrap ? 'none' : mode,
    wrapSide: ['bothSides', 'left', 'right', 'largest'].includes(spec.wrapSide) ? spec.wrapSide : 'bothSides',
    behindDoc: mode === 'behind',
    distance: { top: 6, right: 12, bottom: 6, left: 12, ...(spec.wrapDistance || {}) },
    relativeHeight: mode === 'behind' ? 251657216 : 251659264,
    allowOverlap: spec.allowOverlap !== false,
    layoutInCell: true,
  });
}

/**
 * @brief 解析首字下沉参数（支持 "none"、"drop"、"margin"、"drop:3"、"margin:3:4" 或 { mode, lines, hSpace }）。
 */
export function parseWordDropCapSpec(rawVal) {
  if (!rawVal || rawVal === 'none' || rawVal === 'false' || rawVal === false) return null;
  if (typeof rawVal === 'object') {
    if (!rawVal.mode || rawVal.mode === 'none') return null;
    return {
      mode: rawVal.mode === 'margin' ? 'margin' : 'drop',
      lines: Math.max(1, Math.min(10, Math.round(Number(rawVal.lines) || 3))),
      hSpace: Math.max(0, Math.min(72, Number(rawVal.hSpace) || 4)),
    };
  }
  const parts = String(rawVal).trim().split(/[:：]/);
  const modeStr = parts[0]?.toLowerCase();
  if (!modeStr || modeStr === 'none' || modeStr === 'false') return null;
  return {
    mode: modeStr === 'margin' ? 'margin' : 'drop',
    lines: Math.max(1, Math.min(10, Math.round(Number(parts[1]) || 3))),
    hSpace: Math.max(0, Math.min(72, parts[2] !== undefined && Number.isFinite(Number(parts[2])) ? Number(parts[2]) : 4)),
  };
}

/**
 * @brief 按原生 OOXML / Microsoft Word 标准，将带 wordDropCap 的多字符段落拆分为「单字浮动首字框段落 + 剩余正文段落」双段组合，
 *        确保多页流式画布（height:0 浮动绕排）与 Microsoft Word 打开 .docx 时均呈现真正的首字下沉效果。
 */
export function splitParagraphNodeForDropCap(schema, pmNode) {
  const dc = pmNode?.attrs?.wordDropCap;
  if (!dc || pmNode.type.name !== 'paragraph') return pmNode ? [pmNode] : [];
  const fullChars = [...pmNode.textContent.trimStart()];
  if (fullChars.length < 2) return [pmNode];

  let stripped = false;
  let leadChar = '';
  let leadMarks = [];
  const restChildren = [];
  pmNode.forEach(ch => {
    if (!stripped && ch.isText && ch.text.trim()) {
      const trimmedLead = ch.text.replace(/^\s+/, '');
      const glyphs = [...trimmedLead];
      leadChar = glyphs[0];
      leadMarks = ch.marks;
      stripped = true;
      const remain = glyphs.slice(1).join('');
      if (remain) restChildren.push(schema.text(remain, ch.marks));
    } else if (stripped || !ch.isText || ch.text.trim()) {
      restChildren.push(ch);
    }
  });
  if (!leadChar) return [pmNode];

  const basePt = parseFloat(leadMarks.find(m => m.type.name === 'textStyle')?.attrs?.fontSize) || 12;
  const dropPt = Math.round(basePt * (Number(dc.lines) || 3) * 1.05 * 2) / 2;
  const dropMarks = buildRunMarks(schema, { fontSize: `${dropPt}pt`, bold: true }, leadMarks);
  const frameNode = schema.nodes.paragraph.create(
    { wordDropCap: dc, spaceBefore: 0, spaceAfter: 0, firstLine: null },
    [schema.text(leadChar, dropMarks)],
  );
  const restNode = schema.nodes.paragraph.create(
    { ...pmNode.attrs, wordDropCap: null, firstLine: null },
    restChildren,
  );
  return [frameNode, restNode];
}

export function expandWordBlockNodes(schema, block, insertMark) {
  const single = buildWordBlockNode(schema, block, insertMark);
  if (!single) return [];
  return splitParagraphNodeForDropCap(schema, single);
}

/**
 * @brief 解析段落边框配置（支持 "true"、"#dc2626"、"double:#dc2626"、"thick:#dc2626" 或 { style, width, color, space }）。
 */
export function parseWordParagraphBorderSpec(rawVal, defaultHex = 'd1d5db', defaultWidthPt = 0.75, defaultSpace = 6) {
  if (rawVal === false || rawVal === 'false' || rawVal === 'none' || rawVal === '') return null;
  if (rawVal && typeof rawVal === 'object') {
    const rawStyle = String(rawVal.style || 'single').trim();
    const style = ['single', 'double', 'thick', 'dotted', 'dashed', 'dotDash', 'wave'].includes(rawStyle)
      ? (rawStyle === 'dashed' ? 'dash' : rawStyle)
      : 'single';
    const widthPt = Number.isFinite(Number(rawVal.width)) ? Math.max(0.25, Math.min(12, Number(rawVal.width))) : defaultWidthPt;
    const hexMatch = String(rawVal.color || '').trim().match(/^#?([0-9a-f]{6})$/i);
    const color = hexMatch ? hexMatch[1].toLowerCase() : defaultHex;
    const space = Number.isFinite(Number(rawVal.space)) ? Math.max(0, Math.min(31, Math.round(Number(rawVal.space)))) : defaultSpace;
    return { style, size: Math.max(2, Math.round(widthPt * 8)), space, color };
  }
  const str = String(rawVal ?? '').trim();
  const prefixed = str.match(/^(single|double|thick|dotted|dashed|dash|wave)\s*[:：]\s*#?([0-9a-f]{6})?(?:\s*[:：]\s*(\d+(?:\.\d+)?))?$/i);
  if (prefixed) {
    const rawS = prefixed[1].toLowerCase();
    const style = rawS === 'dashed' ? 'dash' : rawS;
    const color = (prefixed[2] || defaultHex).toLowerCase();
    const widthPt = prefixed[3] ? Math.max(0.25, Math.min(12, Number(prefixed[3]))) : (style === 'thick' ? 2.25 : style === 'double' ? 1.5 : defaultWidthPt);
    return { style, size: Math.max(2, Math.round(widthPt * 8)), space: defaultSpace, color };
  }
  const hexOnly = str.match(/^#?([0-9a-f]{6})$/i);
  const color = hexOnly ? hexOnly[1].toLowerCase() : defaultHex;
  return { style: 'single', size: Math.max(2, Math.round(defaultWidthPt * 8)), space: defaultSpace, color };
}

/**
 * @brief 根据 run 样式配置生成 TipTap 原生字符标记数组（加粗、斜体、线型下划线、字间距、字符缩放、字符边框、文字效果、双行合一、字体、字号、颜色、高亮）。
 */
export function buildRunMarks(schema, spec = {}, baseMarks = []) {
  let marks = [...baseMarks];
  const add = mark => { if (mark) marks = mark.addToSet(marks); };
  if (spec.bold && schema.marks.bold) add(schema.marks.bold.create());
  if (spec.italic && schema.marks.italic) add(schema.marks.italic.create());
  if (spec.strike && schema.marks.strike) add(schema.marks.strike.create());
  const wantUnderline = (spec.underline && spec.underline !== 'none' && spec.underline !== 'false')
    || (spec.underlineStyle && spec.underlineStyle !== 'none');
  if (wantUnderline && (schema.marks.wordUnderline || schema.marks.underline)) {
    const u = schema.marks.wordUnderline || schema.marks.underline;
    const uStyle = wordUnderlineStyle(
      typeof spec.underlineStyle === 'string'
        ? spec.underlineStyle
        : (typeof spec.underline === 'string' && spec.underline !== 'true' ? spec.underline : 'single'),
    );
    const uColor = wordUnderlineColor(spec.underlineColor);
    add(u.create({ style: uStyle, ...(uColor ? { color: uColor } : {}) }));
  }
  if (spec.superscript && schema.marks.superscript) add(schema.marks.superscript.create());
  if (spec.subscript && schema.marks.subscript) add(schema.marks.subscript.create());
  if (spec.characterBorder && schema.marks.characterBorder) {
    add(schema.marks.characterBorder.create());
  }
  if (spec.textEffect && typeof spec.textEffect === 'object' && schema.marks.wordTextEffect) {
    const normalizedEff = wordTextEffect(spec.textEffect);
    if (normalizedEff) add(schema.marks.wordTextEffect.create({ effect: normalizedEff }));
  }
  if (spec.highlight && spec.highlight !== 'false' && spec.highlight !== 'none' && schema.marks.highlight) {
    add(schema.marks.highlight.create({ color: typeof spec.highlight === 'string' && spec.highlight !== 'true' ? spec.highlight : '#fff3bf' }));
  }
  const rawHref = spec.href !== undefined ? spec.href : spec.link;
  if ((rawHref === false || rawHref === 'false' || rawHref === 'none') && schema.marks.link) {
    marks = marks.filter(m => m.type.name !== 'link');
  } else if (typeof rawHref === 'string' && /^(https?:\/\/|mailto:|tel:|#)/i.test(rawHref.trim()) && schema.marks.link) {
    add(schema.marks.link.create({ href: rawHref.trim() }));
  }
  /// 继承 baseMarks 中已有的 textStyle 属性（尤其是原有的黑色 color: #111827），防止仅改字号/字体时覆盖丢失颜色而回退为标题默认蓝色！
  const existingTs = marks.find(m => m.type.name === 'textStyle')?.attrs || {};
  const tsAttrs = { ...existingTs };
  if (spec.fontFamily) tsAttrs.fontFamily = spec.fontFamily;
  if (spec.fontSize) tsAttrs.fontSize = /^\d+(\.\d+)?$/.test(String(spec.fontSize)) ? `${spec.fontSize}pt` : String(spec.fontSize);
  if (spec.color && /^#[0-9a-f]{3,8}$/i.test(String(spec.color))) tsAttrs.color = spec.color;
  if (spec.backgroundColor && /^#[0-9a-f]{3,8}$/i.test(String(spec.backgroundColor))) tsAttrs.backgroundColor = spec.backgroundColor;
  if (spec.letterSpacing !== undefined) {
    tsAttrs.letterSpacing = (spec.letterSpacing === null || spec.letterSpacing === 0) ? null : Number(spec.letterSpacing);
  }
  if (spec.textScale !== undefined) {
    const sc = Number(spec.textScale);
    tsAttrs.textScale = (spec.textScale === null || sc === 100) ? null : (Number.isFinite(sc) && sc >= 1 && sc <= 600 ? sc : null);
  }
  if (spec.textPosition !== undefined) {
    const tp = Number(spec.textPosition);
    tsAttrs.textPosition = (spec.textPosition === null || tp === 0) ? null : (Number.isFinite(tp) ? tp : null);
  }
  if (spec.eastAsianCombine) {
    tsAttrs.eastAsianCombine = typeof spec.eastAsianCombine === 'object'
      ? spec.eastAsianCombine
      : {
          brackets: ['round', 'square', 'angle', 'curly'].includes(spec.eastAsianCombine) ? spec.eastAsianCombine : 'none',
          count: Math.max(2, String(spec.text || '').length),
        };
  }
  if (spec.eastAsianVertical) {
    tsAttrs.eastAsianVertical = { fit: true };
  }
  for (const key of Object.keys(tsAttrs)) {
    if (tsAttrs[key] == null || tsAttrs[key] === '' || Number.isNaN(tsAttrs[key])) delete tsAttrs[key];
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
  const inheritedStyle = {
    ...defaultStyle,
    ...(block.letterSpacing !== undefined ? { letterSpacing: block.letterSpacing } : {}),
    ...(block.textScale !== undefined ? { textScale: block.textScale } : {}),
    ...(block.underlineStyle ? { underlineStyle: block.underlineStyle } : {}),
    ...(block.underlineColor ? { underlineColor: block.underlineColor } : {}),
    ...(block.underline ? { underline: block.underline } : {}),
    ...(block.characterBorder ? { characterBorder: true } : {}),
    ...(block.textEffect ? { textEffect: block.textEffect } : {}),
  };
  if (Array.isArray(block.runs) && block.runs.length) {
    const out = [];
    for (const r of block.runs) {
      if (!r) continue;
      if (r.equation) {
        out.push({ ...inheritedStyle, ...r, equation: String(r.equation).trim(), text: '' });
        continue;
      }
      if (r.field) {
        out.push({ ...inheritedStyle, ...r, field: String(r.field).trim(), text: '' });
        continue;
      }
      if (r.control || r.checkbox !== undefined) {
        const ctrlSpec = r.control && typeof r.control === 'object'
          ? r.control
          : { kind: 'checkbox', checked: Boolean(r.checkbox), text: String(r.text || '') };
        out.push({ ...inheritedStyle, ...r, control: ctrlSpec, text: '' });
        continue;
      }
      if (r.bookmark) {
        out.push({ bookmark: String(r.bookmark).trim(), text: '' });
        continue;
      }
      if (!r.text) continue;
      const parsed = parseInlineRuns(r.text);
      for (const p of parsed) {
        out.push({ ...inheritedStyle, ...r, ...p, bold: Boolean(inheritedStyle.bold || r.bold || p.bold), italic: Boolean(inheritedStyle.italic || r.italic || p.italic) });
      }
    }
    return out;
  }
  const out = [];
  if (block.bookmark) {
    out.push({ bookmark: String(block.bookmark).trim(), text: '' });
  }
  if (block.boldPrefix) {
    out.push({ ...inheritedStyle, text: String(block.boldPrefix), bold: true });
  }
  const text = String(block.text ?? '').trim();
  if (text) {
    for (const p of parseInlineRuns(text)) {
      out.push({ ...inheritedStyle, ...p, bold: Boolean(inheritedStyle.bold || p.bold), italic: Boolean(inheritedStyle.italic || p.italic) });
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
 * @brief 计算表格内简单 Word 域公式（如 =SUM(ABOVE), =AVERAGE(ABOVE), =SUM(LEFT), =COUNT(ABOVE), =MAX(ABOVE), =MIN(ABOVE)）的初始值。
 */
export function evaluateSimpleWordTableFormula(formulaStr, numericGrid, rIdx, cIdx) {
  const clean = String(formulaStr || '').trim().replace(/^=\s*/, '');
  const m = clean.match(/^(SUM|AVERAGE|COUNT|MAX|MIN|PRODUCT)\s*\(\s*(ABOVE|BELOW|LEFT|RIGHT)\s*\)$/i);
  if (!m) return '0';
  const fn = m[1].toUpperCase();
  const dir = m[2].toUpperCase();
  const nums = [];
  const pushCell = val => {
    const cleaned = String(val ?? '').replace(/[,¥$€£%\s]/g, '');
    if (cleaned !== '' && Number.isFinite(Number(cleaned))) nums.push(Number(cleaned));
  };
  if (dir === 'ABOVE') {
    for (let r = 0; r < rIdx; r++) pushCell(numericGrid[r]?.[cIdx]);
  } else if (dir === 'BELOW') {
    for (let r = rIdx + 1; r < numericGrid.length; r++) pushCell(numericGrid[r]?.[cIdx]);
  } else if (dir === 'LEFT') {
    for (let c = 0; c < cIdx; c++) pushCell(numericGrid[rIdx]?.[c]);
  } else if (dir === 'RIGHT') {
    const rowLen = numericGrid[rIdx]?.length || 0;
    for (let c = cIdx + 1; c < rowLen; c++) pushCell(numericGrid[rIdx]?.[c]);
  }
  if (!nums.length) return '0';
  let result = 0;
  if (fn === 'SUM') result = nums.reduce((a, b) => a + b, 0);
  else if (fn === 'AVERAGE') result = nums.reduce((a, b) => a + b, 0) / nums.length;
  else if (fn === 'COUNT') result = nums.length;
  else if (fn === 'MAX') result = Math.max(...nums);
  else if (fn === 'MIN') result = Math.min(...nums);
  else if (fn === 'PRODUCT') result = nums.reduce((a, b) => a * b, 1);
  return Number.isInteger(result) ? String(result) : result.toFixed(2).replace(/\.?0+$/, '');
}

function defaultWordFieldPreview(instruction, explicitValue) {
  if (explicitValue !== undefined && explicitValue !== null && String(explicitValue) !== '') {
    return String(explicitValue);
  }
  const trimmed = String(instruction || '').trim();
  const head = trimmed.replace(/^=/, '=').split(/\s+/)[0].toUpperCase();
  if (head === 'PAGE' || head === 'NUMPAGES' || head === 'SECTIONPAGES' || head === 'SEQ') return '1';
  if (head === 'DATE') return new Date().toLocaleDateString('zh-CN');
  if (head === 'TIME') return new Date().toLocaleTimeString('zh-CN', { hour: '2-digit', minute: '2-digit' });
  if (head === 'STYLEREF') return '章节标题';
  if (head.startsWith('=')) return '0';
  return `«${head || 'FIELD'}»`;
}

/**
 * @brief 将单个 WordBlock 构建为完整的原生 TipTap/ProseMirror 节点（支持原生 Word 样式、比例列宽、对齐、单元格内边距与行高等）。
 */
export function buildWordBlockNode(schema, block, insertMark) {
  const makeInlineNodes = (runs, defaultStyle = {}) => {
    const nodes = [];
    const hbType = schema.nodes.hardBreak;
    const eqType = schema.nodes.wordEquation;
    const fieldType = schema.nodes.wordField;
    const ctrlType = schema.nodes.wordContentControl;
    const bmType = schema.nodes.bookmark;
    for (const run of runs) {
      if (run.bookmark && bmType) {
        const bmName = String(run.bookmark).replace(/[^A-Za-z0-9_\u4e00-\u9fa5]/g, '_').slice(0, 40);
        if (bmName) {
          nodes.push(bmType.create({ name: bmName, edge: 'point' }));
        }
        continue;
      }
      if (run.field && fieldType) {
        const instr = String(run.field).trim();
        if (instr) {
          const base = buildRunMarks(schema, { ...defaultStyle, ...run });
          const fMarks = (insertMark ? insertMark.addToSet(base) : base)
            .filter(m => !fieldType.allowsMarkType || fieldType.allowsMarkType(m.type));
          nodes.push(fieldType.create({
            instruction: ` ${instr} `,
            value: defaultWordFieldPreview(instr, run.value),
          }, null, fMarks));
          continue;
        }
      }
      if (run.control && ctrlType) {
        const rawCtrl = run.control;
        const normalizedItems = Array.isArray(rawCtrl.items)
          ? rawCtrl.items.map(it => (typeof it === 'string' ? { label: it, value: it } : it))
          : [];
        const ctrl = normalizeContentControl({
          kind: rawCtrl.kind || 'text',
          text: rawCtrl.text ?? (rawCtrl.kind === 'dropDownList' && normalizedItems[0] ? normalizedItems[0].label : ''),
          name: rawCtrl.name || rawCtrl.title || '',
          tag: rawCtrl.tag || '',
          items: normalizedItems,
          checked: Boolean(rawCtrl.checked),
          locked: Boolean(rawCtrl.locked),
        });
        if (ctrl) {
          const base = buildRunMarks(schema, { ...defaultStyle, ...run });
          const cMarks = (insertMark ? insertMark.addToSet(base) : base)
            .filter(m => !ctrlType.allowsMarkType || ctrlType.allowsMarkType(m.type));
          nodes.push(ctrlType.create({ control: ctrl }, null, cMarks));
          continue;
        }
      }
      if (run.equation && eqType) {
        const expr = String(run.equation).trim();
        if (!expr) continue;
        try {
          const xml = createOfficeMath(expr, Boolean(run.display));
          const eqMarks = insertMark && eqType.allowsMarkType?.(insertMark.type) ? [insertMark] : [];
          nodes.push(eqType.create({ xml, linear: expr, display: Boolean(run.display) }, null, eqMarks));
          continue;
        } catch {
          run.text = expr;
          run.italic = true;
        }
      }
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
    if (block.align === 'distributed') {
      attrs.textAlign = 'justify';
      attrs.wordDistributed = true;
    } else if (['left', 'center', 'right', 'justify'].includes(block.align)) {
      attrs.textAlign = block.align;
    }
    const parsedDc = parseWordDropCapSpec(block.dropCap);
    if (parsedDc) {
      attrs.wordDropCap = parsedDc;
    }
    if (Number.isFinite(Number(block.firstLine)) && Number(block.firstLine) !== 0) attrs.firstLine = Number(block.firstLine);
    if (Number.isFinite(Number(block.hanging)) && Number(block.hanging) > 0) {
      attrs.firstLine = -Math.abs(Number(block.hanging));
      if (!Number.isFinite(Number(block.indentLeft))) attrs.indentLeft = Math.abs(Number(block.hanging));
    }
    if (Number.isFinite(Number(block.indentLeft))) attrs.indentLeft = Number(block.indentLeft);
    if (Number.isFinite(Number(block.indentRight))) attrs.indentRight = Number(block.indentRight);
    if (Number.isFinite(Number(block.lineHeight)) && Number(block.lineHeight) >= 0.5) attrs.lineHeight = Number(block.lineHeight);
    if (Number.isFinite(Number(block.lineSpacingPoints)) && Number(block.lineSpacingPoints) > 0) {
      attrs.lineSpacingPoints = Number(block.lineSpacingPoints);
      attrs.lineSpacingRule = block.lineSpacingRule === 'atLeast' ? 'atLeast' : 'exact';
    }
    if (Number.isFinite(Number(block.spaceBefore))) attrs.spaceBefore = Number(block.spaceBefore);
    if (Number.isFinite(Number(block.spaceAfter))) attrs.spaceAfter = Number(block.spaceAfter);
    if (block.fontSize) {
      const fPt = parseFloat(block.fontSize);
      if (Number.isFinite(fPt) && fPt >= 4 && fPt <= 300) attrs.wordParagraphFontSize = fPt;
    }
    if (block.shade || block.shading) attrs.shade = block.shade || block.shading;
    if (block.paragraphBorders) {
      attrs.paragraphBorders = block.paragraphBorders;
    } else if (
      block.borderBottom !== undefined
      || block.borderTop !== undefined
      || block.borderLeft !== undefined
      || block.borderRight !== undefined
      || block.borderBox !== undefined
    ) {
      const bObj = {};
      if (block.borderBox !== undefined) {
        const edge = parseWordParagraphBorderSpec(block.borderBox, 'cbd5e1', 0.75, 6);
        if (edge) {
          bObj.top = edge;
          bObj.right = { ...edge, space: 8 };
          bObj.bottom = edge;
          bObj.left = { ...edge, space: 8 };
        }
      }
      if (block.borderTop !== undefined) {
        const edge = parseWordParagraphBorderSpec(block.borderTop, 'd1d5db', 0.75, 6);
        if (edge) bObj.top = edge;
      }
      if (block.borderRight !== undefined) {
        const edge = parseWordParagraphBorderSpec(block.borderRight, 'd1d5db', 0.75, 8);
        if (edge) bObj.right = edge;
      }
      if (block.borderBottom !== undefined) {
        const edge = parseWordParagraphBorderSpec(block.borderBottom, 'd1d5db', 0.75, 6);
        if (edge) bObj.bottom = edge;
      }
      if (block.borderLeft !== undefined) {
        const edge = parseWordParagraphBorderSpec(block.borderLeft, '4b5563', 2.25, 8);
        if (edge) bObj.left = edge;
      }
      if (Object.keys(bObj).length) attrs.paragraphBorders = bObj;
    }
    if (block.wordStyleId) attrs.wordStyleId = block.wordStyleId;
    if (block.paragraphStyle) attrs.paragraphStyle = block.paragraphStyle;
    if (block.keepNext) attrs.keepNext = true;
    if (block.keepLines) attrs.keepLines = true;
    if (typeof block.widowControl === 'boolean') attrs.widowControl = block.widowControl;
    if (block.pageBreakBefore) attrs.pageBreakBefore = true;
    if (block.pageBreakAfter) attrs.pageBreakAfter = true;
    return attrs;
  };

  if (block.type === 'pageBreak' && schema.nodes.pageBreak) {
    const kind = ['page', 'column', 'section', 'continuousSection'].includes(block.kind) ? block.kind : 'page';
    return schema.nodes.pageBreak.create({ kind });
  }

  if (block.type === 'equation' && schema.nodes.wordEquation) {
    const expr = String(block.expression || block.equation || block.latex || block.formula || block.text || '').trim();
    if (!expr) return null;
    const inlineRuns = [{ equation: expr, display: block.display !== false }];
    if (block.number) {
      inlineRuns.push({ text: `    ${String(block.number).trim()}`, color: '#374151' });
    }
    const content = makeInlineNodes(inlineRuns);
    return schema.nodes.paragraph.create(paraAttrs({
      textAlign: block.align || 'center',
      spaceBefore: 6,
      spaceAfter: 6,
    }), content);
  }

  if (block.type === 'title') {
    const style = { bold: true, fontFamily: block.fontFamily || '黑体', fontSize: block.fontSize || '22pt', color: block.color || '#111827' };
    const content = makeInlineNodes(normalizeBlockRuns(block, style));
    return schema.nodes.paragraph.create(paraAttrs({
      paragraphStyle: 'title',
      wordStyleId: 'Title',
      wordParagraphFontSize: parseFloat(style.fontSize) || 22,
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
      wordParagraphFontSize: parseFloat(style.fontSize) || 11,
      textAlign: block.align || 'center',
      spaceAfter: 12,
    }), content);
  }

  if (block.type === 'heading' && schema.nodes.heading) {
    const level = Math.min(6, Math.max(1, Number(block.level) || 1));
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

  if (block.type === 'textbox' && schema.nodes.wordTextBox) {
    const rawText = String(block.text || '').trim();
    const lines = rawText ? rawText.split(/\r?\n/) : [];
    const innerParagraphs = Array.isArray(block.blocks) && block.blocks.length
      ? block.blocks.map(sub => buildWordBlockNode(schema, sub, null)).filter(Boolean).map(n => n.toJSON())
      : lines.map(line => {
          const pRuns = normalizeBlockRuns({ text: line }, {
            ...(block.bold ? { bold: true } : {}),
            ...(block.italic ? { italic: true } : {}),
            ...(block.fontFamily ? { fontFamily: block.fontFamily } : {}),
            fontSize: block.fontSize || '10.5pt',
            color: block.color || '#1f2937',
          });
          return schema.nodes.paragraph.create(
            { textAlign: ['left', 'center', 'right', 'justify'].includes(block.textAlign) ? block.textAlign : 'left', lineHeight: 1.4, spaceBefore: 0, spaceAfter: 2 },
            makeInlineNodes(pRuns),
          ).toJSON();
        });
    const plainJoined = Array.isArray(block.blocks) && block.blocks.length
      ? block.blocks.map(b => String(b.text || '').trim()).filter(Boolean).join('\n')
      : lines.join('\n');
    const floating = buildWordFloatingAttr(block);
    const tbWidth = Math.max(48, Math.min(560, Math.round(Number(block.width) || 240)));
    const tbHeight = Math.max(28, Math.min(720, Math.round(Number(block.height) || Math.max(64, (plainJoined.split('\n').length || 1) * 24 + 24))));
    const tbNode = schema.nodes.wordTextBox.create({
      objectId: block.objectId || crypto.randomUUID(),
      objectName: block.title || block.objectName || '文本框',
      alt: block.alt || block.title || '文本框',
      text: plainJoined,
      wordBaselineText: plainJoined,
      wordContent: innerParagraphs.length ? innerParagraphs : null,
      width: tbWidth,
      height: tbHeight,
      shapeType: ['rect', 'roundRect', 'ellipse', 'diamond', 'parallelogram', 'chevron'].includes(block.shapeType) ? block.shapeType : 'rect',
      fill: block.fill !== undefined ? block.fill : '#f8fafc',
      borderColor: block.borderColor !== undefined ? block.borderColor : '#cbd5e1',
      borderWidth: Number.isFinite(Number(block.borderWidth)) ? Math.max(0, Math.min(12, Number(block.borderWidth))) : 1,
      borderStyle: ['solid', 'dashed', 'dotted'].includes(block.borderStyle) ? block.borderStyle : 'solid',
      verticalAlign: ['top', 'center', 'bottom'].includes(block.verticalAlign) ? block.verticalAlign : 'center',
      padding: { top: 8, right: 12, bottom: 8, left: 12 },
      ...(floating ? { floating } : {}),
    });
    const wrapperAlign = floating ? 'left' : (['left', 'center', 'right'].includes(block.align) ? block.align : 'center');
    return schema.nodes.paragraph.create(paraAttrs({ textAlign: wrapperAlign, spaceBefore: 4, spaceAfter: 6 }), [tbNode]);
  }

  if ((block.type === 'bulletList' || block.type === 'orderedList') && schema.nodes[block.type] && schema.nodes.listItem) {
    const buildListRecursive = (listType, rawItems, numStyle, bulStyle, multiStyle) => {
      const items = (Array.isArray(rawItems) ? rawItems : [])
        .map(item => (typeof item === 'string' ? { text: item } : item))
        .filter(item => item && (item.text || item.boldPrefix || item.runs?.length || item.children?.length));
      if (!items.length) return null;
      const listItems = items.map(item => {
        const content = makeInlineNodes(normalizeBlockRuns(item));
        const p = schema.nodes.paragraph.create({ lineHeight: block.lineHeight || 1.5, spaceAfter: 3 }, content);
        const itemChildren = [p];
        if (Array.isArray(item.children) && item.children.length) {
          const subType = item.subListType === 'orderedList' || item.subListType === 'bulletList' ? item.subListType : listType;
          const subNode = buildListRecursive(subType, item.children, item.numberStyle || null, item.bulletStyle || null, null);
          if (subNode) itemChildren.push(subNode);
        }
        return schema.nodes.listItem.create(null, itemChildren);
      });
      const listAttrs = {};
      if (listType === 'orderedList' && numStyle) listAttrs.numberStyle = numStyle;
      if (listType === 'orderedList' && multiStyle) listAttrs.multilevelStyle = multiStyle;
      if (listType === 'bulletList' && bulStyle) listAttrs.bulletStyle = bulStyle;
      return schema.nodes[listType].create(Object.keys(listAttrs).length ? listAttrs : null, listItems);
    };
    return buildListRecursive(block.type, block.items, block.numberStyle, block.bulletStyle, block.multilevelStyle);
  }

  if (block.type === 'table' && schema.nodes.table && schema.nodes.tableRow && schema.nodes.tableCell) {
    const rawHeaders = Array.isArray(block.headers) ? block.headers : [];
    const rawRows = Array.isArray(block.rows) ? block.rows : [];
    const stylePreset = block.tableStyle || block.style || 'clean_classic';
    const isCoverForm = stylePreset === 'cover_form';
    // 论文/报告封面信息对齐表单（cover_form）：不设灰底表头行，所有行统一为「左列 4 字全角分散对齐标签 + 右列下划线横线居中/左对齐」
    const headers = isCoverForm ? [] : rawHeaders;
    let rows = isCoverForm && rawHeaders.length ? [rawHeaders, ...rawRows] : rawRows;
    if (isCoverForm && rows.length) {
      const has4CharLabel = rows.some(r => Array.isArray(r) && /^[\u4e00-\u9fa5]{3,4}\s*[:：]?$/.test(String(r[0]?.text ?? r[0] ?? '').replace(/[\s\u3000]+/g, '')));
      rows = rows.map(r => {
        if (!Array.isArray(r) || !r.length) return r;
        const first = r[0];
        const rawText = first && typeof first === 'object' ? String(first.text ?? '') : String(first ?? '');
        const compact = rawText.replace(/[\s\u3000]+/g, '').replace(/[:：]$/, '');
        let formatted = rawText.trim();
        if (has4CharLabel && /^[\u4e00-\u9fa5]{2}$/.test(compact)) {
          formatted = `${compact[0]}\u3000\u3000${compact[1]}：`;
        } else if (has4CharLabel && /^[\u4e00-\u9fa5]{3}$/.test(compact)) {
          formatted = `${compact[0]}\u2002${compact[1]}\u2002${compact[2]}：`;
        } else if (/^[\u4e00-\u9fa5]{4}$/.test(compact)) {
          formatted = `${compact}：`;
        }
        if (first && typeof first === 'object') {
          return [{ ...first, text: formatted }, ...r.slice(1)];
        }
        return [formatted, ...r.slice(1)];
      });
    }

    const cellTextOf = c => (c && typeof c === 'object' && !Array.isArray(c) ? String(c.text ?? '') : String(c ?? ''));
    const plainHeaders = headers.map(cellTextOf);
    const plainRows = rows.map(r => (Array.isArray(r) ? r.map(cellTextOf) : []));
    const colCount = Math.max(headers.length, ...rows.map(r => (Array.isArray(r) ? r.length : 0)), 0);
    if (!colCount) return null;

    const widthPct = Number.isFinite(Number(block.widthPct))
      ? Math.min(100, Math.max(25, Number(block.widthPct)))
      : (isCoverForm ? 64 : 100);
    const defaultCoverWeights = isCoverForm && !block.columnWidths
      ? Array.from({ length: colCount }, (_, i) => (i % 2 === 0 ? 31 : 69))
      : block.columnWidths;
    const defaultCoverAligns = isCoverForm && !block.columnAligns
      ? Array.from({ length: colCount }, (_, i) => (i % 2 === 0 ? 'right' : 'center'))
      : block.columnAligns;

    const { colWidths: rawColWidths, colAligns, headerAligns } = computeSmartTableLayout(plainHeaders, plainRows, {
      columnWidths: defaultCoverWeights,
      columnAligns: defaultCoverAligns,
      headerAlign: block.headerAlign,
    });
    const scaleFactor = widthPct / 100;
    const colWidths = rawColWidths.map(w => Math.max(44, Math.round(w * scaleFactor)));
    const vAlign = ['top', 'center', 'bottom'].includes(block.verticalAlign) ? block.verticalAlign : (isCoverForm ? 'bottom' : 'center');
    const cellFont = {
      ...(block.fontFamily ? { fontFamily: block.fontFamily } : (isCoverForm ? { fontFamily: '宋体' } : {})),
      fontSize: block.fontSize || (isCoverForm ? '13.5pt' : '10.5pt'),
    };

    const isClassicNeutral = stylePreset === 'clean_classic' || stylePreset === 'TableGrid' || stylePreset === 'PlainTable1';
    const isThreeLine = stylePreset === 'three_line' || stylePreset === 'PlainTable3';
    const isBorderless = stylePreset === 'borderless';
    const resolvedStyleId = isThreeLine
      ? 'PlainTable3'
      : (isClassicNeutral || isCoverForm || isBorderless)
        ? 'TableGrid'
        : stylePreset;

    const customBorderHex = typeof block.borderColor === 'string' && /^#?[0-9a-f]{6}$/i.test(block.borderColor.trim())
      ? block.borderColor.trim().replace(/^#/, '').toLowerCase()
      : '';
    const cleanBorder = { style: 'single', size: 4, space: 0, color: customBorderHex || 'd1d5db' };
    const threeLineHeavy = { style: 'single', size: 12, space: 0, color: customBorderHex || '1f2937' };
    const threeLineLight = { style: 'single', size: 6, space: 0, color: customBorderHex || '6b7280' };
    const coverUnderline = { style: 'single', size: 6, space: 0, color: customBorderHex || '1f2937' };
    const noBorder = { style: 'nil', size: 0, space: 0, color: 'auto' };

    const wordBorders = (isCoverForm || isBorderless)
      ? { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder, insideH: noBorder, insideV: noBorder }
      : isThreeLine
        ? { top: threeLineHeavy, bottom: threeLineHeavy, left: noBorder, right: noBorder, insideH: noBorder, insideV: noBorder }
        : (isClassicNeutral || customBorderHex)
          ? { top: cleanBorder, bottom: cleanBorder, left: cleanBorder, right: cleanBorder, insideH: cleanBorder, insideV: cleanBorder }
          : null;

    const buildCellNode = (cellSpec, idx, isHeader, rIdx) => {
      const isObj = cellSpec && typeof cellSpec === 'object' && !Array.isArray(cellSpec);
      const text = isObj ? String(cellSpec.text ?? '').trim() : String(cellSpec ?? '').trim();
      const customBg = isObj ? (cellSpec.bg || cellSpec.backgroundColor || null) : null;
      const defaultBg = (isCoverForm || isBorderless)
        ? null
        : isHeader
          ? (block.headerBg || (isClassicNeutral ? '#f4f5f7' : null))
          : (isClassicNeutral && block.bandedRows === true && rIdx % 2 === 1 ? '#fafbfc' : null);
      const bg = customBg || defaultBg;
      const align = (isObj && ['left', 'center', 'right', 'justify'].includes(cellSpec.align))
        ? cellSpec.align
        : (isHeader ? headerAligns[idx] : colAligns[idx]);
      const isCoverLabelCol = isCoverForm && idx % 2 === 0;
      const baseRunStyle = {
        ...cellFont,
        ...(isHeader || isCoverLabelCol ? { bold: true } : {}),
        ...(isHeader && (isClassicNeutral || isThreeLine) ? { color: '#111827' } : { color: isCoverLabelCol ? '#111827' : '#1f2937' }),
        ...(isObj && cellSpec.bold != null ? { bold: Boolean(cellSpec.bold) } : {}),
        ...(isObj && cellSpec.italic != null ? { italic: Boolean(cellSpec.italic) } : {}),
        ...(isObj && cellSpec.color ? { color: cellSpec.color } : {}),
      };
      const runs = isObj && typeof cellSpec.formula === 'string' && cellSpec.formula.trim()
        ? [{
            field: cellSpec.formula.trim().startsWith('=') ? cellSpec.formula.trim() : `=${cellSpec.formula.trim()}`,
            value: evaluateSimpleWordTableFormula(cellSpec.formula, plainRows, isHeader ? 0 : rIdx, idx),
          }]
        : (isObj && Array.isArray(cellSpec.runs) && cellSpec.runs.length
            ? normalizeBlockRuns(cellSpec, baseRunStyle)
            : (text ? parseInlineRuns(text) : []));
      const content = runs.length ? makeInlineNodes(runs, baseRunStyle) : [];
      const colspan = isObj && Number(cellSpec.colspan) > 1 ? Math.round(Number(cellSpec.colspan)) : 1;
      const rowspan = isObj && Number(cellSpec.rowspan) > 1 ? Math.round(Number(cellSpec.rowspan)) : 1;
      const spanWidths = colWidths.slice(idx, idx + colspan);
      const cellType = isHeader ? (schema.nodes.tableHeader || schema.nodes.tableCell) : schema.nodes.tableCell;
      let cellBorders = isCoverForm
        ? (isCoverLabelCol
            ? { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder }
            : { top: noBorder, left: noBorder, right: noBorder, bottom: coverUnderline })
        : (isHeader && isThreeLine ? { bottom: threeLineLight } : null);
      if (isObj && cellSpec.borderBottom === true) {
        cellBorders = { top: noBorder, left: noBorder, right: noBorder, bottom: coverUnderline };
      } else if (isObj && cellSpec.borderBottom === false) {
        cellBorders = { top: noBorder, left: noBorder, right: noBorder, bottom: noBorder };
      }
      const cellTextDir = isObj && ['lrTb', 'tbRl', 'btLr'].includes(cellSpec.textDirection) ? cellSpec.textDirection : null;
      const cellParagraphAttrs = {
        lineHeight: isCoverForm ? 1.35 : (isHeader ? 1.4 : 1.45),
        textAlign: align === 'distributed' ? 'justify' : align,
        ...(align === 'distributed' ? { wordDistributed: true } : {}),
        spaceBefore: 0,
        spaceAfter: 0,
      };
      return cellType.create(
        {
          colspan,
          rowspan,
          verticalAlign: (isObj && ['top', 'center', 'bottom'].includes(cellSpec.verticalAlign)) ? cellSpec.verticalAlign : vAlign,
          colwidth: spanWidths.length ? spanWidths : [colWidths[idx] || 100],
          ...(bg ? { backgroundColor: bg } : {}),
          ...(cellBorders ? { wordBorders: cellBorders } : {}),
          ...(cellTextDir ? { textDirection: cellTextDir } : {}),
          ...(isObj && cellSpec.noWrap ? { noWrap: true } : {}),
        },
        [schema.nodes.paragraph.create(cellParagraphAttrs, content)],
      );
    };

    const pmRows = [];
    if (headers.length) {
      const cells = [];
      for (let idx = 0; idx < headers.length && idx < colCount; idx++) {
        if (headers[idx] === null) continue;
        cells.push(buildCellNode(headers[idx], idx, true, 0));
      }
      if (cells.length) {
        pmRows.push(schema.nodes.tableRow.create({ repeatHeader: true, cantSplit: true, rowHeight: block.headerRowHeight || 34, heightRule: 'atLeast' }, cells));
      }
    }
    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const row = rows[rIdx];
      if (!Array.isArray(row)) continue;
      const cells = [];
      for (let idx = 0; idx < colCount; idx++) {
        const rawCell = idx < row.length ? row[idx] : '';
        if (rawCell === null) continue;
        cells.push(buildCellNode(rawCell, idx, false, rIdx));
      }
      if (cells.length) {
        pmRows.push(schema.nodes.tableRow.create({ cantSplit: true, rowHeight: block.rowHeight || (isCoverForm ? 36 : 30), heightRule: 'atLeast' }, cells));
      }
    }
    const cellMargins = block.cellMargins || (isCoverForm ? { top: 8, right: 6, bottom: 4, left: 6 } : { top: 8, right: 12, bottom: 8, left: 12 });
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
        bandH: isClassicNeutral || isThreeLine || isCoverForm || isBorderless ? false : block.bandedRows !== false,
        firstColumn: Boolean(block.firstColumn),
        lastColumn: false,
        bandV: false,
      }),
      preferredWidth: { value: widthPct, unit: 'pct' },
      alignment: block.align || 'center',
      ...(block.pageBreakBefore ? { pageBreakBefore: true } : {}),
      ...(block.pageBreakAfter ? { pageBreakAfter: true } : {}),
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
  const atomBlocks = [];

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
    const nodeHasAiMark = n => {
      let hit = false;
      n.descendants(c => {
        if (c.marks?.some(m => m.type.name === 'aiChange')) hit = true;
      });
      return hit;
    };
    const instantBlocks = speedMs <= 0 || valid.length <= 2;
    for (let idx = 0; idx < valid.length; idx++) {
      if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');
      const block = valid[idx];
      const hasDropCapSplit = Boolean(parseWordDropCapSpec(block.dropCap));
      const isStreamableTextBlock = !instantBlocks && !hasDropCapSplit && ['title', 'subtitle', 'heading', 'paragraph', 'code', 'codeBlock', 'callout', 'quote'].includes(block.type);

      if (!isStreamableTextBlock) {
        const pmNodes = expandWordBlockNodes(editor.schema, block, insertMark);
        if (!pmNodes.length) continue;
        for (let nIdx = 0; nIdx < pmNodes.length; nIdx++) {
          const pmNode = pmNodes[nIdx];
          const tr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', idx === 0 && nIdx === 0);
          const trailing = trailingEmptyRange();
          let actualFrom = 0;
          if (firstUseEmptyDoc) {
            firstUseEmptyDoc = false;
            actualFrom = 0;
            tr.replaceWith(0, editor.state.doc.content.size, pmNode);
          } else if (trailing) {
            actualFrom = trailing.from;
            tr.replaceWith(trailing.from, trailing.to, pmNode);
          } else {
            const insertPos = insertCursorPos != null
              ? resolveTopLevelInsertPos(editor.state.doc, insertCursorPos)
              : editor.state.doc.content.size;
            actualFrom = insertPos;
            tr.insert(insertPos, pmNode);
            if (insertCursorPos != null) insertCursorPos = insertPos + pmNode.nodeSize;
          }
          editor.view.dispatch(tr);
          if (!nodeHasAiMark(pmNode)) {
            atomBlocks.push({ from: actualFrom, to: actualFrom + pmNode.nodeSize, objectType: pmNode.type.name });
          }
          blockAdded += pmNode.textContent.length;
        }
        if (idx === 0) setActiveAiHunk(editor, hunkId, true);
        if (!instantBlocks && speedMs > 2) await sleep(Math.min(speedMs, 4), signal);
        continue;
      }

      const built = buildWordBlockNode(editor.schema, block, insertMark);
      if (!built || (!built.textContent && built.childCount === 0)) continue;
      const emptyShell = built.type.create(built.attrs);
      const inlineChildren = [];
      built.content.forEach(child => inlineChildren.push(child));

      let writePos;
      let blockStartFrom = 0;
      const trailing = trailingEmptyRange();
      if (firstUseEmptyDoc) {
        firstUseEmptyDoc = false;
        const tr = editor.state.tr.setMeta('skipRevision', true).replaceWith(0, editor.state.doc.content.size, emptyShell);
        editor.view.dispatch(tr);
        blockStartFrom = 0;
        writePos = 1;
        insertCursorPos = null;
      } else if (trailing) {
        const tr = editor.state.tr.setMeta('skipRevision', true).replaceWith(trailing.from, trailing.to, emptyShell);
        editor.view.dispatch(tr);
        blockStartFrom = trailing.from;
        writePos = trailing.from + 1;
      } else if (insertCursorPos != null) {
        const afterBlock = resolveTopLevelInsertPos(editor.state.doc, insertCursorPos);
        const tr = editor.state.tr.setMeta('skipRevision', true).insert(afterBlock, emptyShell);
        editor.view.dispatch(tr);
        blockStartFrom = afterBlock;
        writePos = afterBlock + 1;
        insertCursorPos = afterBlock + emptyShell.nodeSize;
      } else {
        const endPos = editor.state.doc.content.size;
        const tr = editor.state.tr.setMeta('skipRevision', true).insert(endPos, emptyShell);
        editor.view.dispatch(tr);
        blockStartFrom = endPos;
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
        const stepSize = Math.max(64, Math.ceil(chars.length / 4));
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
          if (speedMs > 0) await sleep(Math.min(speedMs, 4), signal);
        }
      }
      const finalBlockNode = editor.state.doc.nodeAt(blockStartFrom);
      if (finalBlockNode && !nodeHasAiMark(finalBlockNode)) {
        atomBlocks.push({ from: blockStartFrom, to: blockStartFrom + finalBlockNode.nodeSize, objectType: finalBlockNode.type.name });
      }
    }
  } finally {
    finalizeAiHunkStreaming(editor, hunkId);
  }

  return { hunkId, summary, added: blockAdded, removed: 0, atomBlocks };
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
