/** @file ai-stage.js
 *  @brief 统一 AI 变动块暂存器：支持 Cursor 风格连续区域自动合并、格式/表格「修改前 ↔ 修改后」画布原地实时对比、与 100% 无损接受/拒绝回滚。
 */
import { Transform } from '@tiptap/pm/transform';
import {
  acceptAiHunk,
  acceptAllAiHunks,
  aiDiffPluginKey,
  collectContiguousAiClusters,
  rejectAiHunk,
  rejectAllAiHunks,
  setActiveAiHunk,
} from './ai-diff.js';

export function createAiStageStore(host) {
  let layoutUnits = [];

  const getEditor = () => host.getEditor?.();

  function getPluginUnits(editor = getEditor()) {
    if (!editor?.state) return [];
    return aiDiffPluginKey.getState(editor.state)?.stageUnits || [];
  }

  function dispatchStageMeta(editor, meta) {
    if (!editor?.view) return;
    const tr = editor.state.tr.setMeta(aiDiffPluginKey, meta).setMeta('addToHistory', false);
    editor.view.dispatch(tr);
  }

  function stageObjectUnit({ id = crypto.randomUUID(), objectType, objectId = '', from, to, blocks = null, summary, detail = '' }) {
    const editor = getEditor();
    if (!editor) return null;
    const normalizedBlocks = Array.isArray(blocks) && blocks.length
      ? blocks.map(b => ({ from: b.from, to: b.to, objectType: b.objectType || objectType || '', objectId: b.objectId || '' }))
      : null;
    const unit = {
      id,
      kind: 'object',
      objectType: objectType || normalizedBlocks?.[0]?.objectType || '',
      objectId,
      from: Number.isInteger(from) ? from : (normalizedBlocks?.[0]?.from ?? 0),
      to: Number.isInteger(to) ? to : (normalizedBlocks?.at(-1)?.to ?? 0),
      ...(normalizedBlocks ? { blocks: normalizedBlocks } : {}),
      summary: summary || '插入 Word 对象',
      detail,
      createdAt: Date.now(),
    };
    dispatchStageMeta(editor, { addStageUnit: unit });
    setActiveAiHunk(editor, id, true);
    return unit;
  }

  function stageFormatUnit({ id = crypto.randomUUID(), blocks = [], summary = '格式精排', detail = '', beforeDesc = '', afterDesc = '' }) {
    const editor = getEditor();
    if (!editor || !blocks.length) return null;
    const unit = {
      id,
      kind: 'format',
      blocks,
      summary,
      detail,
      beforeDesc,
      afterDesc,
      previewOriginal: false,
      createdAt: Date.now(),
    };
    dispatchStageMeta(editor, { addStageUnit: unit });
    setActiveAiHunk(editor, id, true);
    return unit;
  }

  /**
   * @brief 注册一个原地干净替换/删除块切片单元（页面仅保留干净的新内容与连续柔和块底纹，支持一键「对比原样」、接受消隐底色与拒绝 100% 恢复原块）。
   */
  function stageReplaceSliceUnit({
    id = crypto.randomUUID(),
    slices = null,
    from = 0,
    to = 0,
    beforeNodesJSON = [],
    afterNodesJSON = [],
    beforeLayoutPatch = null,
    afterLayoutPatch = null,
    summary = '文档修改',
    detail = '',
    beforeDesc = '',
    afterDesc = '',
    added = 0,
    removed = 0,
    insertedText = '',
    deletedText = '',
  }) {
    const editor = getEditor();
    if (!editor) return null;
    const normSlices = Array.isArray(slices) && slices.length
      ? slices
      : [{ from, to, beforeNodesJSON, afterNodesJSON }];
    const unit = {
      id,
      kind: 'replace_slice',
      from: normSlices[0]?.from ?? from,
      to: normSlices.at(-1)?.to ?? to,
      slices: normSlices,
      ...(beforeLayoutPatch ? { beforeLayoutPatch: structuredClone(beforeLayoutPatch) } : {}),
      ...(afterLayoutPatch ? { afterLayoutPatch: structuredClone(afterLayoutPatch) } : {}),
      summary,
      detail,
      beforeDesc,
      afterDesc,
      added,
      removed,
      insertedText,
      deletedText,
      previewOriginal: false,
      createdAt: Date.now(),
    };
    dispatchStageMeta(editor, { addStageUnit: unit });
    setActiveAiHunk(editor, id, true);
    return unit;
  }

  /**
   * @brief 在画布上原地切换 replace_slice 变动块的「修改前原块 (useOriginal=true)」与「修改后新块 (useOriginal=false)」。
   */
  function applyReplaceSliceSnapshot(editor, unit, useOriginal, { removeUnit = false } = {}) {
    const schema = editor.schema;
    const rawSlices = Array.isArray(unit.slices) ? [...unit.slices] : [];
    if (!rawSlices.length) {
      if (removeUnit) dispatchStageMeta(editor, { removeStageUnitId: unit.id, activeId: '' });
      return false;
    }

    const indexed = rawSlices.map((sl, idx) => ({ ...sl, idx })).sort((a, b) => b.from - a.from);
    const tr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', false);
    const updatedByIdx = new Map();

    for (const sl of indexed) {
      const doc = tr.doc;
      const maxSize = doc.content.size;
      const targetJSON = useOriginal ? (sl.beforeNodesJSON || []) : (sl.afterNodesJSON || []);
      const pmNodes = targetJSON.map(j => {
        try { return schema.nodeFromJSON(j); } catch { return null; }
      }).filter(Boolean);

      let sPos = Math.max(0, Math.min(sl.from, maxSize));
      let ePos = Math.max(sPos, Math.min(sl.to, maxSize));
      if (ePos > sPos) {
        const $s = doc.resolve(Math.min(sPos, maxSize));
        const $e = doc.resolve(Math.min(Math.max(sPos, ePos - 1), maxSize));
        if ($s.depth >= 1) sPos = $s.before(1);
        if ($e.depth >= 1) ePos = $e.after(1);
      } else {
        const $p = doc.resolve(Math.min(sPos, maxSize));
        if ($p.depth >= 1 && sPos > $p.before(1) && sPos < $p.after(1)) {
          sPos = $p.before(1);
        }
        ePos = sPos;
      }

      const oldSpan = ePos - sPos;
      let newSpan = 0;
      if (pmNodes.length > 0) {
        tr.replaceWith(sPos, ePos, pmNodes);
        newSpan = pmNodes.reduce((sum, n) => sum + n.nodeSize, 0);
      } else if (sPos === 0 && ePos >= doc.content.size) {
        const emptyP = schema.nodes.paragraph.create();
        tr.replaceWith(0, doc.content.size, emptyP);
        newSpan = emptyP.nodeSize;
      } else if (ePos > sPos) {
        tr.delete(sPos, ePos);
        newSpan = 0;
      }

      const delta = newSpan - oldSpan;
      for (const [k, prev] of updatedByIdx.entries()) {
        if (prev.from >= ePos) {
          updatedByIdx.set(k, { ...prev, from: prev.from + delta, to: prev.to + delta });
        }
      }
      updatedByIdx.set(sl.idx, {
        ...sl,
        from: sPos,
        to: sPos + newSpan,
      });
    }

    if (removeUnit) {
      tr.setMeta(aiDiffPluginKey, { removeStageUnitId: unit.id, activeId: '' });
    } else {
      const nextSlices = rawSlices.map((_, idx) => {
        const u = updatedByIdx.get(idx);
        return {
          from: u.from,
          to: u.to,
          beforeNodesJSON: u.beforeNodesJSON,
          afterNodesJSON: u.afterNodesJSON,
        };
      });
      tr.setMeta(aiDiffPluginKey, {
        updateStageUnit: {
          id: unit.id,
          patch: {
            previewOriginal: useOriginal,
            slices: nextSlices,
            from: nextSlices[0]?.from ?? 0,
            to: nextSlices.at(-1)?.to ?? 0,
          },
        },
      });
    }
    editor.view.dispatch(tr);
    const layoutPatch = useOriginal ? unit.beforeLayoutPatch : unit.afterLayoutPatch;
    if (layoutPatch && host.setLayout) {
      host.setLayout({ ...layoutPatch, applyTo: 'document' });
    }
    return true;
  }

  /**
   * @brief 注册一个待删除的无文本/空白块单元（如空白表格、空段落、目录、分页符、图表），点击「接受」即彻底删除，点击「拒绝」原样保留。
   */
  function stageDeleteBlockUnit({ id = crypto.randomUUID(), blocks = [], summary = '删除空白区块', detail = '', beforeDesc = '' }) {
    const editor = getEditor();
    if (!editor || !blocks.length) return null;
    const unit = {
      id,
      kind: 'delete_block',
      blocks,
      summary,
      detail,
      beforeDesc,
      createdAt: Date.now(),
    };
    dispatchStageMeta(editor, { addStageUnit: unit });
    setActiveAiHunk(editor, id, true);
    return unit;
  }

  /**
   * @brief 注册一个待审阅的原生 Word 批注/脚注/尾注单元，点击「接受」保留注释，点击「拒绝」移除锚点与注释条目。
   */
  function stageNoteUnit({ id = crypto.randomUUID(), noteIds = [], blocks = [], summary = '添加审阅批注', detail = '' }) {
    const editor = getEditor();
    if (!editor || !noteIds.length) return null;
    const unit = {
      id,
      kind: 'note',
      noteIds,
      blocks,
      summary,
      detail,
      createdAt: Date.now(),
    };
    dispatchStageMeta(editor, { addStageUnit: unit });
    setActiveAiHunk(editor, id, true);
    return unit;
  }

  function stageLayoutUnit({ id = crypto.randomUUID(), beforeLayout, afterPatch, summary = '页面版式设置', detail = '' }) {
    const unit = {
      id,
      kind: 'layout',
      beforeLayout: structuredClone(beforeLayout || {}),
      afterPatch: structuredClone(afterPatch || {}),
      summary,
      detail,
      createdAt: Date.now(),
    };
    layoutUnits.push(unit);
    return unit;
  }

  function listPendingUnits() {
    const editor = getEditor();
    const docClusters = editor ? collectContiguousAiClusters(editor.state).map(c => ({
      id: c.id,
      unitIds: c.unitIds,
      kind: c.kind,
      objectType: c.objectType || '',
      summary: c.summary,
      detail: c.blockCount > 1 ? `${c.blockCount} 个连贯区块` : '',
      beforeDesc: c.beforeDesc || '',
      afterDesc: c.afterDesc || '',
      canCompare: Boolean(c.canCompare),
      previewOriginal: Boolean(c.previewOriginal),
      added: c.added,
      removed: c.removed,
      blockCount: c.blockCount,
      streaming: c.streaming,
      from: c.from,
      to: c.to,
      insertedText: c.insertedText,
      deletedText: c.deletedText,
    })) : [];

    const pageUnits = layoutUnits.map(u => ({
      id: u.id,
      unitIds: [u.id],
      kind: 'layout',
      summary: u.summary,
      detail: u.detail,
      beforeDesc: '',
      afterDesc: '',
      canCompare: false,
      previewOriginal: false,
      added: 0,
      removed: 0,
      blockCount: 1,
      streaming: false,
      from: -1,
      to: -1,
    }));

    return [...pageUnits, ...docClusters].sort((a, b) => a.from - b.from);
  }

  function hasPending() {
    return listPendingUnits().length > 0;
  }

  function locateObjectBlock(doc, unit) {
    if (unit.objectId) {
      let found = null;
      doc.descendants((node, pos) => {
        if (found) return false;
        if (node.attrs?.objectId === unit.objectId) {
          const $p = doc.resolve(pos);
          found = $p.depth >= 1 ? { from: $p.before(1), to: $p.after(1) } : { from: pos, to: pos + node.nodeSize };
          return false;
        }
      });
      if (found) return found;
    }
    if (Number.isInteger(unit.from) && unit.from >= 0 && unit.from < doc.content.size) {
      const node = doc.nodeAt(unit.from);
      if (node && (!unit.objectType || node.type.name === unit.objectType)) {
        return { from: unit.from, to: unit.from + node.nodeSize };
      }
      const $p = doc.resolve(Math.min(unit.from + 1, doc.content.size));
      if ($p.depth >= 1) {
        return { from: $p.before(1), to: $p.after(1) };
      }
    }
    return null;
  }

  /**
   * @brief 在画布上原地切换格式/表格变动块的「修改前原样 (useOriginal=true)」与「修改后新效果 (useOriginal=false)」。
   */
  function applyFormatSnapshot(editor, unit, useOriginal, extraMeta = null) {
    const schema = editor.schema;
    const blocks = [...(unit.blocks || [])].sort((a, b) => b.from - a.from);
    if (!blocks.length) return false;

    const tr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', false);
    let changed = false;

    for (const snap of blocks) {
      const doc = tr.doc;
      const pos = Math.max(0, Math.min(snap.from, doc.content.size - 1));
      let blockPos = pos;
      let node = doc.nodeAt(blockPos);
      if (!node || !node.isBlock) {
        const $p = doc.resolve(Math.min(pos + 1, doc.content.size));
        if ($p.depth >= 1) {
          blockPos = $p.before(1);
          node = doc.nodeAt(blockPos);
        }
      }
      if (!node) continue;

      const nodeJson = useOriginal ? snap.beforeNodeJSON : snap.afterNodeJSON;
      if (nodeJson) {
        try {
          const restored = schema.nodeFromJSON(nodeJson);
          tr.replaceWith(blockPos, blockPos + node.nodeSize, restored);
          changed = true;
        } catch {
          /// 忽略无法反序列化的快照。
        }
        continue;
      }

      if (!node.isTextblock) continue;

      const typeName = useOriginal ? snap.beforeTypeName : (snap.afterTypeName || snap.beforeTypeName);
      const attrs = useOriginal ? snap.beforeAttrs : (snap.afterAttrs || snap.beforeAttrs);
      const runs = useOriginal ? snap.beforeRuns : (snap.afterRuns || snap.beforeRuns);

      const targetType = schema.nodes[typeName] || node.type;
      tr.setNodeMarkup(blockPos, targetType, attrs || {});
      changed = true;

      if (Array.isArray(runs)) {
        const innerStart = blockPos + 1;
        const innerEnd = blockPos + node.nodeSize - 1;
        if (innerEnd > innerStart) {
          const formatMarkNames = ['bold', 'italic', 'strike', 'underline', 'wordUnderline', 'superscript', 'subscript', 'characterBorder', 'wordTextEffect', 'textStyle', 'highlight', 'link'];
          for (const name of formatMarkNames) {
            if (schema.marks[name]) tr.removeMark(innerStart, innerEnd, schema.marks[name]);
          }
          let cursor = innerStart;
          for (const run of runs) {
            const len = run.length || 0;
            const segEnd = Math.min(cursor + len, innerEnd);
            if (segEnd > cursor && Array.isArray(run.marks)) {
              for (const mSpec of run.marks) {
                const mType = schema.marks[mSpec.type];
                if (mType && formatMarkNames.includes(mSpec.type)) {
                  tr.addMark(cursor, segEnd, mType.create(mSpec.attrs || {}));
                }
              }
            }
            cursor = segEnd;
          }
        }
      }
    }

    if (extraMeta) tr.setMeta(aiDiffPluginKey, extraMeta);
    if (changed || extraMeta) editor.view.dispatch(tr);
    return changed;
  }

  /**
   * @brief 在 A4 画布上实时切换「修改前原样 ↔ 修改后新效果」进行直觉对比。
   */
  function toggleCompareUnit(idOrCluster) {
    if (!idOrCluster) return false;
    const editor = getEditor();
    if (!editor) return false;
    const ids = new Set(String(idOrCluster).split('|').filter(Boolean));
    const units = getPluginUnits(editor).filter(u => (u.kind === 'format' || u.kind === 'replace_slice') && ids.has(u.id));
    if (!units.length) return false;

    const nextPreviewOriginal = !units.some(u => u.previewOriginal);
    for (const unit of units) {
      const latest = getPluginUnits(editor).find(u => u.id === unit.id) || unit;
      if (latest.kind === 'replace_slice') {
        applyReplaceSliceSnapshot(editor, latest, nextPreviewOriginal);
      } else {
        applyFormatSnapshot(editor, latest, nextPreviewOriginal, {
          updateStageUnit: { id: latest.id, patch: { previewOriginal: nextPreviewOriginal } },
        });
      }
    }
    return true;
  }

  /**
   * @brief 在用户点击「接受」时，彻底删除 delete_block 单元对应的所有顶层节点（如空白表格/空段落/无文本对象）。
   */
  function commitDeleteBlockUnit(editor, unit, id) {
    const blocks = [...(unit.blocks || [])].sort((a, b) => b.from - a.from);
    if (!blocks.length) {
      dispatchStageMeta(editor, { removeStageUnitId: id, activeId: '' });
      return true;
    }
    const tr = editor.state.tr.setMeta('skipRevision', true);
    for (const blk of blocks) {
      const doc = tr.doc;
      const pos = Math.max(0, Math.min(blk.from, doc.content.size - 1));
      const node = doc.nodeAt(pos);
      if (!node || !node.isBlock) continue;
      if (doc.childCount > 1) {
        tr.delete(pos, pos + node.nodeSize);
      } else {
        tr.replaceWith(0, doc.content.size, editor.schema.nodes.paragraph.create());
      }
    }
    tr.setMeta(aiDiffPluginKey, { removeStageUnitId: id, activeId: '' });
    editor.view.dispatch(tr);
    return true;
  }

  function acceptUnit(idOrCluster) {
    if (!idOrCluster) return false;
    const ids = String(idOrCluster).split('|').filter(Boolean);
    const editor = getEditor();
    let handled = false;

    const contentIds = [];
    /// 先提取并逆序提交 delete_block 单元，确保坐标严格有效。
    const deleteIds = [];
    for (const id of ids) {
      const layoutIdx = layoutUnits.findIndex(u => u.id === id);
      if (layoutIdx >= 0) {
        layoutUnits.splice(layoutIdx, 1);
        handled = true;
        continue;
      }
      if (editor) {
        const pluginUnit = getPluginUnits(editor).find(u => u.id === id);
        if (pluginUnit) {
          if (pluginUnit.kind === 'delete_block') {
            deleteIds.push(id);
            continue;
          }
          /// 若用户正处于「对比原样」视图，点击接受前先恢复到修改后的新效果再提交。
          if (pluginUnit.kind === 'replace_slice' && pluginUnit.previewOriginal) {
            applyReplaceSliceSnapshot(editor, pluginUnit, false, { removeUnit: true });
          } else if (pluginUnit.kind === 'format' && pluginUnit.previewOriginal) {
            applyFormatSnapshot(editor, pluginUnit, false, { removeStageUnitId: id, activeId: '' });
          } else {
            dispatchStageMeta(editor, { removeStageUnitId: id, activeId: '' });
          }
          handled = true;
          /// 同时检查是否存在同 hunkId 的正文 aiChange 标记（如章节中混排了分页符/文本框与普通段落），一并清理底纹。
          contentIds.push(id);
          continue;
        }
      }
      contentIds.push(id);
    }

    if (editor && deleteIds.length) {
      for (const id of deleteIds.reverse()) {
        const latest = getPluginUnits(editor).find(u => u.id === id);
        if (latest) {
          commitDeleteBlockUnit(editor, latest, id);
          handled = true;
        }
      }
    }

    if (editor && contentIds.length) {
      if (acceptAiHunk(editor, contentIds) > 0) handled = true;
    }
    return handled;
  }

  function rejectUnit(idOrCluster) {
    if (!idOrCluster) return false;
    const ids = String(idOrCluster).split('|').filter(Boolean);
    const editor = getEditor();
    let handled = false;

    const layoutHits = [];
    for (const id of ids) {
      const idx = layoutUnits.findIndex(u => u.id === id);
      if (idx >= 0) layoutHits.push(layoutUnits.splice(idx, 1)[0]);
    }
    if (layoutHits.length && host.setLayout) {
      const earliest = layoutHits[0];
      if (earliest?.beforeLayout) {
        const revertPatch = structuredClone(earliest.beforeLayout);
        for (const hit of layoutHits) {
          for (const key of Object.keys(hit?.afterPatch || {})) {
            if (!Object.hasOwn(revertPatch, key)) revertPatch[key] = null;
          }
        }
        host.setLayout({ ...revertPatch, applyTo: 'document' });
      }
      handled = true;
    }

    if (!editor) return handled;

    const remainingIds = new Set(ids);
    const pluginUnits = getPluginUnits(editor).filter(u => remainingIds.has(u.id)).reverse();
    for (const unit of pluginUnits) {
      if (unit.kind !== 'object') remainingIds.delete(unit.id);
      if (unit.kind === 'delete_block') {
        /// 拒绝删除：只需清除待删除标记，保留原区块不动。
        dispatchStageMeta(editor, { removeStageUnitId: unit.id, activeId: '' });
        handled = true;
      } else if (unit.kind === 'note') {
        const idSet = new Set(unit.noteIds || []);
        if (idSet.size) {
          const tr = editor.state.tr.setMeta('skipRevision', true);
          const footnoteRanges = [];
          editor.state.doc.descendants((node, pos) => {
            for (const m of node.marks) {
              if (m.type.name === 'commentAnchor' && idSet.has(m.attrs?.id)) {
                tr.removeMark(pos, pos + node.nodeSize, m);
              }
            }
            if (node.type.name === 'footnote' && idSet.has(node.attrs?.id)) {
              footnoteRanges.push([pos, pos + node.nodeSize]);
            }
          });
          for (const [from, to] of footnoteRanges.reverse()) {
            tr.delete(from, to);
          }
          tr.setMeta(aiDiffPluginKey, { removeStageUnitId: unit.id, activeId: '' });
          editor.view.dispatch(tr);
          const docMeta = host.getDocument?.();
          if (Array.isArray(docMeta?.notes)) {
            docMeta.notes = docMeta.notes.filter(n => !idSet.has(n.id));
          }
          host.refreshNotes?.();
        } else {
          dispatchStageMeta(editor, { removeStageUnitId: unit.id, activeId: '' });
        }
        handled = true;
      } else if (unit.kind === 'replace_slice') {
        const latest = getPluginUnits(editor).find(u => u.id === unit.id) || unit;
        if (!latest.previewOriginal) {
          applyReplaceSliceSnapshot(editor, latest, true, { removeUnit: true });
        } else {
          if (latest.beforeLayoutPatch && host.setLayout) {
            host.setLayout({ ...latest.beforeLayoutPatch, applyTo: 'document' });
          }
          dispatchStageMeta(editor, { removeStageUnitId: latest.id, activeId: '' });
        }
        handled = true;
      } else if (unit.kind === 'format') {
        if (!unit.previewOriginal) {
          applyFormatSnapshot(editor, unit, true, { removeStageUnitId: unit.id, activeId: '' });
        } else {
          dispatchStageMeta(editor, { removeStageUnitId: unit.id, activeId: '' });
        }
        handled = true;
      } else if (unit.kind === 'object') {
        if (Array.isArray(unit.blocks) && unit.blocks.length) {
          const tr = editor.state.tr.setMeta('skipRevision', true);
          const sorted = [...unit.blocks].sort((a, b) => b.from - a.from);
          for (const b of sorted) {
            const doc = tr.doc;
            const pos = Math.max(0, Math.min(b.from, doc.content.size - 1));
            const node = doc.nodeAt(pos);
            if (!node || !node.isBlock) continue;
            if (b.objectType && node.type.name !== b.objectType) continue;
            if (doc.childCount > 1) tr.delete(pos, pos + node.nodeSize);
            else tr.replaceWith(0, doc.content.size, editor.schema.nodes.paragraph.create());
          }
          tr.setMeta(aiDiffPluginKey, { removeStageUnitId: unit.id, activeId: '' });
          editor.view.dispatch(tr);
        } else {
          const range = locateObjectBlock(editor.state.doc, unit);
          if (range) {
            const tr = editor.state.tr.setMeta('skipRevision', true);
            if (tr.doc.childCount > 1) tr.delete(range.from, range.to);
            else tr.replaceWith(0, tr.doc.content.size, editor.schema.nodes.paragraph.create());
            tr.setMeta(aiDiffPluginKey, { removeStageUnitId: unit.id, activeId: '' });
            editor.view.dispatch(tr);
          } else {
            dispatchStageMeta(editor, { removeStageUnitId: unit.id, activeId: '' });
          }
        }
        handled = true;
      }
    }

    const contentIds = [...remainingIds];
    if (contentIds.length) {
      if (rejectAiHunk(editor, contentIds) > 0) handled = true;
    }

    return handled;
  }

  function acceptAll() {
    const editor = getEditor();
    let count = layoutUnits.length;
    layoutUnits = [];
    if (editor) {
      const pUnits = getPluginUnits(editor);
      const deleteIds = [];
      for (const u of pUnits) {
        const latest = getPluginUnits(editor).find(x => x.id === u.id) || u;
        if (latest.kind === 'replace_slice' && latest.previewOriginal) {
          applyReplaceSliceSnapshot(editor, latest, false);
        } else if (latest.kind === 'format' && latest.previewOriginal) {
          applyFormatSnapshot(editor, latest, false);
        } else if (latest.kind === 'delete_block') {
          deleteIds.push(latest.id);
        }
      }
      for (const id of deleteIds.reverse()) {
        const latest = getPluginUnits(editor).find(u => u.id === id);
        if (latest) commitDeleteBlockUnit(editor, latest, id);
      }
      count += pUnits.length;
      dispatchStageMeta(editor, { clearStageUnits: true, activeId: '' });
      count += acceptAllAiHunks(editor);
    }
    return count;
  }

  function rejectAll() {
    const editor = getEditor();
    let count = 0;

    if (editor) {
      const pluginUnits = [...getPluginUnits(editor)].reverse();
      for (const unit of pluginUnits) {
        if (rejectUnit(unit.id)) count++;
      }
      count += rejectAllAiHunks(editor);
    }

    if (layoutUnits.length) {
      const earliest = layoutUnits[0];
      const allHits = [...layoutUnits];
      count += layoutUnits.length;
      layoutUnits = [];
      if (earliest?.beforeLayout && host.setLayout) {
        const revertPatch = structuredClone(earliest.beforeLayout);
        for (const hit of allHits) {
          for (const key of Object.keys(hit?.afterPatch || {})) {
            if (!Object.hasOwn(revertPatch, key)) revertPatch[key] = null;
          }
        }
        host.setLayout({ ...revertPatch, applyTo: 'document' });
      }
    }
    return count;
  }

  function focusUnit(id, scroll = true) {
    const editor = getEditor();
    if (!editor) return;
    setActiveAiHunk(editor, id, scroll);
  }

  function canonicalizeValue(val, isLayout = false) {
    if (val === null || val === undefined) return undefined;
    if (Array.isArray(val)) {
      return val.map(item => {
        const c = canonicalizeValue(item, isLayout);
        return c === undefined ? null : c;
      });
    }
    if (typeof val === 'object') {
      const out = {};
      for (const key of Object.keys(val).sort()) {
        const raw = val[key];
        if (raw === null || raw === undefined) continue;
        if (isLayout) {
          if (raw === '') continue;
          if (key === 'pageNumber' && raw === 'none') continue;
          if (key === 'differentFirstPage' && raw === false) continue;
        }
        const c = canonicalizeValue(raw, isLayout);
        if (c !== undefined) out[key] = c;
      }
      return out;
    }
    return val;
  }

  function computeDocumentFingerprint(cleanContent, layout, docMeta) {
    return JSON.stringify([
      canonicalizeValue(cleanContent, false),
      canonicalizeValue(layout || {}, true),
      canonicalizeValue(docMeta?.notes || [], false),
      canonicalizeValue(docMeta?.comments || [], false),
      docMeta?.systemTemplateId || '',
    ]);
  }

  /**
   * @brief 在不惊动实时编辑器画布与待审阅卡片的前提下，构建一份已完整结算（剥离 aiChange 临时标记、落地 delete_block 删除、复位对比预览）的无损文档状态快照，供多步「还原到此」检查点使用。
   */
  function buildSettledDocumentSnapshot() {
    const editor = getEditor();
    const baseSnap = host.captureDocumentSnapshot?.();
    if (!editor?.state?.doc || !baseSnap) return null;

    const schema = editor.schema;
    const tr = new Transform(editor.state.doc);
    const pUnits = getPluginUnits(editor);
    const layoutOverrides = [];

    // 1. 若有处于「对比原样 (previewOriginal=true)」的单元，在离屏副本中复位至修改后状态
    const previewReplaceSlices = [];
    const previewFormatBlocks = [];
    for (const u of pUnits) {
      if (u.kind === 'replace_slice' && u.previewOriginal) {
        if (u.afterLayoutPatch) layoutOverrides.push(u.afterLayoutPatch);
        for (const sl of (u.slices || [])) previewReplaceSlices.push(sl);
      } else if (u.kind === 'format' && u.previewOriginal) {
        for (const b of (u.blocks || [])) previewFormatBlocks.push(b);
      }
    }
    previewReplaceSlices.sort((a, b) => b.from - a.from);
    for (const sl of previewReplaceSlices) {
      const doc = tr.doc;
      const maxSize = doc.content.size;
      const pmNodes = (sl.afterNodesJSON || []).map(j => {
        try { return schema.nodeFromJSON(j); } catch { return null; }
      }).filter(Boolean);
      let sPos = Math.max(0, Math.min(sl.from, maxSize));
      let ePos = Math.max(sPos, Math.min(sl.to, maxSize));
      if (ePos > sPos) {
        const $s = doc.resolve(Math.min(sPos, maxSize));
        const $e = doc.resolve(Math.min(Math.max(sPos, ePos - 1), maxSize));
        if ($s.depth >= 1) sPos = $s.before(1);
        if ($e.depth >= 1) ePos = $e.after(1);
      }
      if (pmNodes.length > 0) tr.replaceWith(sPos, ePos, pmNodes);
      else if (sPos === 0 && ePos >= doc.content.size) tr.replaceWith(0, doc.content.size, schema.nodes.paragraph.create());
      else if (ePos > sPos) tr.delete(sPos, ePos);
    }

    previewFormatBlocks.sort((a, b) => b.from - a.from);
    for (const snap of previewFormatBlocks) {
      const doc = tr.doc;
      if (!doc.content.size) break;
      const pos = Math.max(0, Math.min(snap.from, doc.content.size - 1));
      const node = doc.nodeAt(pos);
      if (!node) continue;
      if (snap.afterNodeJSON) {
        try {
          tr.replaceWith(pos, pos + node.nodeSize, schema.nodeFromJSON(snap.afterNodeJSON));
        } catch {}
      } else if (node.isTextblock && (snap.afterTypeName || snap.afterAttrs)) {
        const targetType = schema.nodes[snap.afterTypeName || snap.beforeTypeName] || node.type;
        tr.setNodeMarkup(pos, targetType, snap.afterAttrs || snap.beforeAttrs || {});
      }
    }

    // 2. 在离屏副本中落地尚未确认的 delete_block 顶层块删除
    const deletePositions = [];
    const seenDelFrom = new Set();
    for (const u of pUnits) {
      if (u.kind !== 'delete_block') continue;
      for (const b of (u.blocks || [])) {
        const mappedFrom = tr.mapping.map(b.from, 1);
        if (!seenDelFrom.has(mappedFrom)) {
          seenDelFrom.add(mappedFrom);
          deletePositions.push(mappedFrom);
        }
      }
    }
    deletePositions.sort((a, b) => b - a);
    for (const rawPos of deletePositions) {
      const doc = tr.doc;
      if (!doc.content.size) break;
      const pos = Math.max(0, Math.min(rawPos, doc.content.size - 1));
      const node = doc.nodeAt(pos);
      if (!node || !node.isBlock) continue;
      if (doc.childCount > 1) tr.delete(pos, pos + node.nodeSize);
      else tr.replaceWith(0, doc.content.size, schema.nodes.paragraph.create());
    }

    // 3. 剥离所有行内 aiChange 标记（删除 kind==='delete' 的残留旧词段，保留新文本并移除 aiChange mark）
    if (schema.marks.aiChange) {
      const wholeBlocksToRemove = [];
      tr.doc.forEach((node, offset) => {
        if (!node.isBlock) return;
        let hasDel = false;
        let hasOther = false;
        node.descendants(child => {
          if (!child.isInline) return;
          const m = child.marks.find(mk => mk.type.name === 'aiChange');
          if (m && m.attrs.kind === 'delete') hasDel = true;
          else if ((child.text && child.text.length > 0) || !child.isText) hasOther = true;
        });
        if (hasDel && !hasOther) wholeBlocksToRemove.push({ from: offset, to: offset + node.nodeSize });
      });
      for (const blk of wholeBlocksToRemove.reverse()) {
        if (tr.doc.childCount > 1) tr.delete(blk.from, blk.to);
        else tr.replaceWith(0, tr.doc.content.size, schema.nodes.paragraph.create());
      }

      const inlineDelSpans = [];
      tr.doc.descendants((node, pos) => {
        if (!node.isInline) return;
        const m = node.marks.find(mk => mk.type.name === 'aiChange');
        if (m && m.attrs.kind === 'delete') {
          const prev = inlineDelSpans.at(-1);
          if (prev && prev.to === pos) prev.to = pos + node.nodeSize;
          else inlineDelSpans.push({ from: pos, to: pos + node.nodeSize });
        }
      });
      for (const sp of inlineDelSpans.reverse()) {
        tr.delete(sp.from, sp.to);
      }
      if (tr.doc.content.size > 0) {
        tr.removeMark(0, tr.doc.content.size, schema.marks.aiChange);
      }
    }

    const cleanContent = tr.doc.toJSON();
    if (cleanContent.attrs) {
      cleanContent.attrs = { ...cleanContent.attrs };
      delete cleanContent.attrs.wordSectionLayout;
    }

    const mergedLayout = layoutOverrides.length
      ? Object.assign(structuredClone(baseSnap.layout || {}), ...layoutOverrides.map(p => structuredClone(p)))
      : baseSnap.layout;

    const settledDoc = {
      ...baseSnap,
      layout: mergedLayout,
      content: cleanContent,
    };

    const blockCount = tr.doc.childCount;
    const charCount = (tr.doc.textContent || '').trim().length;
    const fingerprint = computeDocumentFingerprint(cleanContent, mergedLayout, settledDoc);

    return {
      snapshot: settledDoc,
      blockCount,
      charCount,
      fingerprint,
    };
  }

  function hasPreviewOriginal() {
    const editor = getEditor();
    if (!editor) return false;
    return getPluginUnits(editor).some(u => Boolean(u.previewOriginal));
  }

  /**
   * @brief 构建当前画布「所见即所得」的真实即时文档指纹与快照（仅剥离临时 aiChange 包裹标记，不强制复位 previewOriginal，也不预删未确认的 delete_block），用于精确检测对比预览、撤销与手动修改。
   */
  function buildActualLiveSnapshot() {
    const editor = getEditor();
    const baseSnap = host.captureDocumentSnapshot?.();
    if (!editor?.state?.doc || !baseSnap) return null;

    const schema = editor.schema;
    const tr = new Transform(editor.state.doc);
    if (schema.marks.aiChange && tr.doc.content.size > 0) {
      tr.removeMark(0, tr.doc.content.size, schema.marks.aiChange);
    }

    const cleanContent = tr.doc.toJSON();
    if (cleanContent.attrs) {
      cleanContent.attrs = { ...cleanContent.attrs };
      delete cleanContent.attrs.wordSectionLayout;
    }

    const liveDoc = {
      ...baseSnap,
      content: cleanContent,
    };
    const blockCount = tr.doc.childCount;
    const charCount = (tr.doc.textContent || '').trim().length;
    const fingerprint = computeDocumentFingerprint(cleanContent, liveDoc.layout, liveDoc);

    return {
      snapshot: liveDoc,
      blockCount,
      charCount,
      fingerprint,
    };
  }

  function resetForNewDocument() {
    layoutUnits = [];
    const editor = getEditor();
    if (editor) dispatchStageMeta(editor, { clearStageUnits: true, activeId: '' });
  }

  return {
    stageObjectUnit,
    stageFormatUnit,
    stageReplaceSliceUnit,
    stageDeleteBlockUnit,
    stageNoteUnit,
    stageLayoutUnit,
    listPendingUnits,
    hasPending,
    hasPreviewOriginal,
    toggleCompareUnit,
    acceptUnit,
    rejectUnit,
    acceptAll,
    rejectAll,
    focusUnit,
    buildSettledDocumentSnapshot,
    buildActualLiveSnapshot,
    resetForNewDocument,
  };
}
