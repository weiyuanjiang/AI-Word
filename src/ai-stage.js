/** @file ai-stage.js
 *  @brief 统一 AI 变动块暂存器：支持 Cursor 风格连续区域自动合并、格式/表格「修改前 ↔ 修改后」画布原地实时对比、与 100% 无损接受/拒绝回滚。
 */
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

  function stageObjectUnit({ id = crypto.randomUUID(), objectType, objectId = '', from, to, summary, detail = '' }) {
    const editor = getEditor();
    if (!editor) return null;
    const unit = {
      id,
      kind: 'object',
      objectType,
      objectId,
      from,
      to,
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
          const formatMarkNames = ['bold', 'italic', 'strike', 'underline', 'wordUnderline', 'textStyle', 'highlight'];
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
    const units = getPluginUnits(editor).filter(u => u.kind === 'format' && ids.has(u.id));
    if (!units.length) return false;

    const nextPreviewOriginal = !units.some(u => u.previewOriginal);
    for (const unit of units) {
      applyFormatSnapshot(editor, unit, nextPreviewOriginal, {
        updateStageUnit: { id: unit.id, patch: { previewOriginal: nextPreviewOriginal } },
      });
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
          if (pluginUnit.kind === 'format' && pluginUnit.previewOriginal) {
            applyFormatSnapshot(editor, pluginUnit, false, { removeStageUnitId: id, activeId: '' });
          } else {
            dispatchStageMeta(editor, { removeStageUnitId: id, activeId: '' });
          }
          handled = true;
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
      if (earliest?.beforeLayout) host.setLayout({ ...earliest.beforeLayout, applyTo: 'document' });
      handled = true;
    }

    if (!editor) return handled;

    const remainingIds = new Set(ids);
    const pluginUnits = getPluginUnits(editor).filter(u => remainingIds.has(u.id)).reverse();
    for (const unit of pluginUnits) {
      remainingIds.delete(unit.id);
      if (unit.kind === 'delete_block') {
        /// 拒绝删除：只需清除待删除标记，保留原区块不动。
        dispatchStageMeta(editor, { removeStageUnitId: unit.id, activeId: '' });
        handled = true;
      } else if (unit.kind === 'format') {
        if (!unit.previewOriginal) {
          applyFormatSnapshot(editor, unit, true, { removeStageUnitId: unit.id, activeId: '' });
        } else {
          dispatchStageMeta(editor, { removeStageUnitId: unit.id, activeId: '' });
        }
        handled = true;
      } else if (unit.kind === 'object') {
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
        if (u.kind === 'format' && u.previewOriginal) {
          applyFormatSnapshot(editor, u, false);
        } else if (u.kind === 'delete_block') {
          deleteIds.push(u.id);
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
      count += layoutUnits.length;
      layoutUnits = [];
      if (earliest?.beforeLayout && host.setLayout) {
        host.setLayout({ ...earliest.beforeLayout, applyTo: 'document' });
      }
    }
    return count;
  }

  function focusUnit(id, scroll = true) {
    const editor = getEditor();
    if (!editor) return;
    setActiveAiHunk(editor, id, scroll);
  }

  function resetForNewDocument() {
    layoutUnits = [];
    const editor = getEditor();
    if (editor) dispatchStageMeta(editor, { clearStageUnits: true, activeId: '' });
  }

  return {
    stageObjectUnit,
    stageFormatUnit,
    stageDeleteBlockUnit,
    stageLayoutUnit,
    listPendingUnits,
    hasPending,
    toggleCompareUnit,
    acceptUnit,
    rejectUnit,
    acceptAll,
    rejectAll,
    focusUnit,
    resetForNewDocument,
  };
}
