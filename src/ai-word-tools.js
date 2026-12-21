/** @file ai-word-tools.js
 *  @brief 内置 Word MCP 工具中心（12 个标准 MCP Tool Schema 工具），让 AI 直接操作原生 Word 对象（页面版式、样式、章节、表格样式、图表、目录、提示框、精准改写与纯格式精排），所有修改进入统一块级暂存审阅层。
 */
import { normalizeChartModel } from './chart-model.js';
import {
  buildDiagramScene,
  buildNativeWordDiagramGroup,
  describeExistingDiagramNode,
  renderDiagramToPngDataUrl,
  renderSvgToPngDataUrl,
  transformExistingDiagramNode,
} from './ai-diagram.js';
import { marginPresets, pageSides, paperSizes } from './model.js';
import { buildRichHeaderFooterPatch, extractStoryRichConfig } from './header-footer-story.js';
import { buildTemplateStarterContent, compileTemplateAiRules, extractTemplateFromDocument } from './ai-template-trainer.js';
import { wrappingMode } from './object-layout.js';
import { normalizeContentControl } from './word-content-controls.js';
import { wordDirectorySettings } from './word-toc.js';
import { paragraphSpacingPresets } from './word-design.js';
import { evaluateWordTableFormula, isWordTableFormula } from './word-table-formulas.js';
import { nativeTableLook } from './word-table-styles.js';
import {
  aiDiffPluginKey,
  buildRunMarks,
  buildWordBlockNode,
  buildWordFloatingAttr,
  computeSmartTableLayout,
  evaluateSimpleWordTableFormula,
  expandWordBlockNodes,
  extractBaselineBeforeSlice,
  finalizeAiHunkStreaming,
  parseWordDropCapSpec,
  parseWordParagraphBorderSpec,
  setActiveAiHunk,
  splitParagraphNodeForDropCap,
  streamDiffIntoRange,
  streamSingleHunkBlocks,
  stripAiMarksFromNodeJSON,
} from './ai-diff.js';
import {
  wasmHasExplicitColorRequest,
  wasmSanitizeBlocksColors,
  wasmSanitizeWordColor,
} from './rust-wasm.js';

/**
 * @brief 枚举文档所有顶层块（段落、标题、表格、列表、目录、图表段落、分页符等），供只读检查与精准定位。
 */
export function listTopLevelBlocks(editor, { pageAt } = {}) {
  if (!editor?.state?.doc) return [];
  const list = [];
  let index = 0;
  editor.state.doc.forEach((node, offset) => {
    let chartTitle = '';
    let chartMetaDesc = '';
    let hasChart = false;
    let diagramTitle = '';
    let diagramMetaDesc = '';
    let hasNativeDiagram = false;
    let hasImageDiagram = false;
    let hasStandaloneTextBox = false;
    let textBoxSummary = '';
    let objectWrap = '';
    const equations = [];
    const controls = [];
    const fields = [];
    const bookmarks = [];
    node.descendants(child => {
      if (child.type.name === 'wordChart') {
        hasChart = true;
        chartTitle = child.attrs?.chartModel?.title || child.attrs?.objectName || '图表';
        objectWrap = wrappingMode(child.attrs);
        const info = describeExistingDiagramNode(child);
        if (info && info.width > 0) chartMetaDesc = ` (${info.width}×${info.height}px${objectWrap !== 'inline' ? `, 环绕:${objectWrap}` : ''})`;
      } else if (child.type.name === 'wordGroup' || child.type.name === 'wordSmartArt') {
        hasNativeDiagram = true;
        diagramTitle = child.attrs?.objectName || child.attrs?.alt || '流程图/框架图';
        objectWrap = wrappingMode(child.attrs);
        const info = describeExistingDiagramNode(child);
        if (info) {
          const nodesPreview = info.labels.length ? `, ${info.shapeCount}框: ${info.labels.slice(0, 14).join(' → ')}` : '';
          diagramMetaDesc = ` (${info.width}×${info.height}px${objectWrap !== 'inline' ? `, 环绕:${objectWrap}` : ''}${nodesPreview})`;
        }
      } else if (child.type.name === 'image') {
        hasImageDiagram = true;
        diagramTitle = child.attrs?.alt || child.attrs?.objectName || '图片';
        objectWrap = wrappingMode(child.attrs);
        const info = describeExistingDiagramNode(child);
        if (info && info.width > 0) {
          diagramMetaDesc = ` (${info.width}×${info.height}px${objectWrap !== 'inline' ? `, 环绕:${objectWrap}` : ''})`;
        }
      } else if (child.type.name === 'wordTextBox' && !hasNativeDiagram) {
        hasStandaloneTextBox = true;
        objectWrap = wrappingMode(child.attrs);
        const tbTitle = child.attrs?.objectName || child.attrs?.alt || '文本框';
        const tbText = String(child.attrs?.text || '').replace(/\s+/g, ' ').trim().slice(0, 90);
        const tbW = Math.round(Number(child.attrs?.width) || 230);
        const tbH = Math.round(Number(child.attrs?.height) || 96);
        textBoxSummary = `[文本框: ${tbTitle} (${tbW}×${tbH}px${objectWrap !== 'inline' ? `, 环绕:${objectWrap}` : ''})${tbText ? `: ${tbText}` : ''}]`;
      } else if (child.type.name === 'wordEquation' && child.attrs?.linear) {
        equations.push(child.attrs.linear);
      } else if (child.type.name === 'wordContentControl' && child.attrs?.control) {
        const c = child.attrs.control;
        controls.push({ kind: c.kind, name: c.name || undefined, text: c.text || '', checked: c.kind === 'checkbox' ? Boolean(c.checked) : undefined });
      } else if (child.type.name === 'wordField') {
        const instr = String(child.attrs?.instruction || '').trim();
        if (instr) fields.push({ instruction: instr, value: child.attrs?.value || '' });
      } else if (child.type.name === 'bookmark' && child.attrs?.name) {
        if (!bookmarks.includes(child.attrs.name)) bookmarks.push(child.attrs.name);
      }
    });
    let effectiveText = '';
    let deletedText = '';
    let hasInsertMark = false;
    let hasDeleteMark = false;
    let hasUnmarkedText = false;
    const isSpecialObjectBlock = hasChart || hasNativeDiagram || (hasImageDiagram && !node.textContent.trim()) || (hasStandaloneTextBox && node.childCount === 1);
    if (!isSpecialObjectBlock && node.type.name !== 'tableOfContents') {
      const collectText = (parent, joinWithNewline = false) => {
        parent.forEach((child, _off, idx) => {
          if (child.isText) {
            const aiMark = child.marks.find(m => m.type.name === 'aiChange');
            if (aiMark?.attrs?.kind === 'delete') {
              hasDeleteMark = true;
              deletedText += child.text;
            } else {
              if (aiMark?.attrs?.kind === 'insert') hasInsertMark = true;
              else if (child.text.length > 0) hasUnmarkedText = true;
              effectiveText += child.text;
            }
          } else if (child.type.name === 'hardBreak') {
            effectiveText += '\n';
          } else if (child.type.name === 'wordEquation' && child.attrs?.linear) {
            effectiveText += `[公式: ${child.attrs.linear}]`;
          } else if (child.type.name === 'wordContentControl' && child.attrs?.control) {
            const c = child.attrs.control;
            hasUnmarkedText = true;
            if (c.kind === 'checkbox') effectiveText += c.checked ? '☒' : '☐';
            else effectiveText += `[${c.name ? `${c.name}: ` : ''}${c.text || (c.kind === 'date' ? '日期控件' : c.kind === 'dropDownList' ? '下拉控件' : '填空控件')}]`;
          } else if (child.type.name === 'wordField') {
            const valStr = String(child.attrs?.value || '').trim();
            const instrStr = String(child.attrs?.instruction || '').trim();
            hasUnmarkedText = true;
            effectiveText += valStr || `[域: ${instrStr}]`;
          } else if (child.type.name === 'wordTextBox') {
            hasUnmarkedText = true;
            effectiveText += textBoxSummary || `[文本框: ${child.attrs?.text || ''}]`;
          } else if (child.isBlock) {
            if (idx > 0 && effectiveText && !effectiveText.endsWith('\n')) {
              effectiveText += joinWithNewline ? '\n' : '\t';
            }
            const nextNewline = child.type.name === 'orderedList'
              || child.type.name === 'bulletList'
              || child.type.name === 'listItem'
              || child.type.name === 'table';
            collectText(child, nextNewline);
          }
        });
      };
      const rootNewline = node.type.name === 'orderedList'
        || node.type.name === 'bulletList'
        || node.type.name === 'table';
      collectText(node, rootNewline);
    }
    const pendingChange = hasDeleteMark && !hasInsertMark && !hasUnmarkedText
      ? 'pending_delete'
      : hasInsertMark && hasDeleteMark
        ? 'pending_modify'
        : hasInsertMark && !hasUnmarkedText
          ? 'pending_insert'
          : (hasInsertMark || hasDeleteMark ? 'pending_modify' : null);

    const secInfo = node.type.name === 'pageBreak' && node.attrs?.section
      ? `, 页码=${node.attrs.section.pageNumberFormat || 'decimal'}${node.attrs.section.pageNumberStart != null ? `@${node.attrs.section.pageNumberStart}` : ''}, ${node.attrs.section.orientation || 'portrait'}`
      : '';
    const displayText = hasChart
      ? `[图表: ${chartTitle}${chartMetaDesc}]`
      : hasNativeDiagram
        ? `[Word原生流程图/框架图: ${diagramTitle}${diagramMetaDesc}]`
        : (hasImageDiagram && !effectiveText.trim())
          ? `[图片流程图/插图: ${diagramTitle}${diagramMetaDesc}]`
          : (hasStandaloneTextBox && node.childCount === 1)
            ? textBoxSummary
            : node.type.name === 'tableOfContents'
              ? '[自动目录]'
              : node.type.name === 'pageBreak'
                ? `[分页/分节符: ${node.attrs?.kind || 'page'}${secInfo}]`
                : (equations.length && !effectiveText.trim())
                  ? `[公式: ${equations.join('; ')}]`
                  : pendingChange === 'pending_delete'
                    ? `[待删除] ${deletedText.slice(0, 120)}`
                    : effectiveText;

    const firstText = node.isTextblock ? node.firstChild : null;
    const tsMark = firstText?.marks?.find(m => m.type.name === 'textStyle');
    const measuredPage = typeof pageAt === 'function' ? pageAt(offset) : null;
    list.push({
      index,
      from: offset,
      to: offset + node.nodeSize,
      innerFrom: node.isTextblock ? offset + 1 : offset,
      innerTo: node.isTextblock ? offset + node.nodeSize - 1 : offset + node.nodeSize,
      nodeType: hasChart
        ? 'wordChart'
        : hasNativeDiagram
          ? 'wordGroup'
          : (hasImageDiagram && !effectiveText.trim())
            ? 'image'
            : (hasStandaloneTextBox && node.childCount === 1)
              ? 'wordTextBox'
              : node.type.name,
      isTextblock: node.isTextblock,
      level: node.attrs?.level || null,
      page: Number.isInteger(measuredPage) && measuredPage >= 1 ? measuredPage : null,
      pageBreakBefore: Boolean(node.attrs?.pageBreakBefore),
      pageBreakAfter: Boolean(node.attrs?.pageBreakAfter),
      keepNext: Boolean(node.attrs?.keepNext),
      spaceBefore: node.attrs?.spaceBefore ?? null,
      spaceAfter: node.attrs?.spaceAfter ?? null,
      text: displayText,
      pendingChange,
      shade: node.attrs?.shade || null,
      align: node.attrs?.wordDistributed ? 'distributed' : (node.attrs?.textAlign || null),
      dropCap: node.attrs?.wordDropCap || null,
      firstLine: node.attrs?.firstLine || 0,
      lineHeight: node.attrs?.lineHeight || null,
      paragraphStyle: node.attrs?.paragraphStyle || null,
      wordStyleId: node.attrs?.wordStyleId || null,
      fontFamily: tsMark?.attrs?.fontFamily || null,
      fontSize: tsMark?.attrs?.fontSize || null,
      letterSpacing: tsMark?.attrs?.letterSpacing ?? null,
      wrapMode: objectWrap || undefined,
      controls: controls.length ? controls : undefined,
      fields: fields.length ? fields : undefined,
      bookmarks: bookmarks.length ? bookmarks : undefined,
      tableRows: node.type.name === 'table' ? node.childCount : undefined,
      tableStyle: node.type.name === 'table' ? (node.attrs?.wordTableStyleId || '') : undefined,
      chartTitle: hasChart ? chartTitle : undefined,
      node,
    });
    index++;
  });
  return list;
}

/**
 * @brief 将本轮工具调用中传入的快照块索引映射为当前最新块索引，彻底杜绝单轮并行多工具插入/替换后导致的块索引错位。
 */
function mapCtxIndex(ctx, idx) {
  if (!Number.isInteger(idx)) return idx;
  if (typeof ctx?.mapBlockIndex === 'function') return ctx.mapBlockIndex(idx);
  return idx;
}

function mapCtxIndices(ctx, indices) {
  if (!Array.isArray(indices)) return [];
  return [...new Set(indices.filter(Number.isInteger).map(i => mapCtxIndex(ctx, i)))];
}

/**
 * @brief 在表格写入或编辑后使用完整 Word 表格公式引擎重算所有计算域（支持 =B2*C2、=SUM(B2:D2)、=ROUND(...)、\# 数字格式开关等）。
 */
function refreshTableFormulasInEditor(editor, range = null) {
  if (!editor?.state?.doc) return;
  const updates = [];
  const doc = editor.state.doc;
  doc.descendants((node, pos) => {
    if (range && (pos < range.from || pos >= range.to)) return;
    if (node.type.name !== 'wordField' || !isWordTableFormula(node.attrs?.instruction)) return;
    const computed = evaluateWordTableFormula(doc, pos, node.attrs.instruction);
    if (computed !== null && computed !== node.attrs.value) {
      updates.push({ pos, attrs: { ...node.attrs, value: computed } });
    }
  });
  if (!updates.length) return;
  const tr = editor.state.tr.setMeta('skipRevision', true).setMeta('addToHistory', false);
  for (const u of updates) tr.setNodeMarkup(u.pos, undefined, u.attrs);
  editor.view.dispatch(tr);
}

/**
 * @brief 解析块级精确插入锚点（支持 beforeBlockIndex、afterBlockIndex 与 position: 'start' | 'end'，并自动映射同轮并行偏移）。
 */
function resolveBlockInsertAnchor(editor, args, ctx = null) {
  const existing = listTopLevelBlocks(editor);
  if (Number.isInteger(args?.beforeBlockIndex)) {
    const mapped = mapCtxIndex(ctx, args.beforeBlockIndex);
    if (mapped <= 0) return 0;
    const before = existing[mapped];
    return before ? before.from : editor.state.doc.content.size;
  }
  if (Number.isInteger(args?.afterBlockIndex)) {
    if (args.afterBlockIndex < 0) return 0;
    const mapped = mapCtxIndex(ctx, args.afterBlockIndex);
    const anchor = existing[mapped];
    return anchor ? anchor.to : editor.state.doc.content.size;
  }
  if (args?.position === 'start') return 0;
  return null;
}

/**
 * @brief 将给定位置解析为原子对象块级插入坐标（支持 'end' | 'start' | beforeBlockIndex | afterBlockIndex）。
 */
function resolveInsertPos(doc, { afterBlockIndex, beforeBlockIndex, position } = {}, ctx = null) {
  const blocks = [];
  doc.forEach((node, offset) => blocks.push({ from: offset, to: offset + node.nodeSize }));
  if (!doc.textContent.trim() && doc.childCount === 1) {
    return { replaceFrom: 0, replaceTo: doc.content.size };
  }
  if (Number.isInteger(beforeBlockIndex)) {
    const mapped = mapCtxIndex(ctx, beforeBlockIndex);
    if (mapped <= 0) return 0;
    if (mapped < blocks.length) return blocks[mapped].from;
    return doc.content.size;
  }
  if (Number.isInteger(afterBlockIndex)) {
    if (afterBlockIndex < 0) return 0;
    const mapped = mapCtxIndex(ctx, afterBlockIndex);
    if (mapped >= 0 && mapped < blocks.length) return blocks[mapped].to;
    return doc.content.size;
  }
  if (position === 'start') return 0;
  /// 若末尾是自动生成的空段落，原地替换它以避免多余空行。
  const last = doc.lastChild;
  if (last && last.type.name === 'paragraph' && last.content.size === 0 && doc.childCount > 1) {
    return { replaceFrom: doc.content.size - last.nodeSize, replaceTo: doc.content.size };
  }
  return doc.content.size;
}

/**
 * @brief 规范化图表子类型简写（允许模型传 column / bar / line / pie / area / doughnut 等直观名称）。
 */
function resolveChartSubtypeId(rawType) {
  const key = String(rawType || 'column').toLowerCase().trim();
  const alias = {
    column: 'column-clustered',
    'column-clustered': 'column-clustered',
    'column-stacked': 'column-stacked',
    bar: 'bar-clustered',
    'bar-clustered': 'bar-clustered',
    'bar-stacked': 'bar-stacked',
    line: 'line-standard-markers',
    'line-standard': 'line-standard',
    'line-markers': 'line-standard-markers',
    'line-standard-markers': 'line-standard-markers',
    pie: 'pie',
    doughnut: 'doughnut',
    area: 'area-standard',
    'area-standard': 'area-standard',
    'area-stacked': 'area-stacked',
    radar: 'radar-marker',
    funnel: 'funnel',
    waterfall: 'waterfall',
    combo: 'combo-line',
  };
  return alias[key] || 'column-clustered';
}

/**
 * @brief 将 ProseMirror 稀疏表格（含 colspan / rowspan 合并单元格）展开为与 word_edit_table 完全一致的稠密逻辑矩阵（R × C）。
 */
function extractDenseTableView(tableNode) {
  const rowCount = tableNode?.childCount || 0;
  const dense = Array.from({ length: rowCount }, () => []);
  const spans = [];
  let firstRowHeader = false;
  let maxCols = 0;

  for (let rIdx = 0; rIdx < rowCount; rIdx++) {
    const rowNode = tableNode.child(rIdx);
    let logicalCol = 0;
    for (let cIdx = 0; cIdx < rowNode.childCount; cIdx++) {
      while (dense[rIdx][logicalCol] !== undefined) logicalCol++;
      const cellNode = rowNode.child(cIdx);
      if (rIdx === 0 && cellNode.type.name === 'tableHeader') firstRowHeader = true;
      let cellStr = '';
      cellNode.descendants(leaf => {
        if (leaf.isText) cellStr += leaf.text;
        else if (leaf.type.name === 'wordField') cellStr += leaf.attrs?.value || `[域:${String(leaf.attrs?.instruction || '').trim()}]`;
        else if (leaf.type.name === 'wordContentControl') {
          const c = leaf.attrs?.control;
          cellStr += c?.kind === 'checkbox' ? (c.checked ? '☒' : '☐') : (c?.text || '');
        }
      });
      const text = cellStr.trim();
      const cs = Math.max(1, Number(cellNode.attrs?.colspan) || 1);
      const rs = Math.max(1, Number(cellNode.attrs?.rowspan) || 1);
      const td = cellNode.attrs?.textDirection;
      if (cs > 1 || rs > 1 || (td && td !== 'lrTb')) {
        spans.push({
          row: rIdx,
          col: logicalCol,
          ...(cs > 1 ? { colspan: cs } : {}),
          ...(rs > 1 ? { rowspan: rs } : {}),
          ...(td && td !== 'lrTb' ? { textDirection: td } : {}),
        });
      }
      for (let dr = 0; dr < rs && rIdx + dr < rowCount; dr++) {
        for (let dc = 0; dc < cs; dc++) {
          dense[rIdx + dr][logicalCol + dc] = dr === 0 && dc === 0 ? { text, origin: true } : { text: '', origin: false };
        }
      }
      maxCols = Math.max(maxCols, logicalCol + cs);
      logicalCol += cs;
    }
  }

  const allRows = dense.map(row => {
    const out = [];
    for (let c = 0; c < maxCols; c++) out.push(row[c]?.text ?? '');
    return out;
  });
  return { dense, allRows, spans, firstRowHeader, maxCols };
}
function hasExplicitColorRequest(userPrompt) {
  const wasmRes = wasmHasExplicitColorRequest(userPrompt);
  if (typeof wasmRes === 'boolean') return wasmRes;
  return /(蓝|红|绿|橙|紫|黄|粉|金|青|褐|棕|彩|配色|主题色|色系|标红|标蓝|标绿|颜色|高亮|醒目|着色|color|blue|red|green|orange|purple|yellow|pink|cyan|accent|highlight|theme)/i.test(String(userPrompt || ''));
}

function isNeutralHex(hex) {
  const m = String(hex || '').trim().match(/^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i);
  if (!m) return false;
  const r = parseInt(m[1], 16), g = parseInt(m[2], 16), b = parseInt(m[3], 16);
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  return max - min <= 34;
}

function sanitizeWordColor(color, userPrompt, fallback = '#111827') {
  if (!color) return fallback;
  const wasmColor = wasmSanitizeWordColor(color, userPrompt, fallback);
  if (wasmColor) return wasmColor;
  if (hasExplicitColorRequest(userPrompt) || isNeutralHex(color)) return color;
  return fallback;
}

function sanitizeBlocksColors(blocks, userPrompt) {
  const wasmBlocks = wasmSanitizeBlocksColors(blocks, userPrompt);
  if (wasmBlocks) return wasmBlocks;
  if (hasExplicitColorRequest(userPrompt)) return blocks;
  return (blocks || []).map(blk => {
    if (!blk || typeof blk !== 'object') return blk;
    if (blk.type === 'code' || blk.type === 'codeBlock') return blk;
    const next = { ...blk };
    if (next.color) next.color = sanitizeWordColor(next.color, userPrompt, '#111827');
    if (Array.isArray(next.runs)) {
      next.runs = next.runs.map(r => (r && typeof r === 'object' && r.color
        ? { ...r, color: sanitizeWordColor(r.color, userPrompt, '#111827') }
        : r));
    }
    if (Array.isArray(next.items)) {
      next.items = next.items.map(it => {
        if (!it || typeof it !== 'object') return it;
        const nItem = { ...it };
        if (nItem.color) nItem.color = sanitizeWordColor(nItem.color, userPrompt, '#111827');
        if (Array.isArray(nItem.runs)) {
          nItem.runs = nItem.runs.map(r => (r && typeof r === 'object' && r.color
            ? { ...r, color: sanitizeWordColor(r.color, userPrompt, '#111827') }
            : r));
        }
        return nItem;
      });
    }
    return next;
  });
}

/**
 * @brief 规范化表格样式预设：默认素雅克制的灰白细线表（clean_classic）与经典三线表（three_line），仅用户明确指定彩色时才用主题色表。
 */
function resolveTableStyleId(styleName, userPrompt = '') {
  const key = String(styleName || 'clean_classic').toLowerCase().trim();
  const presets = {
    clean_classic: 'clean_classic',
    classic: 'clean_classic',
    minimal: 'clean_classic',
    three_line: 'three_line',
    academic: 'three_line',
    cover_form: 'cover_form',
    form: 'cover_form',
    borderless: 'borderless',
    invisible: 'borderless',
    plain: 'TableGrid',
    grid: 'TableGrid',
    clean_grid: 'PlainTable1',
    accent_grid: 'GridTable4-Accent1',
    blue_grid: 'GridTable4-Accent1',
    modern_list: 'ListTable3-Accent1',
    list: 'ListTable1Light',
  };
  let resolved = presets[key] || (/^(GridTable|ListTable|PlainTable|TableGrid)/i.test(String(styleName || '')) ? String(styleName) : 'clean_classic');
  /// 用户未明确要求彩色表格时，阻止模型习惯性套用带 Accent 蓝色的花哨样式。
  if (!hasExplicitColorRequest(userPrompt) && /Accent\d/i.test(resolved)) {
    resolved = 'clean_classic';
  }
  return resolved;
}

function tableStyleLabel(styleId) {
  const map = {
    clean_classic: '素雅浅灰细线表',
    three_line: '经典三线表',
    cover_form: '双列下划线对齐表单',
    borderless: '无边框对齐布局表',
    PlainTable3: '经典三线表',
    TableGrid: '标准黑色细线表',
    PlainTable1: '极简浅灰网格表',
    'GridTable4-Accent1': '主题蓝网格表',
    'ListTable3-Accent1': '主题列表表',
    'ListTable4-Accent1': '现代列表表',
  };
  return map[styleId] || styleId || '默认表格';
}

/**
 * @brief 将目标旧块数组原地干净替换为新节点数组（绝不在页面残留红色删除线旧段落占用版面与推挤分页，原始基线完整存入 replace_slice 支持「⇄ 对比原样」与一键拒绝还原）。
 */
function replaceTargetBlocksInPlace(editor, ctx, { targets, newPmNodes, hunkId = crypto.randomUUID(), summary = '文档修改', detail = '原地替换', beforeLayoutPatch = null, afterLayoutPatch = null }) {
  const sorted = [...targets].sort((a, b) => a.from - b.from);
  const groups = [];
  for (const blk of sorted) {
    const last = groups.at(-1);
    if (last && blk.from === last.to) {
      last.to = blk.to;
      last.blocks.push(blk);
    } else {
      groups.push({ from: blk.from, to: blk.to, blocks: [blk] });
    }
  }

  const deletedText = sorted.map(b => b.text || '').filter(Boolean).join(' ').slice(0, 180);
  const insertedText = newPmNodes.map(n => n.textContent || '').filter(Boolean).join(' ').slice(0, 180);
  const added = newPmNodes.reduce((s, n) => s + (n.textContent?.length || 0), 0);
  const removed = sorted.reduce((s, b) => s + (b.text?.length || 0), 0);

  const slices = [];
  for (let gIdx = groups.length - 1; gIdx >= 0; gIdx--) {
    const grp = groups[gIdx];
    const { beforeNodesJSON, alignedFrom, alignedTo } = extractBaselineBeforeSlice(editor, grp.from, grp.to, { ignoreUnitId: hunkId });
    const replacement = gIdx === 0 ? newPmNodes : [];
    const tr = editor.state.tr.setMeta('skipRevision', true);
    let newSpan = 0;
    if (replacement.length > 0) {
      tr.replaceWith(alignedFrom, alignedTo, replacement);
      newSpan = replacement.reduce((sum, n) => sum + n.nodeSize, 0);
    } else if (alignedFrom === 0 && alignedTo >= tr.doc.content.size) {
      const emptyP = editor.schema.nodes.paragraph.create();
      tr.replaceWith(0, tr.doc.content.size, emptyP);
      newSpan = emptyP.nodeSize;
    } else {
      tr.delete(alignedFrom, alignedTo);
      newSpan = 0;
    }
    if (tr.docChanged) editor.view.dispatch(tr);

    const delta = newSpan - (alignedTo - alignedFrom);
    for (const prevSl of slices) {
      if (prevSl.from >= alignedTo) {
        prevSl.from += delta;
        prevSl.to += delta;
      }
    }
    slices.unshift({
      from: alignedFrom,
      to: alignedFrom + newSpan,
      beforeNodesJSON,
      afterNodesJSON: replacement.map(n => stripAiMarksFromNodeJSON(n.toJSON())),
    });
  }

  const unit = ctx.stage.stageReplaceSliceUnit({
    id: hunkId,
    slices,
    beforeLayoutPatch,
    afterLayoutPatch,
    summary,
    detail,
    beforeDesc: deletedText.slice(0, 72) || `原 ${targets.length} 个区块`,
    afterDesc: insertedText.slice(0, 72) || (newPmNodes.length ? `新 ${newPmNodes.length} 个区块` : '已移除'),
    added,
    removed,
    insertedText,
    deletedText,
  });
  return { unitId: unit?.id || hunkId, added, removed };
}

/**
 * @brief 自动识别文档开头已有的标题头/封面区块索引（在首个目录/章节标题/正文前），防止改版首页时重复前置插入第二份标题。
 */
function detectLeadingFrontTitleIndices(blocks, incomingTitle = '') {
  if (!Array.isArray(blocks) || !blocks.length) return [];
  const norm = s => String(s || '').replace(/\s+/g, '').toLowerCase();
  const normIncoming = norm(incomingTitle);
  const first = blocks[0];
  const firstLooksLikeTitle = first.paragraphStyle === 'title'
    || first.align === 'center'
    || (normIncoming.length >= 3 && norm(first.text).includes(normIncoming));
  if (!firstLooksLikeTitle) return [];

  const indices = [];
  for (let i = 0; i < Math.min(blocks.length, 9); i++) {
    const b = blocks[i];
    if (
      b.nodeType === 'tableOfContents'
      || b.nodeType === 'heading'
      || b.nodeType === 'bulletList'
      || b.nodeType === 'orderedList'
      || b.nodeType === 'wordChart'
      || b.nodeType === 'wordGroup'
      || b.nodeType === 'image'
    ) {
      break;
    }
    if (b.nodeType === 'pageBreak') {
      indices.push(b.index);
      break;
    }
    if (b.nodeType === 'table') {
      // 仅包含无灰底表头的窄宽封面信息表单表，遇到正文数据表则停止
      const firstCellType = b.node?.firstChild?.firstChild?.type?.name;
      const pct = b.node?.attrs?.preferredWidth?.value;
      if (firstCellType === 'tableCell' && Number(pct) > 0 && Number(pct) <= 85) {
        indices.push(b.index);
        continue;
      }
      break;
    }
    const isFrontPara = b.paragraphStyle === 'title'
      || b.paragraphStyle === 'subtitle'
      || (b.align === 'center' && (b.firstLine || 0) === 0 && String(b.text || '').length <= 140)
      || (!String(b.text || '').trim() && indices.length > 0);
    if (isFrontPara) {
      indices.push(b.index);
    } else {
      break;
    }
  }
  return indices;
}

/**
 * @brief 检测是否存在连续多行不等长「标签：值」误用普通居中段落（导致冒号与左右边界参差不齐）的典型排版失误。
 */
export function detectCoverFormMisalignment(blocks) {
  const warnings = [];
  const kvRegex = /^[\u4e00-\u9fa5A-Za-z\s\u3000]{2,10}[:：]\s*\S/;
  let run = [];
  const flushRun = () => {
    if (run.length >= 3) {
      const lengths = run.map(b => [...b.text.trim()].length);
      const minL = Math.min(...lengths);
      const maxL = Math.max(...lengths);
      if (maxL - minL >= 2) {
        warnings.push({
          startIndex: run[0].index,
          endIndex: run.at(-1).index,
          issue: `区块 [${run[0].index}..${run.at(-1).index}] 连续 ${run.length} 行「标签：内容」使用了普通居中段落（align:center），因各行总字数不同导致冒号、左标签与右值左右参差不齐。请改用原生双列对齐表格（如 word_insert_table({ style: "cover_form" | "borderless", replaceBlockIndices: [${run.map(b => b.index).join(', ')}], rows: [["标签：", "内容"], ...] })）使所有标签、冒号与内容列垂直严丝合缝对齐。`,
        });
      }
    }
    run = [];
  };
  for (const b of blocks) {
    if (b.nodeType === 'paragraph' && b.align === 'center' && kvRegex.test(String(b.text || '').trim())) {
      run.push(b);
    } else {
      flushRun();
    }
  }
  flushRun();
  return warnings;
}

function resolveTablePadding(padding) {
  if (padding === 'compact') return { top: 5, right: 8, bottom: 5, left: 8 };
  if (padding === 'relaxed') return { top: 11, right: 15, bottom: 11, left: 15 };
  return { top: 8, right: 12, bottom: 8, left: 12 };
}

/**
 * @brief 捕获某个文本块修改前的完整快照（用于 word_format_blocks 拒绝时 100% 精准回滚）。
 */
function captureTextBlockSnapshot(node, blockPos) {
  const beforeRuns = [];
  node.content.forEach(child => {
    if (child.isText) {
      beforeRuns.push({
        length: child.text.length,
        marks: child.marks.map(m => ({ type: m.type.name, attrs: { ...m.attrs } })),
      });
    } else if (child.isInline) {
      beforeRuns.push({ length: child.nodeSize, marks: [] });
    }
  });
  return {
    from: blockPos,
    to: blockPos + node.nodeSize,
    beforeTypeName: node.type.name,
    beforeAttrs: structuredClone(node.attrs || {}),
    beforeRuns,
  };
}

/**
 * @brief 内置 12 个标准 MCP Word 工具定义（可无缝扩展外部 MCP Tool）。
 */
export const WORD_MCP_TOOLS = [
  {
    name: 'word_get_document_state',
    label: '读取文档结构与页面设置',
    readOnly: true,
    description: '读取当前 Word 文档的页面纸张/边距/页眉页脚/页码/水印、标题大纲与对象数量统计。注意：对话开头的【当前 Word 文档状态】已包含纸张、页数、页眉与区块快照，仅在快照未覆盖且确需核查详细版式或批注统计时按需调用，无需重复读取已知信息。',
    inputSchema: {
      type: 'object',
      properties: {},
    },
    async execute(_args, ctx) {
      const editor = ctx.host.getEditor();
      const docMeta = ctx.host.getDocument?.() || {};
      const layout = docMeta.layout || {};
      const blocks = listTopLevelBlocks(editor);
      const outline = blocks
        .filter(b => b.nodeType === 'heading' || b.paragraphStyle === 'title')
        .map(b => ({ index: b.index, level: b.paragraphStyle === 'title' ? 0 : b.level, text: b.text.slice(0, 80) }));
      const fullText = editor.state.doc.textContent || '';
      const sel = editor.state.selection;
      const selectedText = !sel.empty ? editor.state.doc.textBetween(sel.from, sel.to, '\n').trim() : '';

      const notesList = Array.isArray(docMeta.notes) ? docMeta.notes : [];
      const comments = notesList.filter(n => n.kind === 'comment');
      const footnotes = notesList.filter(n => n.kind !== 'comment');

      return {
        ok: true,
        summary: `${blocks.length} 个区块 · ${fullText.trim().length} 字`,
        data: {
          title: docMeta.title || '未命名文档',
          isEmpty: !fullText.trim() && blocks.length <= 1,
          blockCount: blocks.length,
          charCount: fullText.trim().length,
          layout: {
            size: layout.size || 'A4',
            orientation: layout.orientation || 'portrait',
            margins: layout.margins || marginPresets.normal,
            columns: layout.columns || 1,
            header: layout.header || '',
            headerHasLogo: extractStoryRichConfig(layout, 'header', 'default').hasLogo,
            footer: layout.footer || '',
            footerHasLogo: extractStoryRichConfig(layout, 'footer', 'default').hasLogo,
            pageNumber: layout.pageNumber || '',
            pageNumberFormat: layout.pageNumberFormat || 'decimal',
            pageNumberStart: layout.pageNumberStart ?? null,
            differentFirstPage: Boolean(layout.differentFirstPage),
            evenAndOdd: Boolean(layout.evenAndOdd),
            pageBorder: Boolean(layout.border),
            lineNumbers: Boolean(layout.lineNumbers),
            verticalAlign: layout.verticalAlign || 'top',
            textDirection: layout.textDirection || 'lrTb',
            watermark: layout.watermark || '',
            paragraphSpacing: layout.paragraphSpacing || 'default',
          },
          outline,
          counts: {
            tables: blocks.filter(b => b.nodeType === 'table').length,
            charts: blocks.filter(b => b.nodeType === 'wordChart').length,
            diagrams: blocks.filter(b => b.nodeType === 'wordGroup' || b.nodeType === 'image').length,
            textBoxes: blocks.filter(b => b.nodeType === 'wordTextBox').length,
            controls: blocks.reduce((acc, b) => acc + (b.controls?.length || 0), 0),
            sections: 1 + blocks.filter(b => b.nodeType === 'pageBreak' && b.node?.attrs?.section).length,
            tocs: blocks.filter(b => b.nodeType === 'tableOfContents').length,
            comments: comments.length,
            footnotes: footnotes.length,
          },
          ...(notesList.length ? {
            notes: notesList.slice(0, 30).map(n => ({
              id: n.id,
              kind: n.kind,
              label: n.label || undefined,
              author: n.author || undefined,
              text: String(n.text || '').slice(0, 300),
            })),
          } : {}),
          selection: selectedText ? { from: sel.from, to: sel.to, text: selectedText.slice(0, 1200) } : null,
        },
      };
    },
  },

  {
    name: 'word_read_blocks',
    label: '读取段落与排版属性',
    readOnly: true,
    description: '按块索引范围读取 Word 文档中的段落、标题、列表、表格等详细文本与排版属性（字体、字号、对齐、首行缩进、行距、样式）。',
    inputSchema: {
      type: 'object',
      properties: {
        startIndex: { type: 'integer', description: '起始块索引（从 0 开始，默认 0）' },
        endIndex: { type: 'integer', description: '结束块索引（含，默认最多读取 40 个块）' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const blocks = listTopLevelBlocks(editor, { pageAt: ctx.host.getPageAtPos });
      const rawStart = Number.isInteger(args?.startIndex) ? mapCtxIndex(ctx, args.startIndex) : 0;
      const start = Math.max(0, Number(rawStart) || 0);
      const rawEnd = Number.isInteger(args?.endIndex) ? mapCtxIndex(ctx, args.endIndex) : start + 39;
      const end = Math.min(blocks.length - 1, rawEnd);
      const slice = blocks.slice(start, Math.max(start, end + 1)).map(b => {
        let tableData;
        if (b.nodeType === 'table' && b.node) {
          const { allRows, spans, firstRowHeader } = extractDenseTableView(b.node);
          tableData = firstRowHeader && allRows.length
            ? { headers: allRows[0], rows: allRows.slice(1), ...(spans.length ? { mergedOrStyledCells: spans } : {}) }
            : { headers: [], rows: allRows, ...(spans.length ? { mergedOrStyledCells: spans } : {}) };
        }
        return {
          index: b.index,
          nodeType: b.nodeType,
          level: b.level,
          page: b.page || undefined,
          pageBreakBefore: b.pageBreakBefore || undefined,
          pageBreakAfter: b.pageBreakAfter || undefined,
          keepNext: b.keepNext || undefined,
          spaceBefore: b.spaceBefore ?? undefined,
          spaceAfter: b.spaceAfter ?? undefined,
          text: b.text.slice(0, 4000),
          pendingChange: b.pendingChange || undefined,
          shade: b.shade || undefined,
          align: b.align,
          dropCap: b.dropCap || undefined,
          firstLine: b.firstLine,
          indentLeft: b.node?.attrs?.indentLeft || undefined,
          indentRight: b.node?.attrs?.indentRight || undefined,
          lineHeight: b.lineHeight,
          lineSpacingPoints: b.node?.attrs?.lineSpacingPoints || undefined,
          lineSpacingRule: b.node?.attrs?.lineSpacingRule || undefined,
          fontFamily: b.fontFamily,
          fontSize: b.fontSize,
          letterSpacing: b.letterSpacing ?? undefined,
          wrapMode: b.wrapMode || undefined,
          controls: b.controls || undefined,
          fields: b.fields || undefined,
          bookmarks: b.bookmarks || undefined,
          sectionLayout: b.nodeType === 'pageBreak' && b.node?.attrs?.section
            ? {
                orientation: b.node.attrs.section.orientation,
                columns: b.node.attrs.section.columns,
                pageNumberFormat: b.node.attrs.section.pageNumberFormat,
                pageNumberStart: b.node.attrs.section.pageNumberStart,
              }
            : undefined,
          paragraphStyle: b.paragraphStyle,
          tableRows: b.tableRows,
          tableStyle: b.tableStyle,
          ...(tableData ? { tableData } : {}),
        };
      });
      const layoutWarnings = detectCoverFormMisalignment(blocks.slice(start, Math.max(start, end + 1)));
      return {
        ok: true,
        summary: `已读取第 ${start}-${Math.max(start, start + slice.length - 1)} 块（共 ${blocks.length} 块）`,
        data: {
          totalBlocks: blocks.length,
          totalPages: ctx.host.getPageCount?.() || 1,
          ...(layoutWarnings.length ? { layoutDiagnostics: layoutWarnings } : {}),
          blocks: slice,
        },
      };
    },
  },

  {
    name: 'word_search_document',
    label: '全文检索关键词或正则',
    readOnly: true,
    description: '在整篇 Word 文档的所有区块（含正文段落、各级标题、列表条目、表格单元格及流程图文字）中快速搜索关键词或正则表达式，返回命中的精确块索引（blockIndex）、表格行列坐标与上下文摘要。适合在长文档中快速定位目标章节或条款。',
    inputSchema: {
      type: 'object',
      required: ['query'],
      properties: {
        query: { type: 'string', description: '要检索的关键词或正则表达式，如 "违约责任" 或 "202[4-6]年"' },
        isRegex: { type: 'boolean', description: '是否将 query 解析为正则表达式，默认 false' },
        caseSensitive: { type: 'boolean', description: '是否区分大小写，默认 false' },
        maxResults: { type: 'integer', description: '最多返回的命中区块数（1 ~ 100，默认 30）' },
      },
    },
    async execute(args, ctx) {
      const rawQuery = String(args?.query ?? '');
      if (!rawQuery.trim()) return { ok: false, error: 'query 不能为空' };
      const editor = ctx.host.getEditor();
      const blocks = listTopLevelBlocks(editor);
      const flags = args?.caseSensitive ? 'gu' : 'giu';
      let regex;
      try {
        const source = args?.isRegex ? rawQuery : rawQuery.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        regex = new RegExp(source, flags);
      } catch (err) {
        return { ok: false, error: `正则表达式语法错误：${err?.message || err}` };
      }

      const limit = Math.min(100, Math.max(1, Number(args?.maxResults) || 30));
      let totalMatches = 0;
      const matchedBlocks = [];

      for (const b of blocks) {
        const text = String(b.text || '');
        if (!text) continue;
        regex.lastIndex = 0;
        const hits = [...text.matchAll(regex)];
        if (!hits.length) continue;
        totalMatches += hits.length;

        if (matchedBlocks.length < limit) {
          const snippets = hits.slice(0, 4).map(m => {
            const idx = m.index || 0;
            const s = Math.max(0, idx - 28);
            const e = Math.min(text.length, idx + m[0].length + 36);
            return `${s > 0 ? '…' : ''}${text.slice(s, e).replace(/\s+/g, ' ')}${e < text.length ? '…' : ''}`;
          });
          let tableHits;
          if (b.nodeType === 'table' && b.node) {
            tableHits = [];
            const { dense, maxCols } = extractDenseTableView(b.node);
            for (let rIdx = 0; rIdx < dense.length; rIdx++) {
              for (let cIdx = 0; cIdx < maxCols; cIdx++) {
                const cell = dense[rIdx]?.[cIdx];
                if (!cell?.origin || !cell.text) continue;
                regex.lastIndex = 0;
                if (regex.test(cell.text) && tableHits.length < 12) {
                  tableHits.push({ row: rIdx, col: cIdx, text: cell.text.slice(0, 120) });
                }
              }
            }
          }
          matchedBlocks.push({
            blockIndex: b.index,
            nodeType: b.nodeType,
            level: b.level,
            matchCount: hits.length,
            snippets,
            ...(tableHits?.length ? { tableHits } : {}),
          });
        }
      }

      return {
        ok: true,
        summary: `检索「${rawQuery.slice(0, 14)}」命中 ${totalMatches} 处（${matchedBlocks.length} 块）`,
        data: {
          query: rawQuery,
          totalMatches,
          matchedBlockCount: matchedBlocks.length,
          matches: matchedBlocks,
        },
      };
    },
  },

  {
    name: 'word_set_page_layout',
    label: '设置 Word 页面、富媒体页眉页脚与 Logo',
    readOnly: false,
    description: '直接修改原生 Word 页面与版式设置：纸张尺寸、横纵向、页边距、分栏、段间距预设、页眉与页脚（原生支持在真正 Word 页眉/页脚 w:hdr / w:ftr 中嵌入矢量 SVG Logo 徽标或图片、左 Logo 右文字双栏对齐、页眉底部分隔细线）、页码位置、首页不同（differentFirstPage）、水印文字。实时生效于多页 A4 画布并随 .docx 原样导出到 word/header1.xml，支持一键拒绝回滚。',
    inputSchema: {
      type: 'object',
      properties: {
        size: { type: 'string', description: '纸张规格，如 A4、Letter、A3、A5、B5、16 开' },
        orientation: { type: 'string', enum: ['portrait', 'landscape'], description: '页面方向：portrait 纵向 / landscape 横向' },
        marginPreset: { type: 'string', enum: ['normal', 'narrow', 'moderate', 'wide', 'mirror'], description: 'Word 标准页边距预设' },
        margins: {
          type: 'object',
          description: '自定义页边距（单位毫米 mm）',
          properties: {
            top: { type: 'number' },
            bottom: { type: 'number' },
            left: { type: 'number' },
            right: { type: 'number' },
          },
        },
        columns: { type: 'integer', enum: [1, 2, 3], description: '分栏数（1/2/3）' },
        columnSeparator: { type: 'boolean', description: '可选：多栏排版时是否在栏间显示分隔竖线' },
        columnGap: { type: 'number', description: '可选：栏间距（磅 pt，默认 36）' },
        paragraphSpacing: { type: 'string', enum: ['default', 'none', 'compact', 'tight', 'open', 'relaxed', 'double'], description: 'Word 设计选项卡的全局段落间距预设' },
        pageColor: { type: 'string', description: '可选：页面背景色 hex（如 "#fffdf8"；默认 "#ffffff"）' },
        pageBorder: {
          type: 'object',
          description: '可选：Word 页面边框（w:pgBorders，常用于证书、封面外框、公文框）：{ style: "single"|"double"|"thick"|"dashed"|"none", width: 1.5, color: "#1f2937", display: "allPages"|"firstPage"|"notFirstPage", offset: "page"|"text", shadow: false }',
          properties: {
            style: { type: 'string', enum: ['none', 'single', 'double', 'thick', 'dashed', 'dotted'] },
            width: { type: 'number', description: '边框线宽（磅 pt，如 0.75 ~ 3）' },
            color: { type: 'string', description: '边框颜色 hex' },
            display: { type: 'string', enum: ['allPages', 'firstPage', 'notFirstPage'] },
            offset: { type: 'string', enum: ['page', 'text'] },
            shadow: { type: 'boolean' },
          },
        },
        lineNumbers: {
          type: 'object',
          description: '可选：Word 页面行号（w:lnNumType，常用于法律合同、专利说明书、审稿论文）：{ enabled: true, start: 1, countBy: 5, restart: "newPage"|"newSection"|"continuous" }',
          properties: {
            enabled: { type: 'boolean' },
            start: { type: 'integer' },
            countBy: { type: 'integer' },
            restart: { type: 'string', enum: ['newPage', 'newSection', 'continuous'] },
          },
        },
        verticalAlign: {
          type: 'string',
          enum: ['top', 'center', 'justify', 'bottom'],
          description: '可选：页面垂直对齐方式（如独立封面节可设为 center 垂直居中，默认 top）',
        },
        textDirection: {
          type: 'string',
          enum: ['lrTb', 'tbRl'],
          description: '可选：页面文字排列方向（lrTb 标准横排 / tbRl 古籍或牌匾竖排）',
        },
        headerDistance: { type: 'number', description: '可选：页眉距页面顶端距离（mm，默认 12.7）' },
        footerDistance: { type: 'number', description: '可选：页脚距页面底端距离（mm，默认 12.7）' },
        gutter: { type: 'number', description: '可选：装订线宽度（mm，默认 0）' },
        header: { type: 'string', description: '页眉主文本（当同时设置 headerLogoSvg 时可作为左侧品牌名或页眉文字）' },
        headerRightText: { type: 'string', description: '可选：页眉右侧对齐文字（配合左侧 Logo 或左侧主文字构成经典「左 Logo/标题 + 右章节/编号」双栏页眉）' },
        headerIncludeChapter: { type: 'boolean', description: '可选：是否在页眉右侧嵌入原生 Word 动态章节标题域（STYLEREF "Heading 1"，每页自动显示当前所在一级章节标题）' },
        headerAlign: { type: 'string', enum: ['left', 'center', 'right'], description: '可选：纯文字页眉对齐方式' },
        headerLogoSvg: {
          type: 'string',
          description: '可选：直接嵌入真正 Word 页眉（w:hdr）内的矢量 Logo / 图标徽标完整 <svg viewBox="...">...</svg> 源码（系统自动 3× 超清光栅化为透明底 PNG 嵌入每页页眉，并随 .docx 写入 word/header1.xml；切勿把页眉 Logo 塞进正文段落！）',
        },
        headerLogoDataUrl: {
          type: 'string',
          description: '可选：直接嵌入页眉的 PNG/JPEG data:image/... 图片地址（例如复用文档中已有的 Logo 图片）',
        },
        headerLogoUploadedIndex: {
          type: 'integer',
          description: '可选：直接将用户在本次对话中发送/粘贴的第 N 张图片（0 为第 1 张）嵌入页眉作为 Logo，无需复述 base64',
        },
        headerLogoPosition: {
          type: 'string',
          enum: ['left', 'center', 'right'],
          description: '页眉 Logo 对齐位置，默认 left（左 Logo + 右文字）',
        },
        headerLogoHeight: {
          type: 'number',
          description: '页眉 Logo 显示高度 px（推荐 18 ~ 36，默认 24，宽度按宽高比自动计算）',
        },
        headerDivider: {
          type: 'boolean',
          description: '是否在页眉底部显示精致分隔横线（带 Logo 时默认 true）',
        },
        clearHeaderLogo: {
          type: 'boolean',
          description: '可选：传 true 移除页眉中的 Logo 图片',
        },
        footer: { type: 'string', description: '页脚主文本' },
        footerRightText: { type: 'string', description: '可选：页脚右侧文字' },
        footerAlign: { type: 'string', enum: ['left', 'center', 'right'], description: '可选：页脚对齐方式' },
        footerLogoSvg: { type: 'string', description: '可选：嵌入页脚（w:ftr）的矢量 Logo <svg>...</svg> 源码' },
        footerLogoDataUrl: { type: 'string', description: '可选：嵌入页脚的 PNG/JPEG dataURL 图片' },
        footerLogoUploadedIndex: { type: 'integer', description: '可选：直接将用户在本次对话中发送/粘贴的第 N 张图片（0 为第 1 张）嵌入页脚作为 Logo' },
        footerLogoHeight: { type: 'number', description: '页脚 Logo 高度 px，默认 20' },
        footerDivider: { type: 'boolean', description: '是否在页脚顶部显示分隔细线' },
        clearFooterLogo: { type: 'boolean', description: '可选：传 true 移除页脚 Logo 图片' },
        pageNumber: { type: 'string', enum: ['none', 'header', 'footer'], description: '页码位置：footer 页脚 / header 页眉 / none 不显示' },
        pageNumberStyle: {
          type: 'string',
          enum: ['plain', 'page_x', 'page_x_of_y'],
          description: '可选：页码呈现样式：plain 纯数字（1）/ page_x（第 1 页）/ page_x_of_y（第 1 页 共 N 页，基于原生 PAGE + NUMPAGES 双域）',
        },
        pageNumberFormat: {
          type: 'string',
          enum: ['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter'],
          description: '可选：页码数字编号格式（w:pgNumType）：decimal（1,2,3）/ upperRoman（I,II,III，常用于目录节）/ lowerRoman（i,ii,iii）/ upperLetter（A,B,C）/ lowerLetter（a,b,c）',
        },
        pageNumberStart: {
          type: 'integer',
          description: '可选：本节起始页码（如传 1 从第 1 页重新编号；传 -1 则续前节编号）',
        },
        differentFirstPage: { type: 'boolean', description: '首页不同（开启后第 1 页封面不显示页眉与页脚页码，第 2 页起正常显示带 Logo 页眉与页码；若希望第 1 页也显示该页眉则传 false）' },
        evenAndOdd: { type: 'boolean', description: '可选：奇偶页不同（书籍双面排版时开启，配合 evenHeader / evenFooter 设置偶数页页眉页脚）' },
        evenHeader: { type: 'string', description: '可选：开启 evenAndOdd 时的偶数页页眉文本' },
        evenFooter: { type: 'string', description: '可选：开启 evenAndOdd 时的偶数页页脚文本' },
        watermark: { type: 'string', description: '页面水印文本（传空字符串清除水印）' },
        summary: { type: 'string', description: '简短的中文变动摘要，如「设置带 Logo 图标与细线的双栏页眉」' },
      },
    },
    async execute(args, ctx) {
      const docMeta = ctx.host.getDocument?.();
      if (!docMeta || !ctx.host.setLayout) {
        return { ok: false, error: '当前文档暂不支持页面设置' };
      }
      const beforeLayout = {
        differentFirstPage: false,
        headerVariants: null,
        footerVariants: null,
        nativeSection: null,
        ...structuredClone(docMeta.layout || {}),
      };
      const patch = {};
      const descParts = [];

      if (args?.size) {
        const matchedSize = Object.keys(paperSizes).find(
          k => k.replace(/\s+/g, '').toLowerCase() === String(args.size).replace(/\s+/g, '').toLowerCase(),
        );
        if (matchedSize) {
          patch.size = matchedSize;
          descParts.push(matchedSize);
        }
      }
      if (['portrait', 'landscape'].includes(args?.orientation)) {
        patch.orientation = args.orientation;
        descParts.push(args.orientation === 'landscape' ? '横向' : '纵向');
      }
      if (args?.marginPreset && Object.hasOwn(marginPresets, args.marginPreset)) {
        patch.margins = { ...marginPresets[args.marginPreset] };
        descParts.push(`页边距:${args.marginPreset}`);
      }
      if (args?.margins && typeof args.margins === 'object') {
        patch.margins = { ...(patch.margins || beforeLayout.margins || marginPresets.normal) };
        for (const side of ['top', 'right', 'bottom', 'left']) {
          if (Number.isFinite(Number(args.margins[side]))) patch.margins[side] = Number(args.margins[side]);
        }
        descParts.push('自定义边距');
      }
      if ([1, 2, 3, 4].includes(Number(args?.columns))) {
        patch.columns = Math.min(3, Number(args.columns));
        descParts.push(`${patch.columns}栏`);
      }
      if (typeof args?.columnSeparator === 'boolean' || Number.isFinite(Number(args?.columnGap))) {
        patch.columnFormat = {
          ...(beforeLayout.columnFormat || {}),
          ...(typeof args?.columnSeparator === 'boolean' ? { separator: args.columnSeparator } : {}),
          ...(Number.isFinite(Number(args?.columnGap)) ? { gap: Math.max(0, Math.min(144, Number(args.columnGap))) } : {}),
        };
        if (args?.columnSeparator) descParts.push('栏间分隔线');
      }
      if (args?.paragraphSpacing && Object.hasOwn(paragraphSpacingPresets, args.paragraphSpacing)) {
        patch.paragraphSpacing = args.paragraphSpacing;
      }
      if (typeof args?.pageColor === 'string' && /^#[0-9a-f]{6}$/i.test(args.pageColor.trim())) {
        patch.color = args.pageColor.trim().toLowerCase();
        descParts.push(`页面底色${patch.color}`);
      }
      if (args?.pageBorder !== undefined) {
        const pb = args.pageBorder;
        const isObj = pb && typeof pb === 'object';
        const isOffPb = pb === false || pb === 'none' || pb === 'false' || pb === '' || (isObj && (pb.enabled === false || pb.style === 'none'));
        if (isOffPb) {
          patch.border = false;
          patch.pageBorder = null;
          descParts.push('移除页面边框');
        } else {
          const rawStyle = isObj ? String(pb.style || 'single') : String(pb);
          const style = ['single', 'double', 'thick', 'dashed', 'dotted', 'dashSmallGap', 'triple'].includes(rawStyle)
            ? (rawStyle === 'dashed' ? 'dashSmallGap' : rawStyle)
            : 'single';
          const width = isObj && Number.isFinite(Number(pb.width)) ? Math.max(0.25, Math.min(12, Number(pb.width))) : (style === 'double' ? 1.5 : style === 'thick' ? 2.25 : 0.75);
          const rawColor = isObj && typeof pb.color === 'string' ? pb.color.trim() : '#334155';
          const color = /^#[0-9a-f]{6}$/i.test(rawColor) ? sanitizeWordColor(rawColor, ctx.userPrompt, '#334155') : '#334155';
          const edge = { style, width, color, spacing: 24, ...(isObj && pb.shadow ? { shadow: true } : {}) };
          patch.border = true;
          patch.pageBorder = {
            sides: Object.fromEntries(pageSides.map(s => [s, edge])),
            offset: isObj && pb.offset === 'text' ? 'text' : 'page',
            display: isObj && ['allPages', 'firstPage', 'notFirstPage'].includes(pb.display) ? pb.display : 'allPages',
            zOrder: 'front',
          };
          descParts.push('页面外框');
        }
      }
      if (args?.lineNumbers !== undefined) {
        const ln = args.lineNumbers;
        const enabled = typeof ln === 'object' ? ln?.enabled !== false : Boolean(ln);
        patch.lineNumbers = enabled;
        if (enabled) {
          patch.lineNumbering = {
            start: Math.max(1, Math.trunc(Number(ln?.start) || 1)),
            countBy: Math.max(1, Math.trunc(Number(ln?.countBy) || 1)),
            restart: ['newPage', 'newSection', 'continuous'].includes(ln?.restart) ? ln.restart : 'newPage',
            distance: null,
          };
          descParts.push('页面行号');
        } else {
          patch.lineNumbering = null;
          descParts.push('关闭行号');
        }
      }
      if (['top', 'center', 'justify', 'bottom'].includes(args?.verticalAlign)) {
        patch.verticalAlign = args.verticalAlign;
        descParts.push(`垂直${args.verticalAlign === 'center' ? '居中' : args.verticalAlign}`);
      }
      if (['lrTb', 'tbRl'].includes(args?.textDirection)) {
        patch.textDirection = args.textDirection;
        descParts.push(args.textDirection === 'tbRl' ? '竖排文字' : '横排文字');
      }
      for (const [distKey, label] of [['headerDistance', '页眉距边'], ['footerDistance', '页脚距边'], ['gutter', '装订线']]) {
        if (Number.isFinite(Number(args?.[distKey])) && Number(args[distKey]) >= 0) {
          patch[distKey] = Number(args[distKey]);
          descParts.push(`${label}${patch[distKey]}mm`);
        }
      }
      if (['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter'].includes(args?.pageNumberFormat)) {
        patch.pageNumberFormat = args.pageNumberFormat;
        descParts.push(`页码格式:${args.pageNumberFormat}`);
      }
      if (Number.isInteger(args?.pageNumberStart)) {
        patch.pageNumberStart = args.pageNumberStart < 0 ? null : Math.max(0, args.pageNumberStart);
        descParts.push(patch.pageNumberStart == null ? '页码续前节' : `起始页码:${patch.pageNumberStart}`);
      }
      if (typeof args?.pageNumber === 'string') {
        const raw = args.pageNumber.toLowerCase();
        patch.pageNumber = raw.includes('header') || raw.includes('top')
          ? 'header'
          : (raw === 'none' || raw === '')
            ? ''
            : 'footer';
        if (patch.pageNumber) descParts.push(patch.pageNumber === 'footer' ? '页脚页码' : '页眉页码');
      } else if (args?.pageNumberStyle && !beforeLayout.pageNumber) {
        patch.pageNumber = 'footer';
        descParts.push('页脚页码');
      }

      const workingLayout = { ...beforeLayout, ...patch };
      const effPageNumTarget = patch.pageNumber !== undefined ? patch.pageNumber : (beforeLayout.pageNumber || '');
      const hasRichHeaderArgs = args?.headerLogoSvg !== undefined
        || args?.headerLogoDataUrl !== undefined
        || Number.isInteger(args?.headerLogoUploadedIndex)
        || args?.headerRightText !== undefined
        || args?.headerIncludeChapter !== undefined
        || args?.headerAlign !== undefined
        || args?.headerDivider !== undefined
        || args?.headerLogoPosition !== undefined
        || args?.headerLogoHeight !== undefined
        || args?.clearHeaderLogo === true
        || (args?.pageNumberStyle && effPageNumTarget === 'header');
      const existingHeaderRich = extractStoryRichConfig(beforeLayout, 'header', 'default');

      if (hasRichHeaderArgs || (typeof args?.header === 'string' && existingHeaderRich.hasRichStory)) {
        let hLogoSrc;
        let hLogoW;
        let hLogoH = Number(args?.headerLogoHeight) > 0 ? Math.min(56, Math.max(14, Math.round(Number(args.headerLogoHeight)))) : undefined;
        if (Number.isInteger(args?.headerLogoUploadedIndex) && ctx.uploadedImages?.[args.headerLogoUploadedIndex]?.dataUrl) {
          const up = ctx.uploadedImages[args.headerLogoUploadedIndex];
          const targetH = hLogoH || 24;
          const ratio = (up.width > 0 && up.height > 0) ? (up.width / up.height) : 1;
          hLogoSrc = up.dataUrl;
          hLogoH = targetH;
          hLogoW = Math.max(14, Math.round(targetH * ratio));
          descParts.push('页眉用户上传Logo');
        } else if (typeof args?.headerLogoSvg === 'string' && args.headerLogoSvg.trim()) {
          const targetH = hLogoH || 24;
          const rendered = await renderSvgToPngDataUrl(args.headerLogoSvg, { height: targetH, transparent: true });
          hLogoSrc = rendered.dataUrl;
          hLogoW = rendered.width;
          hLogoH = rendered.height;
          descParts.push('页眉矢量Logo');
        } else if (typeof args?.headerLogoDataUrl === 'string' && /^data:image\//i.test(args.headerLogoDataUrl.trim())) {
          hLogoSrc = args.headerLogoDataUrl.trim();
          hLogoH = hLogoH || 24;
          descParts.push('页眉Logo图片');
        }
        if (args?.headerIncludeChapter) descParts.push('动态章节标题页眉');
        const richHeaderPatch = buildRichHeaderFooterPatch(workingLayout, {
          kind: 'header',
          variant: 'default',
          ...(typeof args?.header === 'string' ? { text: args.header.slice(0, 300) } : {}),
          ...(typeof args?.headerRightText === 'string' ? { rightText: args.headerRightText.slice(0, 200) } : {}),
          ...(typeof args?.headerIncludeChapter === 'boolean' ? { includeChapter: args.headerIncludeChapter } : {}),
          ...(args?.headerAlign ? { align: args.headerAlign } : {}),
          ...(hLogoSrc !== undefined ? { logoSrc: hLogoSrc } : {}),
          ...(hLogoW !== undefined ? { logoWidth: hLogoW } : {}),
          ...(hLogoH !== undefined ? { logoHeight: hLogoH } : {}),
          ...(args?.headerLogoPosition ? { logoPosition: args.headerLogoPosition } : {}),
          ...(typeof args?.headerDivider === 'boolean' ? { divider: args.headerDivider } : {}),
          ...(patch.pageNumber !== undefined ? { pageNumber: patch.pageNumber === 'header' } : {}),
          ...(args?.pageNumberStyle && effPageNumTarget === 'header' ? { pageNumberStyle: args.pageNumberStyle } : {}),
          clearLogo: Boolean(args?.clearHeaderLogo),
        });
        Object.assign(patch, richHeaderPatch);
        Object.assign(workingLayout, richHeaderPatch);
      } else if (typeof args?.header === 'string') {
        patch.header = args.header.slice(0, 300);
        if (patch.header) descParts.push(`页眉「${patch.header.slice(0, 14)}」`);
      }

      const hasRichFooterArgs = args?.footerLogoSvg !== undefined
        || args?.footerLogoDataUrl !== undefined
        || Number.isInteger(args?.footerLogoUploadedIndex)
        || args?.footerRightText !== undefined
        || args?.footerAlign !== undefined
        || args?.footerDivider !== undefined
        || args?.footerLogoHeight !== undefined
        || args?.clearFooterLogo === true
        || (args?.pageNumberStyle && effPageNumTarget !== 'header')
        || (effPageNumTarget === 'footer' && Boolean((typeof args?.footer === 'string' ? args.footer : beforeLayout.footer || '').trim()));
      const existingFooterRich = extractStoryRichConfig(beforeLayout, 'footer', 'default');

      if (hasRichFooterArgs || (typeof args?.footer === 'string' && existingFooterRich.hasRichStory)) {
        let fLogoSrc;
        let fLogoW;
        let fLogoH = Number(args?.footerLogoHeight) > 0 ? Math.min(48, Math.max(12, Math.round(Number(args.footerLogoHeight)))) : undefined;
        if (Number.isInteger(args?.footerLogoUploadedIndex) && ctx.uploadedImages?.[args.footerLogoUploadedIndex]?.dataUrl) {
          const up = ctx.uploadedImages[args.footerLogoUploadedIndex];
          const targetH = fLogoH || 20;
          const ratio = (up.width > 0 && up.height > 0) ? (up.width / up.height) : 1;
          fLogoSrc = up.dataUrl;
          fLogoH = targetH;
          fLogoW = Math.max(12, Math.round(targetH * ratio));
          descParts.push('页脚用户上传Logo');
        } else if (typeof args?.footerLogoSvg === 'string' && args.footerLogoSvg.trim()) {
          const targetH = fLogoH || 20;
          const rendered = await renderSvgToPngDataUrl(args.footerLogoSvg, { height: targetH, transparent: true });
          fLogoSrc = rendered.dataUrl;
          fLogoW = rendered.width;
          fLogoH = rendered.height;
          descParts.push('页脚Logo');
        } else if (typeof args?.footerLogoDataUrl === 'string' && /^data:image\//i.test(args.footerLogoDataUrl.trim())) {
          fLogoSrc = args.footerLogoDataUrl.trim();
          fLogoH = fLogoH || 20;
          descParts.push('页脚图片');
        }
        if (args?.pageNumberStyle === 'page_x_of_y') descParts.push('第X页共Y页');
        const richFooterPatch = buildRichHeaderFooterPatch(workingLayout, {
          kind: 'footer',
          variant: 'default',
          ...(typeof args?.footer === 'string' ? { text: args.footer.slice(0, 300) } : {}),
          ...(typeof args?.footerRightText === 'string' ? { rightText: args.footerRightText.slice(0, 200) } : {}),
          ...(args?.footerAlign ? { align: args.footerAlign } : {}),
          ...(fLogoSrc !== undefined ? { logoSrc: fLogoSrc } : {}),
          ...(fLogoW !== undefined ? { logoWidth: fLogoW } : {}),
          ...(fLogoH !== undefined ? { logoHeight: fLogoH } : {}),
          ...(typeof args?.footerDivider === 'boolean' ? { divider: args.footerDivider } : {}),
          ...(patch.pageNumber !== undefined ? { pageNumber: patch.pageNumber === 'footer' } : {}),
          ...(args?.pageNumberStyle && effPageNumTarget !== 'header' ? { pageNumberStyle: args.pageNumberStyle } : {}),
          clearLogo: Boolean(args?.clearFooterLogo),
        });
        Object.assign(patch, richFooterPatch);
        Object.assign(workingLayout, richFooterPatch);
      } else if (typeof args?.footer === 'string') {
        patch.footer = args.footer.slice(0, 300);
        if (patch.footer) descParts.push(`页脚「${patch.footer.slice(0, 14)}」`);
      }
      if (typeof args?.differentFirstPage === 'boolean') {
        patch.differentFirstPage = args.differentFirstPage;
        descParts.push(args.differentFirstPage ? '首页不显示页眉页码' : '取消首页不同');
      }
      if (typeof args?.evenAndOdd === 'boolean') {
        patch.evenAndOdd = args.evenAndOdd;
        descParts.push(args.evenAndOdd ? '奇偶页不同' : '取消奇偶页不同');
      }
      if (typeof args?.evenHeader === 'string') {
        const ehPatch = buildRichHeaderFooterPatch(workingLayout, {
          kind: 'header',
          variant: 'even',
          text: args.evenHeader.slice(0, 300),
          pageNumber: effPageNumTarget === 'header',
        });
        Object.assign(patch, ehPatch);
        Object.assign(workingLayout, ehPatch);
        patch.evenAndOdd = true;
      }
      if (typeof args?.evenFooter === 'string') {
        const efPatch = buildRichHeaderFooterPatch(workingLayout, {
          kind: 'footer',
          variant: 'even',
          text: args.evenFooter.slice(0, 300),
          pageNumber: effPageNumTarget === 'footer',
        });
        Object.assign(patch, efPatch);
        Object.assign(workingLayout, efPatch);
        patch.evenAndOdd = true;
      }
      if (typeof args?.watermark === 'string') {
        patch.watermark = args.watermark.slice(0, 60);
        if (patch.watermark) descParts.push(`水印「${patch.watermark}」`);
      }

      if (!Object.keys(patch).length) {
        return { ok: true, summary: '页面参数无变化', data: { applied: false } };
      }

      ctx.host.setLayout({ ...patch, applyTo: 'document' });
      const summary = args?.summary || (descParts.length ? `页面版式 · ${descParts.slice(0, 3).join(' / ')}` : '页面版式设置');
      const unit = ctx.stage.stageLayoutUnit({
        beforeLayout,
        afterPatch: patch,
        summary,
        detail: descParts.join(' · '),
      });

      return {
        ok: true,
        summary,
        unitId: unit.id,
        data: { applied: true, patch, unitId: unit.id },
      };
    },
  },

  {
    name: 'word_insert_title_block',
    label: '写入或原地替换文档标题头/扉页区块',
    readOnly: false,
    description: '写入或原地替换文档开头的标题头或独立扉页/封面区块（支持上方引导标题 overline、主标题 title、副标题 subtitle、单行元信息 meta 或多行双列下划线对齐字段表 fields、独立成页 standalonePage）。注意：改版已有文档开头标题区时请传入 replaceBlockIndices 原地替换旧块，若需更自由的多段/表格/分隔组合版面也可直接调用 word_insert_section(replaceBlockIndices:[...]) 自由编排。',
    inputSchema: {
      type: 'object',
      required: ['title'],
      properties: {
        overline: {
          type: 'string',
          description: '可选：主标题上方的引导行或文种大类标题（支持多行用 \\n 分隔）',
        },
        overlineFontSize: { type: 'string', description: '可选：overline 字号，如 18pt、24pt' },
        title: { type: 'string', description: '文档主标题纯文本' },
        subtitle: { type: 'string', description: '可选副标题' },
        meta: { type: 'string', description: '可选单行元信息' },
        fields: {
          type: 'array',
          description: '可选：居中双列下划线对齐字段表（每项为 [标签, 内容] 数组，左列标签与冒号垂直对齐、右列带下划线，适合任意需要纵向对齐的多行键值信息）',
          items: {
            type: 'array',
            items: { type: 'string' },
          },
        },
        align: { type: 'string', enum: ['center', 'left'], description: '对齐方式，默认 center' },
        fontFamily: { type: 'string', description: '主标题字体，如 黑体、小标宋、宋体、微软雅黑' },
        fontSize: { type: 'string', description: '主标题字号，如 20pt、22pt、26pt' },
        color: { type: 'string', description: '主标题十六进制颜色，默认 #111827（沉稳深黑）' },
        spaceBefore: { type: 'number', description: '可选：标题区顶部段前间距（磅）' },
        spaceAfter: { type: 'number', description: '可选：主/副标题与下方组件之间的段后间距（磅）' },
        divider: { type: 'boolean', description: '是否在末尾添加细灰底线，默认 false' },
        standalonePage: { type: 'boolean', description: '可选：是否让该标题/扉页区块独立占一页' },
        differentFirstPage: { type: 'boolean', description: '可选：当独立占第 1 页时是否同时开启「首页不同」以隐藏首页页眉页码' },
        replaceBlockIndices: {
          type: 'array',
          items: { type: 'integer' },
          description: '可选：要原地替换的已有块索引数组（如 [0, 1, 2]），原地干净替换且不产生重复标题',
        },
        position: { type: 'string', enum: ['start', 'end'], description: '可选：插入位置，默认 start' },
        beforeBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之前' },
        afterBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之后' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const docMeta = ctx.host.getDocument?.() || {};
      const existingBlocks = listTopLevelBlocks(editor);
      const hasExistingContent = Boolean(editor.state.doc.textContent.trim());
      const titleColor = sanitizeWordColor(args?.color, ctx.userPrompt, '#111827');
      const align = args?.align || 'center';
      const hasFields = Array.isArray(args?.fields) && args.fields.length > 0;
      const standalone = Boolean(args?.standalonePage);
      const blocks = [];

      const overlineLines = String(args?.overline || '')
        .split(/\r?\n/)
        .map(s => s.trim())
        .filter(Boolean);
      overlineLines.forEach((line, idx) => {
        blocks.push({
          type: 'paragraph',
          align,
          spaceBefore: idx === 0 ? (Number(args?.spaceBefore) || (standalone ? 36 : 8)) : 6,
          spaceAfter: idx === overlineLines.length - 1 ? 32 : 8,
          lineHeight: 1.35,
          runs: [{
            text: line,
            fontFamily: args?.fontFamily || '黑体',
            fontSize: args?.overlineFontSize || '22pt',
            bold: true,
            color: '#111827',
          }],
        });
      });

      const hasSub = Boolean(String(args?.subtitle || '').trim());
      blocks.push({
        type: 'title',
        text: String(args?.title || '').trim(),
        align,
        fontFamily: args?.fontFamily || '黑体',
        fontSize: args?.fontSize || '22pt',
        color: titleColor,
        lineHeight: 1.38,
        ...(overlineLines.length === 0 && (args?.spaceBefore != null || standalone)
          ? { spaceBefore: Number(args?.spaceBefore) || (standalone ? 42 : 0) }
          : {}),
        ...(!hasSub && (args?.spaceAfter != null || hasFields)
          ? { spaceAfter: Number(args?.spaceAfter) || (hasFields ? 48 : 10) }
          : {}),
      });

      if (hasSub) {
        blocks.push({
          type: 'subtitle',
          text: String(args.subtitle).trim(),
          align,
          ...(args?.spaceAfter != null || hasFields
            ? { spaceAfter: Number(args?.spaceAfter) || (hasFields ? 44 : 10) }
            : {}),
        });
      }

      if (args?.meta) {
        blocks.push({
          type: 'paragraph',
          align,
          spaceAfter: hasFields ? 24 : 10,
          lineHeight: 1.35,
          runs: [{ text: String(args.meta).trim(), fontSize: '10.5pt', color: '#4b5563' }],
        });
      }

      if (hasFields) {
        const normalizedRows = args.fields
          .filter(r => Array.isArray(r) && r.length >= 1 && String(r[0] ?? '').trim())
          .map(r => [String(r[0] ?? '').trim(), String(r[1] ?? '').trim()]);
        if (normalizedRows.length) {
          blocks.push({
            type: 'table',
            tableStyle: 'cover_form',
            widthPct: 66,
            fontFamily: '宋体',
            fontSize: '13.5pt',
            rowHeight: 36,
            rows: normalizedRows,
          });
        }
      }

      if (args?.divider === true && blocks.at(-1)?.type !== 'table') {
        const last = blocks.at(-1);
        last.paragraphBorders = {
          bottom: { style: 'single', size: 6, space: 6, color: 'd1d5db' },
        };
        last.spaceAfter = 14;
      }

      let replaceIndices = mapCtxIndices(ctx, args?.replaceBlockIndices).sort((a, b) => a - b);
      const hasExplicitAnchor = Number.isInteger(args?.beforeBlockIndex)
        || Number.isInteger(args?.afterBlockIndex)
        || args?.position === 'end';
      if (!replaceIndices.length && hasExistingContent && !hasExplicitAnchor) {
        replaceIndices = detectLeadingFrontTitleIndices(existingBlocks, args?.title);
      }

      let atPos = resolveBlockInsertAnchor(editor, args, ctx);
      if (atPos == null && hasExistingContent && args?.position !== 'end') {
        atPos = 0;
      }
      if (standalone) {
        const startsAtDocTop = replaceIndices.length ? replaceIndices[0] === 0 : (!atPos || atPos === 0);
        if (!startsAtDocTop) blocks[0].pageBreakBefore = true;
        blocks.at(-1).pageBreakAfter = true;
      }

      let beforeLayoutPatch = null;
      let afterLayoutPatch = null;
      const wantDiffFirst = args?.differentFirstPage === true
        || (standalone && args?.differentFirstPage !== false && Boolean(docMeta.layout?.header || docMeta.layout?.footer || docMeta.layout?.pageNumber));
      if (wantDiffFirst && ctx.host.setLayout && !docMeta.layout?.differentFirstPage) {
        beforeLayoutPatch = { differentFirstPage: false };
        afterLayoutPatch = { differentFirstPage: true };
        ctx.host.setLayout({ differentFirstPage: true, applyTo: 'document' });
      }

      const summary = `${standalone ? '独立扉页/封面' : '文档标题'} · ${String(args?.title || '').slice(0, 14)}`;

      if (replaceIndices.length) {
        const targets = replaceIndices.map(i => existingBlocks[i]).filter(Boolean);
        if (targets.length) {
          const hunkId = crypto.randomUUID();
          const builtNodes = blocks.map(blk => buildWordBlockNode(editor.schema, blk, null)).filter(Boolean);
          const rep = replaceTargetBlocksInPlace(editor, ctx, {
            targets,
            newPmNodes: builtNodes,
            hunkId,
            summary,
            detail: `原地替换旧块 [${targets.map(t => t.index).join(',')}]`,
            beforeLayoutPatch,
            afterLayoutPatch,
          });
          return {
            ok: true,
            summary,
            unitId: rep.unitId,
            data: {
              hunkId: rep.unitId,
              replacedBlockIndices: targets.map(t => t.index),
              standalonePage: standalone,
              differentFirstPage: Boolean(afterLayoutPatch?.differentFirstPage || docMeta.layout?.differentFirstPage),
            },
          };
        }
      }

      const res = await streamSingleHunkBlocks(editor, {
        blocks,
        summary,
        atPos,
        signal: ctx.signal,
        speedMs: ctx.speedMs ?? 2,
      });
      return {
        ok: true,
        summary,
        unitId: res.hunkId,
        data: {
          hunkId: res.hunkId,
          added: res.added,
          standalonePage: standalone,
        },
      };
    },
  },

  {
    name: 'word_insert_toc',
    label: '插入 Word 原生自动目录',
    readOnly: false,
    description: '在文档中插入真正的 Microsoft Word 自动目录节点（tableOfContents），会自动联动文档中的 Heading 1-3 标题并带页码前导符。支持单块接受/拒绝。',
    inputSchema: {
      type: 'object',
      properties: {
        title: { type: 'string', enum: ['目录', '内容'], description: '目录标题，默认「目录」' },
        levels: { type: 'integer', description: '显示标题级别 1-6，默认 3' },
        standalonePage: { type: 'boolean', description: '可选：是否让目录单独占一页（自动同时开启目录前与目录后分页，使目录独立成页，绝不与封面标题或正文混排）' },
        replaceBlockIndices: { type: 'array', items: { type: 'integer' }, description: '可选：要原地替换为自动目录的已有块索引数组' },
        position: { type: 'string', enum: ['start', 'end'], description: '可选：插入到文档开头（start）或末尾（end）' },
        beforeBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之前（如传 0 插入到文档最前，或传首个一级标题索引插入到正文前）' },
        afterBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之后；不传则追加在文末' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const tocType = editor.schema.nodes.tableOfContents;
      if (!tocType) return { ok: false, error: '当前编辑器未启用自动目录节点' };
      const settings = wordDirectorySettings({
        title: args?.title === '内容' ? '内容' : '目录',
        levels: Number(args?.levels) || 3,
      });
      const standalone = args?.standalonePage === true;
      const summary = `自动目录（1-${settings.levels} 级）${standalone ? ' · 独占一页' : ''}`;
      const replaceIndices = mapCtxIndices(ctx, args?.replaceBlockIndices).sort((a, b) => a - b);
      if (replaceIndices.length) {
        const existing = listTopLevelBlocks(editor);
        const targets = replaceIndices.map(i => existing[i]).filter(Boolean);
        if (targets.length) {
          const tocNode = tocType.create({
            settings,
            ...(standalone && targets[0].index > 0 ? { pageBreakBefore: true } : {}),
            ...(standalone ? { pageBreakAfter: true } : {}),
          });
          const rep = replaceTargetBlocksInPlace(editor, ctx, {
            targets,
            newPmNodes: [tocNode],
            summary,
            detail: '原地替换为原生自动目录',
          });
          return { ok: true, summary, unitId: rep.unitId, data: { unitId: rep.unitId, settings } };
        }
      }
      const posInfo = resolveInsertPos(editor.state.doc, {
        afterBlockIndex: args?.afterBlockIndex,
        beforeBlockIndex: args?.beforeBlockIndex,
        position: args?.position,
      }, ctx);
      const targetPos = typeof posInfo === 'object' ? posInfo.replaceFrom : posInfo;
      const tocNode = tocType.create({
        settings,
        ...(standalone && targetPos > 0 ? { pageBreakBefore: true } : {}),
        ...(standalone ? { pageBreakAfter: true } : {}),
      });
      const tr = editor.state.tr.setMeta('skipRevision', true);
      let insertedFrom = 0;
      if (typeof posInfo === 'object') {
        insertedFrom = posInfo.replaceFrom;
        tr.replaceWith(posInfo.replaceFrom, posInfo.replaceTo, tocNode);
      } else {
        insertedFrom = posInfo;
        tr.insert(posInfo, tocNode);
      }
      editor.view.dispatch(tr);

      const unit = ctx.stage.stageObjectUnit({
        objectType: 'tableOfContents',
        from: insertedFrom,
        to: insertedFrom + tocNode.nodeSize,
        summary,
        detail: '原生 Word 自动目录',
      });
      return { ok: true, summary, unitId: unit.id, data: { unitId: unit.id, settings } };
    },
  },

  {
    name: 'word_insert_section',
    label: '写入原生 Word 章节区块',
    readOnly: false,
    description: '向 Word 文档写入或原地替换为一个完整的专业区块/章节（包含原生 Heading 标题、首行缩进正文段落、行内加粗/颜色 runs、原生无序/编号列表、提示框、代码块 code）。整节作为【1 个逻辑变动块】流式呈现，块尾带「拒绝/接受」栏。若需把已有列表/段落替换为新结构（如把编号列表改为 ①②③ 段落或代码块），直接传 replaceBlockIndices 即可一次性原地完成，严禁在文本中出现 Markdown 符号（#、**、``` 等）。',
    inputSchema: {
      type: 'object',
      required: ['blocks'],
      properties: {
        sectionTitle: { type: 'string', description: '该区块简短摘要名称（显示在块尾审阅栏）' },
        replaceBlockIndices: {
          type: 'array',
          items: { type: 'integer' },
          description: '可选：要原地替换的旧块索引数组（自动将旧块标记待删并在原位置紧邻插入新块，自动合并为 1 个审阅块，无需另调 word_delete_blocks）',
        },
        afterBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之后；不传则顺序追加在文末' },
        beforeBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之前' },
        blocks: {
          type: 'array',
          description: '本章节的结构化 Word 块列表',
          items: {
            type: 'object',
            required: ['type'],
            properties: {
              type: {
                type: 'string',
                enum: ['heading', 'paragraph', 'title', 'subtitle', 'bulletList', 'orderedList', 'callout', 'quote', 'code', 'table', 'textbox', 'equation', 'pageBreak', 'divider'],
              },
              level: { type: 'integer', description: 'heading 标题级别 1-6' },
              text: { type: 'string', description: '纯文本内容（多行代码或文本框可用 \\n 换行）' },
              expression: { type: 'string', description: '仅 equation 公式块使用：Office 线性数学表达式，如 "x=(-b+sqrt(b^2-4ac))/(2a)" 或 "sum(i=1,n,a_i^2)"' },
              number: { type: 'string', description: '仅 equation 公式块可选：公式编号，如 "(1)"' },
              kind: { type: 'string', enum: ['page', 'column', 'section', 'continuousSection'], description: '仅 pageBreak 使用：分页/分栏/分节类型，默认 page' },
              theme: { type: 'string', enum: ['light', 'dark'], description: 'code 代码块主题：dark 深黑底白字 / light 浅灰底深色字' },
              shade: { type: 'string', description: '可选段落底纹十六进制色，如 #1e1e1e 或 #f4f6f8' },
              align: { type: 'string', enum: ['left', 'center', 'right', 'justify', 'distributed'], description: '对齐方式（distributed 为中文分散对齐）' },
              dropCap: { type: 'string', description: '可选：首字下沉（"drop" 下沉3行 / "drop:4" 下沉4行 / "margin" 悬挂下沉 / "none"）' },
              borderBottom: { type: 'string', description: '可选：段落底线（支持 "#1f2937"、"double:#dc2626" 公文双红线、"thick:#dc2626" 或 "none"）' },
              borderBox: { type: 'string', description: '可选：段落四周边框（"true" / "#hex" / "double:#hex" / "none"）' },
              firstLine: { type: 'number', description: '首行缩进磅值（中文正文常用 24~32；传负值如 -21 表示悬挂缩进）' },
              hanging: { type: 'number', description: '可选：悬挂缩进正磅值（如参考文献传 21）' },
              indentLeft: { type: 'number', description: '可选：左缩进磅值' },
              indentRight: { type: 'number', description: '可选：右缩进磅值' },
              lineHeight: { type: 'number', description: '多倍行距，如 1.5' },
              lineSpacingPoints: { type: 'number', description: '可选：固定值/最小值行距磅值（如公文常用 28）' },
              lineSpacingRule: { type: 'string', enum: ['exact', 'atLeast'], description: '配合 lineSpacingPoints 使用：exact 固定值 / atLeast 最小值' },
              spaceBefore: { type: 'number', description: '可选：段前间距（磅）' },
              spaceAfter: { type: 'number', description: '可选：段后间距（磅）' },
              keepNext: { type: 'boolean', description: '与下段同页' },
              keepLines: { type: 'boolean', description: '可选：段中不分页' },
              pageBreakBefore: { type: 'boolean', description: '段前分页' },
              pageBreakAfter: { type: 'boolean', description: '段后分页' },
              fontFamily: { type: 'string', description: '字体，如 宋体、仿宋、黑体、楷体、微软雅黑、Times New Roman' },
              fontSize: { type: 'string', description: '字号，如 12pt、14pt、16pt' },
              letterSpacing: { type: 'number', description: '可选：字符间距磅值（如封面/公文标题字距加宽 3~6）' },
              color: { type: 'string', description: '十六进制颜色' },
              bold: { type: 'boolean' },
              italic: { type: 'boolean' },
              underlineStyle: { type: 'string', enum: ['single', 'double', 'thick', 'dotted', 'dash', 'wave'], description: '可选：下划线线型' },
              underlineColor: { type: 'string', description: '可选：下划线颜色 hex' },
              numberStyle: { type: 'string', enum: ['1', '1-paren', 'a-paren', 'A', 'a', 'I', 'i', 'chinese', 'chinese-paren'], description: 'orderedList 编号样式' },
              multilevelStyle: { type: 'string', enum: ['decimal', 'dotted', 'outline', 'article'], description: '可选：orderedList 多级列表编号样式（如 decimal 1 / 1.1 / 1.1.1）' },
              bulletStyle: { type: 'string', enum: ['disc', 'circle', 'square', 'diamond', 'check', 'arrow', 'star'], description: 'bulletList 项目符号样式' },
              shapeType: { type: 'string', enum: ['rect', 'roundRect', 'ellipse', 'diamond', 'chevron'], description: '仅 type="textbox" 可选：文本框形状' },
              width: { type: 'number', description: '仅 type="textbox" 可选：文本框宽度 px（默认 240）' },
              height: { type: 'number', description: '仅 type="textbox" 可选：文本框高度 px' },
              fill: { type: 'string', description: '仅 type="textbox" 可选：文本框填充色 hex' },
              borderColor: { type: 'string', description: '仅 type="textbox" 可选：文本框边框色 hex' },
              wrapMode: { type: 'string', enum: ['inline', 'square', 'tight', 'topAndBottom', 'behind', 'inFront'], description: '仅 type="textbox" 可选：文字环绕方式（如 square 四周型绕排）' },
              floatAlign: { type: 'string', enum: ['left', 'center', 'right'], description: '仅 type="textbox" 且浮动环绕时可选：水平停靠位置' },
              runs: {
                type: 'array',
                description: '精细行内片段（支持局部加粗/斜体/多线型下划线/字间距/高亮/上下标/颜色/超链接 href/行内公式 equation/动态域 field/交互表单内容控件 control/书签锚点 bookmark）',
                items: {
                  type: 'object',
                  properties: {
                    text: { type: 'string' },
                    equation: { type: 'string', description: '可选：嵌入行内的原生可编辑数学公式表达式，如 "E=mc^2"' },
                    field: { type: 'string', description: '可选：原生 Word 动态域指令（w:fldSimple），如 "PAGE"、"NUMPAGES"、"DATE"、"TIME"、"TITLE"、"AUTHOR"、"STYLEREF \\"Heading 1\\""、"SEQ 图"' },
                    control: {
                      type: 'object',
                      description: '可选：原生 Word 交互式内容控件（w:sdt，用于表单/清单/合同填空）：{ kind: "checkbox"|"text"|"dropDownList"|"comboBox"|"date", text: "默认值或占位提示", checked: false, name: "标签名", items: ["选项A", "选项B"] }',
                      properties: {
                        kind: { type: 'string', enum: ['checkbox', 'text', 'dropDownList', 'comboBox', 'date'] },
                        text: { type: 'string' },
                        checked: { type: 'boolean' },
                        name: { type: 'string' },
                        items: { type: 'array', items: { type: 'string' } },
                      },
                    },
                    checkbox: { type: 'boolean', description: '可选快捷属性：传 false 插入未勾选原生复选框 ☐，传 true 插入已勾选复选框 ☒' },
                    bookmark: { type: 'string', description: '可选：在此位置插入原生 Word 书签锚点名（可配合其他 run 的 href: "#书签名" 实现点击跳转交叉引用）' },
                    href: { type: 'string', description: '可选：原生 Word 可点击超链接 URL（"https://..."、"mailto:..." 或文档内书签 "#书签名"）' },
                    bold: { type: 'boolean' },
                    italic: { type: 'boolean' },
                    underline: { type: 'boolean' },
                    underlineStyle: { type: 'string', enum: ['single', 'double', 'thick', 'dotted', 'dash', 'wave'] },
                    underlineColor: { type: 'string' },
                    strike: { type: 'boolean' },
                    superscript: { type: 'boolean' },
                    subscript: { type: 'boolean' },
                    letterSpacing: { type: 'number' },
                    characterBorder: { type: 'boolean' },
                    highlight: { type: 'string', description: '荧光笔高亮底色 hex，如 "#fef08a"' },
                    color: { type: 'string' },
                    fontFamily: { type: 'string' },
                    fontSize: { type: 'string' },
                  },
                },
              },
              items: {
                type: 'array',
                description: 'bulletList / orderedList 列表条目（传入 { boldPrefix, text, runs, children } 对象，也兼容纯字符串）',
                items: {
                  type: 'object',
                  properties: {
                    boldPrefix: { type: 'string', description: '条目开头的加粗小标题' },
                    text: { type: 'string', description: '条目正文' },
                    runs: {
                      type: 'array',
                      items: {
                        type: 'object',
                        properties: {
                          text: { type: 'string' },
                          bold: { type: 'boolean' },
                          italic: { type: 'boolean' },
                          underline: { type: 'boolean' },
                          color: { type: 'string' },
                          href: { type: 'string' },
                          equation: { type: 'string' },
                        },
                      },
                    },
                    children: {
                      type: 'array',
                      description: '嵌套下一级子列表条目',
                      items: {
                        type: 'object',
                        properties: {
                          boldPrefix: { type: 'string' },
                          text: { type: 'string' },
                        },
                      },
                    },
                  },
                },
              },
              headers: { type: 'array', description: '仅 type="table" 使用：表头数组（无表头表单/布局表可省略）', items: { type: 'string' } },
              rows: { type: 'array', description: '仅 type="table" 使用：二维数据行数组（单元格支持字符串或以 "=" 开头的表格公式如 "=SUM(ABOVE)" / "=B2*C2"）', items: { type: 'array', items: { type: 'string' } } },
              tableStyle: { type: 'string', enum: ['clean_classic', 'three_line', 'cover_form', 'borderless', 'plain'], description: '仅 type="table" 使用：clean_classic / three_line / cover_form（双列下划线表单）/ borderless（无边框多列对齐布局表，如签章栏、双栏元信息）' },
              widthPct: { type: 'number', description: '仅 type="table" 可选：表格占版心宽度百分比（25~100）' },
              columnWidths: { type: 'array', items: { type: 'number' }, description: '仅 type="table" 可选：各列宽度权重数组' },
              columnAligns: { type: 'array', items: { type: 'string', enum: ['left', 'center', 'right'] }, description: '仅 type="table" 可选：各列对齐数组' },
              rowHeight: { type: 'number', description: '仅 type="table" 可选：最小行高 px' },
              tone: { type: 'string', enum: ['info', 'tip', 'warning', 'note'], description: 'callout 色调' },
              title: { type: 'string', description: 'callout 前缀标题' },
            },
          },
        },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const rawBlocks = sanitizeBlocksColors(Array.isArray(args?.blocks) ? args.blocks : [], ctx.userPrompt);
      if (!rawBlocks.length) return { ok: false, error: 'blocks 不能为空' };

      const firstHeading = rawBlocks.find(b => b.type === 'heading')?.text;
      const summary = String(args?.sectionTitle || firstHeading || 'Word 章节').slice(0, 22);
      const hunkId = crypto.randomUUID();

      const replaceIndices = mapCtxIndices(ctx, args?.replaceBlockIndices).sort((a, b) => a - b);
      if (replaceIndices.length) {
        const existing = listTopLevelBlocks(editor);
        const targets = replaceIndices.map(i => existing[i]).filter(Boolean);
        if (targets.length) {
          const builtNodes = rawBlocks.flatMap(blk => expandWordBlockNodes(editor.schema, blk, null));
          const rep = replaceTargetBlocksInPlace(editor, ctx, {
            targets,
            newPmNodes: builtNodes,
            hunkId,
            summary,
            detail: '原地替换区块',
          });
          refreshTableFormulasInEditor(editor);
          const latestBlocks = listTopLevelBlocks(editor, { pageAt: ctx.host.getPageAtPos });
          return {
            ok: true,
            summary,
            unitId: rep.unitId,
            data: {
              hunkId: rep.unitId,
              added: rep.added,
              removed: rep.removed,
              blockCount: builtNodes.length,
              replacedCount: targets.length,
              totalBlocks: latestBlocks.length,
              totalPages: ctx.host.getPageCount?.() || 1,
              hint: '已在原位干净替换为新区块（旧块无残影占高），无需再调用 word_read_blocks 回读确认。',
            },
          };
        }
      }

      const atPos = resolveBlockInsertAnchor(editor, args, ctx);
      const res = await streamSingleHunkBlocks(editor, {
        blocks: rawBlocks,
        hunkId,
        summary,
        atPos,
        signal: ctx.signal,
        speedMs: ctx.speedMs ?? 7,
      });
      refreshTableFormulasInEditor(editor);
      let outUnitId = res.hunkId;
      if (res.atomBlocks?.length) {
        const objId = res.added > 0 ? crypto.randomUUID() : res.hunkId;
        ctx.stage.stageObjectUnit({
          id: objId,
          objectType: res.atomBlocks[0].objectType,
          blocks: res.atomBlocks,
          summary,
          detail: '原生对象/分页区块',
        });
        if (!(res.added > 0)) outUnitId = objId;
      }
      return {
        ok: true,
        summary,
        unitId: outUnitId,
        data: {
          hunkId: outUnitId,
          added: res.added,
          blockCount: rawBlocks.length,
          replacedCount: 0,
          totalBlocks: listTopLevelBlocks(editor).length,
          totalPages: ctx.host.getPageCount?.() || 1,
          hint: '修改已实时呈现在画布审阅区，无需再调用 word_read_blocks 回读确认。',
        },
      };
    },
  },

  {
    name: 'word_insert_table',
    label: '插入原生样式 Word 表格',
    readOnly: false,
    description: '插入带 Microsoft Word 原生表格样式族（蓝灰网格表、深色表头、现代列表表、学术三线表等，含重复表头行与镶边行）的真实 Word 表格。整张表格作为独立变动块可接受或拒绝。',
    inputSchema: {
      type: 'object',
      required: ['rows'],
      properties: {
        caption: { type: 'string', description: '可选：表格上方居中表题，如「表 1：2026 年季度核心经营指标对比」（封面信息表单 cover_form 请勿传 caption）' },
        headers: {
          type: 'array',
          items: { type: 'string' },
          description: '可选：表头列名数组（常规数据表填写；style="cover_form" 封面信息表单无需表头，传空数组或省略即可）',
        },
        rows: {
          type: 'array',
          description: '二维单元格数组（支持字符串单元格，或以 "=" 开头的原生 Word 表格公式如 "=SUM(ABOVE)" / "=B2*C2"；如需合并单元格/竖排文字也可在插入后或对已有表调用 word_edit_table 的 mergeCells / setCells）',
          items: { type: 'array', items: { type: 'string' } },
        },
        style: {
          type: 'string',
          enum: ['clean_classic', 'three_line', 'cover_form', 'borderless', 'plain', 'clean_grid', 'accent_grid', 'modern_list'],
          description: '表格样式预设：clean_classic（默认素雅浅灰表头细线表）；three_line（学术经典三线表）；cover_form（双列下划线对齐表单：左列标签右对齐、右列带底部单横线）；borderless（全无边框对齐布局表：适合签章栏、双列/多列信息对齐）；plain（纯白黑线网格）；accent_grid（主题色网格）',
        },
        widthPct: { type: 'number', description: '可选：表格占页面正文宽度百分比（25 ~ 100，默认 100）' },
        fontFamily: { type: 'string', description: '可选：表格统一字体' },
        fontSize: { type: 'string', description: '可选：表格统一字号，如 10pt、10.5pt' },
        headerBg: { type: 'string', description: '可选：自定义表头底色 hex' },
        borderColor: { type: 'string', description: '可选：自定义边框线颜色 hex' },
        headerRowHeight: { type: 'number', description: '可选：表头最小行高 px' },
        rowHeight: { type: 'number', description: '可选：数据行最小行高 px' },
        columnWidths: {
          type: 'array',
          items: { type: 'number' },
          description: '可选：各列宽度比例权重（如 [20, 40, 40]）；不传则按单元格文字长度自动智能分配最佳比例列宽',
        },
        columnAligns: {
          type: 'array',
          items: { type: 'string', enum: ['left', 'center', 'right'] },
          description: '可选：各列水平对齐方式；不传则自动对数值/标签列居中、说明文字左对齐',
        },
        headerAlign: { type: 'string', enum: ['left', 'center', 'right'], description: '可选：表头统一对齐方式' },
        verticalAlign: { type: 'string', enum: ['center', 'top', 'bottom'], description: '单元格垂直对齐，默认 center（上下居中）' },
        padding: { type: 'string', enum: ['compact', 'normal', 'relaxed'], description: '单元格内边距松紧度，默认 normal（舒适留白）' },
        bandedRows: { type: 'boolean', description: '是否启用极淡隔行灰底，默认 false' },
        firstColumn: { type: 'boolean', description: '是否强调首列，默认 false' },
        replaceBlockIndices: { type: 'array', items: { type: 'integer' }, description: '可选：原地替换已有块索引' },
        afterBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之后' },
        beforeBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之前' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const headers = Array.isArray(args?.headers) ? args.headers : [];
      const rows = Array.isArray(args?.rows) ? args.rows : [];
      if (!headers.length && !rows.length) return { ok: false, error: '表格 headers 与 rows 不能同时为空' };

      const blocks = [];
      if (args?.caption) {
        blocks.push({
          type: 'paragraph',
          align: 'center',
          spaceBefore: 8,
          spaceAfter: 5,
          keepNext: true,
          runs: [{ text: String(args.caption).trim(), bold: true, fontSize: '10.5pt', color: '#111827' }],
        });
      }
      blocks.push({
        type: 'table',
        headers,
        rows,
        tableStyle: resolveTableStyleId(args?.style, ctx.userPrompt),
        widthPct: args?.widthPct,
        fontFamily: args?.fontFamily,
        fontSize: args?.fontSize,
        headerBg: args?.headerBg,
        borderColor: args?.borderColor,
        headerRowHeight: args?.headerRowHeight,
        rowHeight: args?.rowHeight,
        columnWidths: args?.columnWidths,
        columnAligns: args?.columnAligns,
        headerAlign: args?.headerAlign,
        verticalAlign: args?.verticalAlign || 'center',
        cellMargins: resolveTablePadding(args?.padding),
        bandedRows: Boolean(args?.bandedRows),
        firstColumn: Boolean(args?.firstColumn),
      });

      const hunkId = crypto.randomUUID();
      const resolvedStyle = resolveTableStyleId(args?.style, ctx.userPrompt);
      const summary = String(args?.caption || (resolvedStyle === 'cover_form' ? '封面信息对齐栏' : `Word 表格（${rows.length} 行 × ${headers.length || rows[0]?.length || 1} 列）`)).slice(0, 22);
      const replaceIndices = mapCtxIndices(ctx, args?.replaceBlockIndices).sort((a, b) => a - b);
      if (replaceIndices.length) {
        const existing = listTopLevelBlocks(editor);
        const targets = replaceIndices.map(i => existing[i]).filter(Boolean);
        if (targets.length) {
          const builtNodes = blocks.map(blk => buildWordBlockNode(editor.schema, blk, null)).filter(Boolean);
          const rep = replaceTargetBlocksInPlace(editor, ctx, {
            targets,
            newPmNodes: builtNodes,
            hunkId,
            summary,
            detail: resolvedStyle === 'cover_form' ? '标准双列下划线封面表单' : '原地替换表格',
          });
          refreshTableFormulasInEditor(editor);
          return {
            ok: true,
            summary,
            unitId: rep.unitId,
            data: {
              hunkId: rep.unitId,
              rows: rows.length,
              cols: headers.length || rows[0]?.length || 2,
              replacedCount: targets.length,
              totalPages: ctx.host.getPageCount?.() || 1,
              hint: '已在原位干净替换为对齐表格（无旧块残影占高），无需再调用 word_read_blocks 回读确认。',
            },
          };
        }
      }

      const atPos = resolveBlockInsertAnchor(editor, args, ctx);
      const res = await streamSingleHunkBlocks(editor, {
        blocks,
        hunkId,
        summary,
        atPos,
        signal: ctx.signal,
        speedMs: ctx.speedMs ?? 6,
      });
      refreshTableFormulasInEditor(editor);
      return { ok: true, summary, unitId: res.hunkId, data: { hunkId: res.hunkId, rows: rows.length, cols: headers.length || rows[0]?.length || 2 } };
    },
  },

  {
    name: 'word_edit_table',
    label: '原地编辑表格内容（合并拆分/公式/竖排/增删行列）',
    readOnly: false,
    description: '无需整表重写，直接在原位修改文档中已有 Word 表格：按行列修改单元格文字、竖排文字方向（textDirection: "tbRl"）、原生表格计算公式（formula: "=SUM(ABOVE)" / "=AVERAGE(LEFT)"）与样式（setCells），合并矩形范围单元格（mergeCells，自动生成 OOXML gridSpan / vMerge），拆分已合并单元格（splitCells），或追加/插入/删除行列（appendRows / insertRows / deleteRows / insertColumns / deleteColumns），自动重算比例列宽并保留原表样式。支持画布「⇄ 对比原样」与一键拒绝还原。',
    inputSchema: {
      type: 'object',
      properties: {
        blockIndex: { type: 'integer', description: '目标表格所在顶层块索引（省略时自动定位当前选中或文档中的表格）' },
        setCells: {
          type: 'array',
          description: '按逻辑行列索引精准修改单元格（row 从 0 开始，含表头行作为第 0 行；col 从 0 开始）',
          items: {
            type: 'object',
            required: ['row', 'col'],
            properties: {
              row: { type: 'integer' },
              col: { type: 'integer' },
              text: { type: 'string', description: '新单元格文本' },
              formula: { type: 'string', description: '可选：原生 Word 表格域公式，如 "=SUM(ABOVE)"、"=AVERAGE(ABOVE)"、"=SUM(LEFT)"、"=MAX(ABOVE)"' },
              textDirection: { type: 'string', enum: ['lrTb', 'tbRl', 'btLr'], description: '可选：单元格文字排列方向（如左侧窄分类栏常用 "tbRl" 从上到下竖排）' },
              verticalAlign: { type: 'string', enum: ['top', 'center', 'bottom'], description: '可选：单元格垂直对齐' },
              bold: { type: 'boolean' },
              italic: { type: 'boolean' },
              color: { type: 'string' },
              bg: { type: 'string', description: '单元格底色 hex' },
              align: { type: 'string', enum: ['left', 'center', 'right', 'distributed'] },
            },
          },
        },
        mergeCells: {
          type: 'array',
          description: '可选：要合并的矩形单元格范围数组，如 [{ startRow: 1, startCol: 0, endRow: 3, endCol: 0 }]（合并第 1~3 行首列纵向分类格）或 [{ startRow: 0, startCol: 0, endRow: 0, endCol: 3 }]（合并横向通栏表头）',
          items: {
            type: 'object',
            required: ['startRow', 'startCol', 'endRow', 'endCol'],
            properties: {
              startRow: { type: 'integer' },
              startCol: { type: 'integer' },
              endRow: { type: 'integer' },
              endCol: { type: 'integer' },
            },
          },
        },
        splitCells: {
          type: 'array',
          description: '可选：要恢复拆分的已合并单元格坐标数组，如 [{ row: 1, col: 0 }]',
          items: {
            type: 'object',
            required: ['row', 'col'],
            properties: {
              row: { type: 'integer' },
              col: { type: 'integer' },
            },
          },
        },
        appendRows: {
          type: 'array',
          description: '在表尾追加若干行数据，如 [["Ubuntu 24.04", "LTS 长期支持", "生产首选"]]',
          items: { type: 'array', items: { type: 'string' } },
        },
        insertRows: {
          type: 'array',
          description: '在指定行号处插入新行，如 [{ atRow: 1, cells: ["...", "..."] }]',
          items: {
            type: 'object',
            required: ['atRow', 'cells'],
            properties: {
              atRow: { type: 'integer' },
              cells: { type: 'array', items: { type: 'string' } },
            },
          },
        },
        deleteRows: {
          type: 'array',
          items: { type: 'integer' },
          description: '要删除的行索引数组（0 为首行）',
        },
        insertColumns: {
          type: 'array',
          description: '新增列，如 [{ atCol: 3, header: "备注", values: ["推荐", "可选"] }]',
          items: {
            type: 'object',
            required: ['header'],
            properties: {
              atCol: { type: 'integer', description: '插入列位置（省略则追加到最后一列）' },
              header: { type: 'string', description: '新列表头文字' },
              values: { type: 'array', items: { type: 'string' }, description: '各数据行对应的新列文本' },
              align: { type: 'string', enum: ['left', 'center', 'right'] },
            },
          },
        },
        deleteColumns: {
          type: 'array',
          items: { type: 'integer' },
          description: '要删除的列索引数组（从 0 开始）',
        },
        summary: { type: 'string', description: '简短修改摘要，如「合并首列分类格并添加合计公式」' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const schema = editor.schema;
      const blocks = listTopLevelBlocks(editor);
      const allTables = blocks.filter(b => b.node.type.name === 'table');
      if (!allTables.length) return { ok: false, error: '当前文档中未找到可编辑的 Word 表格' };

      const mappedTableIdx = Number.isInteger(args?.blockIndex) ? mapCtxIndex(ctx, args.blockIndex) : null;
      let blk = Number.isInteger(mappedTableIdx) && blocks[mappedTableIdx]?.node.type.name === 'table'
        ? blocks[mappedTableIdx]
        : null;
      if (args?.blockIndex !== undefined && (!Number.isInteger(args.blockIndex) || !blk)) {
        return { ok: false, error: '指定的 blockIndex 不是有效表格，请重新检查文档后再定位' };
      }
      if (!blk) {
        const { from: selFrom, to: selTo } = editor.state.selection;
        blk = allTables.find(b => b.from <= selTo && b.to >= selFrom) || allTables[0];
      }

      const tableNode = blk.node;
      const rawRowCount = tableNode.childCount;
      if (!rawRowCount) return { ok: false, error: '目标表格无有效行' };

      // 计算逻辑总列数并展开为严格的 R × C 二维逻辑矩阵（完整保留已有 colspan / rowspan / textDirection / formula）
      let logicalCols = 0;
      tableNode.firstChild?.forEach(c => { logicalCols += Math.max(1, Number(c.attrs?.colspan) || 1); });
      if (!logicalCols) logicalCols = 1;

      let hasHeaderRow = false;
      const rowAttrsList = [];
      const matrix = Array.from({ length: rawRowCount }, () => Array.from({ length: logicalCols }, () => null));

      tableNode.forEach((rowNode, _off, rIdx) => {
        rowAttrsList.push({ ...rowNode.attrs });
        let colCursor = 0;
        rowNode.forEach(cellNode => {
          while (colCursor < logicalCols && matrix[rIdx][colCursor] !== null) colCursor++;
          if (colCursor >= logicalCols) {
            for (const rowArr of matrix) rowArr.push(null);
            logicalCols = colCursor + 1;
          }
          if (rIdx === 0 && cellNode.type.name === 'tableHeader') hasHeaderRow = true;
          const firstP = cellNode.firstChild;
          let firstText = null;
          let existingFormula = '';
          let plainVal = '';
          cellNode.descendants(leaf => {
            if (leaf.isText) {
              if (!firstText) firstText = leaf;
              plainVal += leaf.text;
            } else if (leaf.type.name === 'wordField') {
              const instr = String(leaf.attrs?.instruction || '').trim();
              if (instr.startsWith('=')) existingFormula = instr;
              plainVal += leaf.attrs?.value || '';
            }
          });
          const ts = firstText?.marks?.find(m => m.type.name === 'textStyle')?.attrs || {};
          const cs = Math.max(1, Math.min(logicalCols - colCursor, Number(cellNode.attrs?.colspan) || 1));
          const rs = Math.max(1, Math.min(rawRowCount - rIdx, Number(cellNode.attrs?.rowspan) || 1));
          matrix[rIdx][colCursor] = {
            anchor: true,
            originalNode: cellNode,
            text: plainVal,
            formula: existingFormula || null,
            textDirection: cellNode.attrs?.textDirection || null,
            isHeader: cellNode.type.name === 'tableHeader',
            bg: cellNode.attrs?.backgroundColor || null,
            verticalAlign: cellNode.attrs?.verticalAlign || 'center',
            wordBorders: cellNode.attrs?.wordBorders || null,
            colspan: cs,
            rowspan: rs,
            align: firstP?.attrs?.wordDistributed ? 'distributed' : (firstP?.attrs?.textAlign || null),
            bold: Boolean(firstText?.marks?.some(m => m.type.name === 'bold')),
            italic: Boolean(firstText?.marks?.some(m => m.type.name === 'italic')),
            color: ts.color || null,
            fontFamily: ts.fontFamily || null,
            fontSize: ts.fontSize || null,
          };
          for (let dr = 0; dr < rs; dr++) {
            for (let dc = 0; dc < cs; dc++) {
              if (dr === 0 && dc === 0) continue;
              if (rIdx + dr < matrix.length && colCursor + dc < logicalCols) {
                matrix[rIdx + dr][colCursor + dc] = { coveredBy: [rIdx, colCursor] };
              }
            }
          }
          colCursor += cs;
        });
        for (let c = 0; c < logicalCols; c++) {
          if (!matrix[rIdx][c]) {
            matrix[rIdx][c] = { anchor: true, text: '', formula: null, textDirection: null, isHeader: rIdx === 0 && hasHeaderRow, bg: null, verticalAlign: 'center', wordBorders: null, colspan: 1, rowspan: 1, align: null, bold: false, italic: false, color: null, fontFamily: null, fontSize: null };
          }
        }
      });

      // Only simple, single-run text / table formula cells can be replaced as text.
      // Other content must not be flattened implicitly (images, fields, bookmarks, multiple paragraphs, mixed runs).
      const canReplaceText = node => {
        if (!node) return true;
        if (node.childCount !== 1 || node.firstChild.type.name !== 'paragraph') return false;
        const paragraph = node.firstChild;
        if (paragraph.childCount === 0) return true;
        if (paragraph.childCount !== 1) return false;
        const child = paragraph.firstChild;
        return child.isText || (child.type.name === 'wordField' && isWordTableFormula(child.attrs?.instruction));
      };
      const refreshCoveredCoordinates = () => {
        for (let r = 0; r < matrix.length; r++) {
          for (let c = 0; c < matrix[r].length; c++) {
            const cell = matrix[r][c];
            if (!cell?.anchor) continue;
            for (let dr = 0; dr < cell.rowspan; dr++) {
              for (let dc = 0; dc < cell.colspan; dc++) {
                if ((dr || dc) && matrix[r + dr]?.[c + dc]) matrix[r + dr][c + dc] = { coveredBy: [r, c] };
              }
            }
          }
        }
      };

      const unmergeAnchorAt = (ar, ac) => {
        const cell = matrix[ar]?.[ac];
        if (!cell?.anchor || (cell.colspan <= 1 && cell.rowspan <= 1)) return;
        const cs = cell.colspan;
        const rs = cell.rowspan;
        cell.colspan = 1;
        cell.rowspan = 1;
        for (let dr = 0; dr < rs; dr++) {
          for (let dc = 0; dc < cs; dc++) {
            if (dr === 0 && dc === 0) continue;
            if (matrix[ar + dr] && ac + dc < matrix[ar + dr].length) {
              matrix[ar + dr][ac + dc] = {
                ...cell,
                originalNode: null,
                patch: null,
                anchor: true,
                text: '',
                formula: null,
                colspan: 1,
                rowspan: 1,
              };
            }
          }
        }
      };

      const unmergeAtCoord = (r, c) => {
        const slot = matrix[r]?.[c];
        if (!slot) return;
        if (slot.coveredBy) unmergeAnchorAt(slot.coveredBy[0], slot.coveredBy[1]);
        else if (slot.anchor) unmergeAnchorAt(r, c);
      };

      // 0. 显式拆分已合并单元格（splitCells）
      if (Array.isArray(args?.splitCells) && args.splitCells.length) {
        for (const sp of args.splitCells) {
          if (!sp || !Number.isInteger(sp.row) || !Number.isInteger(sp.col) || !matrix[sp.row]?.[sp.col]) {
            return { ok: false, error: 'splitCells 行列索引超出表格范围' };
          }
          unmergeAtCoord(sp.row, sp.col);
        }
      }

      // 1. 删除指定行（先拆开涉及该行的纵向合并，保持矩阵规整）
      if (Array.isArray(args?.deleteRows) && args.deleteRows.length) {
        if (args.deleteRows.some(i => !Number.isInteger(i) || i < 0 || i >= matrix.length)) return { ok: false, error: 'deleteRows 行索引超出表格范围' };
        const delSet = new Set(args.deleteRows);
        if (delSet.size >= matrix.length) return { ok: false, error: '不能删除表格的全部行' };
        for (const r of delSet) {
          for (let c = 0; c < (matrix[0]?.length || 0); c++) unmergeAtCoord(r, c);
        }
        for (let r = matrix.length - 1; r >= 0; r--) {
          if (delSet.has(r) && matrix.length > 1) {
            matrix.splice(r, 1);
            rowAttrsList.splice(r, 1);
            if (r === 0) hasHeaderRow = false;
          }
        }
        refreshCoveredCoordinates();
      }

      // 2. 删除指定列（先拆开涉及该列的横向合并）
      if (Array.isArray(args?.deleteColumns) && args.deleteColumns.length) {
        if (args.deleteColumns.some(i => !Number.isInteger(i) || i < 0 || i >= matrix[0].length)) return { ok: false, error: 'deleteColumns 列索引超出表格范围' };
        const delCols = [...new Set(args.deleteColumns)].sort((a, b) => b - a);
        if (delCols.length >= matrix[0].length) return { ok: false, error: '不能删除表格的全部列' };
        for (const c of delCols) {
          for (let r = 0; r < matrix.length; r++) unmergeAtCoord(r, c);
        }
        for (let r = 0; r < matrix.length; r++) {
          for (const c of delCols) {
            if (c < matrix[r].length && matrix[r].length > 1) matrix[r].splice(c, 1);
          }
        }
        // 重新刷新残余 coveredBy 坐标偏移
        for (let r = 0; r < matrix.length; r++) {
          for (let c = 0; c < matrix[r].length; c++) {
            const cell = matrix[r][c];
            if (cell?.anchor && (cell.colspan > 1 || cell.rowspan > 1)) {
              for (let dr = 0; dr < cell.rowspan; dr++) {
                for (let dc = 0; dc < cell.colspan; dc++) {
                  if ((dr || dc) && matrix[r + dr]?.[c + dc]) matrix[r + dr][c + dc] = { coveredBy: [r, c] };
                }
              }
            }
          }
        }
      }

      // 3. 插入新列
      if (Array.isArray(args?.insertColumns) && args.insertColumns.length) {
        for (const colSpec of args.insertColumns) {
          if (!colSpec || typeof colSpec !== 'object') return { ok: false, error: 'insertColumns 参数无效' };
          const colCountNow = matrix[0]?.length || 0;
          if (colSpec.atCol !== undefined && (!Number.isInteger(colSpec.atCol) || colSpec.atCol < 0 || colSpec.atCol > colCountNow)) return { ok: false, error: 'insertColumns 列索引超出表格范围' };
          const atCol = colSpec.atCol ?? colCountNow;
          if (atCol > 0 && atCol < colCountNow) {
            for (let r = 0; r < matrix.length; r++) {
              if (matrix[r][atCol]?.coveredBy) unmergeAtCoord(r, atCol);
            }
          }
          const vals = Array.isArray(colSpec.values) ? colSpec.values : [];
          matrix.forEach((rowArr, rIdx) => {
            const rawRef = rowArr[Math.max(0, Math.min(rowArr.length - 1, atCol - 1))] || rowArr[0];
            const refCell = rawRef?.coveredBy ? matrix[rawRef.coveredBy[0]][rawRef.coveredBy[1]] : (rawRef || {});
            const isHdr = rIdx === 0 && (hasHeaderRow || refCell.isHeader);
            const text = isHdr ? String(colSpec.header ?? '') : String(vals[hasHeaderRow ? rIdx - 1 : rIdx] ?? '');
            rowArr.splice(atCol, 0, {
              ...refCell,
              originalNode: null,
              patch: null,
              anchor: true,
              colspan: 1,
              rowspan: 1,
              formula: null,
              text,
              align: colSpec.align || refCell.align || (isHdr ? 'center' : 'left'),
            });
          });
          // 刷新合并锚点坐标
          for (let r = 0; r < matrix.length; r++) {
            for (let c = 0; c < matrix[r].length; c++) {
              const cell = matrix[r][c];
              if (cell?.anchor && (cell.colspan > 1 || cell.rowspan > 1)) {
                for (let dr = 0; dr < cell.rowspan; dr++) {
                  for (let dc = 0; dc < cell.colspan; dc++) {
                    if ((dr || dc) && matrix[r + dr]?.[c + dc]) matrix[r + dr][c + dc] = { coveredBy: [r, c] };
                  }
                }
              }
            }
          }
        }
      }

      const makeMatrixRowFromTemplate = cellTexts => {
        const colLen = matrix[0]?.length || 1;
        const tmplIdx = matrix.length - 1;
        return Array.from({ length: colLen }, (_, cIdx) => {
          const rawRef = matrix[tmplIdx]?.[cIdx];
          const ref = rawRef?.coveredBy ? matrix[rawRef.coveredBy[0]][rawRef.coveredBy[1]] : (rawRef || {});
          const rawVal = cellTexts[cIdx];
          const strVal = String(rawVal ?? '').trim();
          const isFormula = strVal.startsWith('=');
          return {
            ...ref,
            originalNode: null,
            patch: null,
            anchor: true,
            colspan: 1,
            rowspan: 1,
            isHeader: false,
            bold: false,
            bg: null,
            wordBorders: null,
            textDirection: null,
            formula: isFormula ? strVal : null,
            text: isFormula ? '' : strVal,
          };
        });
      };

      // 4. 在指定位置插入行
      if (Array.isArray(args?.insertRows) && args.insertRows.length) {
        if (args.insertRows.some(it => !it || !Number.isInteger(it.atRow) || it.atRow < 0 || it.atRow > matrix.length || !Array.isArray(it.cells))) return { ok: false, error: 'insertRows 参数或行索引无效' };
        const sortedIns = [...args.insertRows]
          .sort((a, b) => b.atRow - a.atRow);
        for (const ins of sortedIns) {
          const idx = Math.max(0, Math.min(matrix.length, ins.atRow));
          if (idx > 0 && idx < matrix.length) {
            for (let c = 0; c < (matrix[0]?.length || 0); c++) {
              if (matrix[idx][c]?.coveredBy) unmergeAtCoord(idx, c);
            }
          }
          const tmplAttrs = { ...(rowAttrsList.at(-1) || rowAttrsList[0] || {}), repeatHeader: false };
          matrix.splice(idx, 0, makeMatrixRowFromTemplate(ins.cells));
          rowAttrsList.splice(idx, 0, tmplAttrs);
          refreshCoveredCoordinates();
        }
      }

      // 5. 追加行
      if (Array.isArray(args?.appendRows) && args.appendRows.length) {
        for (const rCells of args.appendRows) {
          if (Array.isArray(rCells)) {
            const tmplAttrs = { ...(rowAttrsList.at(-1) || rowAttrsList[0] || {}), repeatHeader: false };
            matrix.push(makeMatrixRowFromTemplate(rCells));
            rowAttrsList.push(tmplAttrs);
          }
        }
      }

      // 6. 精准修改单元格（setCells）
      if (Array.isArray(args?.setCells) && args.setCells.length) {
        for (const patch of args.setCells) {
          if (!patch || !Number.isInteger(patch.row) || !Number.isInteger(patch.col)) return { ok: false, error: 'setCells 需要有效的行列索引' };
          const slot = matrix[patch.row]?.[patch.col];
          if (!slot) return { ok: false, error: 'setCells 行列索引超出表格范围' };
          const cell = slot.coveredBy ? matrix[slot.coveredBy[0]]?.[slot.coveredBy[1]] : slot;
          if (!cell?.anchor) return { ok: false, error: 'setCells 无法定位目标单元格' };
          if (patch.formula !== undefined && typeof patch.formula !== 'string') {
            return { ok: false, error: 'setCells formula 必须为字符串' };
          }
          if ((patch.text !== undefined || patch.formula !== undefined) && !canReplaceText(cell.originalNode)) {
            return { ok: false, error: '目标单元格含图片、多段落或复杂内容，请手动编辑文字以避免丢失内容' };
          }
          cell.patch = { ...cell.patch, ...patch };
          const beforeText = cell.text;
          const beforeFormula = cell.formula;
          if (typeof patch.formula === 'string') {
            const fStr = patch.formula.trim();
            cell.formula = fStr ? (fStr.startsWith('=') ? fStr : `=${fStr}`) : null;
          }
          if (patch.text !== undefined) {
            const tStr = String(patch.text);
            if (!patch.formula && tStr.trim().startsWith('=') && /^=\s*(?:SUM|AVERAGE|COUNT|MAX|MIN|PRODUCT)\s*\(/i.test(tStr.trim())) {
              cell.formula = tStr.trim();
              cell.text = '';
            } else {
              cell.text = tStr;
              if (patch.formula === undefined) cell.formula = null;
            }
          }
          if (cell.text !== beforeText || cell.formula !== beforeFormula) cell.replaceContent = true;
          if (['lrTb', 'tbRl', 'btLr'].includes(patch.textDirection)) cell.textDirection = patch.textDirection;
          if (['top', 'center', 'bottom'].includes(patch.verticalAlign)) cell.verticalAlign = patch.verticalAlign;
          if (typeof patch.bold === 'boolean') cell.bold = patch.bold;
          if (typeof patch.italic === 'boolean') cell.italic = patch.italic;
          if (patch.color) cell.color = sanitizeWordColor(patch.color, ctx.userPrompt, '#1f2937');
          if (patch.bg !== undefined) cell.bg = patch.bg ? sanitizeWordColor(patch.bg, ctx.userPrompt, '#f4f5f7') : null;
          if (['left', 'center', 'right', 'distributed'].includes(patch.align)) cell.align = patch.align;
        }
      }

      // 7. 合并矩形范围单元格（mergeCells -> 生成标准 ProseMirror / OOXML colspan + rowspan）
      if (Array.isArray(args?.mergeCells) && args.mergeCells.length) {
        const maxR = matrix.length - 1;
        const maxC = (matrix[0]?.length || 1) - 1;
        for (const mg of args.mergeCells) {
          if (!mg || ![mg.startRow, mg.endRow, mg.startCol, mg.endCol].every(Number.isInteger)
            || mg.startRow < 0 || mg.startCol < 0 || mg.endRow > maxR || mg.endCol > maxC
            || mg.startRow > mg.endRow || mg.startCol > mg.endCol) return { ok: false, error: 'mergeCells 合并范围无效' };
          const { startRow: r0, endRow: r1, startCol: c0, endCol: c1 } = mg;
          if (r0 === r1 && c0 === c1) continue;
          for (let r = r0; r <= r1; r++) {
            for (let c = c0; c <= c1; c++) unmergeAtCoord(r, c);
          }
          const anchor = matrix[r0][c0];
          const mergedTexts = [];
          for (let r = r0; r <= r1; r++) {
            for (let c = c0; c <= c1; c++) {
              if (!canReplaceText(matrix[r][c]?.originalNode) || matrix[r][c]?.formula) {
                return { ok: false, error: '合并范围包含公式、图片或复杂内容，请手动合并以避免丢失' };
              }
              const t = String(matrix[r][c]?.text || '').trim();
              if (t && !mergedTexts.includes(t)) mergedTexts.push(t);
            }
          }
          anchor.text = mergedTexts.join(' ');
          anchor.replaceContent = true;
          anchor.formula = null;
          anchor.colspan = c1 - c0 + 1;
          anchor.rowspan = r1 - r0 + 1;
          for (let r = r0; r <= r1; r++) {
            for (let c = c0; c <= c1; c++) {
              if (r === r0 && c === c0) continue;
              matrix[r][c] = { coveredBy: [r0, c0] };
            }
          }
        }
      }

      // 构建数值网格用于实时计算表格内 Word 公式（如 =SUM(ABOVE)）
      const fullPlainGrid = matrix.map(rowArr => rowArr.map(slot => {
        if (!slot || slot.coveredBy) return '';
        return slot.text || '';
      }));

      // 重新按最新行列内容计算智能比例列宽
      const plainHeaders = hasHeaderRow ? fullPlainGrid[0] : [];
      const plainBody = hasHeaderRow ? fullPlainGrid.slice(1) : fullPlainGrid;
      const { colWidths, colAligns, headerAligns } = computeSmartTableLayout(plainHeaders, plainBody, {});
      // Reuse existing widths in their new logical positions; newly inserted columns
      // use the layout suggestion. New rows must not conflict with existing widths.
      const knownWidths = new Map();
      matrix.forEach(row => row.forEach((cell, col) => {
        if (!cell?.anchor) return;
        const widths = cell.originalNode?.attrs?.colwidth || [];
        for (let i = 0; i < Math.min(widths.length, cell.colspan); i++) {
          if (widths[i] > 0 && !knownWidths.has(col + i)) knownWidths.set(col + i, widths[i]);
        }
      }));
      const spanFor = (col, span) => Array.from({ length: span }, (_, i) => knownWidths.get(col + i) || colWidths[col + i] || 0);

      const patchExistingMarks = (marks, patch, color) => {
        let next = marks;
        for (const key of ['bold', 'italic']) {
          if (typeof patch?.[key] !== 'boolean' || !schema.marks[key]) continue;
          next = schema.marks[key].removeFromSet(next);
          if (patch[key]) next = schema.marks[key].create().addToSet(next);
        }
        if (patch?.color) next = buildRunMarks(schema, { color }, next);
        return next;
      };
      const patchExistingContent = (node, patch, color) => {
        if (!patch) return node;
        if (node.isText || node.type.name === 'wordField') return node.mark(patchExistingMarks(node.marks, patch, color));
        if (node.isLeaf) return node;
        const attrs = { ...node.attrs };
        if (node.type.name === 'paragraph' && ['left', 'center', 'right', 'distributed'].includes(patch.align)) {
          attrs.textAlign = patch.align === 'distributed' ? 'justify' : patch.align;
          attrs.wordDistributed = patch.align === 'distributed';
        }
        const children = [];
        node.forEach(child => children.push(patchExistingContent(child, patch, color)));
        return node.type.create(attrs, children, node.marks);
      };

      const pmRows = matrix.map((rowArr, rIdx) => {
        const isHdr = rIdx === 0 && hasHeaderRow;
        const pmCells = [];
        rowArr.forEach((c, cIdx) => {
          if (!c || c.coveredBy) return;
          const cType = (isHdr || c.isHeader) ? (schema.nodes.tableHeader || schema.nodes.tableCell) : schema.nodes.tableCell;
          // Existing cells retain their original node tree and all unrelated attributes.
          const original = c.originalNode;
          const patch = c.patch;
          if (original && !c.replaceContent) {
            if (!patch && original.attrs.colspan === c.colspan && original.attrs.rowspan === c.rowspan) {
              pmCells.push(original);
              return;
            }
            const attrs = { ...original.attrs, colspan: c.colspan, rowspan: c.rowspan };
            if (attrs.colwidth && attrs.colwidth.length !== c.colspan) attrs.colwidth = attrs.colwidth.length >= c.colspan ? attrs.colwidth.slice(0, c.colspan) : null;
            if (patch?.verticalAlign !== undefined) attrs.verticalAlign = c.verticalAlign;
            if (patch?.bg !== undefined) attrs.backgroundColor = c.bg;
            if (patch?.textDirection !== undefined) attrs.textDirection = c.textDirection;
            const children = [];
            original.forEach(child => children.push(patchExistingContent(child, patch, c.color)));
            pmCells.push(original.type.create(attrs, children, original.marks));
            return;
          }
          const marks = original
            ? patchExistingMarks(original.firstChild?.firstChild?.marks || [], patch, c.color)
            : buildRunMarks(schema, {
            bold: c.bold || isHdr,
            italic: c.italic,
            color: c.color || (isHdr ? '#111827' : '#1f2937'),
            fontFamily: c.fontFamily || undefined,
            fontSize: c.fontSize || '10.5pt',
          });
          const pContent = [];
          if (c.formula && schema.nodes.wordField) {
            const evalVal = evaluateSimpleWordTableFormula(c.formula, fullPlainGrid, rIdx, cIdx);
            fullPlainGrid[rIdx][cIdx] = evalVal;
            const fMarks = marks.filter(m => !schema.nodes.wordField.allowsMarkType || schema.nodes.wordField.allowsMarkType(m.type));
            pContent.push(schema.nodes.wordField.create({
              instruction: ` ${c.formula} `,
              value: evalVal,
            }, null, fMarks));
          } else if (c.text) {
            const hbType = schema.nodes.hardBreak;
            const lines = hbType && String(c.text).includes('\n') ? String(c.text).split('\n') : [String(c.text)];
            lines.forEach((ln, lIdx) => {
              if (lIdx > 0 && hbType) pContent.push(hbType.create());
              if (ln) pContent.push(schema.text(ln, marks));
            });
          }
          const rawAlign = c.align || (isHdr ? headerAligns[cIdx] : colAligns[cIdx]) || 'left';
          const isDist = rawAlign === 'distributed';
          const pAlign = isDist ? 'justify' : rawAlign;
          const spanWidths = spanFor(cIdx, c.colspan || 1);
          pmCells.push((original?.type || cType).create(
            original ? {
              ...original.attrs,
              colspan: c.colspan, rowspan: c.rowspan,
              colwidth: original.attrs.colwidth?.length === c.colspan ? original.attrs.colwidth : null,
              ...(patch?.verticalAlign !== undefined ? { verticalAlign: c.verticalAlign } : {}),
              ...(patch?.bg !== undefined ? { backgroundColor: c.bg } : {}),
              ...(patch?.textDirection !== undefined ? { textDirection: c.textDirection } : {}),
            } : {
              colspan: c.colspan || 1,
              rowspan: c.rowspan || 1,
              verticalAlign: c.verticalAlign || 'center',
              colwidth: spanWidths.length ? spanWidths : null,
              backgroundColor: c.bg,
              wordBorders: c.wordBorders,
              ...(c.textDirection && c.textDirection !== 'lrTb' ? { textDirection: c.textDirection } : {}),
            },
            [schema.nodes.paragraph.create(original ? {
              ...original.firstChild.attrs,
              ...(patch?.align ? { textAlign: pAlign, wordDistributed: isDist } : {}),
            } : {
              lineHeight: isHdr ? 1.4 : 1.45,
              textAlign: pAlign,
              ...(isDist ? { wordDistributed: true } : {}),
              spaceBefore: 0,
              spaceAfter: 0,
            }, pContent)],
          ));
        });
        return schema.nodes.tableRow.create(rowAttrsList[rIdx] || {}, pmCells);
      });

      const rebuilt = tableNode.type.create({ ...tableNode.attrs }, pmRows);
      if (rebuilt.eq(tableNode)) {
        return { ok: true, summary: '表格无需修改', data: { unchanged: true } };
      }
      const beforeDesc = `${tableNode.childCount} 行 × ${logicalCols} 列`;
      const afterDesc = `${matrix.length} 行 × ${matrix[0]?.length || 0} 列`;
      const summary = String(args?.summary || `编辑表格（${afterDesc}）`).slice(0, 24);

      const tr = editor.state.tr.setMeta('skipRevision', true);
      tr.replaceWith(blk.from, blk.to, rebuilt);
      editor.view.dispatch(tr);
      refreshTableFormulasInEditor(editor, { from: blk.from, to: blk.from + rebuilt.nodeSize });
      const updatedTableNode = editor.state.doc.nodeAt(blk.from) || rebuilt;

      const unit = ctx.stage.stageFormatUnit({
        blocks: [{
          from: blk.from,
          to: blk.from + updatedTableNode.nodeSize,
          beforeNodeJSON: tableNode.toJSON(),
          afterNodeJSON: updatedTableNode.toJSON(),
        }],
        summary,
        detail: `${beforeDesc} → ${afterDesc}`,
        beforeDesc,
        afterDesc,
      });

      return {
        ok: true,
        summary,
        unitId: unit.id,
        data: { unitId: unit.id, rows: matrix.length, cols: matrix[0]?.length || 0 },
      };
    },
  },

  {
    name: 'word_insert_chart',
    label: '插入原生 Word 图表',
    readOnly: false,
    description: '调用 Word 原生图表引擎插入可编辑、可导出为 .docx 原生图表的 wordChart 对象（支持柱形图 column、条形图 bar、折线图 line、饼图 pie、圆环图 doughnut、面积图 area、漏斗图 funnel、瀑布图 waterfall、组合图 combo）。支持单块接受或拒绝。',
    inputSchema: {
      type: 'object',
      required: ['title', 'categories', 'series'],
      properties: {
        chartType: {
          type: 'string',
          enum: ['column', 'column-stacked', 'bar', 'line', 'pie', 'doughnut', 'area', 'funnel', 'waterfall', 'combo'],
          description: '图表类型，默认 column（簇状柱形图）',
        },
        title: { type: 'string', description: '图表标题' },
        categories: { type: 'array', items: { type: 'string' }, description: 'X 轴分类标签数组，如 ["Q1","Q2","Q3","Q4"]' },
        series: {
          type: 'array',
          description: '数据系列数组（饼图/圆环图只需 1 个系列）',
          items: {
            type: 'object',
            required: ['name', 'values'],
            properties: {
              name: { type: 'string', description: '系列名称，如「营收（万元）」' },
              values: { type: 'array', items: { type: 'number' }, description: '与 categories 等长的数值数组' },
            },
          },
        },
        palette: { type: 'string', enum: ['office', 'warm', 'cool', 'blue', 'green', 'gray'], description: 'Office 图表配色方案，默认 office' },
        width: { type: 'number', description: '可选：图表像素宽度（180 ~ 572，默认 520）' },
        height: { type: 'number', description: '可选：图表像素高度（120 ~ 480，默认 300）' },
        showLegend: { type: 'boolean', description: '是否显示图例，默认 true' },
        showGridlines: { type: 'boolean', description: '是否显示网格线，默认 true' },
        showDataLabels: { type: 'boolean', description: '是否显示数据标签，默认 true' },
        standalonePage: { type: 'boolean', description: '可选：是否让该图表单独占一页' },
        beforeBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之前' },
        afterBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之后' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const chartNodeType = editor.schema.nodes.wordChart;
      if (!chartNodeType) return { ok: false, error: '当前编辑器未启用原生图表节点' };

      const subtypeId = resolveChartSubtypeId(args?.chartType);
      const model = normalizeChartModel({
        id: subtypeId,
        title: String(args?.title || '数据图表'),
        categories: Array.isArray(args?.categories) ? args.categories : [],
        series: Array.isArray(args?.series) ? args.series : [],
        palette: args?.palette || 'office',
        style: 1,
        showLegend: args?.showLegend !== false,
        showGridlines: args?.showGridlines !== false,
        showDataLabels: args?.showDataLabels !== false,
      });
      if (!model) {
        return { ok: false, error: '图表数据无效：请确保 categories 与 series.values 均为非空数组且包含数值' };
      }

      const chartW = Number.isFinite(Number(args?.width)) ? Math.min(572, Math.max(180, Math.round(Number(args.width)))) : 520;
      const chartH = Number.isFinite(Number(args?.height)) ? Math.min(480, Math.max(120, Math.round(Number(args.height)))) : 300;
      const objectId = crypto.randomUUID();
      const chartNode = chartNodeType.create({
        objectId,
        objectName: model.title || '图表',
        alt: model.title || '图表',
        width: chartW,
        height: chartH,
        chartModel: model,
        chartPreview: model,
      });
      const posInfo = resolveInsertPos(editor.state.doc, {
        afterBlockIndex: args?.afterBlockIndex,
        beforeBlockIndex: args?.beforeBlockIndex,
      }, ctx);
      const chartTargetPos = typeof posInfo === 'object' ? posInfo.replaceFrom : posInfo;
      const standaloneChart = args?.standalonePage === true;
      const wrapperPara = editor.schema.nodes.paragraph.create(
        {
          textAlign: 'center',
          spaceBefore: 8,
          spaceAfter: 8,
          ...(standaloneChart && chartTargetPos > 0 ? { pageBreakBefore: true } : {}),
          ...(standaloneChart ? { pageBreakAfter: true } : {}),
        },
        [chartNode]
      );

      const tr = editor.state.tr.setMeta('skipRevision', true);
      let insertedFrom = 0;
      if (typeof posInfo === 'object') {
        insertedFrom = posInfo.replaceFrom;
        tr.replaceWith(posInfo.replaceFrom, posInfo.replaceTo, wrapperPara);
      } else {
        insertedFrom = posInfo;
        tr.insert(posInfo, wrapperPara);
      }
      editor.view.dispatch(tr);

      const summary = `图表 · ${model.title.slice(0, 16)}`;
      const unit = ctx.stage.stageObjectUnit({
        objectType: 'wordChart',
        objectId,
        from: insertedFrom,
        to: insertedFrom + wrapperPara.nodeSize,
        summary,
        detail: `${model.label || args?.chartType || '图表'} · ${model.series.length} 系列`,
      });
      return { ok: true, summary, unitId: unit.id, data: { unitId: unit.id, objectId, title: model.title } };
    },
  },

  {
    name: 'word_insert_diagram',
    label: '绘制流程图或架构框架图',
    readOnly: false,
    description: '在 Word 文档中绘制专业流程图（flowchart）、分层系统架构/框架图（architecture）或树状模块拓扑/组织架构图（hierarchy）。同时支持两种渲染载体：① renderMode="native"（默认）：100% Word 原生可编辑形状组合（<wpg:wgp> + <wps:wsp>）；② renderMode="image"：3× 高清 PNG 图片（<pic:pic>）。支持紧凑密度（density="compact"/"mini"）、S 型蛇形多列折行排版（direction="SNAKE" 或 direction="AUTO"，5 步以上顺序流程默认多列折行，告别超长单列占满整页）、任意缩放倍率（scale）与最大宽高约束（maxWidth/maxHeight），并支持通过 replaceBlockIndices 原地重绘替换。',
    inputSchema: {
      type: 'object',
      required: ['diagramType', 'title'],
      properties: {
        diagramType: {
          type: 'string',
          enum: ['flowchart', 'architecture', 'hierarchy', 'custom'],
          description: '图形模式：flowchart（自动拓扑流程图）、architecture（分层系统架构/框架图）、hierarchy（树状结构/模块分解图）、custom（自由 2D 画布：通过 elements 自由编排任意形状坐标与连接线，如泳道图、四象限、闭环控制框图等）',
        },
        renderMode: {
          type: 'string',
          enum: ['native', 'image'],
          description: '渲染载体：native 为 Word 原生可编辑形状组合（<wpg:wgp> + <wps:wsp>，默认）；image 为 3× 高清 PNG 图片（<pic:pic>）',
        },
        density: {
          type: 'string',
          enum: ['normal', 'compact', 'mini', 'spacious'],
          description: '紧凑度预设：normal（默认精炼比例）、compact（紧凑小巧，缩小框体留白、箭头长度与字号）、mini（超紧凑微型流程图）、spacious（宽松展示）',
        },
        direction: {
          type: 'string',
          enum: ['AUTO', 'SNAKE', 'TB', 'LR'],
          description: 'flowchart 排布方向：AUTO（默认智能选择：>=5 步单链顺序流程自动采用 SNAKE 多列折行，带分支流程采用紧凑 TB）、SNAKE（S 型多列蛇形折行，极省纵向高度）、TB（从上到下）、LR（从左到右）',
        },
        columns: {
          type: 'integer',
          description: '可选：SNAKE 多列折行模式下每行的步骤列数（2~6，默认 3 或 4 列）',
        },
        scale: {
          type: 'number',
          description: '可选：整体等比例缩放倍率（0.35 ~ 1.5），例如 0.72 表示整体与字号等比例缩小至 72%',
        },
        maxWidth: {
          type: 'number',
          description: '可选：图形最大像素宽度约束（120 ~ 572）',
        },
        maxHeight: {
          type: 'number',
          description: '可选：图形最大像素高度约束（60 ~ 800），超出时自动等比例缩小，彻底避免占满整页',
        },
        fontSize: {
          type: 'number',
          description: '可选：框内主文字字号（pt，6.5 ~ 14）',
        },
        rankGap: {
          type: 'number',
          description: '可选：相邻层级箭头间距（px，8 ~ 60，紧凑建议 10~15）',
        },
        nodeGap: {
          type: 'number',
          description: '可选：同行相邻节点间距（px，8 ~ 60）',
        },
        theme: {
          type: 'string',
          enum: ['classic_slate', 'academic_mono', 'tech_blueprint'],
          description: '配色风格：classic_slate（默认商务素雅灰蓝）、academic_mono（学术论文/公文黑白线框）、tech_blueprint（现代科技架构蓝图）',
        },
        title: { type: 'string', description: '流程图/框架图名称（用于对象标题与无障碍描述）' },
        caption: { type: 'string', description: '可选：图形下方居中图题，如「图 1：系统总体架构设计图」' },
        wrapMode: {
          type: 'string',
          enum: ['inline', 'square', 'tight', 'topAndBottom', 'behind', 'inFront'],
          description: '可选：Word 原生文字环绕方式（默认 inline 嵌入型；传 square 四周型或 tight 紧密型可实现图文混排绕排）',
        },
        floatAlign: {
          type: 'string',
          enum: ['left', 'center', 'right'],
          description: '可选：当 wrapMode 非 inline 时的水平停靠对齐位置（默认 right）',
        },
        nodes: {
          type: 'array',
          description: 'flowchart 或扁平 hierarchy 的节点数组（支持按节点自定义宽高、配色、字号与形状）',
          items: {
            type: 'object',
            required: ['id', 'label'],
            properties: {
              id: { type: 'string', description: '节点唯一短标识，如 "n1", "check"' },
              label: { type: 'string', description: '节点主标题文本' },
              subtitle: { type: 'string', description: '可选：节点副标题或简短说明' },
              shape: {
                type: 'string',
                description: '节点形状：支持 terminator/process/decision/io/storage/subroutine/highlight 或任意 OOXML 形状名（rect, roundRect, ellipse, diamond, parallelogram, chevron, homePlate, can, rightArrow 等）',
              },
              width: { type: 'number', description: '可选：自定义节点像素宽度' },
              height: { type: 'number', description: '可选：自定义节点像素高度' },
              fill: { type: 'string', description: '可选：自定义填充色 hex（如 "#eff6ff" 或 "transparent"）' },
              borderColor: { type: 'string', description: '可选：自定义边框色 hex' },
              textColor: { type: 'string', description: '可选：自定义文字颜色 hex' },
              fontSize: { type: 'number', description: '可选：自定义节点字号 pt' },
              parentId: { type: 'string', description: '仅扁平 hierarchy 模式可选：父节点 id' },
            },
          },
        },
        edges: {
          type: 'array',
          description: 'flowchart 的有向连线数组（若省略则按 nodes 顺序依次串联）',
          items: {
            type: 'object',
            required: ['from', 'to'],
            properties: {
              from: { type: 'string', description: '起点节点 id' },
              to: { type: 'string', description: '终点节点 id' },
              label: { type: 'string', description: '可选连线分支标签，如「是」「否」「超时重试」' },
              color: { type: 'string', description: '可选：自定义连线颜色 hex' },
              dashed: { type: 'boolean', description: '可选：是否虚线' },
              bidirectional: { type: 'boolean', description: '可选：是否双向箭头' },
            },
          },
        },
        elements: {
          type: 'array',
          description: '仅 custom 自由画布模式使用：由 AI 自由定义任意 Word 形状（kind="shape": { id, shapeType, x, y, width, height, text, subtitle, fill, borderColor, borderStyle, textColor, fontSize, align }）与连接线（kind="connector": { from, to, fromPort, toPort, routing:"orthogonal"|"straight", points:[{x,y},...], label, color, dashed, bidirectional }）',
          items: {
            type: 'object',
            properties: {
              kind: { type: 'string', enum: ['shape', 'connector'], description: '图元类别：shape 形状框 / connector 连接线' },
              id: { type: 'string', description: 'shape 唯一标识' },
              shapeType: { type: 'string', description: 'OOXML 几何形状名（如 roundRect, rect, diamond, ellipse, flowChartTerminator, chevron, can 等）' },
              x: { type: 'number', description: '左上角 X 像素坐标' },
              y: { type: 'number', description: '左上角 Y 像素坐标' },
              width: { type: 'number', description: '像素宽度' },
              height: { type: 'number', description: '像素高度' },
              text: { type: 'string', description: '形状主文本' },
              subtitle: { type: 'string', description: '可选副标题或第二行说明' },
              fill: { type: 'string', description: '填充色 hex 或 "transparent"' },
              borderColor: { type: 'string', description: '边框色 hex' },
              borderStyle: { type: 'string', enum: ['solid', 'dashed', 'dotted'] },
              textColor: { type: 'string', description: '文字颜色 hex' },
              fontSize: { type: 'number', description: '字号 pt' },
              align: { type: 'string', enum: ['left', 'center', 'right'] },
              from: { type: 'string', description: 'connector 起点 shape id' },
              to: { type: 'string', description: 'connector 终点 shape id' },
              fromPort: { type: 'string', enum: ['top', 'bottom', 'left', 'right', 'auto'] },
              toPort: { type: 'string', enum: ['top', 'bottom', 'left', 'right', 'auto'] },
              routing: { type: 'string', enum: ['orthogonal', 'straight'] },
              label: { type: 'string', description: '连线标签' },
              color: { type: 'string', description: '连线颜色 hex' },
              dashed: { type: 'boolean' },
              bidirectional: { type: 'boolean' },
            },
          },
        },
        canvasWidth: { type: 'number', description: '仅 custom 模式可选：自定义画布总像素宽度（省略则自动按图元包围盒计算）' },
        canvasHeight: { type: 'number', description: '仅 custom 模式可选：自定义画布总像素高度' },
        svg: {
          type: 'string',
          description: '可选（图片模式专属）：由 AI 直接编写完整的 <svg viewBox="...">...</svg> 矢量源码，系统自动按 3× Retina 高清光栅化为 PNG 图片嵌入 Word',
        },
        headerTitle: { type: 'string', description: '仅 architecture 模式可选：框架图顶部贯通横幅标题' },
        layers: {
          type: 'array',
          description: '仅 architecture（分层架构/框架图）必填：从上到下的各层定义',
          items: {
            type: 'object',
            required: ['title', 'items'],
            properties: {
              title: { type: 'string', description: '分层名称，如「展现交互层」「核心业务层」「数据基础设施层」' },
              subtitle: { type: 'string', description: '可选分层副标题' },
              columns: { type: 'integer', description: '可选：该层每行排布的模块列数（1-4）' },
              items: {
                type: 'array',
                description: '该层内的功能模块卡片列表',
                items: {
                  type: 'object',
                  required: ['title'],
                  properties: {
                    title: { type: 'string', description: '模块名称' },
                    desc: { type: 'string', description: '可选模块子项或职责简述' },
                    highlight: { type: 'boolean', description: '是否作为核心重点模块高亮' },
                  },
                },
              },
            },
          },
        },
        leftPillars: {
          type: 'array',
          items: { type: 'string' },
          description: '仅 architecture 模式可选：左侧纵向贯通支撑体系柱，如 ["安全防护体系"]',
        },
        rightPillars: {
          type: 'array',
          items: { type: 'string' },
          description: '仅 architecture 模式可选：右侧纵向贯通支撑体系柱，如 ["标准运维体系"]',
        },
        flowDirection: {
          type: 'string',
          enum: ['none', 'down', 'up', 'bidirectional'],
          description: '仅 architecture 模式可选：层与层之间的箭头方向，默认 none',
        },
        root: {
          type: 'object',
          description: '仅 hierarchy 模式可选：嵌套树根节点 { label, subtitle?, children?: [...] }',
          properties: {
            label: { type: 'string', description: '根节点标题' },
            subtitle: { type: 'string', description: '可选根节点副标题' },
            children: {
              type: 'array',
              description: '子节点数组（结构同根节点，可递归多层）',
              items: {
                type: 'object',
                properties: {
                  label: { type: 'string' },
                  subtitle: { type: 'string' },
                },
              },
            },
          },
        },
        standalonePage: { type: 'boolean', description: '可选：是否让该流程图/框架图（含图题）单独占一页' },
        beforeBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之前' },
        afterBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之后' },
        replaceBlockIndices: {
          type: 'array',
          items: { type: 'integer' },
          description: '可选：原地替换已有块索引（如将已有图片流程图原地替换为原生组件，或重新绘制某张框架图）',
        },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const schema = editor.schema;
      const hasRawSvg = typeof args?.svg === 'string' && args.svg.includes('<svg');
      const mode = hasRawSvg || args?.renderMode === 'image' ? 'image' : 'native';

      const diagramType = ['flowchart', 'architecture', 'hierarchy', 'custom'].includes(args?.diagramType)
        ? args.diagramType
        : (Array.isArray(args?.elements) && args.elements.length
          ? 'custom'
          : (Array.isArray(args?.layers) && args.layers.length
            ? 'architecture'
            : (args?.root ? 'hierarchy' : 'flowchart')));

      if (!hasRawSvg) {
        if (diagramType === 'custom' && (!Array.isArray(args?.elements) || !args.elements.length)) {
          return { ok: false, error: 'custom 自由画布模式需要提供非空 elements 图元数组' };
        }
        if (diagramType === 'flowchart' && (!Array.isArray(args?.nodes) || !args.nodes.length)) {
          return { ok: false, error: 'flowchart 模式需要提供非空 nodes 数组' };
        }
        if (diagramType === 'architecture' && (!Array.isArray(args?.layers) || !args.layers.length)) {
          return { ok: false, error: 'architecture 模式需要提供非空 layers 分层数组' };
        }
      }

      const title = String(args?.title || (diagramType === 'architecture' ? '系统架构框架图' : diagramType === 'hierarchy' ? '模块结构拓扑图' : '业务流程图')).trim();
      const objectId = crypto.randomUUID();
      const hunkId = crypto.randomUUID();

      let diagramInlineNode;
      let objectType;
      let outW = 0;
      let outH = 0;

      if (hasRawSvg) {
        if (!schema.nodes.image) return { ok: false, error: '当前编辑器未启用图片节点' };
        let rendered;
        try {
          rendered = await renderSvgToPngDataUrl(args.svg, {
            width: args?.width || args?.canvasWidth || args?.maxWidth,
            height: args?.height || args?.canvasHeight || args?.maxHeight,
            scale: 3,
          });
        } catch (err) {
          return { ok: false, error: err?.message || String(err) };
        }
        outW = rendered.width;
        outH = rendered.height;
        diagramInlineNode = schema.nodes.image.create({
          objectId,
          objectName: title,
          alt: title,
          src: rendered.dataUrl,
          width: rendered.width,
          height: rendered.height,
        });
        objectType = 'image';
      } else {
        const scene = buildDiagramScene({
          ...args,
          diagramType,
        });
        outW = scene.width;
        outH = scene.height;
        if (mode === 'image') {
          if (!schema.nodes.image) return { ok: false, error: '当前编辑器未启用图片节点' };
          const rendered = renderDiagramToPngDataUrl(scene, { scale: 3 });
          outW = rendered.width;
          outH = rendered.height;
          diagramInlineNode = schema.nodes.image.create({
            objectId,
            objectName: title,
            alt: title,
            src: rendered.dataUrl,
            width: rendered.width,
            height: rendered.height,
          });
          objectType = 'image';
        } else {
          if (!schema.nodes.wordGroup || !schema.nodes.wordTextBox) {
            return { ok: false, error: '当前编辑器未启用 Word 原生形状组合节点' };
          }
          diagramInlineNode = buildNativeWordDiagramGroup(schema, scene, { title, objectId });
          objectType = 'wordGroup';
        }
      }

      const diagFloating = buildWordFloatingAttr(args);
      if (diagFloating) {
        diagramInlineNode = diagramInlineNode.type.create(
          { ...diagramInlineNode.attrs, floating: diagFloating },
          diagramInlineNode.content,
          diagramInlineNode.marks,
        );
      }

      const wrapperPara = schema.nodes.paragraph.create(
        { textAlign: diagFloating ? 'left' : 'center', spaceBefore: 6, spaceAfter: args?.caption ? 3 : 8, keepNext: Boolean(args?.caption) },
        [diagramInlineNode],
      );

      const insertNodes = [wrapperPara];
      const captionText = String(args?.caption || '').trim();
      if (captionText) {
        const markType = schema.marks.aiChange;
        const textStyleType = schema.marks.textStyle;
        const boldType = schema.marks.bold;
        const marks = [];
        if (boldType) marks.push(boldType.create());
        if (textStyleType) marks.push(textStyleType.create({ fontSize: '10pt', color: '#111827' }));
        if (markType) marks.push(markType.create({ id: hunkId, kind: 'insert', streaming: false, summary: title }));
        insertNodes.push(
          schema.nodes.paragraph.create(
            { textAlign: 'center', spaceBefore: 2, spaceAfter: 8, lineHeight: 1.35 },
            [schema.text(captionText, marks)],
          ),
        );
      }

      const modeLabel = mode === 'image' ? '高清图片' : 'Word 原生组件';
      const kindLabel = diagramType === 'architecture' ? '架构框架图' : diagramType === 'hierarchy' ? '树状框架图' : diagramType === 'custom' ? '自定义框架图' : '流程图';
      const summary = `${kindLabel}（${modeLabel}）· ${title.slice(0, 12)}`;

      // 严格按 AI 显式传入的 replaceBlockIndices 执行替换，不做后台猜测覆盖
      const currentBlocks = listTopLevelBlocks(editor);
      const replaceIndices = mapCtxIndices(ctx, args?.replaceBlockIndices).filter(i => i >= 0).sort((a, b) => a - b);
      const targets = replaceIndices.map(i => currentBlocks[i]).filter(Boolean);

      if (targets.length === 1 && (targets[0].nodeType === 'wordGroup' || targets[0].nodeType === 'image') && !captionText) {
        const blk = targets[0];
        let oldInline = null;
        blk.node.descendants(c => {
          if (c.type.name === 'wordGroup' || c.type.name === 'image') oldInline = c;
        });
        const oldInfo = describeExistingDiagramNode(oldInline);
        const pluginUnits = aiDiffPluginKey.getState(editor.state)?.stageUnits || [];
        const existingUnit = pluginUnits.find(u => (
          (oldInline?.attrs?.objectId && u.objectId === oldInline.attrs.objectId)
          || (Array.isArray(u.blocks) && u.blocks.some(sb => sb.from === blk.from))
        ));

        const tr = editor.state.tr.setMeta('skipRevision', true);
        tr.replaceWith(blk.from, blk.to, wrapperPara);
        if (existingUnit) {
          tr.setMeta(aiDiffPluginKey, { removeStageUnitId: existingUnit.id });
        }
        editor.view.dispatch(tr);

        let unit;
        if (existingUnit?.kind === 'object') {
          unit = ctx.stage.stageObjectUnit({
            id: hunkId,
            objectType,
            objectId,
            from: blk.from,
            to: blk.from + wrapperPara.nodeSize,
            summary,
            detail: `${modeLabel} · ${outW}×${outH}px`,
          });
        } else {
          const trueBeforeJSON = existingUnit?.blocks?.[0]?.beforeNodeJSON || blk.node.toJSON();
          const beforeDesc = oldInfo ? `原图 ${oldInfo.width}×${oldInfo.height}px` : '原图';
          const afterDesc = `${modeLabel} ${outW}×${outH}px`;
          unit = ctx.stage.stageFormatUnit({
            blocks: [{
              from: blk.from,
              to: blk.from + wrapperPara.nodeSize,
              beforeNodeJSON: trueBeforeJSON,
              afterNodeJSON: wrapperPara.toJSON(),
            }],
            summary,
            detail: `${beforeDesc} → ${afterDesc}`,
            beforeDesc,
            afterDesc,
          });
        }

        return {
          ok: true,
          summary,
          unitId: unit.id,
          data: {
            unitId: unit.id,
            objectId,
            diagramType,
            renderMode: mode,
            width: outW,
            height: outH,
            replacedInPlace: true,
          },
        };
      }

      if (targets.length) {
        const cleanNodes = insertNodes.map(n => schema.nodeFromJSON(stripAiMarksFromNodeJSON(n.toJSON())));
        const rep = replaceTargetBlocksInPlace(editor, ctx, {
          targets,
          newPmNodes: cleanNodes,
          hunkId,
          summary,
          detail: `${modeLabel} · ${outW}×${outH}px`,
        });
        return {
          ok: true,
          summary,
          unitId: rep.unitId,
          data: {
            unitId: rep.unitId,
            objectId,
            diagramType,
            renderMode: mode,
            width: outW,
            height: outH,
            replacedInPlace: true,
          },
        };
      }

      const posInfo = resolveInsertPos(editor.state.doc, {
        afterBlockIndex: args?.afterBlockIndex,
        beforeBlockIndex: args?.beforeBlockIndex,
      }, ctx);
      const diagTargetPos = typeof posInfo === 'object' ? posInfo.replaceFrom : posInfo;
      if (args?.standalonePage === true) {
        if (diagTargetPos > 0) {
          insertNodes[0] = insertNodes[0].type.create({ ...insertNodes[0].attrs, pageBreakBefore: true }, insertNodes[0].content);
        }
        const lastIdx = insertNodes.length - 1;
        insertNodes[lastIdx] = insertNodes[lastIdx].type.create({ ...insertNodes[lastIdx].attrs, pageBreakAfter: true }, insertNodes[lastIdx].content);
      }

      const tr = editor.state.tr.setMeta('skipRevision', true);
      let insertedFrom = 0;
      if (typeof posInfo === 'object') {
        insertedFrom = posInfo.replaceFrom;
        tr.replaceWith(posInfo.replaceFrom, posInfo.replaceTo, insertNodes);
      } else {
        insertedFrom = posInfo;
        tr.insert(posInfo, insertNodes);
      }
      editor.view.dispatch(tr);

      const unit = ctx.stage.stageObjectUnit({
        id: captionText ? crypto.randomUUID() : hunkId,
        objectType,
        objectId,
        from: insertedFrom,
        to: insertedFrom + wrapperPara.nodeSize,
        summary,
        detail: `${modeLabel} · ${outW}×${outH}px`,
      });
      if (captionText) {
        finalizeAiHunkStreaming(editor, hunkId);
      }

      return {
        ok: true,
        summary,
        unitId: unit.id,
        data: {
          unitId: unit.id,
          objectId,
          diagramType,
          renderMode: mode,
          width: outW,
          height: outH,
        },
      };
    },
  },

  {
    name: 'word_resize_diagram',
    label: '原地缩小或紧凑化流程图/框架图',
    readOnly: false,
    description: '无需重写节点，直接在原位将文档中已有的 Word 原生组合流程图/框架图（wordGroup）或图片流程图（image）收紧间距并等比例缩小/放大：自动裁去多余外框留白、将过长的连接线间距压缩至紧凑间距（compactGaps），并按 scale 倍率或 maxWidth/maxHeight 像素上限等比例缩放框体与内部字号。支持「⇄ 对比原样」与一键拒绝还原。',
    inputSchema: {
      type: 'object',
      properties: {
        blockIndex: {
          type: 'integer',
          description: '目标流程图/框架图所在顶层块索引（省略时自动定位当前选中或文档中的流程图）',
        },
        scale: {
          type: 'number',
          description: '等比例缩放倍率（0.35 ~ 1.6），例如 0.72 表示将尺寸与内部字号同步缩小至 72%',
        },
        maxWidth: {
          type: 'number',
          description: '可选：最大像素宽度上限（100 ~ 572）',
        },
        maxHeight: {
          type: 'number',
          description: '可选：最大像素高度上限（60 ~ 700），例如将占满整页的长流程图限制在 maxHeight=260 以内',
        },
        compactGaps: {
          type: 'boolean',
          description: '是否同时压缩框体之间过长的空白箭头连接间距并裁去外框空白，默认 true',
        },
        targetGap: {
          type: 'number',
          description: '框体之间连接线的紧凑目标长度（px，8 ~ 36，默认 14）',
        },
        wrapMode: {
          type: 'string',
          enum: ['inline', 'square', 'tight', 'topAndBottom', 'behind', 'inFront'],
          description: '可选：同时修改该图片/流程图的 Word 原生文字环绕方式（如改为 square 四周型绕排，或 inline 恢复嵌入型）',
        },
        floatAlign: {
          type: 'string',
          enum: ['left', 'center', 'right'],
          description: '可选：浮动环绕时的水平停靠位置（left / center / right）',
        },
        summary: {
          type: 'string',
          description: '简短操作摘要，如「紧凑化并缩小流程图尺寸」',
        },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const schema = editor.schema;
      const blocks = listTopLevelBlocks(editor);
      const isResizableObj = b => b.nodeType === 'wordGroup' || b.nodeType === 'image' || b.nodeType === 'wordChart';
      const allDiagrams = blocks.filter(isResizableObj);
      if (!allDiagrams.length) {
        return { ok: false, error: '当前文档中未找到可调整尺寸的流程图、图片或图表' };
      }

      let targets = [];
      const mappedDiagIdx = Number.isInteger(args?.blockIndex) ? mapCtxIndex(ctx, args.blockIndex) : null;
      if (Number.isInteger(mappedDiagIdx) && blocks[mappedDiagIdx]) {
        const candidate = blocks[mappedDiagIdx];
        if (isResizableObj(candidate)) targets = [candidate];
      }
      if (!targets.length) {
        const { from: selFrom, to: selTo } = editor.state.selection;
        const selected = allDiagrams.find(b => b.from <= selTo && b.to >= selFrom);
        targets = selected ? [selected] : [allDiagrams.at(-1)];
      }

      const blk = targets[0];
      let oldInline = null;
      blk.node.descendants(c => {
        if (c.type.name === 'wordGroup' || c.type.name === 'image' || c.type.name === 'wordChart') oldInline = c;
      });
      if (!oldInline) return { ok: false, error: '目标区块不包含有效的流程图或图片节点' };

      const oldInfo = describeExistingDiagramNode(oldInline);
      const defaultScale = (args?.scale == null && args?.maxWidth == null && args?.maxHeight == null)
        ? (args?.wrapMode ? 1 : 0.8)
        : args?.scale;
      let transformed = transformExistingDiagramNode(oldInline, schema, {
        scale: defaultScale,
        maxWidth: args?.maxWidth,
        maxHeight: args?.maxHeight,
        compactGaps: args?.wrapMode && args?.compactGaps === undefined ? false : args?.compactGaps !== false,
        targetGap: args?.targetGap ?? 14,
      });
      if (!transformed) return { ok: false, error: '无法缩放该图形节点' };
      if (args?.wrapMode) {
        const nextFloat = buildWordFloatingAttr(args);
        transformed = transformed.type.create(
          { ...transformed.attrs, floating: nextFloat },
          transformed.content,
          transformed.marks,
        );
      }

      const newInfo = describeExistingDiagramNode(transformed);
      const nextPara = blk.node.type.create(
        { ...blk.node.attrs, spaceBefore: Math.min(Number(blk.node.attrs?.spaceBefore) || 6, 6), spaceAfter: Math.min(Number(blk.node.attrs?.spaceAfter) || 8, 8) },
        [transformed],
      );

      const pluginUnits = aiDiffPluginKey.getState(editor.state)?.stageUnits || [];
      const existingUnit = pluginUnits.find(u => (
        (oldInline.attrs?.objectId && u.objectId === oldInline.attrs.objectId)
        || (Array.isArray(u.blocks) && u.blocks.some(sb => sb.from === blk.from))
      ));

      const tr = editor.state.tr.setMeta('skipRevision', true);
      tr.replaceWith(blk.from, blk.to, nextPara);
      if (existingUnit) {
        tr.setMeta(aiDiffPluginKey, { removeStageUnitId: existingUnit.id });
      }
      editor.view.dispatch(tr);

      const summary = String(args?.summary || `紧凑缩放 · ${(oldInfo?.title || '流程图').slice(0, 12)}`).slice(0, 26);
      const beforeDesc = oldInfo ? `${oldInfo.width}×${oldInfo.height}px` : '原尺寸';
      const afterDesc = newInfo ? `${newInfo.width}×${newInfo.height}px` : '紧凑尺寸';

      let unit;
      if (existingUnit?.kind === 'object') {
        unit = ctx.stage.stageObjectUnit({
          objectType: transformed.type.name,
          objectId: transformed.attrs?.objectId || '',
          from: blk.from,
          to: blk.from + nextPara.nodeSize,
          summary,
          detail: `${beforeDesc} → ${afterDesc}`,
        });
      } else {
        const trueBeforeJSON = existingUnit?.blocks?.[0]?.beforeNodeJSON || blk.node.toJSON();
        unit = ctx.stage.stageFormatUnit({
          blocks: [{
            from: blk.from,
            to: blk.from + nextPara.nodeSize,
            beforeNodeJSON: trueBeforeJSON,
            afterNodeJSON: nextPara.toJSON(),
          }],
          summary,
          detail: `${beforeDesc} → ${afterDesc}`,
          beforeDesc,
          afterDesc,
        });
      }

      return {
        ok: true,
        summary,
        unitId: unit.id,
        data: {
          unitId: unit.id,
          before: beforeDesc,
          after: afterDesc,
          width: newInfo?.width,
          height: newInfo?.height,
          wrapMode: wrappingMode(transformed.attrs),
          hint: `已原地将流程图从 ${beforeDesc} 紧凑缩小为 ${afterDesc}，无需回读确认。`,
        },
      };
    },
  },

  {
    name: 'word_insert_textbox_or_image',
    label: '插入或设置 Word 原生文本框与独立插图/徽标',
    readOnly: false,
    description: '插入真正的 Word 原生文本框（<wps:txbx>，支持侧边栏注解框、浮动引语框、公文签章框、封面徽标框）或独立矢量/位图插图（<pic:pic>，支持透明底 SVG 矢量图标/印章/插画或 data:image/... 图片），或原地修改已有图片/文本框的尺寸、边框与 Word 文字环绕方式（wrapMode: inline 嵌入型 / square 四周型 / tight 紧密型 / topAndBottom 上下型 / behind 衬于文字下方 / inFront 浮于文字上方）。',
    inputSchema: {
      type: 'object',
      properties: {
        objectKind: {
          type: 'string',
          enum: ['textbox', 'image', 'update_existing'],
          description: '对象操作类型：textbox（插入原生 Word 文本框 <wps:txbx>）/ image（插入独立矢量 SVG 或位图图片 <pic:pic>）/ update_existing（原地修改 blockIndex 处已有图片或文本框的尺寸、文字环绕、边框或内容）',
        },
        blockIndex: {
          type: 'integer',
          description: '当 objectKind="update_existing" 时，目标图片或文本框所在的顶层块索引',
        },
        replaceBlockIndices: {
          type: 'array',
          items: { type: 'integer' },
          description: '可选：原地替换的旧块索引数组',
        },
        afterBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之后' },
        beforeBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之前' },
        title: { type: 'string', description: '对象名称/无障碍描述，如「侧边栏要点框」或「产品徽标」' },
        text: { type: 'string', description: '仅 textbox 使用：文本框内文字（支持 \\n 多行）' },
        svg: {
          type: 'string',
          description: '仅 image 使用：完整 <svg viewBox="...">...</svg> 矢量图形源码（自动 3× 超清光栅化为透明底 PNG 嵌入 .docx）',
        },
        dataUrl: {
          type: 'string',
          description: '仅 image 使用：data:image/png;base64,... 或 jpeg/gif/bmp 图片数据地址',
        },
        uploadedImageIndex: {
          type: 'integer',
          description: '仅 image 使用：直接将用户在本次对话中发送/粘贴的第 N 张图片（0 表示第 1 张附图）插入到文档，自动保持原图清晰度与宽高比，无需传输 base64',
        },
        transparent: {
          type: 'boolean',
          description: '仅 image + svg 可选：是否保持透明背景（徽标/图标/印章默认 true）',
        },
        shapeType: {
          type: 'string',
          enum: ['rect', 'roundRect', 'ellipse', 'diamond', 'chevron'],
          description: '仅 textbox 可选：文本框几何形状，默认 rect（圆角框可传 roundRect）',
        },
        width: { type: 'number', description: '显示宽度 px（40 ~ 560）' },
        height: { type: 'number', description: '显示高度 px（24 ~ 720）' },
        fill: { type: 'string', description: '仅 textbox 可选：填充背景色 hex（如 "#f8fafc"；传 "none" 为透明无填充）' },
        borderColor: { type: 'string', description: '边框颜色 hex（如 "#cbd5e1"）' },
        borderWidth: { type: 'number', description: '边框粗细 px（0 表示无边框，默认 textbox=1，image=0）' },
        borderStyle: { type: 'string', enum: ['solid', 'dashed', 'dotted'], description: '仅 textbox 可选：边框线型' },
        fontFamily: { type: 'string', description: '仅 textbox 可选：字体名称' },
        fontSize: { type: 'string', description: '仅 textbox 可选：字号，如 "10.5pt"' },
        color: { type: 'string', description: '仅 textbox 可选：文字颜色 hex' },
        bold: { type: 'boolean', description: '仅 textbox 可选：是否加粗' },
        textAlign: { type: 'string', enum: ['left', 'center', 'right', 'justify'], description: '仅 textbox 可选：内部段落水平对齐' },
        verticalAlign: { type: 'string', enum: ['top', 'center', 'bottom'], description: '仅 textbox 可选：内部垂直对齐' },
        wrapMode: {
          type: 'string',
          enum: ['inline', 'square', 'tight', 'topAndBottom', 'behind', 'inFront'],
          description: 'Word 原生文字环绕方式：inline（嵌入型，默认）/ square（四周型图文混排）/ tight（紧密型）/ topAndBottom（上下型）/ behind（衬于文字下方，如印章背景）/ inFront（浮于文字上方）',
        },
        floatAlign: {
          type: 'string',
          enum: ['left', 'center', 'right'],
          description: '当 wrapMode 非 inline 时的水平停靠位置（默认 right）；当 wrapMode="inline" 时表示所在段落对齐位置（默认 center）',
        },
        offsetX: { type: 'number', description: '可选：浮动环绕时的水平像素偏移' },
        offsetY: { type: 'number', description: '可选：浮动环绕时的垂直像素偏移' },
        caption: { type: 'string', description: '可选：下方居中图题，如「图 2：模块示意图」' },
        summary: { type: 'string', description: '简短中文操作摘要' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const schema = editor.schema;
      const blocks = listTopLevelBlocks(editor);
      const hasUploadedIdx = Number.isInteger(args?.uploadedImageIndex);
      const kind = args?.objectKind || (Number.isInteger(args?.blockIndex) && !args?.svg && !args?.dataUrl && !hasUploadedIdx && !args?.text ? 'update_existing' : (args?.svg || args?.dataUrl || hasUploadedIdx ? 'image' : 'textbox'));

      // 1. 原地更新已有图片或文本框（尺寸 / 环绕方式 / 边框 / 文本框内容）
      if (kind === 'update_existing') {
        const mappedIdx = Number.isInteger(args?.blockIndex) ? mapCtxIndex(ctx, args.blockIndex) : null;
        const blk = Number.isInteger(mappedIdx) ? blocks[mappedIdx] : blocks.find(b => ['image', 'wordTextBox', 'wordGroup'].includes(b.nodeType));
        if (!blk) return { ok: false, error: '未定位到可更新的图片或文本框区块，请传入有效的 blockIndex' };
        let targetChild = null;
        blk.node.descendants(c => {
          if (!targetChild && ['image', 'wordTextBox', 'wordGroup'].includes(c.type.name)) targetChild = c;
        });
        if (!targetChild) return { ok: false, error: '目标区块中未找到图片或文本框节点' };

        const beforeJSON = blk.node.toJSON();
        const nextChildAttrs = { ...targetChild.attrs };
        if (Number.isFinite(Number(args?.width)) && Number(args.width) > 0) {
          const w = Math.max(16, Math.min(572, Math.round(Number(args.width))));
          if (!Number.isFinite(Number(args?.height)) && nextChildAttrs.width > 0 && nextChildAttrs.height > 0) {
            nextChildAttrs.height = Math.max(16, Math.round(w * (nextChildAttrs.height / nextChildAttrs.width)));
          }
          nextChildAttrs.width = w;
        }
        if (Number.isFinite(Number(args?.height)) && Number(args.height) > 0) {
          nextChildAttrs.height = Math.max(16, Math.min(760, Math.round(Number(args.height))));
        }
        if (args?.wrapMode) {
          nextChildAttrs.floating = buildWordFloatingAttr(args);
        }
        if (typeof args?.borderColor === 'string') {
          nextChildAttrs.borderColor = args.borderColor === 'none' ? null : sanitizeWordColor(args.borderColor, ctx.userPrompt, '#64748b');
        }
        if (Number.isFinite(Number(args?.borderWidth))) {
          nextChildAttrs.borderWidth = Math.max(0, Math.min(16, Number(args.borderWidth)));
        }
        if (targetChild.type.name === 'wordTextBox') {
          if (typeof args?.fill === 'string') {
            nextChildAttrs.fill = args.fill === 'none' ? '' : sanitizeWordColor(args.fill, ctx.userPrompt, '#f8fafc');
          }
          if (typeof args?.text === 'string') {
            nextChildAttrs.text = args.text;
            nextChildAttrs.wordBaselineText = args.text;
            nextChildAttrs.wordContent = null;
          }
          if (['rect', 'roundRect', 'ellipse', 'diamond', 'chevron'].includes(args?.shapeType)) {
            nextChildAttrs.shapeType = args.shapeType;
          }
        }
        const updatedChild = targetChild.type.create(nextChildAttrs, targetChild.content, targetChild.marks);
        const nextParaAttrs = { ...blk.node.attrs };
        if (!nextChildAttrs.floating && ['left', 'center', 'right'].includes(args?.floatAlign)) {
          nextParaAttrs.textAlign = args.floatAlign;
        } else if (nextChildAttrs.floating) {
          nextParaAttrs.textAlign = 'left';
        }
        const rebuiltPara = blk.node.type.create(nextParaAttrs, [updatedChild], blk.node.marks);
        const tr = editor.state.tr.setMeta('skipRevision', true);
        tr.replaceWith(blk.from, blk.to, rebuiltPara);
        editor.view.dispatch(tr);

        const summary = String(args?.summary || `调整${targetChild.type.name === 'wordTextBox' ? '文本框' : '图片'}版式与环绕`).slice(0, 26);
        const unit = ctx.stage.stageFormatUnit({
          blocks: [{
            from: blk.from,
            to: blk.from + rebuiltPara.nodeSize,
            beforeNodeJSON: beforeJSON,
            afterNodeJSON: rebuiltPara.toJSON(),
          }],
          summary,
          detail: `${nextChildAttrs.width}×${nextChildAttrs.height}px · 环绕:${wrappingMode(nextChildAttrs)}`,
          beforeDesc: `原版式 (${wrappingMode(targetChild.attrs)})`,
          afterDesc: `${nextChildAttrs.width}×${nextChildAttrs.height}px (${wrappingMode(nextChildAttrs)})`,
        });
        return {
          ok: true,
          summary,
          unitId: unit.id,
          data: {
            unitId: unit.id,
            width: nextChildAttrs.width,
            height: nextChildAttrs.height,
            wrapMode: wrappingMode(nextChildAttrs),
          },
        };
      }

      // 2. 插入新的独立图片（SVG 矢量或位图 dataUrl）或原生 Word 文本框（wordTextBox）
      const objectId = crypto.randomUUID();
      const hunkId = crypto.randomUUID();
      const title = String(args?.title || (kind === 'image' ? '文档插图' : '文本框')).trim();
      let wrapperPara;
      let objectType;
      let outW = 0;
      let outH = 0;

      if (kind === 'image') {
        if (!schema.nodes.image) return { ok: false, error: '当前编辑器未启用图片节点' };
        let src = '';
        const uploadedCandidate = Number.isInteger(args?.uploadedImageIndex)
          ? ctx.uploadedImages?.[args.uploadedImageIndex]
          : (!args?.svg && !args?.dataUrl && ctx.uploadedImages?.length === 1 ? ctx.uploadedImages[0] : null);
        if (uploadedCandidate?.dataUrl) {
          src = uploadedCandidate.dataUrl;
          const natW = Math.max(24, Number(uploadedCandidate.width) || 360);
          const natH = Math.max(24, Number(uploadedCandidate.height) || 240);
          const ratio = natH / natW;
          if (Number(args?.width) > 0 && Number(args?.height) > 0) {
            outW = Math.max(24, Math.min(560, Math.round(Number(args.width))));
            outH = Math.max(24, Math.min(720, Math.round(Number(args.height))));
          } else if (Number(args?.width) > 0) {
            outW = Math.max(24, Math.min(560, Math.round(Number(args.width))));
            outH = Math.max(24, Math.min(720, Math.round(outW * ratio)));
          } else if (Number(args?.height) > 0) {
            outH = Math.max(24, Math.min(720, Math.round(Number(args.height))));
            outW = Math.max(24, Math.min(560, Math.round(outH / Math.max(0.1, ratio))));
          } else {
            const defaultMaxW = (args?.wrapMode && args.wrapMode !== 'inline') ? 220 : 460;
            outW = Math.min(defaultMaxW, natW);
            outH = Math.max(24, Math.min(720, Math.round(outW * ratio)));
          }
        } else if (typeof args?.svg === 'string' && args.svg.includes('<svg')) {
          const rendered = await renderSvgToPngDataUrl(args.svg, {
            width: args?.width,
            height: args?.height,
            scale: 3,
            transparent: args?.transparent !== false,
          });
          src = rendered.dataUrl;
          outW = rendered.width;
          outH = rendered.height;
        } else if (typeof args?.dataUrl === 'string' && /^data:image\/(png|jpeg|gif|bmp);base64,/i.test(args.dataUrl.trim())) {
          src = args.dataUrl.trim();
          outW = Math.max(24, Math.min(560, Math.round(Number(args?.width) || 240)));
          outH = Math.max(24, Math.min(700, Math.round(Number(args?.height) || 160)));
        } else {
          return { ok: false, error: '插入图片需提供 uploadedImageIndex（用户附图索引 0..N-1）、有效的 svg（<svg>...</svg>）或 dataUrl' };
        }
        const floating = buildWordFloatingAttr(args);
        const imgNode = schema.nodes.image.create({
          objectId,
          objectName: title,
          alt: title,
          src,
          width: outW,
          height: outH,
          ...(Number(args?.borderWidth) > 0 ? {
            borderWidth: Math.min(16, Number(args.borderWidth)),
            borderColor: sanitizeWordColor(args?.borderColor || '#cbd5e1', ctx.userPrompt, '#cbd5e1'),
          } : {}),
          ...(floating ? { floating } : {}),
        });
        const pAlign = floating ? 'left' : (['left', 'center', 'right'].includes(args?.floatAlign) ? args.floatAlign : 'center');
        wrapperPara = schema.nodes.paragraph.create(
          { textAlign: pAlign, spaceBefore: 6, spaceAfter: args?.caption ? 3 : 8, keepNext: Boolean(args?.caption) },
          [imgNode],
        );
        objectType = 'image';
      } else {
        if (!schema.nodes.wordTextBox) return { ok: false, error: '当前编辑器未启用原生文本框节点' };
        const fillHex = args?.fill === 'none'
          ? ''
          : sanitizeWordColor(args?.fill || '#f8fafc', ctx.userPrompt, '#f8fafc');
        const borderHex = args?.borderColor === 'none'
          ? ''
          : sanitizeWordColor(args?.borderColor || '#cbd5e1', ctx.userPrompt, '#cbd5e1');
        const textColor = sanitizeWordColor(args?.color || '#1f2937', ctx.userPrompt, '#1f2937');
        wrapperPara = buildWordBlockNode(schema, {
          type: 'textbox',
          objectId,
          title,
          text: String(args?.text || ''),
          shapeType: args?.shapeType || 'rect',
          width: args?.width,
          height: args?.height,
          fill: fillHex,
          borderColor: borderHex,
          borderWidth: args?.borderWidth,
          borderStyle: args?.borderStyle,
          fontFamily: args?.fontFamily,
          fontSize: args?.fontSize,
          color: textColor,
          bold: args?.bold,
          textAlign: args?.textAlign,
          verticalAlign: args?.verticalAlign,
          wrapMode: args?.wrapMode,
          floatAlign: args?.floatAlign,
          offsetX: args?.offsetX,
          offsetY: args?.offsetY,
          align: ['left', 'center', 'right'].includes(args?.floatAlign) ? args.floatAlign : 'center',
        }, null);
        const tbChild = wrapperPara?.firstChild;
        outW = tbChild?.attrs?.width || 240;
        outH = tbChild?.attrs?.height || 96;
        objectType = 'wordTextBox';
      }

      const insertNodes = [wrapperPara];
      const captionText = String(args?.caption || '').trim();
      if (captionText) {
        const marks = [];
        if (schema.marks.bold) marks.push(schema.marks.bold.create());
        if (schema.marks.textStyle) marks.push(schema.marks.textStyle.create({ fontSize: '10pt', color: '#111827' }));
        if (schema.marks.aiChange) marks.push(schema.marks.aiChange.create({ id: hunkId, kind: 'insert', streaming: false, summary: title }));
        insertNodes.push(
          schema.nodes.paragraph.create(
            { textAlign: 'center', spaceBefore: 2, spaceAfter: 8, lineHeight: 1.35 },
            [schema.text(captionText, marks)],
          ),
        );
      }

      const summary = String(args?.summary || `${objectType === 'image' ? '插图' : '文本框'} · ${title}`).slice(0, 24);
      const replaceIndices = mapCtxIndices(ctx, args?.replaceBlockIndices).sort((a, b) => a - b);
      if (replaceIndices.length) {
        const targets = replaceIndices.map(i => blocks[i]).filter(Boolean);
        if (targets.length) {
          const cleanNodes = insertNodes.map(n => schema.nodeFromJSON(stripAiMarksFromNodeJSON(n.toJSON())));
          const rep = replaceTargetBlocksInPlace(editor, ctx, {
            targets,
            newPmNodes: cleanNodes,
            hunkId,
            summary,
            detail: `${objectType === 'image' ? '插图' : '原生文本框'} · ${outW}×${outH}px`,
          });
          return {
            ok: true,
            summary,
            unitId: rep.unitId,
            data: { unitId: rep.unitId, objectId, objectType, width: outW, height: outH, wrapMode: args?.wrapMode || 'inline' },
          };
        }
      }

      const posInfo = resolveInsertPos(editor.state.doc, {
        afterBlockIndex: args?.afterBlockIndex,
        beforeBlockIndex: args?.beforeBlockIndex,
      }, ctx);
      const tr = editor.state.tr.setMeta('skipRevision', true);
      let insertedFrom = 0;
      if (typeof posInfo === 'object') {
        insertedFrom = posInfo.replaceFrom;
        tr.replaceWith(posInfo.replaceFrom, posInfo.replaceTo, insertNodes);
      } else {
        insertedFrom = posInfo;
        tr.insert(posInfo, insertNodes);
      }
      editor.view.dispatch(tr);

      const unit = ctx.stage.stageObjectUnit({
        id: captionText ? crypto.randomUUID() : hunkId,
        objectType,
        objectId,
        from: insertedFrom,
        to: insertedFrom + wrapperPara.nodeSize,
        summary,
        detail: `${objectType === 'image' ? '原生图片' : '原生文本框'} · ${outW}×${outH}px · ${args?.wrapMode || 'inline'}`,
      });
      if (captionText) finalizeAiHunkStreaming(editor, hunkId);

      return {
        ok: true,
        summary,
        unitId: unit.id,
        data: {
          unitId: unit.id,
          objectId,
          objectType,
          width: outW,
          height: outH,
          wrapMode: args?.wrapMode || 'inline',
        },
      };
    },
  },

  {
    name: 'word_generate_and_insert_image',
    label: '生成 AI 配图/插画并填充到文档',
    readOnly: false,
    description: '按文档主题自动生成高清配图/插画并直接嵌入 Word 文档指定位置（<pic:pic>），支持居中横幅插图、章节概念配图、左文右图/左图右文四周环绕混排（wrapMode:"square"）与标准图题（caption）。双引擎保障 100% 出图：① 若配置了生图模型或传 preferRasterApi=true，优先调用上游 AI 图像生成接口；② 同时支持传入精心构图的 svgIllustration 矢量插画源码（渐变背景、几何层次、图标场景与中文标签），由本地 3× 超采样光栅化为超清 PNG 嵌入 .docx，兼容任意大模型与离线导出！',
    inputSchema: {
      type: 'object',
      required: ['title'],
      properties: {
        title: { type: 'string', description: '配图主题名称与无障碍描述，如「系统总体场景示意图」' },
        prompt: { type: 'string', description: '详细的视觉画面构图描述词（用于生图模型或自动构图参考）' },
        svgIllustration: {
          type: 'string',
          description: '强烈推荐同时提供的完整高清矢量场景插画 <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 800 420">...</svg> 源码（建议设计优雅渐变底色、层次丰富的卡片/建筑/设备/数据流几何插画元素与清晰中文视觉标注；当当前接口为纯对话模型如 Claude/DeepSeek/Kimi 时，系统自动以 3× 超高清光栅化为 PNG 图片填充进文档，100% 稳定美观）',
        },
        preferRasterApi: {
          type: 'boolean',
          description: '可选：是否优先请求上游点阵生图 API（当 AI 设置中填写了生图模型时默认自动开启；失败时无缝回退至 svgIllustration 渲染）',
        },
        caption: { type: 'string', description: '可选：图片下方居中的标准 Word 图题，如「图 1：多智能体协同作业场景示意图」' },
        width: { type: 'number', description: '图片在 Word 页面中的显示宽度 px（80 ~ 540；独立横幅配图推荐 440~500，四周环绕插图推荐 190~240）' },
        height: { type: 'number', description: '可选：图片显示高度 px（省略时按真实图片宽高比自动等比计算）' },
        wrapMode: {
          type: 'string',
          enum: ['inline', 'square', 'tight', 'topAndBottom', 'behind', 'inFront'],
          description: 'Word 原生文字环绕方式：inline（居中或行内嵌入，默认）/ square（四周型图文绕排，适合段落侧边配图）/ tight（紧密型）/ topAndBottom（上下型）',
        },
        floatAlign: {
          type: 'string',
          enum: ['left', 'center', 'right'],
          description: '当 wrapMode="inline" 时为段落对齐（默认 center）；当 wrapMode 为浮动环绕时为水平停靠位置（默认 right，实现左文右图）',
        },
        borderWidth: { type: 'number', description: '可选：图片外边框粗细 px（0~6，默认 0）' },
        borderColor: { type: 'string', description: '可选：图片外边框颜色 hex' },
        afterBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之后' },
        beforeBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之前' },
        replaceBlockIndices: { type: 'array', items: { type: 'integer' }, description: '可选：原地替换的旧块索引数组' },
        summary: { type: 'string', description: '简短中文操作摘要，如「生成并插入系统场景配图」' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const schema = editor.schema;
      if (!schema.nodes.image) return { ok: false, error: '当前编辑器未启用图片节点' };
      const blocks = listTopLevelBlocks(editor);
      const title = String(args?.title || 'AI 生成配图').trim();
      const promptText = String(args?.prompt || title).trim();
      const isFloatingWrap = Boolean(args?.wrapMode && args.wrapMode !== 'inline');
      const targetW = Math.max(80, Math.min(540, Math.round(Number(args?.width) || (isFloatingWrap ? 215 : 460))));

      let pngDataUrl = '';
      let outW = targetW;
      let outH = Number(args?.height) > 0 ? Math.max(60, Math.min(680, Math.round(Number(args.height)))) : 0;
      let engineUsed = 'svg_illustration_3x';

      // 1. 若配置了生图模型或显式请求点阵生图 API，则优先尝试上游生图端点
      const shouldTryApi = Boolean(
        ctx.desktop?.aiGenerateImage
        && ctx.endpoint?.apiKey
        && (Boolean(ctx.endpoint?.imageModel) || args?.preferRasterApi === true),
      );
      if (shouldTryApi) {
        try {
          const genRes = await ctx.desktop.aiGenerateImage({
            protocol: ctx.endpoint.protocol,
            baseUrl: ctx.endpoint.baseUrl,
            apiKey: ctx.endpoint.apiKey,
            imageModel: ctx.endpoint.imageModel || '',
            prompt: promptText,
            size: isFloatingWrap ? '1024x1024' : '1024x1024',
          });
          if (genRes?.ok && genRes.dataBase64) {
            const rawUrl = `data:${genRes.mimeType || 'image/png'};base64,${genRes.dataBase64}`;
            const normalized = await new Promise((resolve, reject) => {
              const img = new Image();
              img.onload = () => {
                const nw = img.naturalWidth || 1024;
                const nh = img.naturalHeight || 1024;
                const canvas = document.createElement('canvas');
                canvas.width = nw;
                canvas.height = nh;
                const c2d = canvas.getContext('2d');
                c2d.drawImage(img, 0, 0);
                resolve({ dataUrl: canvas.toDataURL('image/png'), width: nw, height: nh });
              };
              img.onerror = () => reject(new Error('生成图像解码失败'));
              img.src = rawUrl;
            });
            pngDataUrl = normalized.dataUrl;
            const ratio = normalized.height / Math.max(1, normalized.width);
            outW = targetW;
            outH = outH || Math.max(60, Math.min(680, Math.round(targetW * ratio)));
            engineUsed = `raster_api:${genRes.model || 'image'}`;
          }
        } catch {
          // 自动平滑回退至 3× 高清矢量插图光栅化引擎
        }
      }

      // 2. 矢量插图 3× 高清光栅化引擎（支持模型自定义 SVG 插画或内置现代主题插画兜底）
      if (!pngDataUrl) {
        let svgCode = typeof args?.svgIllustration === 'string' && args.svgIllustration.includes('<svg')
          ? args.svgIllustration.trim()
          : '';
        if (!svgCode) {
          const escXml = s => String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
          const safeTitle = escXml(title.slice(0, 26));
          const safeSub = escXml(promptText.replace(/\s+/g, ' ').slice(0, 44));
          svgCode = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 800 400" width="800" height="400">
            <defs>
              <linearGradient id="bg" x1="0%" y1="0%" x2="100%" y2="100%">
                <stop offset="0%" stop-color="#f8fafc"/>
                <stop offset="55%" stop-color="#eef2ff"/>
                <stop offset="100%" stop-color="#e0f2fe"/>
              </linearGradient>
              <linearGradient id="accent" x1="0%" y1="0%" x2="100%" y2="0%">
                <stop offset="0%" stop-color="#2563eb"/>
                <stop offset="100%" stop-color="#0ea5e9"/>
              </linearGradient>
            </defs>
            <rect width="800" height="400" rx="18" fill="url(#bg)" stroke="#cbd5e1" stroke-width="2"/>
            <circle cx="690" cy="95" r="110" fill="#bae6fd" opacity="0.35"/>
            <circle cx="130" cy="320" r="95" fill="#c7d2fe" opacity="0.35"/>
            <rect x="56" y="56" width="84" height="8" rx="4" fill="url(#accent)"/>
            <text x="56" y="108" font-family="Microsoft YaHei, sans-serif" font-size="28" font-weight="700" fill="#0f172a">${safeTitle}</text>
            <text x="56" y="144" font-family="Microsoft YaHei, sans-serif" font-size="15" fill="#475569">${safeSub}</text>
            <g transform="translate(56, 182)">
              <rect x="0" y="0" width="208" height="154" rx="12" fill="#ffffff" stroke="#cbd5e1" stroke-width="1.5"/>
              <circle cx="38" cy="40" r="18" fill="#dbeafe"/>
              <rect x="28" y="32" width="20" height="16" rx="4" fill="#2563eb"/>
              <rect x="24" y="76" width="120" height="12" rx="6" fill="#1e293b" opacity="0.82"/>
              <rect x="24" y="100" width="156" height="9" rx="4.5" fill="#94a3b8" opacity="0.55"/>
              <rect x="24" y="118" width="132" height="9" rx="4.5" fill="#94a3b8" opacity="0.4"/>
              <rect x="240" y="0" width="208" height="154" rx="12" fill="#ffffff" stroke="#cbd5e1" stroke-width="1.5"/>
              <circle cx="278" cy="40" r="18" fill="#e0f2fe"/>
              <polygon points="278,27 290,48 266,48" fill="#0284c7"/>
              <rect x="264" y="76" width="128" height="12" rx="6" fill="#1e293b" opacity="0.82"/>
              <rect x="264" y="100" width="156" height="9" rx="4.5" fill="#94a3b8" opacity="0.55"/>
              <rect x="264" y="118" width="118" height="9" rx="4.5" fill="#94a3b8" opacity="0.4"/>
              <rect x="480" y="0" width="208" height="154" rx="12" fill="#ffffff" stroke="#cbd5e1" stroke-width="1.5"/>
              <circle cx="518" cy="40" r="18" fill="#dcfce7"/>
              <circle cx="518" cy="40" r="8" fill="#16a34a"/>
              <rect x="504" y="76" width="116" height="12" rx="6" fill="#1e293b" opacity="0.82"/>
              <rect x="504" y="100" width="154" height="9" rx="4.5" fill="#94a3b8" opacity="0.55"/>
              <rect x="504" y="118" width="136" height="9" rx="4.5" fill="#94a3b8" opacity="0.4"/>
            </g>
          </svg>`;
        }
        const rendered = await renderSvgToPngDataUrl(svgCode, {
          width: targetW,
          ...(outH > 0 ? { height: outH } : {}),
          scale: 3,
          transparent: false,
        });
        pngDataUrl = rendered.dataUrl;
        outW = rendered.width;
        outH = rendered.height;
      }

      const objectId = crypto.randomUUID();
      const hunkId = crypto.randomUUID();
      const floating = buildWordFloatingAttr(args);
      const imgNode = schema.nodes.image.create({
        objectId,
        objectName: title,
        alt: title,
        src: pngDataUrl,
        width: outW,
        height: outH,
        ...(Number(args?.borderWidth) > 0 ? {
          borderWidth: Math.min(8, Number(args.borderWidth)),
          borderColor: sanitizeWordColor(args?.borderColor || '#cbd5e1', ctx.userPrompt, '#cbd5e1'),
        } : {}),
        ...(floating ? { floating } : {}),
      });
      const pAlign = floating ? 'left' : (['left', 'center', 'right'].includes(args?.floatAlign) ? args.floatAlign : 'center');
      const wrapperPara = schema.nodes.paragraph.create(
        { textAlign: pAlign, spaceBefore: 6, spaceAfter: args?.caption ? 3 : 8, keepNext: Boolean(args?.caption) },
        [imgNode],
      );

      const insertNodes = [wrapperPara];
      const captionText = String(args?.caption || '').trim();
      if (captionText && !floating) {
        const marks = [];
        if (schema.marks.bold) marks.push(schema.marks.bold.create());
        if (schema.marks.textStyle) marks.push(schema.marks.textStyle.create({ fontSize: '10pt', color: '#111827' }));
        if (schema.marks.aiChange) marks.push(schema.marks.aiChange.create({ id: hunkId, kind: 'insert', streaming: false, summary: title }));
        insertNodes.push(
          schema.nodes.paragraph.create(
            { textAlign: 'center', spaceBefore: 2, spaceAfter: 8, lineHeight: 1.35 },
            [schema.text(captionText, marks)],
          ),
        );
      }

      const summary = String(args?.summary || `AI配图 · ${title}`).slice(0, 24);
      const replaceIndices = mapCtxIndices(ctx, args?.replaceBlockIndices).sort((a, b) => a - b);
      if (replaceIndices.length) {
        const targets = replaceIndices.map(i => blocks[i]).filter(Boolean);
        if (targets.length) {
          const cleanNodes = insertNodes.map(n => schema.nodeFromJSON(stripAiMarksFromNodeJSON(n.toJSON())));
          const rep = replaceTargetBlocksInPlace(editor, ctx, {
            targets,
            newPmNodes: cleanNodes,
            hunkId,
            summary,
            detail: `AI配图 · ${outW}×${outH}px`,
          });
          return {
            ok: true,
            summary,
            unitId: rep.unitId,
            data: { unitId: rep.unitId, objectId, engineUsed, width: outW, height: outH, wrapMode: args?.wrapMode || 'inline' },
          };
        }
      }

      const posInfo = resolveInsertPos(editor.state.doc, {
        afterBlockIndex: args?.afterBlockIndex,
        beforeBlockIndex: args?.beforeBlockIndex,
      }, ctx);
      const tr = editor.state.tr.setMeta('skipRevision', true);
      let insertedFrom = 0;
      if (typeof posInfo === 'object') {
        insertedFrom = posInfo.replaceFrom;
        tr.replaceWith(posInfo.replaceFrom, posInfo.replaceTo, insertNodes);
      } else {
        insertedFrom = posInfo;
        tr.insert(posInfo, insertNodes);
      }
      editor.view.dispatch(tr);

      const unit = ctx.stage.stageObjectUnit({
        id: captionText && !floating ? crypto.randomUUID() : hunkId,
        objectType: 'image',
        objectId,
        from: insertedFrom,
        to: insertedFrom + wrapperPara.nodeSize,
        summary,
        detail: `AI配图 · ${outW}×${outH}px · ${args?.wrapMode || 'inline'}`,
      });
      return {
        ok: true,
        summary,
        unitId: unit.id,
        data: {
          unitId: unit.id,
          objectId,
          engineUsed,
          width: outW,
          height: outH,
          wrapMode: args?.wrapMode || 'inline',
        },
      };
    },
  },

  {
    name: 'word_insert_callout',
    label: '插入重点提示框',
    readOnly: false,
    description: '插入带原生 Word 左侧主题色粗边框与柔和底纹的重点提示框/核心结论摘要框（导出 .docx 保留原生边框与底纹）。',
    inputSchema: {
      type: 'object',
      required: ['text'],
      properties: {
        title: { type: 'string', description: '提示框小标题，如「核心结论」或「注意事项」' },
        text: { type: 'string', description: '提示框正文内容' },
        tone: { type: 'string', enum: ['note', 'info', 'tip', 'warning'], description: '视觉色调，默认 note（素雅中性灰）' },
        replaceBlockIndices: { type: 'array', items: { type: 'integer' }, description: '可选：要原地替换为提示框的已有块索引数组' },
        beforeBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之前' },
        afterBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之后' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const summary = `提示框 · ${String(args?.title || args?.text || '').slice(0, 14)}`;
      const calloutSpec = {
        type: 'callout',
        title: args?.title || '',
        text: String(args?.text || '').trim(),
        tone: ['note', 'info', 'tip', 'warning'].includes(args?.tone) ? args.tone : 'note',
      };
      const replaceIndices = mapCtxIndices(ctx, args?.replaceBlockIndices).sort((a, b) => a - b);
      if (replaceIndices.length) {
        const existing = listTopLevelBlocks(editor);
        const targets = replaceIndices.map(i => existing[i]).filter(Boolean);
        if (targets.length) {
          const pmNode = buildWordBlockNode(editor.schema, calloutSpec, null);
          const rep = replaceTargetBlocksInPlace(editor, ctx, {
            targets,
            newPmNodes: pmNode ? [pmNode] : [],
            summary,
            detail: '原地替换为重点提示框',
          });
          return { ok: true, summary, unitId: rep.unitId, data: { hunkId: rep.unitId } };
        }
      }
      const atPos = resolveBlockInsertAnchor(editor, args, ctx);
      const res = await streamSingleHunkBlocks(editor, {
        blocks: [calloutSpec],
        summary,
        atPos,
        signal: ctx.signal,
        speedMs: ctx.speedMs ?? 6,
      });
      return {
        ok: true,
        summary,
        unitId: res.hunkId,
        data: { hunkId: res.hunkId, added: res.added },
      };
    },
  },

  {
    name: 'word_edit_selection',
    label: '精准修改或排版当前选区',
    readOnly: false,
    description: '直接对用户当前在画布中框选的精确字符区间执行局部文本改写（newText）或局部字符级样式设置（加粗、斜体、下划线、删除线、高亮、颜色、字体、字号、上下标、超链接），丝毫不影响同段落内未选中的前后语句。当存在【当前用户选区】且做局部润色/翻译/精简/高亮加粗时优先调用，可配合 finalReply 一步极速完成。',
    inputSchema: {
      type: 'object',
      properties: {
        newText: {
          type: 'string',
          description: '可选：用于替换当前选中文本的新文本（若仅调整选中文字的加粗/高亮/字号等样式而不改文字，请勿传此字段）',
        },
        format: {
          type: 'object',
          description: '可选：应用到选中文字的字符级格式',
          properties: {
            bold: { type: 'boolean' },
            italic: { type: 'boolean' },
            underline: { type: 'boolean' },
            underlineStyle: {
              type: 'string',
              enum: ['single', 'double', 'thick', 'dotted', 'dash', 'dotDash', 'wave', 'words', 'none'],
              description: '可选：Word 原生下划线线型（如 double 双下划线、thick 粗线、wave 波浪线、dotted 点线）',
            },
            underlineColor: { type: 'string', description: '可选：独立下划线颜色 hex（如 "#dc2626"）' },
            strike: { type: 'boolean' },
            superscript: { type: 'boolean' },
            subscript: { type: 'boolean' },
            letterSpacing: { type: 'number', description: '可选：字符间距磅值（如 2~6 表示标题加宽字距，0 恢复标准字距）' },
            textScale: { type: 'number', description: '可选：字符水平缩放百分比（1~600，100 为标准）' },
            characterBorder: { type: 'boolean', description: '可选：字符方框边框（方框字）' },
            highlight: { type: 'string', description: '高亮底色 hex（如 "#fef08a"；传 "none" 移除高亮）' },
            backgroundColor: { type: 'string', description: '可选：字符底纹背景色 hex' },
            color: { type: 'string', description: '文字颜色 hex' },
            fontFamily: { type: 'string', description: '字体名称，如 微软雅黑、楷体、宋体、Times New Roman' },
            fontSize: { type: 'string', description: '字号，如 12pt、14pt' },
            href: { type: 'string', description: '超链接 URL（如 "https://..." 或页内书签 "#bookmarkName"；传 "none" 移除链接）' },
          },
        },
        summary: { type: 'string', description: '简短摘要，如「润色选中语句」或「选区加粗高亮」' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const schema = editor.schema;
      const docSize = editor.state.doc.content.size;
      const liveSel = editor.state.selection;
      const rawFrom = Number.isInteger(ctx.selection?.from) ? ctx.selection.from : liveSel?.from;
      const rawTo = Number.isInteger(ctx.selection?.to) ? ctx.selection.to : liveSel?.to;

      if (!Number.isInteger(rawFrom) || !Number.isInteger(rawTo) || rawTo <= rawFrom) {
        return { ok: false, error: '当前未检测到非空文本选区，请改用 word_replace_blocks 或 word_format_blocks 按块索引操作' };
      }

      const safeFrom = Math.max(0, Math.min(rawFrom, docSize));
      const safeTo = Math.max(safeFrom, Math.min(rawTo, docSize));
      if (safeTo <= safeFrom) {
        return { ok: false, error: '选区范围无效' };
      }

      const fmt = args?.format && typeof args.format === 'object' ? { ...args.format } : null;
      if (fmt?.color) {
        fmt.color = sanitizeWordColor(fmt.color, ctx.userPrompt, '#111827');
      }

      // 模式 A：文本改写（可选同步携带字符样式）
      if (typeof args?.newText === 'string') {
        const summary = String(args?.summary || '改写选中内容').slice(0, 22);
        const res = await streamDiffIntoRange(editor, {
          from: safeFrom,
          to: safeTo,
          newText: args.newText,
          summary,
          style: fmt,
          signal: ctx.signal,
          speedMs: 0,
        });
        return {
          ok: true,
          summary,
          unitId: res.changed ? res.hunkId : '',
          data: {
            hunkId: res.changed ? res.hunkId : '',
            changed: res.changed,
            added: res.added,
            removed: res.removed,
            hint: '选区改写已实时呈现，无需回读确认。',
          },
        };
      }

      // 模式 B：纯字符格式设置（不改动原文文字）
      if (!fmt || !Object.keys(fmt).length) {
        return { ok: false, error: '请提供 newText（改写文本）或 format（字符样式）' };
      }

      const blocks = listTopLevelBlocks(editor).filter(b => safeFrom < b.to && safeTo > b.from);
      if (!blocks.length) {
        return { ok: false, error: '未定位到选区所在段落区块' };
      }

      const beforeByFrom = new Map();
      for (const blk of blocks) {
        beforeByFrom.set(blk.from, blk.node.toJSON());
      }

      const isOff = v => v === false || v === 'false' || v === 'none' || v === '';
      const tr = editor.state.tr.setMeta('skipRevision', true);

      if (fmt.bold === false && schema.marks.bold) tr.removeMark(safeFrom, safeTo, schema.marks.bold);
      if (fmt.italic === false && schema.marks.italic) tr.removeMark(safeFrom, safeTo, schema.marks.italic);
      if (fmt.strike === false && schema.marks.strike) tr.removeMark(safeFrom, safeTo, schema.marks.strike);
      if (fmt.superscript === false && schema.marks.superscript) tr.removeMark(safeFrom, safeTo, schema.marks.superscript);
      if (fmt.subscript === false && schema.marks.subscript) tr.removeMark(safeFrom, safeTo, schema.marks.subscript);
      if (fmt.underline === false || fmt.underlineStyle === 'none') {
        if (schema.marks.wordUnderline) tr.removeMark(safeFrom, safeTo, schema.marks.wordUnderline);
        if (schema.marks.underline) tr.removeMark(safeFrom, safeTo, schema.marks.underline);
      }
      if (fmt.characterBorder === false && schema.marks.characterBorder) {
        tr.removeMark(safeFrom, safeTo, schema.marks.characterBorder);
      }
      if (fmt.highlight !== undefined && isOff(fmt.highlight) && schema.marks.highlight) {
        tr.removeMark(safeFrom, safeTo, schema.marks.highlight);
      }
      if (fmt.href !== undefined && isOff(fmt.href) && schema.marks.link) {
        tr.removeMark(safeFrom, safeTo, schema.marks.link);
      }

      const tsKeys = ['fontFamily', 'fontSize', 'color', 'backgroundColor', 'letterSpacing', 'textScale', 'textPosition', 'eastAsianCombine', 'eastAsianVertical'];
      const nonTsSpec = { ...fmt };
      for (const k of tsKeys) delete nonTsSpec[k];
      const addMarks = buildRunMarks(schema, nonTsSpec);
      for (const m of addMarks) tr.addMark(safeFrom, safeTo, m);

      const hasTsPatch = tsKeys.some(k => fmt[k] !== undefined);
      if (hasTsPatch && schema.marks.textStyle) {
        editor.state.doc.nodesBetween(safeFrom, safeTo, (node, pos) => {
          if (!node.isText) return;
          const segStart = Math.max(pos, safeFrom);
          const segEnd = Math.min(pos + node.nodeSize, safeTo);
          if (segEnd <= segStart) return;
          const tsMarks = buildRunMarks(schema, Object.fromEntries(tsKeys.filter(k => fmt[k] !== undefined).map(k => [k, fmt[k]])), node.marks);
          const tsMark = tsMarks.find(m => m.type.name === 'textStyle');
          if (tsMark) tr.addMark(segStart, segEnd, tsMark);
          else tr.removeMark(segStart, segEnd, schema.marks.textStyle);
        });
      }

      if (tr.docChanged) editor.view.dispatch(tr);

      const afterDoc = editor.state.doc;
      const snapshots = blocks.map(blk => {
        const afterNode = afterDoc.nodeAt(blk.from);
        return {
          from: blk.from,
          to: blk.from + (afterNode ? afterNode.nodeSize : blk.node.nodeSize),
          beforeNodeJSON: beforeByFrom.get(blk.from),
          afterNodeJSON: afterNode ? afterNode.toJSON() : blk.node.toJSON(),
        };
      });

      const summary = String(args?.summary || '选区字符格式').slice(0, 22);
      const unit = ctx.stage.stageFormatUnit({
        blocks: snapshots,
        summary,
        detail: `选区 ${safeTo - safeFrom} 字样式更新`,
        beforeDesc: '原选区字符样式',
        afterDesc: summary,
      });

      return {
        ok: true,
        summary,
        unitId: unit.id,
        data: { unitId: unit.id, range: [safeFrom, safeTo] },
      };
    },
  },

  {
    name: 'word_replace_blocks',
    label: '原地改写指定段落',
    readOnly: false,
    description: '对文档中已有的指定文本块（按 blockIndex）执行干净的原地改写（不残留红色删除线旧文，多个连续改写块自动合并为 1 个连续柔和底纹审阅块，支持一键对比原样与 100% 拒绝还原原文）。',
    inputSchema: {
      type: 'object',
      required: ['replacements'],
      properties: {
        summary: { type: 'string', description: '本次改写的简短中文摘要' },
        replacements: {
          type: 'array',
          description: '需要改写的块列表',
          items: {
            type: 'object',
            required: ['blockIndex', 'newText'],
            properties: {
              blockIndex: { type: 'integer', description: '目标块索引（由 word_read_blocks 返回）' },
              newText: { type: 'string', description: '改写后的纯文本（严禁含 Markdown 符号）' },
              style: {
                type: 'object',
                description: '可选同步应用的段落格式',
                properties: {
                  align: { type: 'string', enum: ['left', 'center', 'right', 'justify'] },
                  firstLine: { type: 'number' },
                  lineHeight: { type: 'number' },
                  headingLevel: { type: 'integer' },
                  fontFamily: { type: 'string' },
                  fontSize: { type: 'string' },
                  color: { type: 'string' },
                  bold: { type: 'boolean' },
                },
              },
            },
          },
        },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const rawList = Array.isArray(args?.replacements) ? args.replacements : (Array.isArray(args?.edits) ? args.edits : []);
      const items = [...rawList]
        .filter(r => r && Number.isInteger(r.blockIndex) && typeof r.newText === 'string')
        .map(r => ({ ...r, blockIndex: mapCtxIndex(ctx, r.blockIndex) }))
        .sort((a, b) => b.blockIndex - a.blockIndex);
      if (!items.length) return { ok: false, error: 'replacements 不能为空' };

      const hunkId = crypto.randomUUID();
      const summary = String(args?.summary || '润色改写').slice(0, 22);
      let totalAdded = 0;
      let totalRemoved = 0;
      let changedCount = 0;
      const skipped = [];

      for (const item of items) {
        const blocks = listTopLevelBlocks(editor);
        const target = blocks[item.blockIndex];
        if (!target) {
          skipped.push({ blockIndex: item.blockIndex, reason: '索引超出文档范围' });
          continue;
        }
        if (target.nodeType === 'bulletList' || target.nodeType === 'orderedList') {
          const itemParas = [];
          target.node.descendants((ch, rel) => {
            if (ch.isTextblock) {
              itemParas.push({
                from: target.from + 1 + rel + 1,
                to: target.from + 1 + rel + ch.nodeSize - 1,
              });
            }
          });
          const newLines = String(item.newText || '')
            .split(/\r?\n/)
            .map(l => l.replace(/^\s*(?:[-*•]|\d+[.)、]|[（(]\d+[)）])\s*/, '').trim())
            .filter(Boolean);
          if (itemParas.length && newLines.length === itemParas.length) {
            let listChanged = false;
            for (let li = itemParas.length - 1; li >= 0; li--) {
              const pRange = itemParas[li];
              const res = await streamDiffIntoRange(editor, {
                from: pRange.from,
                to: pRange.to,
                newText: newLines[li],
                summary,
                hunkId,
                finalize: false,
                signal: ctx.signal,
                speedMs: ctx.speedMs ?? 6,
              });
              if (res.changed) {
                listChanged = true;
                totalAdded += res.added;
                totalRemoved += res.removed;
              }
            }
            if (listChanged) changedCount++;
          } else if (newLines.length) {
            const newListNode = buildWordBlockNode(editor.schema, { type: target.nodeType, items: newLines }, null);
            if (newListNode) {
              const rep = replaceTargetBlocksInPlace(editor, ctx, {
                targets: [target],
                newPmNodes: [newListNode],
                hunkId,
                summary,
                detail: '列表更新',
              });
              totalAdded += rep.added;
              totalRemoved += rep.removed;
              changedCount++;
            }
          }
          continue;
        }
        if (!target.isTextblock) {
          const guide = target.nodeType === 'table'
            ? '目标为表格，请使用 word_edit_table 或 word_find_replace'
            : (target.nodeType === 'wordGroup' || target.nodeType === 'image')
              ? '目标为流程图/图片，请使用 word_insert_diagram(replaceBlockIndices) 或 word_resize_diagram'
              : `节点类型 ${target.nodeType} 不支持纯文本改写，可使用 word_insert_section(replaceBlockIndices)`;
          skipped.push({ blockIndex: item.blockIndex, nodeType: target.nodeType, reason: guide });
          continue;
        }
        let cleanStyle = item.style && typeof item.style === 'object' ? { ...item.style } : null;
        if (cleanStyle?.color) {
          let existingNeutral = '';
          target.node.forEach(ch => {
            if (!existingNeutral && ch.isText) {
              const c = ch.marks?.find(m => m.type.name === 'textStyle')?.attrs?.color;
              if (c && isNeutralHex(c)) existingNeutral = c;
            }
          });
          cleanStyle.color = sanitizeWordColor(cleanStyle.color, ctx.userPrompt, existingNeutral || '#111827');
        }
        const res = await streamDiffIntoRange(editor, {
          from: target.innerFrom,
          to: target.innerTo,
          newText: item.newText,
          summary,
          style: cleanStyle,
          hunkId,
          finalize: false,
          signal: ctx.signal,
          speedMs: ctx.speedMs ?? 9,
        });
        if (res.changed) {
          changedCount++;
          totalAdded += res.added;
          totalRemoved += res.removed;
        }
      }

      if (changedCount > 0) {
        /// 完成流式状态并聚焦审阅栏。
        finalizeAiHunkStreaming(editor, hunkId);
        setActiveAiHunk(editor, hunkId, true);
      }

      return {
        ok: changedCount > 0 || skipped.length === 0,
        summary: `${summary}（${changedCount} 处）`,
        unitId: changedCount > 0 ? hunkId : '',
        ...(changedCount === 0 && skipped.length ? { error: skipped.map(s => `[${s.blockIndex}] ${s.reason}`).join('；') } : {}),
        data: {
          hunkId: changedCount > 0 ? hunkId : '',
          changedCount,
          added: totalAdded,
          removed: totalRemoved,
          ...(skipped.length ? { skipped } : {}),
          hint: '修改已实时呈现在画布审阅区，无需再调用 word_read_blocks 回读确认。',
        },
      };
    },
  },

  {
    name: 'word_find_replace',
    label: '批量查找与替换文本',
    readOnly: false,
    description: '在整篇 Word 文档或指定区块范围内执行一处或多处关键词/正则表达式批量查找替换（全面覆盖正文段落、标题、列表条目与表格单元格），所有替换原地干净生效并以连续柔和底纹审阅块呈现，支持一键对比原样、接受确认或拒绝还原。',
    inputSchema: {
      type: 'object',
      required: ['replacements'],
      properties: {
        replacements: {
          type: 'array',
          description: '查找替换规则数组（按顺序应用）',
          items: {
            type: 'object',
            required: ['find', 'replace'],
            properties: {
              find: { type: 'string', description: '要查找的目标词或正则表达式' },
              replace: { type: 'string', description: '替换为的新文本（正则模式下支持 $1 等捕获组）' },
              isRegex: { type: 'boolean', description: '是否作为正则表达式匹配，默认 false' },
              caseSensitive: { type: 'boolean', description: '是否区分大小写，默认 true' },
            },
          },
        },
        blockIndices: {
          type: 'array',
          items: { type: 'integer' },
          description: '可选：限定仅在指定顶层块索引范围内替换；省略则默认扫描全文',
        },
        summary: { type: 'string', description: '简短修改摘要，如「批量统一公司简称与年份」' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const rawRules = Array.isArray(args?.replacements) ? args.replacements : [];
      const compiled = [];
      for (const r of rawRules) {
        const findStr = String(r?.find ?? '');
        if (!findStr) continue;
        const repStr = String(r?.replace ?? '');
        const flags = r?.caseSensitive === false ? 'giu' : 'gu';
        try {
          const src = r?.isRegex ? findStr : findStr.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
          compiled.push({ regex: new RegExp(src, flags), replace: repStr });
        } catch (err) {
          return { ok: false, error: `查找规则「${findStr}」正则无效：${err?.message || err}` };
        }
      }
      if (!compiled.length) return { ok: false, error: '请提供至少一条有效的 find/replace 规则' };

      const blocks = listTopLevelBlocks(editor);
      const scopeSet = Array.isArray(args?.blockIndices) && args.blockIndices.length
        ? new Set(mapCtxIndices(ctx, args.blockIndices))
        : null;

      const textRanges = [];
      for (const blk of blocks) {
        if (scopeSet && !scopeSet.has(blk.index)) continue;
        if (blk.isTextblock) {
          const orig = blk.node.textContent || '';
          if (!orig) continue;
          let next = orig;
          for (const rule of compiled) next = next.replace(rule.regex, rule.replace);
          if (next !== orig) {
            textRanges.push({ from: blk.innerFrom, to: blk.innerTo, newText: next });
          }
        } else if (blk.nodeType === 'bulletList' || blk.nodeType === 'orderedList' || blk.nodeType === 'table') {
          blk.node.descendants((ch, rel) => {
            if (!ch.isTextblock) return;
            const orig = ch.textContent || '';
            if (!orig) return false;
            let next = orig;
            for (const rule of compiled) next = next.replace(rule.regex, rule.replace);
            if (next !== orig) {
              const pStart = blk.from + 1 + rel;
              textRanges.push({
                from: pStart + 1,
                to: pStart + ch.nodeSize - 1,
                newText: next,
              });
            }
            return false;
          });
        }
      }

      if (!textRanges.length) {
        return {
          ok: true,
          summary: '未匹配到待替换内容（0 处）',
          unitId: '',
          data: { replacedLocations: 0, added: 0, removed: 0 },
        };
      }

      textRanges.sort((a, b) => b.from - a.from);
      const hunkId = crypto.randomUUID();
      const firstRule = rawRules.find(r => r?.find);
      const summary = String(args?.summary || `替换「${String(firstRule?.find || '').slice(0, 8)}」→「${String(firstRule?.replace || '').slice(0, 8)}」`).slice(0, 24);
      const fastSpeed = textRanges.length > 3 ? 0 : (ctx.speedMs ?? 4);

      let totalAdded = 0;
      let totalRemoved = 0;
      let changedLocations = 0;

      for (const rng of textRanges) {
        const res = await streamDiffIntoRange(editor, {
          from: rng.from,
          to: rng.to,
          newText: rng.newText,
          summary,
          hunkId,
          finalize: false,
          signal: ctx.signal,
          speedMs: fastSpeed,
        });
        if (res.changed) {
          changedLocations++;
          totalAdded += res.added;
          totalRemoved += res.removed;
        }
      }

      if (changedLocations > 0) {
        finalizeAiHunkStreaming(editor, hunkId);
        setActiveAiHunk(editor, hunkId, true);
      }

      return {
        ok: true,
        summary: `${summary}（${changedLocations} 处）`,
        unitId: changedLocations > 0 ? hunkId : '',
        data: {
          hunkId: changedLocations > 0 ? hunkId : '',
          replacedLocations: changedLocations,
          added: totalAdded,
          removed: totalRemoved,
          hint: '批量替换已呈现在画布审阅区，无需再回读确认。',
        },
      };
    },
  },

  {
    name: 'word_add_comment',
    label: '添加原生 Word 批注或脚注',
    readOnly: false,
    description: '在文档指定段落或关键语句上添加真正的 Microsoft Word 原生审阅批注（comment，导出至 word/comments.xml，不污染正文）、页底脚注（footnote，导出至 word/footnotes.xml）或文末尾注（endnote）。非常适合合同风险审阅、论文审稿意见与文献注释；支持单块接受或一键拒绝移除。',
    inputSchema: {
      type: 'object',
      required: ['notes'],
      properties: {
        notes: {
          type: 'array',
          description: '要添加的一条或多条批注/脚注列表',
          items: {
            type: 'object',
            required: ['blockIndex', 'text'],
            properties: {
              kind: {
                type: 'string',
                enum: ['comment', 'footnote', 'endnote'],
                description: '注释类型：comment 审阅批注（默认）/ footnote 页底脚注 / endnote 尾注',
              },
              blockIndex: { type: 'integer', description: '目标段落/区块索引' },
              quoteText: {
                type: 'string',
                description: '可选：要锚定的具体原句或词组（批注将高亮包裹该词句，脚注将紧贴该词句末尾插入；省略则锚定整段）',
              },
              text: { type: 'string', description: '批注审阅意见或脚注正文内容' },
              author: { type: 'string', description: '可选：批注署名，默认 "AI 审阅助手"' },
            },
          },
        },
        summary: { type: 'string', description: '简短摘要，如「添加 3 条合同风险审阅批注」' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const docMeta = ctx.host.getDocument?.();
      if (!editor || !docMeta) return { ok: false, error: '当前文档未就绪' };
      const rawItems = Array.isArray(args?.notes)
        ? args.notes.filter(n => n && Number.isInteger(n.blockIndex) && String(n.text || '').trim())
        : [];
      if (!rawItems.length) return { ok: false, error: 'notes 列表不能为空' };

      if (!Array.isArray(docMeta.notes)) docMeta.notes = [];
      const schema = editor.schema;
      const blocks = listTopLevelBlocks(editor);

      // 按块位置逆序处理，防止插入脚注原子节点导致前序位置偏移
      const ops = [];
      for (const item of rawItems) {
        const blk = blocks[mapCtxIndex(ctx, item.blockIndex)];
        if (!blk) continue;
        const kind = ['comment', 'footnote', 'endnote'].includes(item.kind) ? item.kind : 'comment';
        let anchorFrom = blk.isTextblock ? blk.innerFrom : blk.from + 1;
        let anchorTo = blk.isTextblock ? blk.innerTo : Math.max(anchorFrom, blk.to - 1);

        const quote = String(item.quoteText || '').trim();
        if (quote) {
          let matched = null;
          blk.node.descendants((ch, rel) => {
            if (matched || !ch.isTextblock) return;
            const pText = ch.textContent || '';
            const idx = pText.indexOf(quote);
            if (idx >= 0) {
              const pBase = blk.isTextblock ? blk.innerFrom : (blk.from + 1 + rel + 1);
              matched = { from: pBase + idx, to: pBase + idx + quote.length };
            }
          });
          if (!matched && blk.isTextblock) {
            const pText = blk.node.textContent || '';
            const idx = pText.indexOf(quote);
            if (idx >= 0) {
              matched = { from: blk.innerFrom + idx, to: blk.innerFrom + idx + quote.length };
            }
          }
          if (matched) {
            anchorFrom = matched.from;
            anchorTo = matched.to;
          }
        }
        ops.push({
          kind,
          blockFrom: blk.from,
          blockTo: blk.to,
          anchorFrom,
          anchorTo,
          text: String(item.text).trim(),
          author: String(item.author || 'AI 审阅助手').trim().slice(0, 32),
        });
      }

      if (!ops.length) return { ok: false, error: '未匹配到有效的目标区块索引' };

      ops.sort((a, b) => b.anchorTo - a.anchorTo);
      const tr = editor.state.tr.setMeta('skipRevision', true);
      const createdNoteIds = [];
      const touchedBlocks = new Map();
      let footnoteSeq = docMeta.notes.filter(n => n.kind !== 'comment').length;

      for (const op of ops) {
        const noteId = crypto.randomUUID();
        if (op.kind === 'comment') {
          if (!schema.marks.commentAnchor) continue;
          const end = Math.min(op.anchorTo, tr.doc.content.size);
          const start = Math.max(0, Math.min(op.anchorFrom, end));
          if (end <= start) continue;
          tr.addMark(start, end, schema.marks.commentAnchor.create({ id: noteId }));
          docMeta.notes.push({
            id: noteId,
            kind: 'comment',
            text: op.text,
            author: op.author,
            initials: 'AI',
            date: new Date().toISOString(),
            resolved: false,
          });
          createdNoteIds.push(noteId);
          touchedBlocks.set(op.blockFrom, { from: op.blockFrom, to: op.blockTo });
        } else {
          if (!schema.nodes.footnote) continue;
          footnoteSeq++;
          const label = String(footnoteSeq);
          const pos = Math.max(1, Math.min(op.anchorTo, tr.doc.content.size - 1));
          tr.insert(pos, schema.nodes.footnote.create({ id: noteId, label }));
          docMeta.notes.push({
            id: noteId,
            kind: op.kind,
            label,
            text: op.text,
            author: op.author,
            initials: 'AI',
            date: new Date().toISOString(),
            resolved: false,
          });
          createdNoteIds.push(noteId);
          touchedBlocks.set(op.blockFrom, { from: op.blockFrom, to: op.blockTo + 1 });
        }
      }

      if (!createdNoteIds.length) return { ok: false, error: '无法在目标位置插入批注或脚注锚点' };
      if (tr.docChanged) editor.view.dispatch(tr);
      ctx.host.refreshNotes?.();

      const hasComments = ops.some(o => o.kind === 'comment');
      const kindLabel = hasComments ? '审阅批注' : '脚注注释';
      const summary = String(args?.summary || `添加 ${createdNoteIds.length} 条${kindLabel}`).slice(0, 24);
      const unit = ctx.stage.stageNoteUnit?.({
        noteIds: createdNoteIds,
        blocks: [...touchedBlocks.values()].sort((a, b) => a.from - b.from),
        summary,
        detail: `${createdNoteIds.length} 条原生 Word ${kindLabel}`,
      });

      return {
        ok: true,
        summary,
        unitId: unit?.id || '',
        data: {
          unitId: unit?.id || '',
          addedNotes: createdNoteIds.length,
          noteIds: createdNoteIds,
        },
      };
    },
  },

  {
    name: 'word_delete_blocks',
    label: '标记删除指定区块',
    readOnly: false,
    description: '将指定块索引范围的内容标记为待删除（红底删除线），等待用户点击接受后删除，点击拒绝则无损保留。',
    inputSchema: {
      type: 'object',
      required: ['blockIndices'],
      properties: {
        blockIndices: { type: 'array', items: { type: 'integer' }, description: '要标记删除的块索引数组' },
        summary: { type: 'string', description: '删除原因简述' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const indices = mapCtxIndices(ctx, args?.blockIndices);
      if (!indices.length) return { ok: false, error: '请指定要删除的 blockIndices' };

      const blocks = listTopLevelBlocks(editor);
      const targets = indices.map(i => blocks[i]).filter(Boolean);
      if (!targets.length) return { ok: false, error: '未匹配到有效的待删除块索引' };

      const hunkId = crypto.randomUUID();
      const summary = String(args?.summary || '删除多余内容').slice(0, 22);
      const rep = replaceTargetBlocksInPlace(editor, ctx, {
        targets,
        newPmNodes: [],
        hunkId,
        summary,
        detail: `已移除 ${targets.length} 个区块`,
      });
      return {
        ok: true,
        summary,
        unitId: rep.unitId,
        data: {
          hunkId: rep.unitId,
          removedBlocks: targets.length,
          totalBlocks: listTopLevelBlocks(editor).length,
          totalPages: ctx.host.getPageCount?.() || 1,
          hint: '目标区块已从页面移除（不残留占高，用户可随时查看原样或拒绝恢复），无需回读确认。',
        },
      };
    },
  },

  {
    name: 'word_manage_pagination',
    label: '管理分页、分节与独立成页',
    readOnly: false,
    description: '专门用于 Word 页面分页、分节与「单独占一页（独占一页）」的精准排版控制。当用户要求让【目录、封面/标题区、某张表格（自动连带表题）、某张流程图/图表（自动连带图题）或某个章节】单独占一页时，请优先调用本工具（action="isolate_on_page"）：它会自动同时检查并建立目标【前方】与【后方】的双向分页边界，绝不只处理一半，也不会在文首或已有分页处产生多余空白页；同时支持某区块另起一页（break_before）、其后换页（break_after）、全文一级标题章前分页（chapter_breaks）、宽表/大图独立横向分节页（landscape_section）以及清除分页（clear_breaks）。支持画布「⇄ 对比原样」与一键拒绝还原。',
    inputSchema: {
      type: 'object',
      properties: {
        action: {
          type: 'string',
          enum: ['isolate_on_page', 'break_before', 'break_after', 'chapter_breaks', 'landscape_section', 'section_break', 'clear_breaks'],
          description: '分页动作：isolate_on_page（默认：让目标前后双向分页、单独占一页）/ break_before（目标另起新页）/ break_after（目标之后另起新页）/ chapter_breaks（所有一级标题另起一页）/ landscape_section（将目标单独置于横向页面分节中）/ section_break（为目标区间建立原生 Word 独立分节 w:sectPr，支持独立页码格式如封面无页码、目录罗马数字 I/II、正文重新从 1 开始阿拉伯数字，或局部多栏分节）/ clear_breaks（取消手动分页）',
        },
        target: {
          type: 'string',
          enum: ['auto', 'toc', 'cover', 'blocks'],
          description: '快捷目标定位：toc 自动定位目录；cover 自动定位文首主标题/副标题/元信息封面区；blocks 按 blockIndex 或 startBlockIndex..endBlockIndex 定位；auto 自动按参数识别',
        },
        blockIndex: {
          type: 'integer',
          description: '目标区块索引（当指向表格/流程图/图表时自动捆绑紧邻的表题/图题；指向标题且 includeSectionBody!=false 时自动覆盖该标题所属本节内容）',
        },
        startBlockIndex: { type: 'integer', description: '可选：多块连续范围起始索引（含）' },
        endBlockIndex: { type: 'integer', description: '可选：多块连续范围结束索引（含）' },
        afterBlockIndex: { type: 'integer', description: '可选：在指定块索引之后插入分页符或分节符（适合按顺序边写边分节）' },
        includeSectionBody: {
          type: 'boolean',
          description: '当目标为章节标题且 action="isolate_on_page" 时，是否连同该标题下的本节正文一并独立成页（默认 true，防止只把标题孤立在空白页上）',
        },
        differentFirstPage: {
          type: 'boolean',
          description: '可选：当让封面（cover）单独占第一页时，是否同步开启 Word「首页不同」（使封面页隐藏页眉页脚）',
        },
        sectionBreakKind: {
          type: 'string',
          enum: ['nextPage', 'continuous'],
          description: '仅 action="section_break" 可选：nextPage（默认，下一页分节符）或 continuous（连续分节符，如同一页内局部两栏）',
        },
        pageNumberFormat: {
          type: 'string',
          enum: ['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter'],
          description: '仅 action="section_break" 可选：本分节的页码格式（如目录节传 "upperRoman" 显示 I, II, III）',
        },
        pageNumberStart: {
          type: 'integer',
          description: '仅 action="section_break" 可选：本分节起始页码（如传 1 从 I 或 1 开始）',
        },
        showPageNumber: {
          type: 'boolean',
          description: '仅 action="section_break" 可选：本分节是否显示页码（如封面分节传 false 隐藏页码，目录分节传 true）',
        },
        showHeader: {
          type: 'boolean',
          description: '仅 action="section_break" 可选：本分节是否显示页眉（如封面分节传 false 隐藏页眉）',
        },
        columns: {
          type: 'integer',
          enum: [1, 2, 3],
          description: '仅 action="section_break" 可选：本分节的独立栏数（如配合 sectionBreakKind="continuous" 实现局部双栏）',
        },
        orientation: {
          type: 'string',
          enum: ['portrait', 'landscape'],
          description: '仅 action="section_break" 可选：本分节纸张方向',
        },
        nextSectionPageNumberFormat: {
          type: 'string',
          enum: ['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter'],
          description: '仅 action="section_break" 可选：本分节之后的下一节（如目录之后的正文节）页码格式，常用 "decimal"',
        },
        nextSectionPageNumberStart: {
          type: 'integer',
          description: '仅 action="section_break" 可选：本分节之后的下一节（如目录之后的正文节）起始页码，传 1 让正文从第 1 页重新编号',
        },
        summary: { type: 'string', description: '简短中文说明，如「设置目录独立成页」或「封面与目录分别独立成页」' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const schema = editor.schema;
      const blocks = listTopLevelBlocks(editor, { pageAt: ctx.host.getPageAtPos });
      if (!blocks.length) return { ok: false, error: '当前文档为空' };

      const action = ['isolate_on_page', 'break_before', 'break_after', 'chapter_breaks', 'landscape_section', 'section_break', 'clear_breaks'].includes(args?.action)
        ? args.action
        : 'isolate_on_page';
      const isLive = b => b && b.pendingChange !== 'pending_delete';

      // 1. 全文一级标题章前分页
      if (action === 'chapter_breaks') {
        const h1Targets = [];
        for (let i = 0; i < blocks.length; i++) {
          const b = blocks[i];
          if (!isLive(b) || b.nodeType !== 'heading' || (b.level || 1) !== 1) continue;
          let prev = null;
          for (let p = i - 1; p >= 0; p--) {
            if (isLive(blocks[p])) { prev = blocks[p]; break; }
          }
          // 跳过文首首个无前置正文的 H1，或前一块已是显式分页符/段后分页的 H1，避免空白页
          if (!prev || prev.nodeType === 'pageBreak' || prev.pageBreakAfter) continue;
          if (!b.pageBreakBefore) h1Targets.push(b);
        }
        if (!h1Targets.length) {
          return { ok: true, summary: '各章一级标题均已处于新页起始处', unitId: '', data: { updatedCount: 0 } };
        }
        const tr = editor.state.tr.setMeta('skipRevision', true);
        const snapshots = [];
        for (const blk of [...h1Targets].sort((a, b) => b.from - a.from)) {
          const beforeJSON = blk.node.toJSON();
          const rebuilt = blk.node.type.create({ ...blk.node.attrs, pageBreakBefore: true }, blk.node.content, blk.node.marks);
          tr.replaceWith(blk.from, blk.to, rebuilt);
          snapshots.unshift({
            from: blk.from,
            to: blk.from + rebuilt.nodeSize,
            beforeNodeJSON: beforeJSON,
            afterNodeJSON: rebuilt.toJSON(),
          });
        }
        if (tr.docChanged) editor.view.dispatch(tr);
        const summary = String(args?.summary || `各章一级标题另起一页（${h1Targets.length} 章）`).slice(0, 26);
        const unit = ctx.stage.stageFormatUnit({
          blocks: snapshots,
          summary,
          detail: `${h1Targets.length} 个一级标题开启段前分页`,
          beforeDesc: '章节连续排布',
          afterDesc: '各章一级标题自动另起新页',
        });
        return { ok: true, summary, unitId: unit.id, data: { unitId: unit.id, updatedCount: h1Targets.length } };
      }

      // 2. 解析目标区块范围 [rangeStart .. rangeEnd]
      const rawTarget = args?.target || 'auto';
      const bIdx = Number.isInteger(args?.blockIndex) ? mapCtxIndex(ctx, args.blockIndex) : null;
      const sIdx = Number.isInteger(args?.startBlockIndex) ? mapCtxIndex(ctx, args.startBlockIndex) : null;
      const eIdx = Number.isInteger(args?.endBlockIndex) ? mapCtxIndex(ctx, args.endBlockIndex) : null;
      const afterIdx = Number.isInteger(args?.afterBlockIndex) ? mapCtxIndex(ctx, args.afterBlockIndex) : null;

      let rangeStart = null;
      let rangeEnd = null;
      let targetLabel = '目标区块';
      let forceBreakAfterEnd = false;

      const findTocRange = () => {
        const tocBlk = blocks.find(b => isLive(b) && b.nodeType === 'tableOfContents');
        if (!tocBlk) return null;
        let s = tocBlk.index;
        if (s > 0 && isLive(blocks[s - 1]) && /^(?:目\s*录|contents)$/i.test(String(blocks[s - 1].text || '').trim())) {
          s = s - 1;
        }
        return [s, tocBlk.index, '目录'];
      };

      const findCoverRange = () => {
        let end = -1;
        for (let i = 0; i < Math.min(blocks.length, 8); i++) {
          const b = blocks[i];
          if (!isLive(b)) continue;
          if (b.nodeType === 'tableOfContents' || b.nodeType === 'heading' || b.nodeType === 'table') break;
          const isCoverLine = b.paragraphStyle === 'title'
            || b.paragraphStyle === 'subtitle'
            || (i <= 5 && b.nodeType === 'paragraph' && (b.align === 'center' || !b.text.trim()) && (b.text?.length || 0) <= 140);
          if (isCoverLine) end = i;
          else break;
        }
        return end >= 0 ? [0, end, '封面标题区'] : null;
      };

      if (rawTarget === 'toc') {
        const hit = findTocRange();
        if (!hit) return { ok: false, error: '当前文档中未找到自动目录节点，可先调用 word_insert_toc(standalonePage:true) 插入独立成页目录' };
        [rangeStart, rangeEnd, targetLabel] = hit;
      } else if (rawTarget === 'cover') {
        const hit = findCoverRange();
        if (!hit) return { ok: false, error: '当前文档开头未识别到主标题/封面区块' };
        [rangeStart, rangeEnd, targetLabel] = hit;
      } else if (Number.isInteger(sIdx) || Number.isInteger(eIdx)) {
        rangeStart = Math.max(0, Math.min(blocks.length - 1, Number.isInteger(sIdx) ? sIdx : eIdx));
        rangeEnd = Math.max(rangeStart, Math.min(blocks.length - 1, Number.isInteger(eIdx) ? eIdx : rangeStart));
      } else if (Number.isInteger(afterIdx)) {
        const clampedEnd = Math.max(0, Math.min(blocks.length - 1, afterIdx));
        let secStart = 0;
        for (let k = clampedEnd; k >= 0; k--) {
          if (isLive(blocks[k]) && blocks[k].nodeType === 'pageBreak' && blocks[k].node.attrs?.section) {
            secStart = Math.min(clampedEnd, k + 1);
            break;
          }
        }
        rangeStart = secStart;
        rangeEnd = clampedEnd;
        forceBreakAfterEnd = true;
      } else if (Number.isInteger(bIdx) && blocks[bIdx]) {
        rangeStart = bIdx;
        rangeEnd = bIdx;
        const focal = blocks[bIdx];
        if (focal.nodeType === 'tableOfContents') {
          targetLabel = '目录';
          if (bIdx > 0 && isLive(blocks[bIdx - 1]) && /^(?:目\s*录|contents)$/i.test(String(blocks[bIdx - 1].text || '').trim())) {
            rangeStart = bIdx - 1;
          }
        } else if (focal.paragraphStyle === 'title' && bIdx === 0 && (action === 'isolate_on_page' || action === 'break_after')) {
          const cov = findCoverRange();
          if (cov) [rangeStart, rangeEnd, targetLabel] = cov;
        } else if (focal.nodeType === 'table' && (action === 'isolate_on_page' || action === 'landscape_section')) {
          targetLabel = '表格';
          const prev = bIdx > 0 ? blocks[bIdx - 1] : null;
          if (isLive(prev) && prev.isTextblock && (prev.keepNext || /^(?:表\s*\d+|附表|Table\s*\d+)/i.test(prev.text.trim())) && prev.text.trim().length <= 100) {
            rangeStart = bIdx - 1;
          }
          const nxt = bIdx + 1 < blocks.length ? blocks[bIdx + 1] : null;
          if (isLive(nxt) && nxt.isTextblock && /^(?:注[:：]|资料来源[:：]|数据来源[:：]|Note[:：])/i.test(nxt.text.trim()) && nxt.text.trim().length <= 140) {
            rangeEnd = bIdx + 1;
          }
        } else if (['wordGroup', 'image', 'wordChart'].includes(focal.nodeType) && (action === 'isolate_on_page' || action === 'landscape_section')) {
          targetLabel = focal.nodeType === 'wordChart' ? '图表' : '流程图';
          const nxt = bIdx + 1 < blocks.length ? blocks[bIdx + 1] : null;
          const prev = bIdx > 0 ? blocks[bIdx - 1] : null;
          if (isLive(nxt) && nxt.isTextblock && /^(?:图\s*\d+|附图|Figure\s*\d+|Fig\.\s*\d+)/i.test(nxt.text.trim()) && nxt.text.trim().length <= 100) {
            rangeEnd = bIdx + 1;
          } else if (isLive(prev) && prev.isTextblock && /^(?:图\s*\d+|附图|Figure\s*\d+|Fig\.\s*\d+)/i.test(prev.text.trim()) && prev.text.trim().length <= 100) {
            rangeStart = bIdx - 1;
          }
        } else if (focal.nodeType === 'heading' && action === 'isolate_on_page' && args?.includeSectionBody !== false) {
          const curLevel = focal.level || 1;
          targetLabel = `「${focal.text.trim().slice(0, 12)}」章节`;
          for (let k = bIdx + 1; k < blocks.length; k++) {
            const cand = blocks[k];
            if (!isLive(cand)) continue;
            if (cand.nodeType === 'pageBreak') break;
            if (cand.nodeType === 'heading' && (cand.level || 1) <= curLevel) break;
            rangeEnd = k;
          }
        }
      } else {
        // 未传索引时按 prompt 智能匹配目录或封面
        const promptStr = String(ctx.userPrompt || '');
        const tocHit = /目录|toc/i.test(promptStr) ? findTocRange() : null;
        const covHit = !tocHit && /封面|扉页|标题页/i.test(promptStr) ? findCoverRange() : null;
        if (tocHit) [rangeStart, rangeEnd, targetLabel] = tocHit;
        else if (covHit) [rangeStart, rangeEnd, targetLabel] = covHit;
        else if (action === 'clear_breaks') {
          rangeStart = 0;
          rangeEnd = blocks.length - 1;
          targetLabel = '全文';
        }
      }

      if (rangeStart == null || rangeEnd == null || !blocks[rangeStart] || !blocks[rangeEnd]) {
        return { ok: false, error: '未能定位目标区块，请传入有效的 target ("toc" / "cover") 或 blockIndex / startBlockIndex..endBlockIndex' };
      }

      // 寻找目标范围前后紧邻的有效非删除区块
      let prevActive = null;
      for (let p = rangeStart - 1; p >= 0; p--) {
        if (isLive(blocks[p])) { prevActive = blocks[p]; break; }
      }
      let nextActive = null;
      for (let n = rangeEnd + 1; n < blocks.length; n++) {
        if (isLive(blocks[n])) { nextActive = blocks[n]; break; }
      }

      // 3. 清除分页（clear_breaks）
      if (action === 'clear_breaks') {
        const clearEnd = nextActive ? Math.min(blocks.length - 1, nextActive.index) : rangeEnd;
        const clearStart = prevActive && prevActive.nodeType === 'pageBreak' ? prevActive.index : rangeStart;
        const tr = editor.state.tr.setMeta('skipRevision', true);
        const formatSnaps = [];
        const breakBlocksToDelete = [];

        for (let i = clearEnd; i >= clearStart; i--) {
          const blk = blocks[i];
          if (!isLive(blk)) continue;
          if (blk.nodeType === 'pageBreak') {
            breakBlocksToDelete.unshift({ from: blk.from, to: blk.to, nodeType: 'pageBreak' });
            continue;
          }
          const clearBefore = i >= rangeStart && Boolean(blk.node.attrs?.pageBreakBefore);
          const clearAfter = i <= rangeEnd && Boolean(blk.node.attrs?.pageBreakAfter);
          if (clearBefore || clearAfter) {
            const beforeJSON = blk.node.toJSON();
            const nextAttrs = { ...blk.node.attrs };
            if (clearBefore) nextAttrs.pageBreakBefore = null;
            if (clearAfter) nextAttrs.pageBreakAfter = null;
            const rebuilt = blk.node.type.create(nextAttrs, blk.node.content, blk.node.marks);
            tr.replaceWith(blk.from, blk.to, rebuilt);
            formatSnaps.unshift({
              from: blk.from,
              to: blk.from + rebuilt.nodeSize,
              beforeNodeJSON: beforeJSON,
              afterNodeJSON: rebuilt.toJSON(),
            });
          }
        }
        if (tr.docChanged) editor.view.dispatch(tr);
        const summary = String(args?.summary || `取消${targetLabel}分页`).slice(0, 24);
        let unitId = '';
        if (formatSnaps.length) {
          const u = ctx.stage.stageFormatUnit({
            blocks: formatSnaps,
            summary,
            detail: '已移除分页属性，恢复连续排版',
            beforeDesc: '强制分页',
            afterDesc: '连续同页排布',
          });
          unitId = u?.id || '';
        }
        if (breakBlocksToDelete.length) {
          const du = ctx.stage.stageDeleteBlockUnit({
            blocks: breakBlocksToDelete,
            summary,
            detail: `移除 ${breakBlocksToDelete.length} 处手动分页符`,
            beforeDesc: '手动分页符',
          });
          if (!unitId) unitId = du?.id || '';
        }
        return { ok: true, summary, unitId, data: { unitId, clearedAttrs: formatSnaps.length, removedPageBreaks: breakBlocksToDelete.length } };
      }

      // 4. 横向独立分节页（landscape_section）或通用原生分节（section_break）
      if (action === 'landscape_section' || action === 'section_break') {
        if (!schema.nodes.pageBreak) return { ok: false, error: '当前编辑器不支持分节符节点' };
        const docMeta = ctx.host.getDocument?.();
        const baseLayout = structuredClone(docMeta?.layout || {});
        const breakKind = action === 'section_break' && args?.sectionBreakKind === 'continuous'
          ? 'continuousSection'
          : 'section';
        const secType = breakKind === 'continuousSection' ? 'continuous' : 'nextPage';

        const priorLayout = { ...structuredClone(baseLayout), sectionType: secType };
        let targetSecLayout = { ...structuredClone(baseLayout), sectionType: secType };
        if (action === 'landscape_section' || args?.orientation === 'landscape') {
          targetSecLayout.orientation = 'landscape';
        } else if (args?.orientation === 'portrait') {
          targetSecLayout.orientation = 'portrait';
        }
        if ([1, 2, 3].includes(Number(args?.columns))) {
          targetSecLayout.columns = Number(args.columns);
        }
        if (['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter'].includes(args?.pageNumberFormat)) {
          targetSecLayout.pageNumberFormat = args.pageNumberFormat;
        }
        if (Number.isInteger(args?.pageNumberStart)) {
          targetSecLayout.pageNumberStart = args.pageNumberStart < 0 ? null : Math.max(0, args.pageNumberStart);
        }
        if (args?.showHeader === false) {
          targetSecLayout = {
            ...targetSecLayout,
            ...buildRichHeaderFooterPatch(targetSecLayout, {
              kind: 'header', variant: 'default', text: '', rightText: '', divider: false, pageNumber: false, includeChapter: false, clearLogo: true,
            }),
          };
        }
        if (args?.showPageNumber === false) {
          const clearedF = buildRichHeaderFooterPatch(targetSecLayout, {
            kind: 'footer', variant: 'default', pageNumber: false, pageNumberStyle: 'plain',
          });
          targetSecLayout = { ...targetSecLayout, ...clearedF, pageNumber: '' };
        } else if (args?.showPageNumber === true && !targetSecLayout.pageNumber) {
          targetSecLayout.pageNumber = 'footer';
        }

        const tr = editor.state.tr.setMeta('skipRevision', true);
        const insertedBreaks = [];
        const replacedBreakSnaps = [];
        const startPos = blocks[rangeStart].from;
        const endPos = blocks[rangeEnd].to;

        const wantNextFmt = ['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter'].includes(args?.nextSectionPageNumberFormat)
          ? args.nextSectionPageNumberFormat
          : null;
        const wantNextStart = Number.isInteger(args?.nextSectionPageNumberStart)
          ? (args.nextSectionPageNumberStart < 0 ? null : Math.max(0, args.nextSectionPageNumberStart))
          : undefined;
        const shouldCloseCurrentWithBreak = Boolean(nextActive || forceBreakAfterEnd || wantNextFmt || wantNextStart !== undefined);

        if (shouldCloseCurrentWithBreak) {
          if (nextActive && nextActive.nodeType === 'pageBreak') {
            const beforeBreakJSON = nextActive.node.toJSON();
            const mergedSec = { ...(nextActive.node.attrs?.section || {}), ...targetSecLayout };
            const updatedBreak = schema.nodes.pageBreak.create({ kind: breakKind, section: mergedSec });
            tr.replaceWith(nextActive.from, nextActive.to, updatedBreak);
            replacedBreakSnaps.push({
              from: nextActive.from,
              to: nextActive.from + updatedBreak.nodeSize,
              beforeNodeJSON: beforeBreakJSON,
              afterNodeJSON: updatedBreak.toJSON(),
            });
          } else {
            const afterSecNode = schema.nodes.pageBreak.create({ kind: breakKind, section: targetSecLayout });
            tr.insert(endPos, afterSecNode);
            insertedBreaks.push({ pos: endPos, size: afterSecNode.nodeSize });
          }
        } else if (ctx.host.setLayout) {
          const beforeDocLayout = structuredClone(docMeta?.layout || {});
          ctx.host.setLayout({ ...targetSecLayout, applyTo: 'document' });
          ctx.stage.stageLayoutUnit({
            beforeLayout: beforeDocLayout,
            afterPatch: targetSecLayout,
            summary: `${targetLabel}分节版式`,
            detail: '当前末尾分节版式与页码',
          });
        }

        if (!forceBreakAfterEnd && prevActive && prevActive.nodeType !== 'pageBreak') {
          const beforeSecNode = schema.nodes.pageBreak.create({ kind: breakKind, section: priorLayout });
          tr.insert(startPos, beforeSecNode);
          for (const b of insertedBreaks) b.pos += beforeSecNode.nodeSize;
          for (const s of replacedBreakSnaps) {
            s.from += beforeSecNode.nodeSize;
            s.to += beforeSecNode.nodeSize;
          }
          insertedBreaks.unshift({ pos: startPos, size: beforeSecNode.nodeSize });
        }

        // 若同时指定了下一分节（如目录后的正文节）重新编号格式/起始页码
        if (shouldCloseCurrentWithBreak && (wantNextFmt || wantNextStart !== undefined)) {
          let laterSecBreak = null;
          if (nextActive) {
            const scanStart = nextActive.nodeType === 'pageBreak' ? nextActive.index + 1 : nextActive.index;
            for (let k = scanStart; k < blocks.length; k++) {
              if (isLive(blocks[k]) && blocks[k].nodeType === 'pageBreak' && blocks[k].node.attrs?.section) {
                laterSecBreak = blocks[k];
                break;
              }
            }
          }
          if (laterSecBreak) {
            const deltaShift = insertedBreaks.reduce((acc, b) => acc + b.size, 0);
            const beforeLaterJSON = laterSecBreak.node.toJSON();
            const nextLaterSec = {
              ...laterSecBreak.node.attrs.section,
              ...(wantNextFmt ? { pageNumberFormat: wantNextFmt } : {}),
              ...(wantNextStart !== undefined ? { pageNumberStart: wantNextStart } : {}),
              ...(!laterSecBreak.node.attrs.section.pageNumber ? { pageNumber: 'footer' } : {}),
            };
            const rebuiltLater = schema.nodes.pageBreak.create({ ...laterSecBreak.node.attrs, section: nextLaterSec });
            tr.replaceWith(laterSecBreak.from + deltaShift, laterSecBreak.to + deltaShift, rebuiltLater);
            replacedBreakSnaps.push({
              from: laterSecBreak.from + deltaShift,
              to: laterSecBreak.from + deltaShift + rebuiltLater.nodeSize,
              beforeNodeJSON: beforeLaterJSON,
              afterNodeJSON: rebuiltLater.toJSON(),
            });
          } else if (ctx.host.setLayout) {
            const curDocMeta = ctx.host.getDocument?.();
            const beforeFinalLayout = structuredClone(curDocMeta?.layout || {});
            const finalPatch = {
              ...(wantNextFmt ? { pageNumberFormat: wantNextFmt } : {}),
              ...(wantNextStart !== undefined ? { pageNumberStart: wantNextStart } : {}),
              ...(!beforeFinalLayout.pageNumber ? { pageNumber: 'footer' } : {}),
            };
            ctx.host.setLayout({ ...finalPatch, applyTo: 'document' });
            ctx.stage.stageLayoutUnit({
              beforeLayout: beforeFinalLayout,
              afterPatch: finalPatch,
              summary: '后续正文节页码重设',
              detail: `${wantNextFmt || beforeFinalLayout.pageNumberFormat || 'decimal'} · 起始 ${wantNextStart ?? 1}`,
            });
          }
        }

        if (tr.docChanged) editor.view.dispatch(tr);
        const defaultSecSum = action === 'landscape_section'
          ? `${targetLabel}独立横向分节页`
          : `${targetLabel}独立分节设置`;
        const summary = String(args?.summary || defaultSecSum).slice(0, 26);
        let unitId = '';
        if (insertedBreaks.length) {
          const unit = ctx.stage.stageObjectUnit({
            objectType: 'pageBreak',
            blocks: insertedBreaks.map(b => ({ from: b.pos, to: b.pos + b.size, objectType: 'pageBreak' })),
            summary,
            detail: action === 'landscape_section' ? '前后原生分节符 · 横向 A4' : '原生 Word 分节符与节内独立版式/页码',
          });
          unitId = unit?.id || '';
        }
        if (replacedBreakSnaps.length) {
          const fu = ctx.stage.stageFormatUnit({
            blocks: replacedBreakSnaps,
            summary,
            detail: '更新原生分节符版式与页码属性',
            beforeDesc: '原分节设置',
            afterDesc: summary,
          });
          if (!unitId) unitId = fu?.id || '';
        }
        return {
          ok: true,
          summary,
          unitId,
          data: {
            unitId,
            range: [rangeStart, rangeEnd],
            sectionBreakKind: breakKind,
            pageNumberFormat: targetSecLayout.pageNumberFormat,
            pageNumberStart: targetSecLayout.pageNumberStart,
            orientation: targetSecLayout.orientation,
            columns: targetSecLayout.columns,
          },
        };
      }

      // 5. isolate_on_page / break_before / break_after：零偏移属性级双向精准分页
      const wantBefore = (action === 'isolate_on_page' || action === 'break_before')
        && Boolean(prevActive && prevActive.nodeType !== 'pageBreak' && !prevActive.pageBreakAfter);
      const wantAfter = (action === 'isolate_on_page' || action === 'break_after');

      const mutations = new Map(); // blockIndex -> patchAttrs
      const queueAttrPatch = (idx, patch) => {
        const cur = mutations.get(idx) || {};
        mutations.set(idx, { ...cur, ...patch });
      };

      if (wantBefore && !blocks[rangeStart].pageBreakBefore) {
        queueAttrPatch(rangeStart, { pageBreakBefore: true });
      }
      if (action === 'isolate_on_page' && rangeEnd > rangeStart) {
        for (let k = rangeStart + 1; k <= rangeEnd; k++) {
          if (isLive(blocks[k]) && blocks[k].pageBreakBefore) {
            queueAttrPatch(k, { pageBreakBefore: null });
          }
          if (k < rangeEnd && isLive(blocks[k]) && blocks[k].pageBreakAfter) {
            queueAttrPatch(k, { pageBreakAfter: null });
          }
        }
      }
      if (wantAfter) {
        if (!blocks[rangeEnd].pageBreakAfter) {
          queueAttrPatch(rangeEnd, { pageBreakAfter: true });
        }
        if (nextActive && nextActive.nodeType !== 'pageBreak' && !nextActive.pageBreakBefore) {
          queueAttrPatch(nextActive.index, { pageBreakBefore: true });
        }
      }

      if (args?.differentFirstPage === true && rangeStart === 0 && ctx.host.setLayout) {
        const docMeta = ctx.host.getDocument?.();
        if (docMeta && !docMeta.layout?.differentFirstPage) {
          const beforeLayout = {
        differentFirstPage: false,
        headerVariants: null,
        footerVariants: null,
        nativeSection: null,
        ...structuredClone(docMeta.layout || {}),
      };
          ctx.host.setLayout({ differentFirstPage: true, applyTo: 'document' });
          ctx.stage.stageLayoutUnit({
            beforeLayout,
            afterPatch: { differentFirstPage: true },
            summary: '开启封面首页不同（隐藏首页页眉页脚）',
            detail: '首页不同',
          });
        }
      }

      if (!mutations.size) {
        const alreadyMsg = action === 'isolate_on_page'
          ? `${targetLabel}前后均已具备分页边界，已独立成页`
          : `${targetLabel}已处于对应分页状态`;
        return { ok: true, summary: alreadyMsg, unitId: '', data: { range: [rangeStart, rangeEnd], alreadySatisfied: true } };
      }

      const tr = editor.state.tr.setMeta('skipRevision', true);
      const snapshots = [];
      for (const idx of [...mutations.keys()].sort((a, b) => b - a)) {
        const blk = blocks[idx];
        if (!blk || blk.nodeType === 'pageBreak') continue;
        const patch = mutations.get(idx);
        const beforeJSON = blk.node.toJSON();
        const rebuilt = blk.node.type.create({ ...blk.node.attrs, ...patch }, blk.node.content, blk.node.marks);
        tr.replaceWith(blk.from, blk.to, rebuilt);
        snapshots.unshift({
          from: blk.from,
          to: blk.from + rebuilt.nodeSize,
          beforeNodeJSON: beforeJSON,
          afterNodeJSON: rebuilt.toJSON(),
        });
      }
      if (tr.docChanged) editor.view.dispatch(tr);

      const defaultSummary = action === 'isolate_on_page'
        ? `${targetLabel}独立成页`
        : action === 'break_before'
          ? `${targetLabel}另起一页`
          : `${targetLabel}后分页`;
      const summary = String(args?.summary || defaultSummary).slice(0, 26);
      const beforeDesc = action === 'isolate_on_page'
        ? (prevActive && nextActive ? '与前后内容混排在同一页' : prevActive ? '紧接前文同页混排' : '与后文同页混排')
        : '连续排布（未分页）';
      const afterDesc = action === 'isolate_on_page'
        ? (prevActive && nextActive ? '前向换页 + 后向换页 · 独占一页' : prevActive ? '段前换页 · 独占末页' : '段后换页 · 独占首页')
        : (action === 'break_before' ? '段前分页 · 从新页顶部开始' : '段后分页 · 后续内容另起新页');

      const unit = ctx.stage.stageFormatUnit({
        blocks: snapshots,
        summary,
        detail: `${beforeDesc} → ${afterDesc}`,
        beforeDesc,
        afterDesc,
      });

      return {
        ok: true,
        summary,
        unitId: unit?.id || '',
        data: {
          unitId: unit?.id || '',
          action,
          target: targetLabel,
          isolatedRange: [rangeStart, rangeEnd],
          brokeBefore: Boolean(wantBefore || !prevActive),
          brokeAfter: Boolean(wantAfter),
          hint: `已同时完成${targetLabel}前后的双向分页边界设置，${targetLabel}现已完整独立占一页，无需再回读确认。`,
        },
      };
    },
  },

  {
    name: 'word_format_blocks',
    label: '纯格式精排（不改原文）',
    readOnly: false,
    description: '不改动文字内容，直接对指定块索引（支持段落、标题、原生有序/无序列表 orderedList / bulletList，或全部正文/全部标题/全部列表）应用专业 Word 排版属性：原生标题级别/样式（Title/Subtitle/Heading1-3/Normal）、字体、字号、颜色、加粗、斜体、对齐、首行缩进、行距、段前段后距、底纹、标题底部分隔线与提示框左边框。实时渲染并保存完整修改前快照，点「拒绝」瞬间 100% 恢复原格式。',
    inputSchema: {
      type: 'object',
      required: ['format'],
      properties: {
        blockIndices: { type: 'array', items: { type: 'integer' }, description: '要设置格式的块索引数组（支持段落、标题与 orderedList/bulletList 原生列表；与 targetFilter 二选一）' },
        targetFilter: { type: 'string', enum: ['all_text', 'all_paragraphs', 'all_headings', 'all_lists'], description: '批量筛选器：all_text 全部文本与列表块 / all_paragraphs 全部正文段 / all_headings 全部标题 / all_lists 全部有序与无序列表' },
        summary: { type: 'string', description: '简短中文排版说明，如「正文与列表统一微软雅黑行距精排」' },
        format: {
          type: 'object',
          properties: {
            styleType: {
              type: 'string',
              enum: ['normal', 'title', 'subtitle', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'quote', 'code', 'code_dark'],
              description: '切换原生 Word 样式类型（code 为浅灰底代码框，code_dark 为 #1e1e1e 深黑底白字代码框）',
            },
            align: { type: 'string', enum: ['left', 'center', 'right', 'justify', 'distributed'], description: '对齐方式（distributed 为中文 Word 经典分散对齐）' },
            dropCap: {
              type: 'string',
              description: '可选：Word 原生首字下沉（w:framePr）：传 "drop"（下沉 3 行）/ "drop:4"（下沉 4 行）/ "margin"（悬挂下沉）/ "none"（取消首字下沉）',
            },
            firstLine: { type: 'number', description: '首行缩进磅值（如 24~32；传 0 取消首行缩进；传负值如 -21 表示悬挂缩进）' },
            hanging: { type: 'number', description: '可选：悬挂缩进正磅值（如参考文献传 21）' },
            indentLeft: { type: 'number', description: '左缩进磅值' },
            indentRight: { type: 'number', description: '右缩进磅值' },
            lineHeight: { type: 'number', description: '多倍行距，如 1.5' },
            lineSpacingPoints: { type: 'number', description: '可选：固定值/最小值行距磅值（如公文 28）' },
            lineSpacingRule: { type: 'string', enum: ['exact', 'atLeast'], description: '配合 lineSpacingPoints 使用：exact 固定值 / atLeast 最小值' },
            spaceBefore: { type: 'number', description: '段前间距（磅）' },
            spaceAfter: { type: 'number', description: '段后间距（磅）' },
            keepNext: { type: 'boolean', description: '与下段同页' },
            keepLines: { type: 'boolean', description: '可选：段中不分页（防止同一段被跨页拆断）' },
            widowControl: { type: 'boolean', description: '可选：孤行控制' },
            pageBreakBefore: { type: 'boolean', description: '段前分页（本区块从新页开始）' },
            pageBreakAfter: { type: 'boolean', description: '段后分页（本区块之后的内容从新页开始）' },
            standalonePage: { type: 'boolean', description: '让本区块单独占一页（自动同时开启段前与段后分页）' },
            shade: { type: 'string', description: '段落底纹十六进制色，如 #f6f7f9' },
            borderBottom: {
              type: 'string',
              description: '段落/标题底部分隔线：支持 "true"、"#1f2937"、"double:#dc2626"（红头公文双红线）、"thick:#dc2626:2.25"、"dashed:#64748b" 或 "none" 移除',
            },
            borderLeft: {
              type: 'string',
              description: '提示框左侧竖线边框：支持 "true"、"#hex"、"thick:#hex" 或 "none"',
            },
            borderTop: {
              type: 'string',
              description: '可选：段落顶边框线（"true" / "#hex" / "double:#hex" / "none"）',
            },
            borderRight: {
              type: 'string',
              description: '可选：段落右边框线（"true" / "#hex" / "none"）',
            },
            borderBox: {
              type: 'string',
              description: '可选：四周边框方框（"true" / "#hex" / "double:#hex" / "none"）',
            },
            numberStyle: {
              type: 'string',
              enum: ['1', '1-paren', 'a-paren', 'A', 'a', 'I', 'i', 'chinese', 'chinese-paren'],
              description: '可选：原生有序列表（orderedList）编号样式',
            },
            multilevelStyle: {
              type: 'string',
              enum: ['decimal', 'dotted', 'outline', 'article'],
              description: '可选：原生多级列表（orderedList）层级编号样式（如 decimal 为 1 / 1.1 / 1.1.1）',
            },
            bulletStyle: {
              type: 'string',
              enum: ['disc', 'circle', 'square', 'diamond', 'check', 'arrow', 'star'],
              description: '可选：原生无序列表（bulletList）符号样式',
            },
            fontFamily: { type: 'string', description: '字体名称，如 仿宋、黑体、宋体、楷体、微软雅黑' },
            fontSize: { type: 'string', description: '字号，如 16pt、12pt、10.5pt' },
            color: { type: 'string', description: '文字十六进制颜色' },
            backgroundColor: { type: 'string', description: '可选：字符底纹背景色 hex' },
            highlight: { type: 'string', description: '荧光笔高亮底色 hex（如 "#fef08a"；传 "none" 或 "false" 移除高亮）' },
            letterSpacing: { type: 'number', description: '可选：字符间距磅值（如 3~6 用于标题加宽字距；传 0 恢复默认）' },
            textScale: { type: 'number', description: '可选：字符水平缩放百分比（1~600，100 为标准）' },
            characterBorder: { type: 'boolean', description: '可选：字符方框边框（方框字）' },
            textEffect: {
              type: 'object',
              description: '可选：Word 原生文字效果（w14 轮廓/阴影/发光），如 { outline: { color: "#1e293b", width: 1 }, shadow: { color: "#94a3b8", blur: 4, distance: 2, angle: 45 }, glow: { color: "#fde047", radius: 6 } }',
              properties: {
                fill: { type: 'string' },
                outline: {
                  type: 'object',
                  properties: { color: { type: 'string' }, width: { type: 'number' } },
                },
                shadow: {
                  type: 'object',
                  properties: { color: { type: 'string' }, blur: { type: 'number' }, distance: { type: 'number' }, angle: { type: 'number' } },
                },
                glow: {
                  type: 'object',
                  properties: { color: { type: 'string' }, radius: { type: 'number' } },
                },
              },
            },
            bold: { type: 'boolean' },
            italic: { type: 'boolean' },
            underline: { type: 'boolean' },
            underlineStyle: {
              type: 'string',
              enum: ['single', 'double', 'thick', 'dotted', 'dash', 'dotDash', 'wave', 'words', 'none'],
              description: '可选：下划线线型（如 double 双线、thick 粗线、wave 波浪线）',
            },
            underlineColor: { type: 'string', description: '可选：下划线独立颜色 hex' },
            strike: { type: 'boolean' },
            superscript: { type: 'boolean' },
            subscript: { type: 'boolean' },
          },
        },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const fmt = { ...(args?.format || {}) };
      const isCodePreset = fmt.styleType === 'code' || fmt.styleType === 'code_dark';
      if (fmt.color && !isCodePreset) fmt.color = sanitizeWordColor(fmt.color, ctx.userPrompt, '#111827');
      const blocks = listTopLevelBlocks(editor);
      const isListBlock = b => b && (b.nodeType === 'orderedList' || b.nodeType === 'bulletList');
      const isSpecialBlock = b => b && (b.nodeType === 'tableOfContents' || b.nodeType === 'table');
      const isFormattable = b => b && (b.isTextblock || isListBlock(b));

      let targets = [];
      if (Array.isArray(args?.blockIndices) && args.blockIndices.length) {
        targets = mapCtxIndices(ctx, args.blockIndices)
          .map(i => blocks[i])
          .filter(b => isFormattable(b) || isSpecialBlock(b));
      } else if (args?.targetFilter === 'all_headings') {
        targets = blocks.filter(b => b.nodeType === 'heading');
      } else if (args?.targetFilter === 'all_lists') {
        targets = blocks.filter(isListBlock);
      } else if (args?.targetFilter === 'all_paragraphs') {
        const isCaptionText = txt => /^(?:[图表]\s*\d+|Figure\s*\d+|Table\s*\d+)\b/i.test(txt);
        targets = blocks.filter(b =>
          b.nodeType === 'paragraph'
          && b.paragraphStyle !== 'title'
          && b.paragraphStyle !== 'subtitle'
          && !(b.align === 'center' && isCaptionText(b.text.trim()))
          && !b.node?.attrs?.shade
          && !b.node?.attrs?.paragraphBorders
          && b.text.trim()
        );
      } else if (args?.targetFilter === 'all_text') {
        targets = blocks.filter(b => isFormattable(b) && b.text.trim());
      }

      if (!targets.length) return { ok: false, error: '未匹配到可排版的文本或列表区块' };

      // 针对首字下沉（dropCap）：采用标准 OOXML「单字浮动首字框段落 + 剩余正文段落」双段拆分/合并结构，避免整段被设为 0 高度浮动框
      if (fmt.dropCap !== undefined && targets.length === 1 && targets[0].node.type.name === 'paragraph') {
        const dcTarget = targets[0];
        const parsedDc = parseWordDropCapSpec(fmt.dropCap);
        const hunkId = crypto.randomUUID();
        if (!parsedDc) {
          let frameBlk = null;
          let bodyBlk = dcTarget;
          if (dcTarget.node.attrs?.wordDropCap && [...dcTarget.node.textContent.trim()].length <= 2 && blocks[dcTarget.index + 1]?.node.type.name === 'paragraph') {
            frameBlk = dcTarget;
            bodyBlk = blocks[dcTarget.index + 1];
          } else if (dcTarget.index > 0 && blocks[dcTarget.index - 1]?.node.attrs?.wordDropCap && [...blocks[dcTarget.index - 1].node.textContent.trim()].length <= 2) {
            frameBlk = blocks[dcTarget.index - 1];
            bodyBlk = dcTarget;
          }
          if (frameBlk && bodyBlk && frameBlk !== bodyBlk) {
            const dropChar = frameBlk.node.textContent;
            const firstMarks = bodyBlk.node.firstChild?.isText ? bodyBlk.node.firstChild.marks : [];
            const mergedKids = [];
            if (dropChar) mergedKids.push(editor.schema.text(dropChar, firstMarks));
            bodyBlk.node.forEach(ch => mergedKids.push(ch));
            const mergedNode = editor.schema.nodes.paragraph.create({ ...bodyBlk.node.attrs, wordDropCap: null }, mergedKids);
            const summary = String(args?.summary || '取消首字下沉').slice(0, 24);
            const rep = replaceTargetBlocksInPlace(editor, ctx, {
              targets: [frameBlk, bodyBlk],
              newPmNodes: [mergedNode],
              hunkId,
              summary,
              detail: '合并还原首字下沉段落',
            });
            return { ok: true, summary, unitId: rep.unitId, data: { unitId: rep.unitId, formattedCount: 1 } };
          }
        } else if ([...dcTarget.node.textContent.trimStart()].length >= 2) {
          const withDc = editor.schema.nodes.paragraph.create({ ...dcTarget.node.attrs, wordDropCap: parsedDc }, dcTarget.node.content, dcTarget.node.marks);
          const pairNodes = splitParagraphNodeForDropCap(editor.schema, withDc);
          if (pairNodes.length === 2) {
            const summary = String(args?.summary || `首字下沉（${parsedDc.lines} 行）`).slice(0, 24);
            const rep = replaceTargetBlocksInPlace(editor, ctx, {
              targets: [dcTarget],
              newPmNodes: pairNodes,
              hunkId,
              summary,
              detail: `首字下沉 ${parsedDc.lines} 行`,
            });
            return { ok: true, summary, unitId: rep.unitId, data: { unitId: rep.unitId, formattedCount: 1 } };
          }
        }
      }

      const schema = editor.schema;
      const snapshots = [];
      const tr = editor.state.tr.setMeta('skipRevision', true);

      const resolveBorderHex = (rawVal, defaultHex) => {
        if (typeof rawVal === 'string' && /^#?[0-9a-f]{6}$/i.test(rawVal.trim())) {
          const withHash = rawVal.trim().startsWith('#') ? rawVal.trim() : `#${rawVal.trim()}`;
          return sanitizeWordColor(withHash, ctx.userPrompt, `#${defaultHex}`).replace(/^#/, '').toLowerCase();
        }
        return defaultHex;
      };

      const isBorderOff = v => v === false || v === 'false' || v === 'none' || v === '';
      const isBorderOn = v => v !== undefined && v !== null && !isBorderOff(v);

      const formatListNode = (listNode, isTopList = false, blockIdx = 0) => {
        const nextListAttrs = { ...listNode.attrs };
        if (listNode.type.name === 'orderedList' && fmt.numberStyle) {
          nextListAttrs.numberStyle = fmt.numberStyle;
        }
        if (listNode.type.name === 'orderedList' && fmt.multilevelStyle) {
          nextListAttrs.multilevelStyle = fmt.multilevelStyle;
        }
        if (listNode.type.name === 'bulletList' && fmt.bulletStyle) {
          nextListAttrs.bulletStyle = fmt.bulletStyle;
        }
        if (isTopList) {
          if (fmt.standalonePage === true) {
            nextListAttrs.pageBreakBefore = blockIdx > 0 ? true : null;
            nextListAttrs.pageBreakAfter = true;
          } else if (fmt.standalonePage === false) {
            nextListAttrs.pageBreakBefore = null;
            nextListAttrs.pageBreakAfter = null;
          }
          if (typeof fmt.pageBreakBefore === 'boolean') nextListAttrs.pageBreakBefore = fmt.pageBreakBefore || null;
          if (typeof fmt.pageBreakAfter === 'boolean') nextListAttrs.pageBreakAfter = fmt.pageBreakAfter || null;
        }
        const nextItems = [];
        listNode.forEach(itemNode => {
          const nextItemChildren = [];
          itemNode.forEach(child => {
            if (child.type.name === 'orderedList' || child.type.name === 'bulletList') {
              nextItemChildren.push(formatListNode(child));
            } else if (child.isTextblock) {
              const pAttrs = { ...child.attrs };
              if (['left', 'center', 'right', 'justify'].includes(fmt.align)) pAttrs.textAlign = fmt.align;
              if (Number.isFinite(Number(fmt.lineHeight)) && Number(fmt.lineHeight) >= 0.5) {
                pAttrs.lineHeight = Number(fmt.lineHeight);
                pAttrs.lineSpacingPoints = null;
                pAttrs.lineSpacingRule = null;
              }
              if (Number.isFinite(Number(fmt.lineSpacingPoints)) && Number(fmt.lineSpacingPoints) > 0) {
                pAttrs.lineSpacingPoints = Number(fmt.lineSpacingPoints);
                pAttrs.lineSpacingRule = fmt.lineSpacingRule === 'atLeast' ? 'atLeast' : 'exact';
                pAttrs.lineHeight = null;
              }
              if (Number.isFinite(Number(fmt.spaceBefore))) pAttrs.spaceBefore = Number(fmt.spaceBefore);
              if (Number.isFinite(Number(fmt.spaceAfter))) pAttrs.spaceAfter = Number(fmt.spaceAfter);
              const inlineChildren = [];
              child.forEach(inl => {
                if (!inl.isText) {
                  inlineChildren.push(inl);
                  return;
                }
                let marks = [...inl.marks];
                if (fmt.bold === false && schema.marks.bold) marks = marks.filter(m => m.type.name !== 'bold');
                else if (fmt.bold === true && schema.marks.bold) marks = schema.marks.bold.create().addToSet(marks);
                if (fmt.italic === false && schema.marks.italic) marks = marks.filter(m => m.type.name !== 'italic');
                else if (fmt.italic === true && schema.marks.italic) marks = schema.marks.italic.create().addToSet(marks);
                if (fmt.strike === false && schema.marks.strike) marks = marks.filter(m => m.type.name !== 'strike');
                else if (fmt.strike === true && schema.marks.strike) marks = schema.marks.strike.create().addToSet(marks);
                if (fmt.superscript === false && schema.marks.superscript) marks = marks.filter(m => m.type.name !== 'superscript');
                else if (fmt.superscript === true && schema.marks.superscript) marks = schema.marks.superscript.create().addToSet(marks);
                if (fmt.subscript === false && schema.marks.subscript) marks = marks.filter(m => m.type.name !== 'subscript');
                else if (fmt.subscript === true && schema.marks.subscript) marks = schema.marks.subscript.create().addToSet(marks);
                if (isBorderOff(fmt.highlight) && schema.marks.highlight) marks = marks.filter(m => m.type.name !== 'highlight');
                else if (isBorderOn(fmt.highlight) && schema.marks.highlight) {
                  const hlColor = (typeof fmt.highlight === 'string' && fmt.highlight !== 'true') ? fmt.highlight : '#fff3bf';
                  marks = schema.marks.highlight.create({ color: hlColor }).addToSet(marks);
                }
                if (fmt.underline === false) marks = marks.filter(m => m.type.name !== 'wordUnderline' && m.type.name !== 'underline');
                else if (fmt.underline === true && (schema.marks.wordUnderline || schema.marks.underline)) {
                  const u = schema.marks.wordUnderline || schema.marks.underline;
                  marks = u.create().addToSet(marks);
                }
                if ((fmt.fontFamily || fmt.fontSize || fmt.color) && schema.marks.textStyle) {
                  const existingTs = marks.find(m => m.type.name === 'textStyle')?.attrs || {};
                  const merged = { ...existingTs };
                  if (fmt.fontFamily) merged.fontFamily = fmt.fontFamily;
                  if (fmt.fontSize) merged.fontSize = /^\d+(\.\d+)?$/.test(String(fmt.fontSize)) ? `${fmt.fontSize}pt` : String(fmt.fontSize);
                  if (fmt.color && /^#[0-9a-f]{3,8}$/i.test(String(fmt.color))) merged.color = fmt.color;
                  marks = schema.marks.textStyle.create(merged).addToSet(marks);
                }
                inlineChildren.push(schema.text(inl.text, marks));
              });
              nextItemChildren.push(child.type.create(pAttrs, inlineChildren));
            } else {
              nextItemChildren.push(child);
            }
          });
          nextItems.push(itemNode.type.create(itemNode.attrs, nextItemChildren));
        });
        return listNode.type.create(nextListAttrs, nextItems);
      };

      for (const blk of [...targets].sort((a, b) => b.from - a.from)) {
        if (isSpecialBlock(blk)) {
          const nextSpecialAttrs = { ...blk.node.attrs };
          if (fmt.standalonePage === true) {
            nextSpecialAttrs.pageBreakBefore = blk.index > 0 ? true : null;
            nextSpecialAttrs.pageBreakAfter = true;
          } else if (fmt.standalonePage === false) {
            nextSpecialAttrs.pageBreakBefore = null;
            nextSpecialAttrs.pageBreakAfter = null;
          }
          if (typeof fmt.pageBreakBefore === 'boolean') nextSpecialAttrs.pageBreakBefore = fmt.pageBreakBefore || null;
          if (typeof fmt.pageBreakAfter === 'boolean') nextSpecialAttrs.pageBreakAfter = fmt.pageBreakAfter || null;
          if (blk.nodeType === 'table' && ['left', 'center', 'right'].includes(fmt.align)) {
            nextSpecialAttrs.alignment = fmt.align;
          }
          const rebuiltSpecial = blk.node.type.create(nextSpecialAttrs, blk.node.content, blk.node.marks);
          tr.replaceWith(blk.from, blk.to, rebuiltSpecial);
          snapshots.unshift({
            from: blk.from,
            to: blk.from + rebuiltSpecial.nodeSize,
            beforeNodeJSON: blk.node.toJSON(),
            afterNodeJSON: rebuiltSpecial.toJSON(),
          });
          continue;
        }
        if (isListBlock(blk)) {
          const rebuiltList = formatListNode(blk.node, true, blk.index);
          tr.replaceWith(blk.from, blk.to, rebuiltList);
          snapshots.unshift({
            from: blk.from,
            to: blk.from + rebuiltList.nodeSize,
            beforeNodeJSON: blk.node.toJSON(),
            afterNodeJSON: rebuiltList.toJSON(),
          });
          continue;
        }
        snapshots.unshift(captureTextBlockSnapshot(blk.node, blk.from));
        const nextAttrs = { ...blk.node.attrs };
        let nextType = blk.node.type;

        if (fmt.styleType) {
          if (fmt.styleType === 'normal') {
            nextType = schema.nodes.paragraph;
            delete nextAttrs.level;
            nextAttrs.paragraphStyle = null;
            nextAttrs.wordStyleId = 'Normal';
          } else if (fmt.styleType === 'title') {
            nextType = schema.nodes.paragraph;
            delete nextAttrs.level;
            nextAttrs.paragraphStyle = 'title';
            nextAttrs.wordStyleId = 'Title';
          } else if (fmt.styleType === 'subtitle') {
            nextType = schema.nodes.paragraph;
            delete nextAttrs.level;
            nextAttrs.paragraphStyle = 'subtitle';
            nextAttrs.wordStyleId = 'Subtitle';
          } else if (/^h([1-6])$/.test(fmt.styleType) && schema.nodes.heading) {
            nextType = schema.nodes.heading;
            nextAttrs.level = Number(fmt.styleType[1]);
            nextAttrs.wordStyleId = `Heading${nextAttrs.level}`;
            nextAttrs.keepNext = true;
          } else if (fmt.styleType === 'quote') {
            nextType = schema.nodes.paragraph;
            nextAttrs.paragraphStyle = 'quote';
            const shadeColor = fmt.shade || '#f4f6f9';
            const shadeHex = String(shadeColor).replace(/^#/, '').slice(0, 6) || 'f4f6f9';
            nextAttrs.shade = shadeColor;
            nextAttrs.indentLeft = 12;
            nextAttrs.paragraphBorders = {
              top: { style: 'single', size: 2, space: 6, color: shadeHex },
              right: { style: 'single', size: 2, space: 8, color: shadeHex },
              bottom: { style: 'single', size: 2, space: 6, color: shadeHex },
              left: { style: 'single', size: 18, space: 8, color: '4b5563' },
            };
          } else if (fmt.styleType === 'code' || fmt.styleType === 'code_dark') {
            const dark = fmt.styleType === 'code_dark';
            nextType = schema.nodes.paragraph;
            delete nextAttrs.level;
            nextAttrs.paragraphStyle = null;
            nextAttrs.firstLine = null;
            nextAttrs.textAlign = 'left';
            nextAttrs.lineHeight = fmt.lineHeight || 1.45;
            nextAttrs.shade = fmt.shade || (dark ? '#1e1e1e' : '#f4f6f8');
            nextAttrs.indentLeft = Number.isFinite(Number(fmt.indentLeft)) ? Number(fmt.indentLeft) : 8;
            nextAttrs.indentRight = 8;
            nextAttrs.spaceBefore = Number.isFinite(Number(fmt.spaceBefore)) ? Number(fmt.spaceBefore) : 6;
            nextAttrs.spaceAfter = Number.isFinite(Number(fmt.spaceAfter)) ? Number(fmt.spaceAfter) : 8;
            const bdr = dark ? '334155' : 'cbd5e1';
            nextAttrs.paragraphBorders = {
              top: { style: 'single', size: 4, space: 6, color: bdr },
              right: { style: 'single', size: 4, space: 10, color: bdr },
              bottom: { style: 'single', size: 4, space: 6, color: bdr },
              left: { style: 'single', size: 12, space: 10, color: dark ? '475569' : '64748b' },
            };
            if (!fmt.fontFamily) fmt.fontFamily = 'Consolas';
            if (!fmt.fontSize) fmt.fontSize = '10.5pt';
            if (!fmt.color) fmt.color = dark ? '#f8fafc' : '#111827';
          }
        }

        if (fmt.align === 'distributed') {
          nextAttrs.textAlign = 'justify';
          nextAttrs.wordDistributed = true;
        } else if (['left', 'center', 'right', 'justify'].includes(fmt.align)) {
          nextAttrs.textAlign = fmt.align;
          nextAttrs.wordDistributed = null;
        }
        if (fmt.dropCap !== undefined) {
          nextAttrs.wordDropCap = parseWordDropCapSpec(fmt.dropCap);
        }
        if (Number.isFinite(Number(fmt.firstLine))) nextAttrs.firstLine = Number(fmt.firstLine) !== 0 ? Number(fmt.firstLine) : null;
        if (Number.isFinite(Number(fmt.hanging)) && Number(fmt.hanging) > 0) {
          nextAttrs.firstLine = -Math.abs(Number(fmt.hanging));
          if (!Number.isFinite(Number(fmt.indentLeft))) nextAttrs.indentLeft = Math.abs(Number(fmt.hanging));
        }
        if (Number.isFinite(Number(fmt.indentLeft))) nextAttrs.indentLeft = Number(fmt.indentLeft) !== 0 ? Number(fmt.indentLeft) : null;
        if (Number.isFinite(Number(fmt.indentRight))) nextAttrs.indentRight = Number(fmt.indentRight) !== 0 ? Number(fmt.indentRight) : null;
        if (Number.isFinite(Number(fmt.lineHeight)) && Number(fmt.lineHeight) >= 0.5) {
          nextAttrs.lineHeight = Number(fmt.lineHeight);
          nextAttrs.lineSpacingPoints = null;
          nextAttrs.lineSpacingRule = null;
        }
        if (Number.isFinite(Number(fmt.lineSpacingPoints)) && Number(fmt.lineSpacingPoints) > 0) {
          nextAttrs.lineSpacingPoints = Number(fmt.lineSpacingPoints);
          nextAttrs.lineSpacingRule = fmt.lineSpacingRule === 'atLeast' ? 'atLeast' : 'exact';
          nextAttrs.lineHeight = null;
        }
        if (Number.isFinite(Number(fmt.spaceBefore))) nextAttrs.spaceBefore = Number(fmt.spaceBefore);
        if (Number.isFinite(Number(fmt.spaceAfter))) nextAttrs.spaceAfter = Number(fmt.spaceAfter);
        if (typeof fmt.keepNext === 'boolean') nextAttrs.keepNext = fmt.keepNext;
        if (typeof fmt.keepLines === 'boolean') nextAttrs.keepLines = fmt.keepLines || null;
        if (typeof fmt.widowControl === 'boolean') nextAttrs.widowControl = fmt.widowControl;
        if (fmt.standalonePage === true) {
          nextAttrs.pageBreakBefore = blk.index > 0 ? true : null;
          nextAttrs.pageBreakAfter = true;
        } else if (fmt.standalonePage === false) {
          nextAttrs.pageBreakBefore = null;
          nextAttrs.pageBreakAfter = null;
        }
        if (typeof fmt.pageBreakBefore === 'boolean') nextAttrs.pageBreakBefore = fmt.pageBreakBefore || null;
        if (typeof fmt.pageBreakAfter === 'boolean') nextAttrs.pageBreakAfter = fmt.pageBreakAfter || null;
        if (typeof fmt.shade === 'string') nextAttrs.shade = fmt.shade || null;
        const sanitizeBorderEdge = (rawVal, defaultHex, defaultWidthPt, defaultSpace) => {
          const parsed = parseWordParagraphBorderSpec(rawVal, defaultHex, defaultWidthPt, defaultSpace);
          if (!parsed) return null;
          const sanitizedColor = sanitizeWordColor(`#${parsed.color}`, ctx.userPrompt, `#${defaultHex}`).replace(/^#/, '').toLowerCase();
          return { ...parsed, color: sanitizedColor };
        };
        if (
          fmt.borderBottom !== undefined
          || fmt.borderLeft !== undefined
          || fmt.borderTop !== undefined
          || fmt.borderRight !== undefined
          || fmt.borderBox !== undefined
        ) {
          const curBorders = nextAttrs.paragraphBorders ? { ...nextAttrs.paragraphBorders } : {};
          if (fmt.borderBox !== undefined) {
            if (isBorderOff(fmt.borderBox)) {
              delete curBorders.top;
              delete curBorders.right;
              delete curBorders.bottom;
              delete curBorders.left;
            } else if (isBorderOn(fmt.borderBox)) {
              const boxEdge = sanitizeBorderEdge(fmt.borderBox, 'cbd5e1', 0.75, 6);
              if (boxEdge) {
                curBorders.top = boxEdge;
                curBorders.right = { ...boxEdge, space: 8 };
                curBorders.bottom = boxEdge;
                curBorders.left = { ...boxEdge, space: 8 };
              }
            }
          }
          if (fmt.borderTop !== undefined) {
            if (isBorderOff(fmt.borderTop)) delete curBorders.top;
            else if (isBorderOn(fmt.borderTop)) curBorders.top = sanitizeBorderEdge(fmt.borderTop, 'd1d5db', 0.75, 6);
          }
          if (fmt.borderRight !== undefined) {
            if (isBorderOff(fmt.borderRight)) delete curBorders.right;
            else if (isBorderOn(fmt.borderRight)) curBorders.right = sanitizeBorderEdge(fmt.borderRight, 'd1d5db', 0.75, 8);
          }
          if (fmt.borderBottom !== undefined) {
            if (isBorderOff(fmt.borderBottom)) delete curBorders.bottom;
            else if (isBorderOn(fmt.borderBottom)) curBorders.bottom = sanitizeBorderEdge(fmt.borderBottom, 'd1d5db', 0.75, 6);
          }
          if (fmt.borderLeft !== undefined) {
            if (isBorderOff(fmt.borderLeft)) delete curBorders.left;
            else if (isBorderOn(fmt.borderLeft)) curBorders.left = sanitizeBorderEdge(fmt.borderLeft, '4b5563', 2.25, 8);
          }
          nextAttrs.paragraphBorders = Object.keys(curBorders).length ? curBorders : null;
        }

        tr.setNodeMarkup(blk.from, nextType, nextAttrs);

        const innerFrom = blk.from + 1;
        const innerTo = blk.to - 1;
        if (innerTo > innerFrom) {
          if (fmt.bold === false && schema.marks.bold) tr.removeMark(innerFrom, innerTo, schema.marks.bold);
          if (fmt.italic === false && schema.marks.italic) tr.removeMark(innerFrom, innerTo, schema.marks.italic);
          if (fmt.strike === false && schema.marks.strike) tr.removeMark(innerFrom, innerTo, schema.marks.strike);
          if (fmt.superscript === false && schema.marks.superscript) tr.removeMark(innerFrom, innerTo, schema.marks.superscript);
          if (fmt.subscript === false && schema.marks.subscript) tr.removeMark(innerFrom, innerTo, schema.marks.subscript);
          if (fmt.characterBorder === false && schema.marks.characterBorder) tr.removeMark(innerFrom, innerTo, schema.marks.characterBorder);
          if (fmt.textEffect === null && schema.marks.wordTextEffect) tr.removeMark(innerFrom, innerTo, schema.marks.wordTextEffect);
          if (fmt.highlight !== undefined && isBorderOff(fmt.highlight) && schema.marks.highlight) {
            tr.removeMark(innerFrom, innerTo, schema.marks.highlight);
          }
          if (fmt.underline === false || fmt.underlineStyle === 'none') {
            if (schema.marks.wordUnderline) tr.removeMark(innerFrom, innerTo, schema.marks.wordUnderline);
            if (schema.marks.underline) tr.removeMark(innerFrom, innerTo, schema.marks.underline);
          }
          /// 按文本节点合并现有 textStyle 属性；若目标为标题且用户未明确要求彩色，统一锁定沉稳深黑，杜绝标题或标题序号回退为默认蓝色！
          const isHeadingNode = nextType === schema.nodes.heading;
          const allowChromatic = hasExplicitColorRequest(ctx.userPrompt);
          let fallbackHeadingBlack = '';
          if (isHeadingNode && !fmt.color && !allowChromatic) {
            let existingNeutral = '';
            let missingOrNonNeutral = blk.node.type !== schema.nodes.heading;
            blk.node.content.forEach(ch => {
              if (!ch.isText) return;
              const c = ch.marks.find(m => m.type.name === 'textStyle')?.attrs?.color;
              if (c && isNeutralHex(c) && !existingNeutral) existingNeutral = c;
              if (!c || !isNeutralHex(c)) missingOrNonNeutral = true;
            });
            if (missingOrNonNeutral || existingNeutral) {
              fallbackHeadingBlack = existingNeutral || '#111827';
            }
          }
          const tsKeys = ['fontFamily', 'fontSize', 'color', 'backgroundColor', 'letterSpacing', 'textScale', 'textPosition', 'eastAsianCombine', 'eastAsianVertical'];
          const hasTextStylePatch = Boolean(tsKeys.some(k => fmt[k] !== undefined) || fallbackHeadingBlack);
          const nonTsSpec = { ...fmt };
          for (const k of tsKeys) delete nonTsSpec[k];
          const nonTsMarks = buildRunMarks(schema, nonTsSpec);
          for (const mark of nonTsMarks) tr.addMark(innerFrom, innerTo, mark);

          if (hasTextStylePatch && schema.marks.textStyle) {
            let cursor = innerFrom;
            blk.node.content.forEach(child => {
              const segStart = cursor;
              const segEnd = cursor + child.nodeSize;
              cursor = segEnd;
              if (!child.isText) return;
              const patchSpec = Object.fromEntries(tsKeys.filter(k => fmt[k] !== undefined).map(k => [k, fmt[k]]));
              const existingColor = child.marks.find(m => m.type.name === 'textStyle')?.attrs?.color;
              if (!patchSpec.color && fallbackHeadingBlack && (!existingColor || !isNeutralHex(existingColor))) {
                patchSpec.color = fallbackHeadingBlack;
              }
              const builtMarks = buildRunMarks(schema, patchSpec, child.marks);
              const tsMark = builtMarks.find(m => m.type.name === 'textStyle');
              if (tsMark) tr.addMark(segStart, segEnd, tsMark);
              else tr.removeMark(segStart, segEnd, schema.marks.textStyle);
            });
          }
        }
      }

      if (tr.docChanged) editor.view.dispatch(tr);

      /// 捕获修改后的段落快照，支持一键在画布上实时切换「对比原样 ↔ 查看新效果」。
      const afterDoc = editor.state.doc;
      for (const snap of snapshots) {
        if (snap.beforeNodeJSON) continue;
        const afterNode = afterDoc.nodeAt(snap.from);
        if (afterNode?.isTextblock) {
          const afterSnap = captureTextBlockSnapshot(afterNode, snap.from);
          snap.afterTypeName = afterSnap.beforeTypeName;
          snap.afterAttrs = afterSnap.beforeAttrs;
          snap.afterRuns = afterSnap.beforeRuns;
        }
      }

      const firstBefore = targets[0];
      const beforeParts = [];
      const afterParts = [];
      if (fmt.standalonePage !== undefined || fmt.pageBreakBefore !== undefined || fmt.pageBreakAfter !== undefined) {
        const oldPb = firstBefore.pageBreakBefore && firstBefore.pageBreakAfter
          ? '前后双向分页'
          : firstBefore.pageBreakBefore
            ? '段前分页'
            : firstBefore.pageBreakAfter
              ? '段后分页'
              : '连续同页';
        const newBefore = fmt.standalonePage === true ? firstBefore.index > 0 : (fmt.pageBreakBefore ?? firstBefore.pageBreakBefore);
        const newAfter = fmt.standalonePage === true ? true : (fmt.pageBreakAfter ?? firstBefore.pageBreakAfter);
        const newPb = newBefore && newAfter ? '前后双向分页（独立成页）' : newBefore ? '段前分页' : newAfter ? '段后分页' : '连续同页';
        beforeParts.push(oldPb);
        afterParts.push(newPb);
      }
      if (fmt.styleType) {
        beforeParts.push(firstBefore.nodeType === 'heading' ? `H${firstBefore.level || 1}` : (firstBefore.paragraphStyle || '正文'));
        afterParts.push(fmt.styleType.toUpperCase());
      }
      if (fmt.fontFamily || fmt.fontSize) {
        beforeParts.push(`${firstBefore.fontFamily || '默认字体'} ${firstBefore.fontSize || '默认字号'}`);
        afterParts.push(`${fmt.fontFamily || firstBefore.fontFamily || '默认字体'} ${fmt.fontSize || firstBefore.fontSize || '默认字号'}`);
      }
      if (fmt.lineHeight || fmt.lineSpacingPoints) {
        const oldLh = firstBefore.node?.attrs?.lineSpacingPoints
          ? `${firstBefore.node.attrs.lineSpacingPoints}pt行距`
          : (firstBefore.lineHeight ? `${firstBefore.lineHeight}倍行距` : '默认行距');
        const newLh = fmt.lineSpacingPoints ? `${fmt.lineSpacingPoints}pt行距` : `${fmt.lineHeight}倍行距`;
        beforeParts.push(oldLh);
        afterParts.push(newLh);
      }
      if (fmt.spaceBefore !== undefined || fmt.spaceAfter !== undefined) {
        beforeParts.push(`段距 ${firstBefore.spaceBefore ?? 0}/${firstBefore.spaceAfter ?? 0}pt`);
        afterParts.push(`段距 ${fmt.spaceBefore ?? firstBefore.spaceBefore ?? 0}/${fmt.spaceAfter ?? firstBefore.spaceAfter ?? 0}pt`);
      }
      if (fmt.firstLine !== undefined || fmt.hanging !== undefined || fmt.indentLeft !== undefined) {
        beforeParts.push(firstBefore.firstLine ? `缩进${firstBefore.firstLine}pt` : '无缩进');
        const nextFl = Number.isFinite(Number(fmt.hanging)) && Number(fmt.hanging) > 0
          ? `悬挂${fmt.hanging}pt`
          : (Number(fmt.firstLine) > 0 ? `缩进${fmt.firstLine}pt` : '无缩进');
        afterParts.push(nextFl);
      }
      if (fmt.align) {
        beforeParts.push(firstBefore.align || '左对齐');
        afterParts.push(fmt.align);
      }
      if (fmt.keepNext !== undefined) {
        beforeParts.push(firstBefore.keepNext ? '与下段同页' : '允许段后换页');
        afterParts.push(fmt.keepNext ? '与下段同页' : '允许段后换页');
      }
      if (fmt.shade !== undefined || fmt.borderBottom !== undefined || fmt.borderLeft !== undefined || fmt.borderBox !== undefined) {
        beforeParts.push(firstBefore.shade ? `底纹${firstBefore.shade}` : '无边框底纹');
        afterParts.push(fmt.shade ? `底纹${fmt.shade}` : '更新边框/底纹');
      }
      if (!beforeParts.length) {
        beforeParts.push(firstBefore.fontFamily || '原段落样式', firstBefore.fontSize || '默认字号', firstBefore.align || '左对齐');
        afterParts.push(
          fmt.bold === true ? '加粗' : fmt.italic === true ? '斜体' : (fmt.color || fmt.numberStyle || fmt.bulletStyle || '新排版样式'),
          fmt.fontSize || firstBefore.fontSize || '默认字号',
          fmt.align || firstBefore.align || '左对齐',
        );
      }

      const summary = String(args?.summary || `格式精排（${targets.length} 段）`).slice(0, 24);
      const unit = ctx.stage.stageFormatUnit({
        blocks: snapshots,
        summary,
        detail: `${targets.length} 段排版更新`,
        beforeDesc: beforeParts.join(' · '),
        afterDesc: afterParts.join(' · '),
      });
      return {
        ok: true,
        summary,
        unitId: unit.id,
        data: {
          unitId: unit.id,
          formattedCount: targets.length,
          hint: '格式修改已实时呈现在画布审阅区，无需再调用 word_read_blocks 回读确认。',
        },
      };
    },
  },

  {
    name: 'word_format_table',
    label: '原地美化 Word 表格（列宽/对齐/间距/样式）',
    readOnly: false,
    description: '原地美化文档中已有的一张或多张 Word 表格（不删表、不改文字数据）：自动按内容比例优化列宽（消除单字折行）、设置每列最佳水平对齐与单元格垂直居中、加大舒适内边距与均匀行高。默认使用克制素雅的 clean_classic（浅灰表头细线表）或 three_line（经典三线表），绝不盲目套用花哨深蓝底纹；支持一键「对比原样」与「拒绝」100% 还原旧表。',
    inputSchema: {
      type: 'object',
      properties: {
        blockIndex: { type: 'integer', description: '目标表格所在块索引（不传则自动美化文档中的所有表格）' },
        style: {
          type: 'string',
          enum: ['clean_classic', 'three_line', 'cover_form', 'borderless', 'plain', 'clean_grid', 'accent_grid', 'modern_list'],
          description: '表格样式预设：默认 clean_classic（素雅浅灰表头+细灰网格线）；three_line（学术经典三线表）；cover_form（双列下划线对齐表单）；borderless（全无边框多列对齐布局表）；plain（纯白黑线）；accent_grid（主题网格）',
        },
        columnWidths: {
          type: 'array',
          items: { type: 'number' },
          description: '可选：各列宽度比例权重（如 [18, 42, 40]）；不传则按各列内容长度自动计算最佳视觉比例',
        },
        columnAligns: {
          type: 'array',
          items: { type: 'string', enum: ['left', 'center', 'right'] },
          description: '可选：各列水平对齐；不传则自动对首列短标签/数值/星级居中、说明文字左对齐',
        },
        headerAlign: { type: 'string', enum: ['left', 'center', 'right'], description: '可选：表头统一对齐方式' },
        verticalAlign: { type: 'string', enum: ['center', 'top', 'bottom'], description: '垂直对齐，默认 center（上下居中）' },
        padding: { type: 'string', enum: ['compact', 'normal', 'relaxed'], description: '单元格内边距松紧度，默认 normal（舒适留白）' },
        headerRowHeight: { type: 'number', description: '表头行最小高度 px，默认 36' },
        rowHeight: { type: 'number', description: '数据行最小高度 px，默认 32' },
        fontFamily: { type: 'string', description: '可选统一表格字体，如 微软雅黑 / 宋体' },
        fontSize: { type: 'string', description: '可选统一表格字号，如 10.5pt' },
        bandedRows: { type: 'boolean', description: '是否启用极淡隔行灰底，默认 false（保持干净白底）' },
        firstColumn: { type: 'boolean', description: '是否加粗/强调首列，默认 false' },
        widthPct: { type: 'number', description: '可选：表格占版心宽度百分比（25~100；普通表格默认 100，cover_form 封面信息对齐表单默认 64）' },
        summary: { type: 'string', description: '简短美化摘要，如「优化表格列宽、对齐与素雅细线样式」' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const blocks = listTopLevelBlocks(editor);
      const mappedFmtTblIdx = Number.isInteger(args?.blockIndex) ? mapCtxIndex(ctx, args.blockIndex) : null;
      const targets = Number.isInteger(mappedFmtTblIdx)
        ? [blocks[mappedFmtTblIdx]].filter(b => b?.nodeType === 'table')
        : blocks.filter(b => b.nodeType === 'table');

      if (!targets.length) return { ok: false, error: '文档中未找到可美化的 Word 表格' };

      const schema = editor.schema;
      const stylePreset = resolveTableStyleId(args?.style || 'clean_classic', ctx.userPrompt);
      const isCoverForm = stylePreset === 'cover_form';
      const isBorderless = stylePreset === 'borderless';
      const isClassicNeutral = stylePreset === 'clean_classic' || stylePreset === 'TableGrid' || stylePreset === 'PlainTable1';
      const isThreeLine = stylePreset === 'three_line' || stylePreset === 'PlainTable3';
      const resolvedStyleId = isThreeLine ? 'PlainTable3' : (isClassicNeutral || isCoverForm || isBorderless) ? 'TableGrid' : stylePreset;
      const vAlign = ['top', 'center', 'bottom'].includes(args?.verticalAlign)
        ? args.verticalAlign
        : (isCoverForm ? 'bottom' : 'center');
      const cellMargins = args?.padding
        ? resolveTablePadding(args.padding)
        : (isCoverForm ? { top: 8, right: 6, bottom: 4, left: 6 } : resolveTablePadding('normal'));
      const headerHeight = Number(args?.headerRowHeight) || 36;
      const bodyHeight = Number(args?.rowHeight) || (isCoverForm ? 36 : 32);
      const widthPct = Number.isFinite(Number(args?.widthPct))
        ? Math.min(100, Math.max(25, Number(args.widthPct)))
        : (isCoverForm ? 64 : 100);

      const cleanBorder = { style: 'single', size: 4, space: 0, color: 'd1d5db' };
      const threeLineHeavy = { style: 'single', size: 12, space: 0, color: '1f2937' };
      const threeLineLight = { style: 'single', size: 6, space: 0, color: '6b7280' };
      const coverUnderline = { style: 'single', size: 6, space: 0, color: '1f2937' };
      const noBorder = { style: 'nil', size: 0, space: 0, color: 'auto' };
      const wordBorders = (isCoverForm || isBorderless)
        ? { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder, insideH: noBorder, insideV: noBorder }
        : isThreeLine
          ? { top: threeLineHeavy, bottom: threeLineHeavy, left: noBorder, right: noBorder, insideH: noBorder, insideV: noBorder }
          : isClassicNeutral
            ? { top: cleanBorder, bottom: cleanBorder, left: cleanBorder, right: cleanBorder, insideH: cleanBorder, insideV: cleanBorder }
            : null;

      const fontSpec = {
        ...(args?.fontFamily ? { fontFamily: args.fontFamily } : {}),
        ...(args?.fontSize ? { fontSize: args.fontSize } : {}),
      };
      const hasFontPatch = Object.keys(fontSpec).length > 0;

      const firstTableAttrs = targets[0].node.attrs || {};
      const oldStyleName = tableStyleLabel(firstTableAttrs.wordTableStyleId);
      const oldPad = firstTableAttrs.cellMargins
        ? `内边距 ${firstTableAttrs.cellMargins.top || 0}×${firstTableAttrs.cellMargins.left || 0}px`
        : '默认紧凑内边距';

      const snapshots = [];
      const tr = editor.state.tr.setMeta('skipRevision', true);

      for (const blk of [...targets].sort((a, b) => b.from - a.from)) {
        const tableNode = blk.node;
        const headers = [];
        const rows = [];
        let hasHeaderRow = false;

        tableNode.forEach((rowNode, _off, rIdx) => {
          const texts = [];
          let rowIsHeader = false;
          rowNode.forEach(cellNode => {
            if (cellNode.type.name === 'tableHeader') rowIsHeader = true;
            texts.push(cellNode.textContent.trim());
          });
          if (!isCoverForm && !isBorderless && rIdx === 0 && (rowIsHeader || tableNode.childCount > 1)) {
            hasHeaderRow = true;
            headers.push(...texts);
          } else {
            rows.push(texts);
          }
        });

        const colCount = Math.max(headers.length, ...rows.map(r => r.length), 0);
        const defaultCoverWeights = isCoverForm && !args?.columnWidths
          ? Array.from({ length: colCount }, (_, i) => (i % 2 === 0 ? 31 : 69))
          : args?.columnWidths;
        const defaultCoverAligns = isCoverForm && !args?.columnAligns
          ? Array.from({ length: colCount }, (_, i) => (i % 2 === 0 ? 'right' : 'center'))
          : args?.columnAligns;

        const { colWidths: rawColWidths, colAligns, headerAligns } = computeSmartTableLayout(headers, rows, {
          columnWidths: defaultCoverWeights,
          columnAligns: defaultCoverAligns,
          headerAlign: args?.headerAlign,
        });
        const colWidths = rawColWidths.map(w => Math.max(44, Math.round(w * (widthPct / 100))));

        const nextRows = [];
        const coveredSlots = Array.from({ length: tableNode.childCount }, () => new Set());
        tableNode.forEach((rowNode, _off, rIdx) => {
          const isHeader = !isCoverForm && rIdx === 0 && hasHeaderRow;
          const nextCells = [];
          let logicalCol = 0;
          rowNode.forEach(cellNode => {
            while (coveredSlots[rIdx]?.has(logicalCol)) logicalCol++;
            const span = Math.max(1, Number(cellNode.attrs?.colspan) || 1);
            const rSpan = Math.max(1, Number(cellNode.attrs?.rowspan) || 1);
            for (let dr = 1; dr < rSpan; dr++) {
              for (let dc = 0; dc < span; dc++) coveredSlots[rIdx + dr]?.add(logicalCol + dc);
            }
            const isCoverLabelCol = isCoverForm && logicalCol % 2 === 0;
            const targetAlign = isHeader ? (headerAligns[logicalCol] || 'center') : (colAligns[logicalCol] || 'left');
            const nextChildren = [];
            cellNode.forEach(child => {
              if (child.isTextblock) {
                const nextPAttrs = {
                  ...child.attrs,
                  textAlign: child.attrs?.wordDistributed ? 'justify' : targetAlign,
                  lineHeight: isCoverForm ? 1.35 : (isHeader ? 1.4 : 1.45),
                  spaceBefore: 0,
                  spaceAfter: 0,
                  firstLine: null,
                };
                const inlineNodes = [];
                child.forEach(inline => {
                  if (inline.isText) {
                    const extra = {
                      ...fontSpec,
                      ...((isHeader && (isClassicNeutral || isThreeLine)) || isCoverLabelCol ? { bold: true, color: '#111827' } : {}),
                      ...(!isHeader && (isClassicNeutral || isThreeLine || (isCoverForm && !isCoverLabelCol)) ? { color: '#1f2937' } : {}),
                    };
                    const marks = (hasFontPatch || isClassicNeutral || isThreeLine || isCoverForm)
                      ? buildRunMarks(schema, extra, inline.marks)
                      : inline.marks;
                    inlineNodes.push(schema.text(inline.text, marks));
                  } else {
                    inlineNodes.push(inline);
                  }
                });
                nextChildren.push(child.type.create(nextPAttrs, inlineNodes));
              } else {
                nextChildren.push(child);
              }
            });
            const cellType = isHeader ? (schema.nodes.tableHeader || cellNode.type) : (schema.nodes.tableCell || cellNode.type);
            const cellBorders = isCoverForm
              ? (isCoverLabelCol
                  ? { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder }
                  : { top: noBorder, left: noBorder, right: noBorder, bottom: coverUnderline })
              : (isHeader && isThreeLine ? { bottom: threeLineLight } : null);
            const spanWidths = colWidths.slice(logicalCol, logicalCol + span);
            logicalCol += span;
            const nextCellAttrs = {
              ...cellNode.attrs,
              verticalAlign: vAlign,
              colwidth: spanWidths.length === span ? spanWidths : cellNode.attrs?.colwidth,
              backgroundColor: isCoverForm
                ? null
                : (isHeader && isClassicNeutral
                    ? '#f4f5f7'
                    : (!isHeader && isClassicNeutral && args?.bandedRows === true && rIdx % 2 === 0 ? '#fafbfc' : null)),
              wordBorders: cellBorders,
            };
            nextCells.push(cellType.create(nextCellAttrs, nextChildren));
          });
          nextRows.push(rowNode.type.create({
            ...rowNode.attrs,
            repeatHeader: isHeader,
            cantSplit: true,
            rowHeight: isHeader ? headerHeight : bodyHeight,
            heightRule: 'atLeast',
          }, nextCells));
        });

        const nextTableAttrs = {
          ...tableNode.attrs,
          nativeTable: true,
          layout: 'fixed',
          explicitLayout: 'fixed',
          alignment: 'center',
          preferredWidth: { value: widthPct, unit: 'pct' },
          cellMargins,
          wordBorders,
          wordTableStyleId: resolvedStyleId,
          wordTableLook: nativeTableLook({
            firstRow: !isCoverForm && hasHeaderRow,
            lastRow: false,
            bandH: isClassicNeutral || isThreeLine || isCoverForm ? false : args?.bandedRows !== false,
            firstColumn: Boolean(args?.firstColumn),
            lastColumn: false,
            bandV: false,
          }),
        };

        const rebuilt = tableNode.type.create(nextTableAttrs, nextRows);
        tr.replaceWith(blk.from, blk.to, rebuilt);
        snapshots.unshift({
          from: blk.from,
          to: blk.from + rebuilt.nodeSize,
          beforeNodeJSON: tableNode.toJSON(),
          afterNodeJSON: rebuilt.toJSON(),
        });
      }

      if (tr.docChanged) editor.view.dispatch(tr);

      const newStyleName = tableStyleLabel(stylePreset);
      const beforeDesc = `${oldStyleName} · ${oldPad}`;
      const afterDesc = `${newStyleName} · 比例列宽 · 垂直居中 · 内边距 ${cellMargins.top}×${cellMargins.left}px`;
      const summary = String(args?.summary || `表格精排（${newStyleName}）`).slice(0, 24);
      const unit = ctx.stage.stageFormatUnit({
        blocks: snapshots,
        summary,
        detail: `${beforeDesc} → ${afterDesc}`,
        beforeDesc,
        afterDesc,
      });
      return { ok: true, summary, unitId: unit.id, data: { unitId: unit.id, formattedTables: targets.length, beforeDesc, afterDesc } };
    },
  },
  {
    name: 'word_save_system_template',
    label: '训练并保存为系统模版',
    readOnly: false,
    description: '将当前打开的 Word 文档深度解析并整理保存为软件「系统模版」（自动提取页面版式、边距、页眉页脚与徽标 Logo、分节结构、原生样式表，自动归一优化正文中少量不一致的字体/字号/缩进/颜色，并支持自定义命名与补充写作排版规范）。当用户要求「将当前文档保存/训练为模版」「保存为系统模版并命名」时调用。',
    inputSchema: {
      type: 'object',
      required: ['templateName'],
      properties: {
        templateName: { type: 'string', description: '要保存到系统模版库的自定义模版名称，如 "公司标准技术方案"' },
        badge: { type: 'string', description: '可选：4~6 字简短分类标签，如 "测试报告"、"技术规范"、"正式公文"' },
        description: { type: 'string', description: '可选：一句话版式摘要说明' },
        defaultOpenMode: {
          type: 'string',
          enum: ['blank_styled', 'with_skeleton'],
          description: '新建文档时的初始内容模式：blank_styled（默认，带完整版式、页眉Logo与样式的空白正文）或 with_skeleton（带封面/目录/章节结构骨架）',
        },
        aiCustomGuidance: {
          type: 'string',
          description: '可选：由你整理提炼的该模版专属文体结构、标题编号与排版补充约定（不含具体旧业务数据）',
        },
        extraOptimizations: {
          type: 'array',
          items: { type: 'string' },
          description: '可选：你在整理该模版时额外收敛优化的少量格式不一致说明列表',
        },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor?.();
      const docMeta = ctx.host.getDocument?.();
      if (!editor || !docMeta) return { ok: false, error: '当前没有打开的文档可供提取模版' };
      if (typeof ctx.host.saveSystemTemplate !== 'function') {
        return { ok: false, error: '当前宿主环境未挂载系统模版库接口' };
      }

      const liveDoc = {
        ...docMeta,
        content: editor.getJSON(),
      };
      const draft = extractTemplateFromDocument(liveDoc, { sourceName: docMeta.title || '' });
      const cleanName = String(args?.templateName || draft.name || '自定义模版').trim().slice(0, 60);
      draft.name = cleanName;
      if (typeof args?.badge === 'string' && args.badge.trim()) {
        draft.badge = args.badge.trim().slice(0, 12);
      }
      if (typeof args?.description === 'string' && args.description.trim()) {
        draft.description = args.description.trim().slice(0, 160);
      }
      if (args?.defaultOpenMode === 'with_skeleton' || args?.defaultOpenMode === 'blank_styled') {
        draft.defaultOpenMode = args.defaultOpenMode;
      }
      if (typeof args?.aiCustomGuidance === 'string' && args.aiCustomGuidance.trim()) {
        draft.aiCustomGuidance = args.aiCustomGuidance.trim().slice(0, 500);
      }
      if (Array.isArray(args?.extraOptimizations)) {
        for (const item of args.extraOptimizations) {
          const s = String(item || '').trim();
          if (s && !draft.inconsistenciesOptimized.includes(s)) {
            draft.inconsistenciesOptimized.push(s);
          }
        }
      }
      draft.aiOrganized = true;
      draft.starterContent = buildTemplateStarterContent(draft);
      draft.aiRules = compileTemplateAiRules(draft);

      const saved = await ctx.host.saveSystemTemplate(draft);
      const summary = `已训练并保存系统模版「${saved.name}」`;
      return {
        ok: true,
        summary,
        data: {
          templateId: saved.id,
          name: saved.name,
          badge: saved.badge,
          description: saved.description,
          inconsistenciesOptimized: saved.inconsistenciesOptimized,
          styleSpec: saved.styleSpec,
        },
      };
    },
  },
];

const FINAL_REPLY_SCHEMA_PROP = {
  type: 'string',
  description: '单轮完结时填1-2句中文总结；需多轮核验则留空',
};

function compactDescriptionText(raw, maxLen) {
  let s = String(raw || '')
    .replace(/\s+/g, ' ')
    // 剔除冗长的括号举例与枚举复述，保留核心字段语义、单位与约束
    .replace(/（(?:例如|如[：:\s]|可选[：:\s]|比如|示例)[^）]*）/g, '')
    .replace(/\((?:e\.g\.|for example)[^)]*\)/gi, '')
    .trim();
  if (!s || s.length <= maxLen) return s;
  const firstClause = s.split(/[。；]/)[0]?.trim() || s;
  if (firstClause.length >= 6 && firstClause.length <= maxLen + 6) {
    return firstClause;
  }
  const cutSlice = s.slice(0, maxLen);
  const punctIdx = Math.max(cutSlice.lastIndexOf('，'), cutSlice.lastIndexOf('、'), cutSlice.lastIndexOf(' '));
  if (punctIdx >= Math.floor(maxLen * 0.55)) {
    return cutSlice.slice(0, punctIdx).trim();
  }
  return cutSlice.trim();
}

function compactSchemaForWire(node, depth = 0) {
  if (!node || typeof node !== 'object') return node;
  if (Array.isArray(node)) return node.map(item => compactSchemaForWire(item, depth));
  const out = {};
  const hasEnum = Array.isArray(node.enum) && node.enum.length > 0;
  for (const [k, v] of Object.entries(node)) {
    if (k === 'description' && typeof v === 'string') {
      const limit = hasEnum ? 18 : (depth <= 1 ? 34 : 24);
      const trimmed = compactDescriptionText(v, limit);
      if (trimmed) out.description = trimmed;
    } else if (k === 'properties' && v && typeof v === 'object') {
      const props = {};
      for (const [pk, pv] of Object.entries(v)) {
        props[pk] = compactSchemaForWire(pv, depth + 1);
      }
      out.properties = props;
    } else if (k === 'items' && v && typeof v === 'object') {
      out.items = compactSchemaForWire(v, depth + 1);
    } else {
      out[k] = v;
    }
  }
  return out;
}

/**
 * @brief 导出提供给大模型的标准 MCP Tool Schema 数组（自动执行无损紧凑化，大幅降低首字 TTFT 预填充耗时）。
 */
export function getWordToolSchemas(extraTools = [], { readOnlyOnly = false, leanToolNames = null, enableFinalReplyShortcut = false, compact = true } = {}) {
  const all = [...WORD_MCP_TOOLS, ...extraTools];
  let filtered = readOnlyOnly ? all.filter(t => t.readOnly === true) : all;
  if (!readOnlyOnly && leanToolNames instanceof Set && leanToolNames.size > 0) {
    filtered = filtered.filter(t => leanToolNames.has(t.name) || extraTools.includes(t));
  }
  return filtered.map(t => {
    let schema = compact ? compactSchemaForWire(t.inputSchema, 0) : t.inputSchema;
    if (enableFinalReplyShortcut && !t.readOnly && schema && schema.type === 'object') {
      schema = {
        ...schema,
        properties: {
          ...(schema.properties || {}),
          finalReply: FINAL_REPLY_SCHEMA_PROP,
        },
      };
    }
    return {
      name: t.name,
      description: compact ? compactDescriptionText(t.description, 58) : t.description,
      inputSchema: schema,
    };
  });
}

export function findWordTool(name, extraTools = []) {
  return WORD_MCP_TOOLS.find(t => t.name === name) || extraTools.find(t => t.name === name) || null;
}
