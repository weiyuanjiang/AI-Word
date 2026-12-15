/** @file ai-word-tools.js
 *  @brief 内置 Word MCP 工具中心（12 个标准 MCP Tool Schema 工具），让 AI 直接操作原生 Word 对象（页面版式、样式、章节、表格样式、图表、目录、提示框、精准改写与纯格式精排），所有修改进入统一块级暂存审阅层。
 */
import { normalizeChartModel } from './chart-model.js';
import { marginPresets, paperSizes } from './model.js';
import { wordDirectorySettings } from './word-toc.js';
import { paragraphSpacingPresets } from './word-design.js';
import { nativeTableLook } from './word-table-styles.js';
import {
  buildRunMarks,
  computeSmartTableLayout,
  finalizeAiHunkStreaming,
  setActiveAiHunk,
  streamDiffIntoRange,
  streamSingleHunkBlocks,
} from './ai-diff.js';
import {
  wasmHasExplicitColorRequest,
  wasmSanitizeBlocksColors,
  wasmSanitizeWordColor,
} from './rust-wasm.js';

/**
 * @brief 枚举文档所有顶层块（段落、标题、表格、列表、目录、图表段落、分页符等），供只读检查与精准定位。
 */
export function listTopLevelBlocks(editor) {
  if (!editor?.state?.doc) return [];
  const list = [];
  let index = 0;
  editor.state.doc.forEach((node, offset) => {
    let chartTitle = '';
    let hasChart = false;
    node.descendants(child => {
      if (child.type.name === 'wordChart') {
        hasChart = true;
        chartTitle = child.attrs?.chartModel?.title || child.attrs?.objectName || '图表';
      }
    });
    let effectiveText = '';
    let deletedText = '';
    let hasInsertMark = false;
    let hasDeleteMark = false;
    let hasUnmarkedText = false;
    if (!hasChart && node.type.name !== 'tableOfContents') {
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

    const displayText = hasChart
      ? `[图表: ${chartTitle}]`
      : node.type.name === 'tableOfContents'
        ? '[自动目录]'
        : pendingChange === 'pending_delete'
          ? `[待删除] ${deletedText.slice(0, 120)}`
          : effectiveText;

    const firstText = node.isTextblock ? node.firstChild : null;
    const tsMark = firstText?.marks?.find(m => m.type.name === 'textStyle');
    list.push({
      index,
      from: offset,
      to: offset + node.nodeSize,
      innerFrom: node.isTextblock ? offset + 1 : offset,
      innerTo: node.isTextblock ? offset + node.nodeSize - 1 : offset + node.nodeSize,
      nodeType: hasChart ? 'wordChart' : node.type.name,
      isTextblock: node.isTextblock,
      level: node.attrs?.level || null,
      text: displayText,
      pendingChange,
      shade: node.attrs?.shade || null,
      align: node.attrs?.textAlign || null,
      firstLine: node.attrs?.firstLine || 0,
      lineHeight: node.attrs?.lineHeight || null,
      paragraphStyle: node.attrs?.paragraphStyle || null,
      wordStyleId: node.attrs?.wordStyleId || null,
      fontFamily: tsMark?.attrs?.fontFamily || null,
      fontSize: tsMark?.attrs?.fontSize || null,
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
 * @brief 解析块级精确插入锚点（使用顶层边界坐标 anchor.to / anchor.from，彻底杜绝多段连续插入漂移到文末）。
 */
function resolveBlockInsertAnchor(editor, args) {
  const existing = listTopLevelBlocks(editor);
  if (Number.isInteger(args?.beforeBlockIndex)) {
    if (args.beforeBlockIndex <= 0) return 0;
    const before = existing[args.beforeBlockIndex];
    return before ? before.from : editor.state.doc.content.size;
  }
  if (Number.isInteger(args?.afterBlockIndex)) {
    if (args.afterBlockIndex < 0) return 0;
    const anchor = existing[args.afterBlockIndex];
    return anchor ? anchor.to : editor.state.doc.content.size;
  }
  return null;
}

/**
 * @brief 将给定位置解析为块级插入坐标（支持 'end' | 'start' | afterBlockIndex）。
 */
function resolveInsertPos(doc, { afterBlockIndex, position } = {}) {
  const blocks = [];
  doc.forEach((node, offset) => blocks.push({ from: offset, to: offset + node.nodeSize }));
  if (Number.isInteger(afterBlockIndex) && afterBlockIndex >= 0 && afterBlockIndex < blocks.length) {
    return blocks[afterBlockIndex].to;
  }
  if (position === 'start') return 0;
  /// 若末尾是自动生成的空段落，原地替换它以避免多余空行。
  const last = doc.lastChild;
  if (last && last.type.name === 'paragraph' && last.content.size === 0 && doc.childCount > 1) {
    return { replaceFrom: doc.content.size - last.nodeSize, replaceTo: doc.content.size };
  }
  if (!doc.textContent.trim() && doc.childCount === 1) {
    return { replaceFrom: 0, replaceTo: doc.content.size };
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
 * @brief 判断用户提示词是否明确要求了彩色/特定颜色/主题配色；未要求时强制保持沉稳黑色，彻底杜绝模型习惯性输出默认蓝色。
 */
function hasExplicitColorRequest(userPrompt) {
  const wasmRes = wasmHasExplicitColorRequest(userPrompt);
  if (typeof wasmRes === 'boolean') return wasmRes;
  /// 注意：严禁将「黑」「白」放入彩色白名单，否则用户提到「黑体」「微软雅黑」「黑色标题」「留白」会误放行模型输出的默认蓝色！
  return /(蓝|红|绿|橙|紫|黄|粉|金|青|褐|彩|配色|主题色|色系|标红|标蓝|标绿|颜色|color|blue|red|green|orange|purple|yellow|pink|cyan|accent)/i.test(String(userPrompt || ''));
}

/**
 * @brief 判断十六进制颜色是否为中性灰/黑/白（R/G/B 通道差值 <= 18，或极深黑灰 max <= 45 且差值 <= 24 如 #111827）。
 */
function isNeutralHex(hex) {
  const m = String(hex || '').trim().match(/^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i);
  if (!m) return false;
  const r = parseInt(m[1], 16), g = parseInt(m[2], 16), b = parseInt(m[3], 16);
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  return (max - min <= 18) || (max <= 45 && max - min <= 24);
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
    if (next.type === 'callout' && next.tone && next.tone !== 'note') next.tone = 'note';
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
    PlainTable3: '经典三线表',
    TableGrid: '标准黑色细线表',
    PlainTable1: '极简浅灰网格表',
    'GridTable4-Accent1': '主题蓝网格表',
    'ListTable3-Accent1': '主题列表表',
    'ListTable4-Accent1': '现代列表表',
  };
  return map[styleId] || styleId || '默认表格';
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
    description: '读取当前 Word 文档的整体状态：页面纸张/方向/边距/页眉页脚/页码/水印/主题、文档标题大纲、段落总数、表格与图表数量以及用户当前选区。开始修改已有文档前应优先调用。',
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
            footer: layout.footer || '',
            pageNumber: layout.pageNumber || '',
            watermark: layout.watermark || '',
            paragraphSpacing: layout.paragraphSpacing || 'default',
          },
          outline,
          counts: {
            tables: blocks.filter(b => b.nodeType === 'table').length,
            charts: blocks.filter(b => b.nodeType === 'wordChart').length,
            tocs: blocks.filter(b => b.nodeType === 'tableOfContents').length,
          },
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
      const blocks = listTopLevelBlocks(editor);
      const start = Math.max(0, Number(args?.startIndex) || 0);
      const end = Math.min(blocks.length - 1, Number.isInteger(args?.endIndex) ? args.endIndex : start + 39);
      const slice = blocks.slice(start, Math.max(start, end + 1)).map(b => ({
        index: b.index,
        nodeType: b.nodeType,
        level: b.level,
        text: b.text.slice(0, 600),
        pendingChange: b.pendingChange || undefined,
        shade: b.shade || undefined,
        align: b.align,
        firstLine: b.firstLine,
        lineHeight: b.lineHeight,
        fontFamily: b.fontFamily,
        fontSize: b.fontSize,
        paragraphStyle: b.paragraphStyle,
        tableRows: b.tableRows,
        tableStyle: b.tableStyle,
      }));
      return {
        ok: true,
        summary: `已读取第 ${start}-${Math.max(start, start + slice.length - 1)} 块（共 ${blocks.length} 块）`,
        data: { totalBlocks: blocks.length, blocks: slice },
      };
    },
  },

  {
    name: 'word_set_page_layout',
    label: '设置 Word 页面与版式',
    readOnly: false,
    description: '直接修改 Word 页面设置：纸张尺寸、横纵向、页边距（预设或具体毫米值）、分栏、段间距预设、页眉文字、页脚文字、页码位置（header/footer/none）、水印文字。实时生效于 A4 画布且支持一键拒绝回滚。',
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
        paragraphSpacing: { type: 'string', enum: ['default', 'none', 'compact', 'tight', 'open', 'relaxed', 'double'], description: 'Word 设计选项卡的全局段落间距预设' },
        header: { type: 'string', description: '页眉文本' },
        footer: { type: 'string', description: '页脚文本' },
        pageNumber: { type: 'string', enum: ['none', 'header', 'footer'], description: '页码位置：footer 页脚 / header 页眉 / none 不显示' },
        watermark: { type: 'string', description: '页面水印文本（传空字符串清除水印）' },
        summary: { type: 'string', description: '简短的中文变动摘要，如「设置公文页面与页码」' },
      },
    },
    async execute(args, ctx) {
      const docMeta = ctx.host.getDocument?.();
      if (!docMeta || !ctx.host.setLayout) {
        return { ok: false, error: '当前文档暂不支持页面设置' };
      }
      const beforeLayout = structuredClone(docMeta.layout || {});
      const patch = {};
      const descParts = [];

      if (args?.size && Object.hasOwn(paperSizes, args.size)) {
        patch.size = args.size;
        descParts.push(args.size);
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
      if ([1, 2, 3].includes(Number(args?.columns))) {
        patch.columns = Number(args.columns);
        descParts.push(`${patch.columns}栏`);
      }
      if (args?.paragraphSpacing && Object.hasOwn(paragraphSpacingPresets, args.paragraphSpacing)) {
        patch.paragraphSpacing = args.paragraphSpacing;
      }
      if (typeof args?.header === 'string') {
        patch.header = args.header.slice(0, 120);
        if (patch.header) descParts.push(`页眉「${patch.header.slice(0, 14)}」`);
      }
      if (typeof args?.footer === 'string') {
        patch.footer = args.footer.slice(0, 120);
        if (patch.footer) descParts.push(`页脚「${patch.footer.slice(0, 14)}」`);
      }
      if (typeof args?.pageNumber === 'string') {
        const raw = args.pageNumber.toLowerCase();
        patch.pageNumber = raw.includes('header') || raw.includes('top')
          ? 'header'
          : (raw === 'none' || raw === '')
            ? ''
            : 'footer';
        if (patch.pageNumber) descParts.push(patch.pageNumber === 'footer' ? '页脚页码' : '页眉页码');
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
    label: '插入 Word 文档主标题区块',
    readOnly: false,
    description: '插入原生 Word Title / Subtitle 样式的文档标题头（含主标题、可选副标题、编制单位/日期元信息与分隔线），作为独立变动块展示，拒绝时可一键整块移除。',
    inputSchema: {
      type: 'object',
      required: ['title'],
      properties: {
        title: { type: 'string', description: '文档主标题纯文本' },
        subtitle: { type: 'string', description: '可选副标题' },
        meta: { type: 'string', description: '可选文档元信息行（如「编制部门：产品战略部  |  日期：2026年第四季度」）' },
        align: { type: 'string', enum: ['center', 'left'], description: '对齐方式，默认 center' },
        fontFamily: { type: 'string', description: '主标题字体，如 黑体、小标宋、微软雅黑' },
        fontSize: { type: 'string', description: '主标题字号，如 22pt、24pt' },
        color: { type: 'string', description: '主标题十六进制颜色，默认 #111827（沉稳深黑，请勿默认用蓝色）' },
        divider: { type: 'boolean', description: '是否在标题区下方添加细灰底线，默认 false' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const titleColor = sanitizeWordColor(args?.color, ctx.userPrompt, '#111827');
      const blocks = [{
        type: 'title',
        text: String(args?.title || '').trim(),
        align: args?.align || 'center',
        fontFamily: args?.fontFamily || '黑体',
        fontSize: args?.fontSize || '22pt',
        color: titleColor,
      }];
      if (args?.subtitle) {
        blocks.push({ type: 'subtitle', text: String(args.subtitle).trim(), align: args?.align || 'center' });
      }
      if (args?.meta) {
        blocks.push({
          type: 'paragraph',
          align: args?.align || 'center',
          spaceAfter: 10,
          lineHeight: 1.35,
          runs: [{ text: String(args.meta).trim(), fontSize: '10.5pt', color: '#6b7280' }],
        });
      }
      if (args?.divider === true) {
        const last = blocks.at(-1);
        last.paragraphBorders = {
          bottom: { style: 'single', size: 6, space: 6, color: 'd1d5db' },
        };
        last.spaceAfter = 14;
      }

      const summary = `文档标题 · ${String(args?.title || '').slice(0, 14)}`;
      const res = await streamSingleHunkBlocks(editor, {
        blocks,
        summary,
        signal: ctx.signal,
        speedMs: ctx.speedMs ?? 6,
      });
      return { ok: true, summary, unitId: res.hunkId, data: { hunkId: res.hunkId, added: res.added } };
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
      const tocNode = tocType.create({ settings });
      const posInfo = resolveInsertPos(editor.state.doc, { afterBlockIndex: args?.afterBlockIndex });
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

      const summary = `自动目录（1-${settings.levels} 级）`;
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
              type: { type: 'string', enum: ['heading', 'paragraph', 'bulletList', 'orderedList', 'callout', 'code', 'divider'] },
              level: { type: 'integer', description: 'heading 级别 1-4' },
              text: { type: 'string', description: '纯文本内容（多行代码可用 \\n 换行，严禁包含 ``` 或 ** 等 Markdown 符号）' },
              theme: { type: 'string', enum: ['light', 'dark'], description: 'code 代码块主题：dark 深黑底白字（#1e1e1e 底纹 + 白色等宽字体）/ light 浅灰底深色字' },
              shade: { type: 'string', description: '可选段落底纹十六进制色，如 #1e1e1e 或 #f4f6f8' },
              align: { type: 'string', enum: ['left', 'center', 'right', 'justify'] },
              firstLine: { type: 'number', description: '首行缩进磅值，中文正文常用 24 或 28（约两字符）' },
              lineHeight: { type: 'number', description: '行距倍数，如 1.5' },
              fontFamily: { type: 'string', description: '字体，如 宋体、仿宋、黑体、楷体、微软雅黑' },
              fontSize: { type: 'string', description: '字号，如 12pt、14pt、16pt' },
              color: { type: 'string', description: '十六进制颜色，如 #1f4e79' },
              bold: { type: 'boolean' },
              runs: {
                type: 'array',
                description: '精细行内样式片段（用于段内局部加粗、标色、下划线等）',
                items: {
                  type: 'object',
                  required: ['text'],
                  properties: {
                    text: { type: 'string' },
                    bold: { type: 'boolean' },
                    italic: { type: 'boolean' },
                    underline: { type: 'boolean' },
                    color: { type: 'string' },
                    fontFamily: { type: 'string' },
                    fontSize: { type: 'string' },
                  },
                },
              },
              items: {
                type: 'array',
                description: 'bulletList / orderedList 列表条目',
                items: {
                  type: 'object',
                  properties: {
                    boldPrefix: { type: 'string', description: '条目开头的加粗小标题，如「目标清晰：」' },
                    text: { type: 'string', description: '条目正文' },
                  },
                },
              },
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

      let atPos = null;
      let replacedCount = 0;
      const replaceIndices = [...new Set((args?.replaceBlockIndices || []).filter(Number.isInteger))].sort((a, b) => a - b);
      if (replaceIndices.length) {
        const existing = listTopLevelBlocks(editor);
        const targets = replaceIndices.map(i => existing[i]).filter(Boolean);
        if (targets.length) {
          const deleteMark = editor.schema.marks.aiChange.create({ id: hunkId, kind: 'delete', streaming: false, summary });
          const tr = editor.state.tr.setMeta('skipRevision', true);
          const textlessBlocks = [];
          for (const blk of targets) {
            let blockMarked = 0;
            blk.node.descendants((child, relPos) => {
              if (child.isInline && (child.isText ? child.text.length > 0 : true)) {
                const absFrom = blk.from + 1 + relPos;
                tr.addMark(absFrom, absFrom + child.nodeSize, deleteMark);
                blockMarked++;
              }
            });
            if (blockMarked === 0) {
              textlessBlocks.push({ from: blk.from, to: blk.to, nodeType: blk.nodeType });
            }
          }
          if (tr.docChanged) editor.view.dispatch(tr);
          if (textlessBlocks.length) {
            ctx.stage.stageDeleteBlockUnit({
              id: crypto.randomUUID(),
              blocks: textlessBlocks,
              summary,
              detail: '待替换旧区块',
            });
          }
          atPos = targets.at(-1).to;
          replacedCount = targets.length;
        }
      } else {
        atPos = resolveBlockInsertAnchor(editor, args);
      }

      const res = await streamSingleHunkBlocks(editor, {
        blocks: rawBlocks,
        hunkId,
        summary,
        atPos,
        signal: ctx.signal,
        speedMs: ctx.speedMs ?? 7,
      });
      return {
        ok: true,
        summary,
        unitId: res.hunkId,
        data: {
          hunkId: res.hunkId,
          added: res.added,
          blockCount: rawBlocks.length,
          replacedCount,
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
      required: ['headers', 'rows'],
      properties: {
        caption: { type: 'string', description: '可选：表格上方居中表题，如「表 1：2026 年季度核心经营指标对比」' },
        headers: { type: 'array', items: { type: 'string' }, description: '表头列名数组' },
        rows: {
          type: 'array',
          description: '二维单元格字符串数组',
          items: { type: 'array', items: { type: 'string' } },
        },
        style: {
          type: 'string',
          enum: ['clean_classic', 'three_line', 'plain', 'clean_grid', 'accent_grid', 'modern_list'],
          description: '表格样式预设（默认 clean_classic 素雅浅灰表头细线表；学术推荐 three_line 经典三线表；plain 纯白黑线网格；仅用户明确要求彩色时再用 accent_grid）',
        },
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
        bandedRows: { type: 'boolean', description: '是否启用极淡隔行灰底，默认 false（保持纯白素雅）' },
        firstColumn: { type: 'boolean', description: '是否强调首列，默认 false' },
        afterBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之后' },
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
        columnWidths: args?.columnWidths,
        columnAligns: args?.columnAligns,
        headerAlign: args?.headerAlign,
        verticalAlign: args?.verticalAlign || 'center',
        cellMargins: resolveTablePadding(args?.padding),
        bandedRows: Boolean(args?.bandedRows),
        firstColumn: Boolean(args?.firstColumn),
      });

      const atPos = resolveBlockInsertAnchor(editor, args);

      const summary = String(args?.caption || `Word 表格（${rows.length} 行 × ${headers.length || rows[0]?.length || 1} 列）`).slice(0, 22);
      const res = await streamSingleHunkBlocks(editor, {
        blocks,
        summary,
        atPos,
        signal: ctx.signal,
        speedMs: ctx.speedMs ?? 6,
      });
      return { ok: true, summary, unitId: res.hunkId, data: { hunkId: res.hunkId, rows: rows.length, cols: headers.length } };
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
        showDataLabels: { type: 'boolean', description: '是否显示数据标签，默认 true' },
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
        showLegend: true,
        showGridlines: true,
        showDataLabels: args?.showDataLabels !== false,
      });
      if (!model) {
        return { ok: false, error: '图表数据无效：请确保 categories 与 series.values 均为非空数组且包含数值' };
      }

      const objectId = crypto.randomUUID();
      const chartNode = chartNodeType.create({
        objectId,
        objectName: model.title || '图表',
        alt: model.title || '图表',
        width: 540,
        height: 316,
        chartModel: model,
        chartPreview: model,
      });
      const wrapperPara = editor.schema.nodes.paragraph.create(
        { textAlign: 'center', spaceBefore: 8, spaceAfter: 8 },
        [chartNode]
      );

      const posInfo = resolveInsertPos(editor.state.doc, { afterBlockIndex: args?.afterBlockIndex });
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
        afterBlockIndex: { type: 'integer', description: '可选：插入到指定块索引之后' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const atPos = resolveBlockInsertAnchor(editor, args);
      const summary = `提示框 · ${String(args?.title || args?.text || '').slice(0, 14)}`;
      const res = await streamSingleHunkBlocks(editor, {
        blocks: [{
          type: 'callout',
          title: args?.title || '',
          text: String(args?.text || '').trim(),
          tone: hasExplicitColorRequest(ctx.userPrompt) ? (args?.tone || 'note') : 'note',
        }],
        summary,
        atPos,
        signal: ctx.signal,
        speedMs: ctx.speedMs ?? 6,
      });
      return { ok: true, summary, unitId: res.hunkId, data: { hunkId: res.hunkId, added: res.added } };
    },
  },

  {
    name: 'word_replace_blocks',
    label: '精准词级 Diff 改写段落',
    readOnly: false,
    description: '对文档中已有的指定文本块（按 blockIndex）执行精准绿增红删 Diff 改写，多个连续改写块合并为 1 个审阅块，拒绝时 100% 还原原文。',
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
      const items = [...(args?.replacements || [])]
        .filter(r => r && Number.isInteger(r.blockIndex) && typeof r.newText === 'string')
        .sort((a, b) => b.blockIndex - a.blockIndex);
      if (!items.length) return { ok: false, error: 'replacements 不能为空' };

      const hunkId = crypto.randomUUID();
      const summary = String(args?.summary || '润色改写').slice(0, 22);
      let totalAdded = 0;
      let totalRemoved = 0;
      let changedCount = 0;

      for (const item of items) {
        const blocks = listTopLevelBlocks(editor);
        const target = blocks[item.blockIndex];
        if (!target || !target.isTextblock) continue;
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
        ok: true,
        summary: `${summary}（${changedCount} 段）`,
        unitId: changedCount > 0 ? hunkId : '',
        data: {
          hunkId,
          changedCount,
          added: totalAdded,
          removed: totalRemoved,
          hint: '修改已实时呈现在画布审阅区，无需再调用 word_read_blocks 回读确认。',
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
      const indices = [...new Set((args?.blockIndices || []).filter(Number.isInteger))];
      if (!indices.length) return { ok: false, error: '请指定要删除的 blockIndices' };

      const blocks = listTopLevelBlocks(editor);
      const hunkId = crypto.randomUUID();
      const summary = String(args?.summary || '删除多余内容').slice(0, 22);
      const deleteMark = editor.schema.marks.aiChange.create({ id: hunkId, kind: 'delete', streaming: false, summary });
      const tr = editor.state.tr.setMeta('skipRevision', true);
      let marked = 0;
      const textlessBlocks = [];

      for (const idx of indices) {
        const blk = blocks[idx];
        if (!blk) continue;
        let blockMarked = 0;
        blk.node.descendants((child, relPos) => {
          if (child.isInline && (child.isText ? child.text.length > 0 : true)) {
            const absFrom = blk.from + 1 + relPos;
            tr.addMark(absFrom, absFrom + child.nodeSize, deleteMark);
            blockMarked++;
            marked++;
          }
        });
        /// 若该块为空白表格、空段落、目录、分隔线或无文字对象，直接走 delete_block 块级暂存，确保点击「接受」彻底删除！
        if (blockMarked === 0) {
          textlessBlocks.push({ from: blk.from, to: blk.to, nodeType: blk.nodeType });
        }
      }
      if (tr.docChanged) {
        editor.view.dispatch(tr);
        setActiveAiHunk(editor, hunkId, true);
      }
      let deleteUnitId = '';
      if (textlessBlocks.length) {
        const desc = textlessBlocks.map(b => (b.nodeType === 'table' ? '空白表格' : b.nodeType === 'tableOfContents' ? '自动目录' : '空白区块')).join('、');
        const unit = ctx.stage.stageDeleteBlockUnit({
          id: marked ? crypto.randomUUID() : hunkId,
          blocks: textlessBlocks,
          summary,
          detail: `待删除：${desc}`,
          beforeDesc: desc,
        });
        deleteUnitId = unit?.id || '';
      }
      return {
        ok: true,
        summary,
        unitId: marked ? hunkId : deleteUnitId,
        data: {
          hunkId: marked ? hunkId : deleteUnitId,
          markedSpans: marked,
          stagedEmptyBlocks: textlessBlocks.length,
          hint: '已标记待删除，无需再调用 word_read_blocks 回读确认。',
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
              enum: ['normal', 'title', 'subtitle', 'h1', 'h2', 'h3', 'quote', 'code', 'code_dark'],
              description: '切换原生 Word 样式类型（code 为浅灰底代码框，code_dark 为 #1e1e1e 深黑底白字代码框）',
            },
            align: { type: 'string', enum: ['left', 'center', 'right', 'justify'] },
            firstLine: { type: 'number', description: '首行缩进磅值（如 24 或 28；传 0 取消首行缩进）' },
            indentLeft: { type: 'number', description: '左缩进磅值' },
            lineHeight: { type: 'number', description: '行距倍数，如 1.5' },
            spaceBefore: { type: 'number', description: '段前间距（磅）' },
            spaceAfter: { type: 'number', description: '段后间距（磅）' },
            shade: { type: 'string', description: '段落底纹十六进制色，如 #f6f7f9' },
            borderBottom: {
              type: ['boolean', 'string'],
              description: '段落/标题底部分隔线：传 true 添加素雅灰线，传十六进制色（如 "#1f2937"）设置指定颜色底线，传 false 移除底线',
            },
            borderLeft: {
              type: ['boolean', 'string'],
              description: '提示框左侧竖线边框：传 true 添加沉稳深灰竖线，传十六进制色设置指定颜色左边框，传 false 移除左边框',
            },
            numberStyle: {
              type: 'string',
              enum: ['1', '1-paren', 'a-paren', 'A', 'chinese', 'chinese-paren'],
              description: '可选：原生有序列表（orderedList）编号样式',
            },
            bulletStyle: {
              type: 'string',
              enum: ['disc', 'circle', 'square'],
              description: '可选：原生无序列表（bulletList）符号样式',
            },
            fontFamily: { type: 'string', description: '字体名称，如 仿宋、黑体、宋体、楷体、微软雅黑' },
            fontSize: { type: 'string', description: '字号，如 16pt、12pt、10.5pt' },
            color: { type: 'string', description: '文字十六进制颜色，默认深黑 #111827' },
            bold: { type: 'boolean' },
            italic: { type: 'boolean' },
            underline: { type: 'boolean' },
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
      const isFormattable = b => b && (b.isTextblock || isListBlock(b));

      let targets = [];
      if (Array.isArray(args?.blockIndices) && args.blockIndices.length) {
        targets = args.blockIndices
          .filter(Number.isInteger)
          .map(i => blocks[i])
          .filter(isFormattable);
      } else if (args?.targetFilter === 'all_headings') {
        targets = blocks.filter(b => b.nodeType === 'heading');
      } else if (args?.targetFilter === 'all_lists') {
        targets = blocks.filter(isListBlock);
      } else if (args?.targetFilter === 'all_paragraphs') {
        targets = blocks.filter(b =>
          b.nodeType === 'paragraph'
          && b.paragraphStyle !== 'title'
          && b.paragraphStyle !== 'subtitle'
          && b.align !== 'center'
          && !b.node?.attrs?.shade
          && !b.node?.attrs?.paragraphBorders
          && b.text.trim()
        );
      } else if (args?.targetFilter === 'all_text') {
        targets = blocks.filter(b => isFormattable(b) && b.text.trim());
      }

      if (!targets.length) return { ok: false, error: '未匹配到可排版的文本或列表区块' };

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

      const formatListNode = listNode => {
        const nextListAttrs = { ...listNode.attrs };
        if (listNode.type.name === 'orderedList' && fmt.numberStyle) {
          nextListAttrs.numberStyle = fmt.numberStyle;
        } else if (listNode.type.name === 'bulletList' && fmt.bulletStyle) {
          nextListAttrs.bulletStyle = fmt.bulletStyle;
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
              if (Number.isFinite(Number(fmt.lineHeight)) && Number(fmt.lineHeight) >= 0.8) pAttrs.lineHeight = Number(fmt.lineHeight);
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
        if (isListBlock(blk)) {
          const rebuiltList = formatListNode(blk.node);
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
          } else if (/^h([1-4])$/.test(fmt.styleType) && schema.nodes.heading) {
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

        if (['left', 'center', 'right', 'justify'].includes(fmt.align)) nextAttrs.textAlign = fmt.align;
        if (Number.isFinite(Number(fmt.firstLine))) nextAttrs.firstLine = Number(fmt.firstLine) > 0 ? Number(fmt.firstLine) : null;
        if (Number.isFinite(Number(fmt.indentLeft))) nextAttrs.indentLeft = Number(fmt.indentLeft) > 0 ? Number(fmt.indentLeft) : null;
        if (Number.isFinite(Number(fmt.lineHeight)) && Number(fmt.lineHeight) >= 0.8) nextAttrs.lineHeight = Number(fmt.lineHeight);
        if (Number.isFinite(Number(fmt.spaceBefore))) nextAttrs.spaceBefore = Number(fmt.spaceBefore);
        if (Number.isFinite(Number(fmt.spaceAfter))) nextAttrs.spaceAfter = Number(fmt.spaceAfter);
        if (typeof fmt.shade === 'string') nextAttrs.shade = fmt.shade || null;
        if (fmt.borderBottom !== undefined || fmt.borderLeft !== undefined) {
          const curBorders = nextAttrs.paragraphBorders ? { ...nextAttrs.paragraphBorders } : {};
          if (fmt.borderBottom === false) {
            delete curBorders.bottom;
          } else if (fmt.borderBottom) {
            curBorders.bottom = { style: 'single', size: 6, space: 6, color: resolveBorderHex(fmt.borderBottom, 'd1d5db') };
          }
          if (fmt.borderLeft === false) {
            delete curBorders.left;
          } else if (fmt.borderLeft) {
            curBorders.left = { style: 'single', size: 18, space: 8, color: resolveBorderHex(fmt.borderLeft, '4b5563') };
          }
          nextAttrs.paragraphBorders = Object.keys(curBorders).length ? curBorders : null;
        }

        tr.setNodeMarkup(blk.from, nextType, nextAttrs);

        const innerFrom = blk.from + 1;
        const innerTo = blk.to - 1;
        if (innerTo > innerFrom) {
          if (fmt.bold === false && schema.marks.bold) tr.removeMark(innerFrom, innerTo, schema.marks.bold);
          if (fmt.italic === false && schema.marks.italic) tr.removeMark(innerFrom, innerTo, schema.marks.italic);
          if (fmt.underline === false) {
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
          const hasTextStylePatch = Boolean(fmt.fontFamily || fmt.fontSize || fmt.color || fallbackHeadingBlack);
          const nonTsSpec = { ...fmt };
          delete nonTsSpec.fontFamily;
          delete nonTsSpec.fontSize;
          delete nonTsSpec.color;
          const nonTsMarks = buildRunMarks(schema, nonTsSpec);
          for (const mark of nonTsMarks) tr.addMark(innerFrom, innerTo, mark);

          if (hasTextStylePatch && schema.marks.textStyle) {
            let cursor = innerFrom;
            blk.node.content.forEach(child => {
              const segStart = cursor;
              const segEnd = cursor + child.nodeSize;
              cursor = segEnd;
              if (!child.isText) return;
              const existingTs = child.marks.find(m => m.type.name === 'textStyle')?.attrs || {};
              const merged = { ...existingTs };
              if (fmt.fontFamily) merged.fontFamily = fmt.fontFamily;
              if (fmt.fontSize) merged.fontSize = /^\d+(\.\d+)?$/.test(String(fmt.fontSize)) ? `${fmt.fontSize}pt` : String(fmt.fontSize);
              if (fmt.color && /^#[0-9a-f]{3,8}$/i.test(String(fmt.color))) {
                merged.color = fmt.color;
              } else if (fallbackHeadingBlack && (!merged.color || !isNeutralHex(merged.color))) {
                merged.color = fallbackHeadingBlack;
              }
              tr.addMark(segStart, segEnd, schema.marks.textStyle.create(merged));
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
      const beforeParts = [
        firstBefore.fontFamily || '默认字体',
        firstBefore.fontSize || '默认字号',
        firstBefore.firstLine ? `缩进${firstBefore.firstLine}pt` : '无缩进',
        firstBefore.align || '左对齐',
      ];
      const afterParts = [
        fmt.fontFamily || firstBefore.fontFamily || '默认字体',
        fmt.fontSize || firstBefore.fontSize || '默认字号',
        Number.isFinite(Number(fmt.firstLine)) ? (Number(fmt.firstLine) > 0 ? `缩进${fmt.firstLine}pt` : '无缩进') : (firstBefore.firstLine ? `缩进${firstBefore.firstLine}pt` : '无缩进'),
        fmt.align || firstBefore.align || '左对齐',
      ];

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
          enum: ['clean_classic', 'three_line', 'plain', 'clean_grid', 'accent_grid', 'modern_list'],
          description: '表格样式预设：默认 clean_classic（素雅浅灰表头+细灰网格线）；学术/正式文档推荐 three_line（经典三线表）；plain（极简纯白黑线）；仅用户明确指定彩色时用 accent_grid',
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
        summary: { type: 'string', description: '简短美化摘要，如「优化表格列宽、对齐与素雅细线样式」' },
      },
    },
    async execute(args, ctx) {
      const editor = ctx.host.getEditor();
      const blocks = listTopLevelBlocks(editor);
      const targets = Number.isInteger(args?.blockIndex)
        ? [blocks[args.blockIndex]].filter(b => b?.nodeType === 'table')
        : blocks.filter(b => b.nodeType === 'table');

      if (!targets.length) return { ok: false, error: '文档中未找到可美化的 Word 表格' };

      const schema = editor.schema;
      const vAlign = ['top', 'center', 'bottom'].includes(args?.verticalAlign) ? args.verticalAlign : 'center';
      const cellMargins = resolveTablePadding(args?.padding || 'normal');
      const headerHeight = Number(args?.headerRowHeight) || 36;
      const bodyHeight = Number(args?.rowHeight) || 32;
      const stylePreset = resolveTableStyleId(args?.style || 'clean_classic', ctx.userPrompt);
      const isClassicNeutral = stylePreset === 'clean_classic' || stylePreset === 'TableGrid' || stylePreset === 'PlainTable1';
      const isThreeLine = stylePreset === 'three_line' || stylePreset === 'PlainTable3';
      const resolvedStyleId = isThreeLine ? 'PlainTable3' : isClassicNeutral ? 'TableGrid' : stylePreset;

      const cleanBorder = { style: 'single', size: 4, space: 0, color: 'd1d5db' };
      const threeLineHeavy = { style: 'single', size: 12, space: 0, color: '1f2937' };
      const threeLineLight = { style: 'single', size: 6, space: 0, color: '6b7280' };
      const noBorder = { style: 'nil', size: 0, space: 0, color: 'auto' };
      const wordBorders = isThreeLine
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
          if (rIdx === 0 && (rowIsHeader || tableNode.childCount > 1)) {
            hasHeaderRow = true;
            headers.push(...texts);
          } else {
            rows.push(texts);
          }
        });

        const { colWidths, colAligns, headerAligns } = computeSmartTableLayout(headers, rows, {
          columnWidths: args?.columnWidths,
          columnAligns: args?.columnAligns,
          headerAlign: args?.headerAlign,
        });

        const nextRows = [];
        tableNode.forEach((rowNode, _off, rIdx) => {
          const isHeader = rIdx === 0 && hasHeaderRow;
          const nextCells = [];
          rowNode.forEach((cellNode, _cOff, cIdx) => {
            const targetAlign = isHeader ? (headerAligns[cIdx] || 'center') : (colAligns[cIdx] || 'left');
            const nextChildren = [];
            cellNode.forEach(child => {
              if (child.isTextblock) {
                const nextPAttrs = {
                  ...child.attrs,
                  textAlign: targetAlign,
                  lineHeight: isHeader ? 1.4 : 1.45,
                  spaceBefore: 0,
                  spaceAfter: 0,
                  firstLine: null,
                };
                const inlineNodes = [];
                child.forEach(inline => {
                  if (inline.isText) {
                    const extra = {
                      ...fontSpec,
                      ...(isHeader && (isClassicNeutral || isThreeLine) ? { bold: true, color: '#111827' } : {}),
                      ...(!isHeader && (isClassicNeutral || isThreeLine) ? { color: '#1f2937' } : {}),
                    };
                    const marks = (hasFontPatch || isClassicNeutral || isThreeLine)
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
            const nextCellAttrs = {
              ...cellNode.attrs,
              verticalAlign: vAlign,
              colwidth: colWidths[cIdx] ? [colWidths[cIdx]] : cellNode.attrs?.colwidth,
              backgroundColor: isHeader && isClassicNeutral
                ? '#f4f5f7'
                : (!isHeader && isClassicNeutral && args?.bandedRows === true && rIdx % 2 === 0 ? '#fafbfc' : null),
              wordBorders: isHeader && isThreeLine ? { bottom: threeLineLight } : null,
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
          preferredWidth: { value: 100, unit: 'pct' },
          cellMargins,
          wordBorders,
          wordTableStyleId: resolvedStyleId,
          wordTableLook: nativeTableLook({
            firstRow: hasHeaderRow,
            lastRow: false,
            bandH: isClassicNeutral || isThreeLine ? false : args?.bandedRows !== false,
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
];

/**
 * @brief 导出提供给大模型的标准 MCP Tool Schema 数组（预留外部 MCP 工具合并接口）。
 */
export function getWordToolSchemas(extraTools = []) {
  return [...WORD_MCP_TOOLS, ...extraTools].map(t => ({
    name: t.name,
    description: t.description,
    inputSchema: t.inputSchema,
  }));
}

export function findWordTool(name, extraTools = []) {
  return WORD_MCP_TOOLS.find(t => t.name === name) || extraTools.find(t => t.name === name) || null;
}
