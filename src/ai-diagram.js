/** @file ai-diagram.js
 *  @brief 专业级 Word 流程图（Flowchart）、分层系统框架图（Architecture）与树状拓扑图（Hierarchy）自动排版及「Word 原生可编辑组件 (<wpg:wgp>/<wps:wsp>) + 3× 高清图片 (<pic:pic>)」双模式渲染引擎。
 */

const MAX_PAGE_DIAGRAM_WIDTH = 572;
const FONT_STACK = '"Microsoft YaHei", "DengXian", "Segoe UI", sans-serif';

export const DIAGRAM_THEMES = {
  classic_slate: {
    id: 'classic_slate',
    label: '商务素雅灰蓝',
    canvasBg: '#ffffff',
    frameBg: '#f8fafc',
    frameBorder: '#cbd5e1',
    titleColor: '#0f172a',
    lineColor: '#475569',
    edgeBadgeBg: '#ffffff',
    edgeBadgeBorder: '#cbd5e1',
    edgeBadgeText: '#334155',
    terminator: { fill: '#1e293b', stroke: '#0f172a', title: '#ffffff', sub: '#cbd5e1' },
    process: { fill: '#ffffff', stroke: '#64748b', title: '#0f172a', sub: '#475569' },
    highlight: { fill: '#eff6ff', stroke: '#2563eb', title: '#1e3a8a', sub: '#3b82f6' },
    decision: { fill: '#fffbeb', stroke: '#d97706', title: '#78350f', sub: '#92400e' },
    io: { fill: '#f0fdf4', stroke: '#15803d', title: '#14532d', sub: '#166534' },
    storage: { fill: '#f5f3ff', stroke: '#6d28d9', title: '#4c1d95', sub: '#5b21b6' },
    subroutine: { fill: '#f1f5f9', stroke: '#334155', title: '#0f172a', sub: '#475569' },
    layers: [
      { bg: '#eff6ff', border: '#93c5fd', tabBg: '#1d4ed8', tabText: '#ffffff', cardBg: '#ffffff', cardBorder: '#bfdbfe' },
      { bg: '#f1f5f9', border: '#cbd5e1', tabBg: '#334155', tabText: '#ffffff', cardBg: '#ffffff', cardBorder: '#cbd5e1' },
      { bg: '#f0fdf4', border: '#86efac', tabBg: '#15803d', tabText: '#ffffff', cardBg: '#ffffff', cardBorder: '#bbf7d0' },
      { bg: '#faf5ff', border: '#d8b4fe', tabBg: '#6d28d9', tabText: '#ffffff', cardBg: '#ffffff', cardBorder: '#e9d5ff' },
      { bg: '#fffbeb', border: '#fcd34d', tabBg: '#b45309', tabText: '#ffffff', cardBg: '#ffffff', cardBorder: '#fde68a' },
    ],
    pillar: { bg: '#1e293b', border: '#0f172a', text: '#ffffff', subBg: '#f1f5f9', subBorder: '#94a3b8', subText: '#1e293b' },
  },

  academic_mono: {
    id: 'academic_mono',
    label: '学术公文黑白',
    canvasBg: '#ffffff',
    frameBg: '#ffffff',
    frameBorder: '#111827',
    titleColor: '#000000',
    lineColor: '#111827',
    edgeBadgeBg: '#ffffff',
    edgeBadgeBorder: '#374151',
    edgeBadgeText: '#111827',
    terminator: { fill: '#f3f4f6', stroke: '#111827', title: '#000000', sub: '#374151' },
    process: { fill: '#ffffff', stroke: '#111827', title: '#000000', sub: '#374151' },
    highlight: { fill: '#e5e7eb', stroke: '#111827', title: '#000000', sub: '#1f2937' },
    decision: { fill: '#ffffff', stroke: '#111827', title: '#000000', sub: '#374151' },
    io: { fill: '#ffffff', stroke: '#111827', title: '#000000', sub: '#374151' },
    storage: { fill: '#f9fafb', stroke: '#111827', title: '#000000', sub: '#374151' },
    subroutine: { fill: '#f9fafb', stroke: '#111827', title: '#000000', sub: '#374151' },
    layers: [
      { bg: '#f9fafb', border: '#374151', tabBg: '#111827', tabText: '#ffffff', cardBg: '#ffffff', cardBorder: '#374151' },
      { bg: '#ffffff', border: '#374151', tabBg: '#374151', tabText: '#ffffff', cardBg: '#f9fafb', cardBorder: '#4b5563' },
    ],
    pillar: { bg: '#f3f4f6', border: '#111827', text: '#000000', subBg: '#ffffff', subBorder: '#374151', subText: '#111827' },
  },

  tech_blueprint: {
    id: 'tech_blueprint',
    label: '现代科技蓝图',
    canvasBg: '#ffffff',
    frameBg: '#f8fafc',
    frameBorder: '#94a3b8',
    titleColor: '#0f172a',
    lineColor: '#334155',
    edgeBadgeBg: '#ffffff',
    edgeBadgeBorder: '#94a3b8',
    edgeBadgeText: '#1e293b',
    terminator: { fill: '#1d4ed8', stroke: '#1e40af', title: '#ffffff', sub: '#dbeafe' },
    process: { fill: '#ffffff', stroke: '#3b82f6', title: '#0f172a', sub: '#475569' },
    highlight: { fill: '#dbeafe', stroke: '#1d4ed8', title: '#1e3a8a', sub: '#1d4ed8' },
    decision: { fill: '#fef3c7', stroke: '#d97706', title: '#78350f', sub: '#92400e' },
    io: { fill: '#ccfbf1', stroke: '#0d9488', title: '#134e4a', sub: '#0f766e' },
    storage: { fill: '#ede9fe', stroke: '#7c3aed', title: '#4c1d95', sub: '#6d28d9' },
    subroutine: { fill: '#e0f2fe', stroke: '#0284c7', title: '#0c4a6e', sub: '#0369a1' },
    layers: [
      { bg: '#eff6ff', border: '#60a5fa', tabBg: '#2563eb', tabText: '#ffffff', cardBg: '#ffffff', cardBorder: '#93c5fd' },
      { bg: '#ecfdf5', border: '#34d399', tabBg: '#059669', tabText: '#ffffff', cardBg: '#ffffff', cardBorder: '#6ee7b7' },
      { bg: '#eef2ff', border: '#818cf8', tabBg: '#4f46e5', tabText: '#ffffff', cardBg: '#ffffff', cardBorder: '#a5b4fc' },
      { bg: '#fff7ed', border: '#fb923c', tabBg: '#ea580c', tabText: '#ffffff', cardBg: '#ffffff', cardBorder: '#fdba74' },
      { bg: '#f1f5f9', border: '#94a3b8', tabBg: '#334155', tabText: '#ffffff', cardBg: '#ffffff', cardBorder: '#cbd5e1' },
    ],
    pillar: { bg: '#1e3a8a', border: '#1e40af', text: '#ffffff', subBg: '#eff6ff', subBorder: '#93c5fd', subText: '#1e3a8a' },
  },
};

export function resolveDiagramTheme(themeId) {
  const key = String(themeId || '').toLowerCase().trim();
  if (key === 'mono' || key === 'academic' || key === 'academic_mono' || key === 'black') return DIAGRAM_THEMES.academic_mono;
  if (key === 'tech' || key === 'blueprint' || key === 'tech_blueprint' || key === 'blue') return DIAGRAM_THEMES.tech_blueprint;
  return DIAGRAM_THEMES.classic_slate;
}

/**
 * @brief 估算中英文混排字符串的视觉像素宽度。
 */
function estimateTextWidthPx(str, fontSizePx = 12) {
  let units = 0;
  for (const ch of String(str || '')) {
    const code = ch.codePointAt(0) || 0;
    if (code > 0x2e80) units += 1.08;
    else if (/[A-Z0-9%]/.test(ch)) units += 0.68;
    else if (/\s/.test(ch)) units += 0.35;
    else units += 0.58;
  }
  return units * fontSizePx;
}

/**
 * @brief 按给定最大像素宽度将中英文文本折行为多行。
 */
function wrapTextLines(rawText, maxWidthPx, fontSizePx = 12) {
  const src = String(rawText || '').replace(/\r\n?/g, '\n').trim();
  if (!src) return [];
  const out = [];
  for (const para of src.split('\n')) {
    const trimmed = para.trim();
    if (!trimmed) continue;
    if (estimateTextWidthPx(trimmed, fontSizePx) <= maxWidthPx) {
      out.push(trimmed);
      continue;
    }
    // Tokenize into words or single CJK chars
    const tokens = trimmed.match(/[A-Za-z0-9_./:-]+|\s+|./gu) || [trimmed];
    let cur = '';
    for (const tok of tokens) {
      if (!cur && /^\s+$/.test(tok)) continue;
      const candidate = cur + tok;
      if (cur && estimateTextWidthPx(candidate, fontSizePx) > maxWidthPx) {
        out.push(cur.trimEnd());
        cur = tok.trimStart();
      } else {
        cur = candidate;
      }
    }
    if (cur.trim()) out.push(cur.trim());
  }
  return out;
}

const DIRECT_OOXML_SHAPES = new Map([
  ['rect', { prst: 'rect', role: 'process' }],
  ['roundrect', { prst: 'roundRect', role: 'process' }],
  ['ellipse', { prst: 'ellipse', role: 'terminator' }],
  ['diamond', { prst: 'diamond', role: 'decision' }],
  ['parallelogram', { prst: 'parallelogram', role: 'io' }],
  ['chevron', { prst: 'chevron', role: 'highlight' }],
  ['homeplate', { prst: 'homePlate', role: 'highlight' }],
  ['can', { prst: 'can', role: 'storage' }],
  ['flowchartprocess', { prst: 'flowChartProcess', role: 'process' }],
  ['flowchartalternateprocess', { prst: 'flowChartAlternateProcess', role: 'process' }],
  ['flowchartdecision', { prst: 'flowChartDecision', role: 'decision' }],
  ['flowchartinputoutput', { prst: 'flowChartInputOutput', role: 'io' }],
  ['flowchartpredefinedprocess', { prst: 'flowChartPredefinedProcess', role: 'subroutine' }],
  ['flowchartterminator', { prst: 'flowChartTerminator', role: 'terminator' }],
  ['flowchartmagneticdisk', { prst: 'flowChartMagneticDisk', role: 'storage' }],
  ['rightarrow', { prst: 'rightArrow', role: 'highlight' }],
  ['leftarrow', { prst: 'leftArrow', role: 'highlight' }],
  ['uparrow', { prst: 'upArrow', role: 'highlight' }],
  ['downarrow', { prst: 'downArrow', role: 'highlight' }],
]);

function mapSemanticShape(rawShape, label = '') {
  const s = String(rawShape || '').toLowerCase().trim();
  if (DIRECT_OOXML_SHAPES.has(s)) return DIRECT_OOXML_SHAPES.get(s);
  if (['terminator', 'start', 'end', 'start_end', 'pill', 'oval'].includes(s)) return { prst: 'flowChartTerminator', role: 'terminator' };
  if (['decision', 'condition', 'branch'].includes(s)) return { prst: 'flowChartDecision', role: 'decision' };
  if (['io', 'input', 'output', 'data'].includes(s)) return { prst: 'flowChartInputOutput', role: 'io' };
  if (['storage', 'database', 'db', 'cylinder'].includes(s)) return { prst: 'can', role: 'storage' };
  if (['subroutine', 'predefined', 'module', 'service'].includes(s)) return { prst: 'flowChartPredefinedProcess', role: 'subroutine' };
  if (['highlight', 'primary', 'core'].includes(s)) return { prst: 'roundRect', role: 'highlight' };
  if (['rectangle', 'box', 'frame', 'lane'].includes(s)) return { prst: 'rect', role: 'process' };
  if (['circle'].includes(s)) return { prst: 'ellipse', role: 'process' };
  if (!s) {
    if (/^(开始|结束|启动|完成|终止|Start|End|Done)$/i.test(label.trim())) return { prst: 'flowChartTerminator', role: 'terminator' };
    if (/[?？]$|^(是否|判断|校验通过|满足)/.test(label.trim())) return { prst: 'flowChartDecision', role: 'decision' };
  }
  return { prst: 'roundRect', role: 'process' };
}

/**
 * @brief 将多段折线 [(x0,y0), (x1,y1), ...] 拆解为标准 OOXML <wps:wsp prst="line"> 线段图元。
 */
function pushPolylineSegments(primitives, points, { color, width = 1.35, dashed = false, arrowAtEnd = true, arrowAtStart = false }) {
  const clean = [];
  for (const pt of points) {
    const prev = clean.at(-1);
    if (!prev || Math.hypot(pt.x - prev.x, pt.y - prev.y) > 0.5) clean.push(pt);
  }
  for (let i = 0; i < clean.length - 1; i++) {
    const a = clean[i];
    const b = clean[i + 1];
    const minX = Math.min(a.x, b.x);
    const minY = Math.min(a.y, b.y);
    const w = Math.abs(b.x - a.x);
    const h = Math.abs(b.y - a.y);
    primitives.push({
      kind: 'line',
      x: minX,
      y: minY,
      width: w,
      height: h,
      x1: a.x,
      y1: a.y,
      x2: b.x,
      y2: b.y,
      flipH: b.x < a.x,
      flipV: b.y < a.y,
      stroke: color,
      strokeWidth: width,
      borderStyle: dashed ? 'dashed' : 'solid',
      headEnd: i === 0 && arrowAtStart ? 'triangle' : 'none',
      tailEnd: i === clean.length - 2 && arrowAtEnd ? 'triangle' : 'none',
    });
  }
}

/* ============================================================================
 * 0. 密度预设与自定义尺寸约束解析 (Density & Size Constraints)
 * ============================================================================ */
function clampNum(v, min, max, fallback) {
  const n = Number(v);
  if (!Number.isFinite(n)) return fallback;
  return Math.min(max, Math.max(min, n));
}

export function resolveDensityProfile(spec = {}) {
  const raw = String(spec.density || spec.size || (spec.compact ? 'compact' : 'normal')).toLowerCase().trim();
  let key = 'normal';
  if (['mini', 'tiny', 'xs', 'ultra_compact', 'ultracompact', '极紧凑', '超小'].includes(raw)) key = 'mini';
  else if (['compact', 'small', 'sm', 'tight', '紧凑', '小'].includes(raw)) key = 'compact';
  else if (['spacious', 'large', 'lg', 'relaxed', '宽松', '大'].includes(raw)) key = 'spacious';

  const presets = {
    mini: {
      key: 'mini',
      titleSizePt: 8,
      subSizePt: 6.8,
      badgeSizePt: 7,
      rankGapTB: 12,
      rankGapLR: 14,
      siblingGapTB: 12,
      siblingGapLR: 10,
      padOuter: 2,
      boxPadX: 12,
      boxPadY: 6,
      minBoxW: 52,
      minBoxH: 21,
      maxInnerWTB: 168,
      maxInnerWLR: 108,
      loopMargin: 26,
      archWidth: 430,
      archTabW: 68,
      archInnerPad: 6,
      archCardGap: 5,
      archLayerGap: 6,
      archMinCardH: 24,
      archMinLayerH: 34,
      archPillarW: 32,
      treeHGap: 10,
      treeVGap: 16,
    },
    compact: {
      key: 'compact',
      titleSizePt: 8.5,
      subSizePt: 7.2,
      badgeSizePt: 7.5,
      rankGapTB: 15,
      rankGapLR: 18,
      siblingGapTB: 15,
      siblingGapLR: 12,
      padOuter: 3,
      boxPadX: 15,
      boxPadY: 8,
      minBoxW: 62,
      minBoxH: 24,
      maxInnerWTB: 186,
      maxInnerWLR: 120,
      loopMargin: 30,
      archWidth: 486,
      archTabW: 76,
      archInnerPad: 7,
      archCardGap: 5,
      archLayerGap: 7,
      archMinCardH: 27,
      archMinLayerH: 38,
      archPillarW: 36,
      treeHGap: 12,
      treeVGap: 20,
    },
    normal: {
      key: 'normal',
      titleSizePt: 9,
      subSizePt: 7.5,
      badgeSizePt: 7.8,
      rankGapTB: 20,
      rankGapLR: 24,
      siblingGapTB: 20,
      siblingGapLR: 16,
      padOuter: 4,
      boxPadX: 18,
      boxPadY: 10,
      minBoxW: 72,
      minBoxH: 28,
      maxInnerWTB: 206,
      maxInnerWLR: 132,
      loopMargin: 34,
      archWidth: 544,
      archTabW: 84,
      archInnerPad: 8,
      archCardGap: 6,
      archLayerGap: 8,
      archMinCardH: 31,
      archMinLayerH: 42,
      archPillarW: 38,
      treeHGap: 14,
      treeVGap: 24,
    },
    spacious: {
      key: 'spacious',
      titleSizePt: 10,
      subSizePt: 8.2,
      badgeSizePt: 8.2,
      rankGapTB: 30,
      rankGapLR: 34,
      siblingGapTB: 26,
      siblingGapLR: 20,
      padOuter: 8,
      boxPadX: 24,
      boxPadY: 14,
      minBoxW: 92,
      minBoxH: 34,
      maxInnerWTB: 220,
      maxInnerWLR: 146,
      loopMargin: 40,
      archWidth: MAX_PAGE_DIAGRAM_WIDTH,
      archTabW: 92,
      archInnerPad: 9,
      archCardGap: 7,
      archLayerGap: 11,
      archMinCardH: 36,
      archMinLayerH: 50,
      archPillarW: 42,
      treeHGap: 18,
      treeVGap: 32,
    },
  };

  const base = { ...presets[key] };
  if (spec.fontSize != null && Number.isFinite(Number(spec.fontSize))) {
    base.titleSizePt = clampNum(spec.fontSize, 5, 28, base.titleSizePt);
    base.subSizePt = Math.max(5, Math.round((base.titleSizePt - 1.3) * 10) / 10);
  }
  if (spec.rankGap != null && Number.isFinite(Number(spec.rankGap))) {
    const rg = clampNum(spec.rankGap, 2, 200, base.rankGapTB);
    base.rankGapTB = rg;
    base.rankGapLR = rg;
  }
  const customNodeGap = spec.nodeGap ?? spec.siblingGap;
  if (customNodeGap != null && Number.isFinite(Number(customNodeGap))) {
    const ng = clampNum(customNodeGap, 2, 200, base.siblingGapTB);
    base.siblingGapTB = ng;
    base.siblingGapLR = ng;
  }
  if (spec.padOuter != null && Number.isFinite(Number(spec.padOuter))) {
    base.padOuter = clampNum(spec.padOuter, 0, 80, base.padOuter);
  }
  if (spec.width != null && Number.isFinite(Number(spec.width))) {
    base.archWidth = clampNum(spec.width, 80, MAX_PAGE_DIAGRAM_WIDTH, base.archWidth);
  }
  return base;
}

/* ============================================================================
 * 1. 流程图自动分层、蛇形多列折行与正交布线引擎 (Flowchart DAG + Snake Engine)
 * ============================================================================ */
function measureFlowNode(n, idx, theme, prof, maxInnerW) {
  const id = String(n.id ?? `n${idx + 1}`);
  const label = String(n.label ?? n.title ?? n.text ?? `步骤 ${idx + 1}`).trim();
  const subtitle = String(n.subtitle ?? n.desc ?? '').trim();
  const { prst, role } = mapSemanticShape(n.shapeType || n.shape || n.kind || n.type, label);
  const basePalette = theme[role] || theme.process;
  const palette = {
    fill: n.fill || basePalette.fill,
    stroke: n.borderColor || n.stroke || basePalette.stroke,
    title: n.textColor || n.color || basePalette.title,
    sub: n.subColor || basePalette.sub,
  };

  const nodeTitlePt = Number.isFinite(Number(n.fontSize)) ? clampNum(n.fontSize, 5, 28, prof.titleSizePt) : prof.titleSizePt;
  const nodeSubPt = Number.isFinite(Number(n.subFontSize)) ? clampNum(n.subFontSize, 5, 24, prof.subSizePt) : Math.max(5, nodeTitlePt - 1.4);
  const titlePx = (nodeTitlePt * 96) / 72;
  const subPx = (nodeSubPt * 96) / 72;
  const titleLh = Math.ceil(titlePx * 1.28);
  const subLh = Math.ceil(subPx * 1.26);

  const effectiveWrapW = Number(n.width) > 24 ? Math.max(20, Number(n.width) - 12) : maxInnerW;
  const titleLines = wrapTextLines(label, effectiveWrapW, titlePx);
  const subLines = subtitle ? wrapTextLines(subtitle, effectiveWrapW, subPx) : [];
  const longestTitle = titleLines.length ? Math.max(20, ...titleLines.map(l => estimateTextWidthPx(l, titlePx))) : 20;
  const longestSub = subLines.length ? Math.max(0, ...subLines.map(l => estimateTextWidthPx(l, subPx))) : 0;
  const textW = Math.max(longestTitle, longestSub);
  const textH = titleLines.length * titleLh + (subLines.length ? 2 + subLines.length * subLh : 0);

  let boxW = Math.max(prof.minBoxW, Math.ceil(textW + prof.boxPadX));
  let boxH = Math.max(prof.minBoxH, Math.ceil(textH + prof.boxPadY));
  if (prst === 'flowChartDecision' || prst === 'diamond') {
    boxW = Math.max(prof.minBoxW + 22, Math.ceil((textW + 6) * 2.04));
    boxH = Math.max(prof.minBoxH + 12, Math.ceil((textH + 5) * 2.04));
  } else if (prst === 'flowChartTerminator') {
    boxH = Math.max(prof.minBoxH + 2, Math.ceil(textH + prof.boxPadY + 4));
    boxW = Math.max(prof.minBoxW + 8, Math.ceil(textW + boxH * 0.48 + prof.boxPadX));
  } else if (prst === 'flowChartInputOutput' || prst === 'parallelogram') {
    boxW = Math.max(prof.minBoxW + 14, Math.ceil(textW * 1.44 + prof.boxPadX + 4));
    boxH = Math.max(prof.minBoxH + 3, Math.ceil(textH + prof.boxPadY + 3));
  } else if (prst === 'flowChartPredefinedProcess') {
    boxW = Math.max(prof.minBoxW + 12, Math.ceil(textW * 1.34 + prof.boxPadX));
    boxH = Math.max(prof.minBoxH + 2, Math.ceil(textH + prof.boxPadY));
  } else if (prst === 'can' || prst === 'flowChartMagneticDisk') {
    boxW = Math.max(prof.minBoxW + 8, Math.ceil(textW + prof.boxPadX + 4));
    boxH = Math.max(prof.minBoxH + 10, Math.ceil(textH * 1.3 + prof.boxPadY + 6));
  }
  // 完整尊重 AI 显式指定的节点宽高
  if (Number.isFinite(Number(n.width)) && Number(n.width) > 8) boxW = Math.round(Number(n.width));
  if (Number.isFinite(Number(n.height)) && Number(n.height) > 8) boxH = Math.round(Number(n.height));

  return {
    id,
    idx,
    label,
    subtitle,
    titleLines,
    subLines,
    prst,
    role,
    palette,
    width: boxW,
    height: boxH,
    titleSizePt: nodeTitlePt,
    subSizePt: nodeSubPt,
    bold: n.bold !== undefined ? Boolean(n.bold) : true,
    align: n.align || 'center',
    borderWidth: Number.isFinite(Number(n.borderWidth)) ? Number(n.borderWidth) : 1.2,
    borderStyle: n.borderStyle || 'solid',
    customPadding: n.padding || null,
    rank: 0,
    order: idx,
    x: Number.isFinite(Number(n.x)) ? Number(n.x) : 0,
    y: Number.isFinite(Number(n.y)) ? Number(n.y) : 0,
  };
}

/**
 * @brief 检测是否为单路径顺序流程链（无分支分叉/汇聚、无回退环），并返回按拓扑顺序排列的节点 ID 序列。
 */
function extractLinearChainOrder(rawNodes, rawEdges) {
  if (!rawNodes.length) return null;
  const ids = rawNodes.map((n, idx) => String(n.id ?? `n${idx + 1}`));
  const idSet = new Set(ids);
  if (!rawEdges.length) return ids;

  const outMap = new Map(ids.map(id => [id, []]));
  const inCount = new Map(ids.map(id => [id, 0]));
  const edgeCount = [];
  for (const e of rawEdges) {
    const from = String(e.from ?? e.source ?? '');
    const to = String(e.to ?? e.target ?? '');
    if (!idSet.has(from) || !idSet.has(to) || from === to) continue;
    outMap.get(from).push(to);
    inCount.set(to, (inCount.get(to) || 0) + 1);
    edgeCount.push([from, to]);
  }
  if (edgeCount.length !== ids.length - 1) return null;
  for (const id of ids) {
    if ((outMap.get(id)?.length || 0) > 1 || (inCount.get(id) || 0) > 1) return null;
  }
  const starts = ids.filter(id => (inCount.get(id) || 0) === 0);
  if (starts.length !== 1) return null;

  const ordered = [];
  let cur = starts[0];
  const seen = new Set();
  while (cur && !seen.has(cur)) {
    seen.add(cur);
    ordered.push(cur);
    const nexts = outMap.get(cur) || [];
    cur = nexts[0] || null;
  }
  return ordered.length === ids.length ? ordered : null;
}

/**
 * @brief S 型蛇形多列紧凑排版（第 1 行左→右，右端垂直向下转入第 2 行右→左，以此类推），将长链条高度压缩 70%~85%。
 */
function layoutSnakeFlowchart(orderedNodes, edgeLabelMap, cols, prof, theme, spec) {
  const colGap = prof.rankGapLR;
  const rowGap = prof.rankGapTB;
  const pad = prof.padOuter;
  const colCount = Math.max(2, Math.min(cols, orderedNodes.length));
  const rowCount = Math.ceil(orderedNodes.length / colCount);

  const grid = Array.from({ length: rowCount }, () => Array(colCount).fill(null));
  orderedNodes.forEach((node, seqIdx) => {
    const r = Math.floor(seqIdx / colCount);
    const offsetInRow = seqIdx % colCount;
    const c = r % 2 === 0 ? offsetInRow : (colCount - 1 - offsetInRow);
    node.snakeRow = r;
    node.snakeCol = c;
    grid[r][c] = node;
  });

  const colWidths = Array.from({ length: colCount }, (_, c) => {
    let w = prof.minBoxW;
    for (let r = 0; r < rowCount; r++) {
      if (grid[r][c]) w = Math.max(w, grid[r][c].width);
    }
    return w;
  });
  const rowHeights = Array.from({ length: rowCount }, (_, r) => {
    let h = prof.minBoxH;
    for (let c = 0; c < colCount; c++) {
      if (grid[r][c]) h = Math.max(h, grid[r][c].height);
    }
    return h;
  });

  const colLefts = [];
  let accX = pad;
  for (let c = 0; c < colCount; c++) {
    colLefts.push(accX);
    accX += colWidths[c] + (c < colCount - 1 ? colGap : 0);
  }
  const totalW = accX + pad;

  const rowTops = [];
  let accY = pad;
  for (let r = 0; r < rowCount; r++) {
    rowTops.push(accY);
    accY += rowHeights[r] + (r < rowCount - 1 ? rowGap : 0);
  }
  const totalH = accY + pad;

  for (const n of orderedNodes) {
    const cw = colWidths[n.snakeCol];
    const rh = rowHeights[n.snakeRow];
    n.x = colLefts[n.snakeCol] + (cw - n.width) / 2;
    n.y = rowTops[n.snakeRow] + (rh - n.height) / 2;
  }

  const primitives = [];
  const edgeBadges = [];

  for (let i = 0; i < orderedNodes.length - 1; i++) {
    const u = orderedNodes[i];
    const v = orderedNodes[i + 1];
    const uCx = u.x + u.width / 2;
    const uCy = u.y + u.height / 2;
    const vCx = v.x + v.width / 2;
    const vCy = v.y + v.height / 2;
    let pts;
    if (u.snakeRow === v.snakeRow) {
      const goRight = v.snakeCol > u.snakeCol;
      pts = [
        { x: goRight ? u.x + u.width : u.x, y: uCy },
        { x: goRight ? v.x : v.x + v.width, y: vCy },
      ];
    } else {
      // S 型换行处两节点处于同一列中心，垂直向下直连
      pts = [
        { x: uCx, y: u.y + u.height },
        { x: vCx, y: v.y },
      ];
    }
    pushPolylineSegments(primitives, pts, {
      color: theme.lineColor,
      width: 1.25,
      dashed: false,
      arrowAtEnd: true,
    });

    const lbl = edgeLabelMap.get(`${u.id}->${v.id}`) || '';
    if (lbl) {
      const mx = (pts[0].x + pts[1].x) / 2;
      const my = (pts[0].y + pts[1].y) / 2;
      const bw = Math.max(28, Math.ceil(estimateTextWidthPx(lbl, 10) + 12));
      const bh = 18;
      edgeBadges.push({
        kind: 'shape',
        shapeType: 'roundRect',
        x: mx - bw / 2,
        y: my - bh / 2,
        width: bw,
        height: bh,
        fill: theme.edgeBadgeBg,
        stroke: theme.edgeBadgeBorder,
        strokeWidth: 0.9,
        padding: { top: 1, right: 2, bottom: 1, left: 2 },
        titleLines: [lbl],
        subLines: [],
        titleColor: theme.edgeBadgeText,
        titleSizePt: prof.badgeSizePt,
        bold: true,
      });
    }
  }

  for (const n of orderedNodes) {
    const padRatio = n.customPadding || (n.prst === 'can'
      ? { top: 6, right: 3, bottom: 2, left: 3 }
      : n.prst === 'flowChartDecision' || n.prst === 'diamond'
        ? { top: 1, right: 2, bottom: 1, left: 2 }
        : { top: 2, right: 3, bottom: 2, left: 3 });
    primitives.push({
      kind: 'shape',
      shapeType: n.prst,
      x: n.x,
      y: n.y,
      width: n.width,
      height: n.height,
      fill: n.palette.fill,
      stroke: n.palette.stroke,
      strokeWidth: n.borderWidth,
      borderStyle: n.borderStyle,
      padding: padRatio,
      titleLines: n.titleLines,
      subLines: n.subLines,
      titleColor: n.palette.title,
      subColor: n.palette.sub,
      titleSizePt: n.titleSizePt,
      subSizePt: n.subSizePt,
      bold: n.bold,
      align: n.align,
      shadow: true,
    });
  }

  primitives.push(...edgeBadges);
  return applySceneScaleAndBounds({ width: totalW, height: totalH, primitives, theme }, spec);
}

function layoutFlowchart(spec, theme, prof) {
  const rawDir = String(spec.direction || 'AUTO').toUpperCase().trim();
  const rawNodes = Array.isArray(spec.nodes) && spec.nodes.length ? spec.nodes : [];
  const rawEdges = Array.isArray(spec.edges) ? spec.edges : [];
  const requestedCols = Number(spec.columns) >= 2 ? Math.min(8, Math.round(Number(spec.columns))) : 0;

  // 严格尊重 AI 显式指定的 direction（如 TB 或 LR），仅在 SNAKE / 显式 columns>=2 / AUTO 模式下启用蛇形折行
  const linearOrder = extractLinearChainOrder(rawNodes, rawEdges);
  const useSnake = Boolean(linearOrder) && (
    ['SNAKE', 'GRID', 'WRAP', 'MULTI'].includes(rawDir)
    || requestedCols >= 2
    || (rawDir === 'AUTO' && rawNodes.length >= 5)
  );

  if (useSnake && linearOrder) {
    const autoCols = requestedCols >= 2
      ? requestedCols
      : (rawNodes.length <= 6 ? 3 : 4);
    const maxBudgetW = Math.min(MAX_PAGE_DIAGRAM_WIDTH, Number(spec.maxWidth) > 120 ? Number(spec.maxWidth) : MAX_PAGE_DIAGRAM_WIDTH);
    const snakeInnerW = Math.max(76, Math.floor((maxBudgetW - prof.padOuter * 2 - (autoCols - 1) * prof.rankGapLR) / autoCols) - prof.boxPadX - 4);
    const measuredById = new Map();
    rawNodes.forEach((n, idx) => {
      const m = measureFlowNode(n, idx, theme, prof, snakeInnerW);
      measuredById.set(m.id, m);
    });
    const orderedNodes = linearOrder.map(id => measuredById.get(id)).filter(Boolean);
    const edgeLabelMap = new Map();
    for (const e of rawEdges) {
      const f = String(e.from ?? e.source ?? '');
      const t = String(e.to ?? e.target ?? '');
      const lbl = String(e.label || e.text || '').trim();
      if (f && t && lbl) edgeLabelMap.set(`${f}->${t}`, lbl);
    }
    return layoutSnakeFlowchart(orderedNodes, edgeLabelMap, autoCols, prof, theme, spec);
  }

  const direction = rawDir === 'LR' ? 'LR' : 'TB';
  const maxInnerW = direction === 'LR' ? prof.maxInnerWLR : prof.maxInnerWTB;
  const nodes = rawNodes.map((n, idx) => measureFlowNode(n, idx, theme, prof, maxInnerW));

  const nodeMap = new Map(nodes.map(n => [n.id, n]));
  const edges = [];
  if (rawEdges.length) {
    for (const e of rawEdges) {
      const from = String(e.from ?? e.source ?? '');
      const to = String(e.to ?? e.target ?? '');
      if (nodeMap.has(from) && nodeMap.has(to) && from !== to) {
        edges.push({
          from,
          to,
          label: String(e.label || e.text || '').trim(),
          color: e.color || e.stroke || '',
          strokeWidth: Number.isFinite(Number(e.strokeWidth)) ? Number(e.strokeWidth) : null,
          dashed: e.dashed === true || e.borderStyle === 'dashed' || e.style === 'dashed',
          bidirectional: Boolean(e.bidirectional),
          arrowAtEnd: e.arrowAtEnd !== false,
          arrowAtStart: Boolean(e.arrowAtStart || e.bidirectional),
          isBack: false,
        });
      }
    }
  } else {
    for (let i = 0; i < nodes.length - 1; i++) {
      edges.push({ from: nodes[i].id, to: nodes[i + 1].id, label: '', isBack: false });
    }
  }

  // Cycle-breaking DFS to identify back-edges (loops/retries)
  const adj = new Map(nodes.map(n => [n.id, []]));
  for (const e of edges) adj.get(e.from).push(e);
  const state = new Map(); // 0=unvisited, 1=active, 2=done
  const dfs = u => {
    state.set(u, 1);
    for (const e of adj.get(u) || []) {
      const st = state.get(e.to) || 0;
      if (st === 1) e.isBack = true;
      else if (st === 0) dfs(e.to);
    }
    state.set(u, 2);
  };
  for (const n of nodes) if (!state.get(n.id)) dfs(n.id);

  // Longest-path rank assignment on DAG (non-back edges)
  const inDeg = new Map(nodes.map(n => [n.id, 0]));
  for (const e of edges) if (!e.isBack) inDeg.set(e.to, (inDeg.get(e.to) || 0) + 1);
  const queue = nodes.filter(n => (inDeg.get(n.id) || 0) === 0).map(n => n.id);
  const visited = new Set(queue);
  while (queue.length) {
    const u = queue.shift();
    const uNode = nodeMap.get(u);
    for (const e of adj.get(u) || []) {
      if (e.isBack) continue;
      const vNode = nodeMap.get(e.to);
      vNode.rank = Math.max(vNode.rank, uNode.rank + 1);
      inDeg.set(e.to, inDeg.get(e.to) - 1);
      if (inDeg.get(e.to) <= 0 && !visited.has(e.to)) {
        visited.add(e.to);
        queue.push(e.to);
      }
    }
  }

  const maxRank = Math.max(0, ...nodes.map(n => n.rank));
  const layers = Array.from({ length: maxRank + 1 }, () => []);
  for (const n of nodes) layers[n.rank].push(n);

  // Barycenter ordering to reduce edge crossings
  for (let pass = 0; pass < 3; pass++) {
    for (let r = 1; r <= maxRank; r++) {
      for (const n of layers[r]) {
        const preds = edges.filter(e => !e.isBack && e.to === n.id).map(e => nodeMap.get(e.from).order);
        if (preds.length) n.bary = preds.reduce((a, b) => a + b, 0) / preds.length;
        else n.bary = n.order;
      }
      layers[r].sort((a, b) => a.bary - b.bary || a.idx - b.idx);
      layers[r].forEach((n, i) => { n.order = i; });
    }
  }

  const hasBackEdges = edges.some(e => e.isBack);
  const padOuter = prof.padOuter;
  const rankGap = direction === 'TB' ? prof.rankGapTB : prof.rankGapLR;
  const siblingGap = direction === 'TB' ? prof.siblingGapTB : prof.siblingGapLR;
  const loopMargin = hasBackEdges ? prof.loopMargin : 0;

  let totalW = 0;
  let totalH = 0;

  if (direction === 'TB') {
    const layerWidths = layers.map(list => list.reduce((s, n) => s + n.width, 0) + Math.max(0, list.length - 1) * siblingGap);
    const contentW = Math.max(prof.minBoxW, ...layerWidths);
    totalW = contentW + padOuter * 2 + loopMargin * 2;
    let curY = padOuter;
    for (const list of layers) {
      const rowH = Math.max(prof.minBoxH, ...list.map(n => n.height));
      const rowW = list.reduce((s, n) => s + n.width, 0) + Math.max(0, list.length - 1) * siblingGap;
      let curX = padOuter + loopMargin + (contentW - rowW) / 2;
      for (const n of list) {
        n.x = curX;
        n.y = curY + (rowH - n.height) / 2;
        curX += n.width + siblingGap;
      }
      curY += rowH + rankGap;
    }
    totalH = Math.max(prof.minBoxH + padOuter * 2, curY - rankGap + padOuter);
  } else {
    const layerHeights = layers.map(list => list.reduce((s, n) => s + n.height, 0) + Math.max(0, list.length - 1) * siblingGap);
    const contentH = Math.max(prof.minBoxH, ...layerHeights);
    totalH = contentH + padOuter * 2 + loopMargin;
    let curX = padOuter;
    for (const list of layers) {
      const colW = Math.max(prof.minBoxW, ...list.map(n => n.width));
      const colH = list.reduce((s, n) => s + n.height, 0) + Math.max(0, list.length - 1) * siblingGap;
      let curY = padOuter + (contentH - colH) / 2;
      for (const n of list) {
        n.x = curX + (colW - n.width) / 2;
        n.y = curY;
        curY += n.height + siblingGap;
      }
      curX += colW + rankGap;
    }
    totalW = Math.max(prof.minBoxW + padOuter * 2, curX - rankGap + padOuter);
  }

  const primitives = [];

  // Pre-count outgoing forward edges per node for clean port spreading
  const outForwardByNode = new Map();
  for (const e of edges) {
    if (e.isBack) continue;
    if (!outForwardByNode.has(e.from)) outForwardByNode.set(e.from, []);
    outForwardByNode.get(e.from).push(e);
  }

  let backIdx = 0;
  const edgeBadges = [];

  for (const e of edges) {
    const u = nodeMap.get(e.from);
    const v = nodeMap.get(e.to);
    const uCx = u.x + u.width / 2;
    const uCy = u.y + u.height / 2;
    const vCx = v.x + v.width / 2;
    const vCy = v.y + v.height / 2;
    let pts;

    if (e.isBack) {
      const channelStep = (backIdx++) * 14;
      if (direction === 'TB') {
        const uRow = layers[u.rank] || [u];
        const useLeftSide = uRow.length > 1 ? u.order <= (uRow.length - 1) / 2 : uCx < totalW / 2;
        if (useLeftSide) {
          const leftTrack = Math.max(10, padOuter + loopMargin - 22 - channelStep);
          pts = [
            { x: u.x, y: uCy },
            { x: leftTrack, y: uCy },
            { x: leftTrack, y: vCy },
            { x: v.x, y: vCy },
          ];
        } else {
          const rightTrack = Math.min(totalW - 10, totalW - padOuter - loopMargin + 22 + channelStep);
          pts = [
            { x: u.x + u.width, y: uCy },
            { x: rightTrack, y: uCy },
            { x: rightTrack, y: vCy },
            { x: v.x + v.width, y: vCy },
          ];
        }
      } else {
        const bottomTrack = totalH - padOuter - loopMargin + 18 + channelStep;
        pts = [
          { x: uCx, y: u.y + u.height },
          { x: uCx, y: bottomTrack },
          { x: vCx, y: bottomTrack },
          { x: vCx, y: v.y + v.height },
        ];
      }
    } else if (direction === 'TB') {
      const outs = outForwardByNode.get(u.id) || [e];
      if (u.prst === 'flowChartDecision' && outs.length >= 2 && Math.abs(vCx - uCx) > 28) {
        // Exit from left or right vertex of decision diamond!
        const goRight = vCx > uCx;
        const startPt = { x: goRight ? u.x + u.width : u.x, y: uCy };
        if (v.rank > u.rank) {
          pts = [startPt, { x: vCx, y: uCy }, { x: vCx, y: v.y }];
        } else {
          pts = [startPt, { x: goRight ? v.x : v.x + v.width, y: vCy }];
        }
      } else if (u.rank === v.rank) {
        const goRight = vCx >= uCx;
        pts = [
          { x: goRight ? u.x + u.width : u.x, y: uCy },
          { x: goRight ? v.x : v.x + v.width, y: vCy },
        ];
      } else {
        const startPt = { x: uCx, y: u.y + u.height };
        const endPt = { x: vCx, y: v.y };
        if (Math.abs(uCx - vCx) < 2) {
          pts = [startPt, endPt];
        } else {
          const midY = (startPt.y + endPt.y) / 2;
          pts = [startPt, { x: startPt.x, y: midY }, { x: endPt.x, y: midY }, endPt];
        }
      }
    } else {
      const outs = outForwardByNode.get(u.id) || [e];
      if (u.prst === 'flowChartDecision' && outs.length >= 2 && Math.abs(vCy - uCy) > 24) {
        const goDown = vCy > uCy;
        const startPt = { x: uCx, y: goDown ? u.y + u.height : u.y };
        if (v.rank > u.rank) {
          pts = [startPt, { x: uCx, y: vCy }, { x: v.x, y: vCy }];
        } else {
          pts = [startPt, { x: vCx, y: goDown ? v.y : v.y + v.height }];
        }
      } else if (u.rank === v.rank) {
        const goDown = vCy >= uCy;
        pts = [
          { x: uCx, y: goDown ? u.y + u.height : u.y },
          { x: vCx, y: goDown ? v.y : v.y + v.height },
        ];
      } else {
        const startPt = { x: u.x + u.width, y: uCy };
        const endPt = { x: v.x, y: vCy };
        if (Math.abs(uCy - vCy) < 2) {
          pts = [startPt, endPt];
        } else {
          const midX = (startPt.x + endPt.x) / 2;
          pts = [startPt, { x: midX, y: startPt.y }, { x: midX, y: endPt.y }, endPt];
        }
      }
    }

    pushPolylineSegments(primitives, pts, {
      color: e.color || theme.lineColor,
      width: e.strokeWidth || 1.3,
      dashed: Boolean(e.dashed || e.isBack),
      arrowAtEnd: e.arrowAtEnd !== false,
      arrowAtStart: Boolean(e.arrowAtStart),
    });

    if (e.label) {
      let anchorX = (pts[0].x + pts[1].x) / 2;
      let anchorY = (pts[0].y + pts[1].y) / 2;
      if (pts.length >= 3) {
        let bestIdx = 0;
        let bestLen = 0;
        for (let si = 0; si < pts.length - 1; si++) {
          const segLen = Math.hypot(pts[si + 1].x - pts[si].x, pts[si + 1].y - pts[si].y);
          if (segLen > bestLen) {
            bestLen = segLen;
            bestIdx = si;
          }
        }
        anchorX = (pts[bestIdx].x + pts[bestIdx + 1].x) / 2;
        anchorY = (pts[bestIdx].y + pts[bestIdx + 1].y) / 2;
      }
      const bw = Math.max(28, Math.ceil(estimateTextWidthPx(e.label, 10) + 14));
      const bh = 18;
      edgeBadges.push({
        kind: 'shape',
        shapeType: 'roundRect',
        x: anchorX - bw / 2,
        y: anchorY - bh / 2,
        width: bw,
        height: bh,
        fill: theme.edgeBadgeBg,
        stroke: theme.edgeBadgeBorder,
        strokeWidth: 0.95,
        padding: { top: 1, right: 2, bottom: 1, left: 2 },
        titleLines: [e.label],
        subLines: [],
        titleColor: theme.edgeBadgeText,
        titleSizePt: prof.badgeSizePt,
        bold: true,
      });
    }
  }

  for (const n of nodes) {
    const padRatio = n.customPadding || (n.prst === 'can'
      ? { top: 6, right: 3, bottom: 2, left: 3 }
      : n.prst === 'flowChartDecision' || n.prst === 'diamond'
        ? { top: 1, right: 2, bottom: 1, left: 2 }
        : { top: 2, right: 3, bottom: 2, left: 3 });
    primitives.push({
      kind: 'shape',
      shapeType: n.prst,
      x: n.x,
      y: n.y,
      width: n.width,
      height: n.height,
      fill: n.palette.fill,
      stroke: n.palette.stroke,
      strokeWidth: n.borderWidth,
      borderStyle: n.borderStyle,
      padding: padRatio,
      titleLines: n.titleLines,
      subLines: n.subLines,
      titleColor: n.palette.title,
      subColor: n.palette.sub,
      titleSizePt: n.titleSizePt,
      subSizePt: n.subSizePt,
      bold: n.bold,
      align: n.align,
      shadow: true,
    });
  }

  primitives.push(...edgeBadges);

  return applySceneScaleAndBounds({ width: totalW, height: totalH, primitives, theme }, spec);
}

/* ============================================================================
 * 2. 企业级分层系统架构图 / 框架图排版引擎 (Layered Architecture / Framework)
 * ============================================================================ */
function layoutArchitecture(spec, theme, prof) {
  const rawLayers = Array.isArray(spec.layers) && spec.layers.length ? spec.layers : [];
  const leftPillars = (Array.isArray(spec.leftPillars) ? spec.leftPillars : (spec.leftPillar ? [spec.leftPillar] : [])).filter(Boolean);
  const rightPillars = (Array.isArray(spec.rightPillars) ? spec.rightPillars : (spec.rightPillar ? [spec.rightPillar] : [])).filter(Boolean);
  const flowDir = String(spec.flowDirection || 'none').toLowerCase();
  const headerTitle = String(spec.headerTitle || '').trim();

  const totalW = prof.archWidth;
  const outerPad = prof.padOuter + 2;
  const pillarW = prof.archPillarW;
  const pillarGap = 6;
  const leftReserved = leftPillars.length ? leftPillars.length * (pillarW + pillarGap) : 0;
  const rightReserved = rightPillars.length ? rightPillars.length * (pillarW + pillarGap) : 0;
  const centerX = outerPad + leftReserved;
  const centerW = Math.max(180, totalW - outerPad * 2 - leftReserved - rightReserved);

  const primitives = [];
  let curY = outerPad;

  if (headerTitle) {
    const headerH = Math.max(26, prof.archMinCardH + 2);
    primitives.push({
      kind: 'shape',
      shapeType: 'roundRect',
      x: outerPad,
      y: curY,
      width: totalW - outerPad * 2,
      height: headerH,
      fill: theme.pillar.bg,
      stroke: theme.pillar.border,
      strokeWidth: 1.15,
      padding: { top: 2, right: 4, bottom: 2, left: 4 },
      titleLines: [headerTitle],
      subLines: [],
      titleColor: theme.pillar.text,
      titleSizePt: Math.min(11, prof.titleSizePt + 0.8),
      bold: true,
    });
    curY += headerH + prof.archLayerGap;
  }

  const layersTopY = curY;
  const layerTabW = prof.archTabW;
  const layerInnerPad = prof.archInnerPad;
  const cardGap = prof.archCardGap;
  const layerGap = flowDir !== 'none' ? Math.max(14, prof.archLayerGap + 8) : prof.archLayerGap;
  const cardTitlePt = Math.max(7, prof.titleSizePt - 0.5);
  const cardSubPt = Math.max(6.5, prof.subSizePt - 0.3);
  const cardTitlePx = (cardTitlePt * 96) / 72;
  const cardSubPx = (cardSubPt * 96) / 72;

  rawLayers.forEach((layer, lIdx) => {
    const tone = theme.layers[lIdx % theme.layers.length];
    const layerTitle = String(layer.title || layer.name || `第 ${lIdx + 1} 层`).trim();
    const rawItems = Array.isArray(layer.items) && layer.items.length
      ? layer.items
      : (Array.isArray(layer.modules) ? layer.modules : [{ title: layerTitle }]);
    const items = rawItems.map(it => (typeof it === 'string' ? { title: it } : (it || { title: '' }))).filter(it => it.title || it.label || it.name);

    const maxCols = Math.min(Number(layer.columns) || 4, Math.max(1, items.length <= 4 ? items.length : Math.ceil(items.length / 2)));
    const gridAreaX = centerX + layerTabW + layerInnerPad;
    const gridAreaW = centerW - layerTabW - layerInnerPad * 2;

    const rows = [];
    for (let i = 0; i < items.length; i += maxCols) rows.push(items.slice(i, i + maxCols));

    const measuredRows = rows.map(rowItems => {
      const cols = rowItems.length;
      const cardW = (gridAreaW - (cols - 1) * cardGap) / cols;
      const cards = rowItems.map(it => {
        const tText = String(it.title || it.label || it.name || '').trim();
        const subItems = Array.isArray(it.items) ? it.items.map(s => String(s).trim()).filter(Boolean) : [];
        const descText = subItems.length ? subItems.join(' · ') : String(it.desc || it.subtitle || '').trim();
        const tLines = wrapTextLines(tText, Math.max(38, cardW - 8), cardTitlePx);
        const dLines = descText ? wrapTextLines(descText, Math.max(38, cardW - 8), cardSubPx) : [];
        const h = Math.max(
          prof.archMinCardH,
          Math.ceil(tLines.length * (cardTitlePx * 1.28) + (dLines.length ? 2 + dLines.length * (cardSubPx * 1.25) : 0) + 8),
        );
        return { tLines, dLines, height: h, highlight: Boolean(it.highlight) };
      });
      const rowH = Math.max(prof.archMinCardH, ...cards.map(c => c.height));
      return { cardW, rowH, cards };
    });

    const cardsTotalH = measuredRows.reduce((s, r) => s + r.rowH, 0) + Math.max(0, measuredRows.length - 1) * cardGap;
    const tabPx = (prof.titleSizePt * 96) / 72;
    const tabTitleLines = wrapTextLines(layerTitle, layerTabW - 10, tabPx);
    const layerH = Math.max(prof.archMinLayerH, cardsTotalH + layerInnerPad * 2, Math.ceil(tabTitleLines.length * (tabPx * 1.28) + 12));

    // Layer outer container band
    primitives.push({
      kind: 'shape',
      shapeType: 'roundRect',
      x: centerX,
      y: curY,
      width: centerW,
      height: layerH,
      fill: tone.bg,
      stroke: tone.border,
      strokeWidth: 1.1,
      noText: true,
      titleLines: [],
      subLines: [],
    });

    // Layer left header tab
    primitives.push({
      kind: 'shape',
      shapeType: 'roundRect',
      x: centerX + 5,
      y: curY + 5,
      width: layerTabW - 5,
      height: layerH - 10,
      fill: tone.tabBg,
      stroke: tone.tabBg,
      strokeWidth: 1,
      padding: { top: 2, right: 2, bottom: 2, left: 2 },
      titleLines: tabTitleLines,
      subLines: layer.subtitle ? wrapTextLines(layer.subtitle, layerTabW - 10, cardSubPx) : [],
      titleColor: tone.tabText,
      subColor: tone.tabText,
      titleSizePt: prof.titleSizePt,
      subSizePt: cardSubPt,
      bold: true,
    });

    // Module cards inside layer
    let rowY = curY + (layerH - cardsTotalH) / 2;
    for (const mRow of measuredRows) {
      let cardX = gridAreaX;
      for (const c of mRow.cards) {
        const hl = c.highlight ? theme.highlight : null;
        primitives.push({
          kind: 'shape',
          shapeType: 'roundRect',
          x: cardX,
          y: rowY,
          width: mRow.cardW,
          height: mRow.rowH,
          fill: hl ? hl.fill : tone.cardBg,
          stroke: hl ? hl.stroke : tone.cardBorder,
          strokeWidth: 1.05,
          padding: { top: 2, right: 3, bottom: 2, left: 3 },
          titleLines: c.tLines,
          subLines: c.dLines,
          titleColor: hl ? hl.title : theme.process.title,
          subColor: hl ? hl.sub : theme.process.sub,
          titleSizePt: cardTitlePt,
          subSizePt: cardSubPt,
          bold: true,
          shadow: true,
        });
        cardX += mRow.cardW + cardGap;
      }
      rowY += mRow.rowH + cardGap;
    }

    // Optional inter-layer vertical connectors
    if (flowDir !== 'none' && lIdx < rawLayers.length - 1) {
      const arrowX = centerX + layerTabW + (centerW - layerTabW) / 2;
      const y1 = curY + layerH + 2;
      const y2 = curY + layerH + layerGap - 2;
      pushPolylineSegments(primitives, [{ x: arrowX, y: y1 }, { x: arrowX, y: y2 }], {
        color: theme.lineColor,
        width: 1.3,
        arrowAtEnd: flowDir === 'down' || flowDir === 'bidirectional',
        arrowAtStart: flowDir === 'up' || flowDir === 'bidirectional',
      });
    }

    curY += layerH + (lIdx < rawLayers.length - 1 ? layerGap : 0);
  });

  const layersTotalH = Math.max(prof.archMinLayerH, curY - layersTopY);

  // Left & Right vertical cross-cutting pillars (e.g. 安全保障体系 / 运维管理体系)
  const drawPillars = (list, startX) => {
    list.forEach((pItem, idx) => {
      const label = typeof pItem === 'string' ? pItem : String(pItem.title || pItem.label || '');
      const verticalChars = [...label.trim()].length <= 10 && /[\u4e00-\u9fff]/.test(label)
        ? [...label.trim()]
        : wrapTextLines(label, pillarW - 8, (prof.titleSizePt * 96) / 72);
      primitives.push({
        kind: 'shape',
        shapeType: 'roundRect',
        x: startX + idx * (pillarW + pillarGap),
        y: layersTopY,
        width: pillarW,
        height: layersTotalH,
        fill: theme.pillar.subBg,
        stroke: theme.pillar.subBorder,
        strokeWidth: 1.1,
        titleLines: verticalChars,
        subLines: [],
        titleColor: theme.pillar.subText,
        titleSizePt: prof.titleSizePt,
        bold: true,
      });
    });
  };

  if (leftPillars.length) drawPillars(leftPillars, outerPad);
  if (rightPillars.length) drawPillars(rightPillars, centerX + centerW + pillarGap);

  return applySceneScaleAndBounds({ width: totalW, height: curY + outerPad, primitives, theme }, spec);
}

/* ============================================================================
 * 3. 树状框架图 / 组织架构图排版引擎 (Hierarchy / Org Tree Engine)
 * ============================================================================ */
function layoutHierarchy(spec, theme, prof) {
  let rootObj = spec.root && typeof spec.root === 'object' ? spec.root : null;
  if (!rootObj && Array.isArray(spec.nodes) && spec.nodes.length) {
    const byId = new Map();
    spec.nodes.forEach((n, idx) => {
      const id = String(n.id ?? `h${idx + 1}`);
      byId.set(id, {
        id,
        label: String(n.label || n.title || n.text || `节点 ${idx + 1}`),
        subtitle: String(n.subtitle || n.desc || ''),
        parentId: n.parentId != null ? String(n.parentId) : null,
        children: [],
      });
    });
    const roots = [];
    for (const item of byId.values()) {
      if (item.parentId && byId.has(item.parentId) && item.parentId !== item.id) {
        byId.get(item.parentId).children.push(item);
      } else {
        roots.push(item);
      }
    }
    rootObj = roots.length === 1 ? roots[0] : { id: 'root', label: String(spec.title || '核心体系'), subtitle: '', children: roots };
  }
  if (!rootObj) rootObj = { label: String(spec.title || '系统框架'), children: [] };

  const hGap = spec.nodeGap != null ? prof.siblingGapTB : prof.treeHGap;
  const vGap = spec.rankGap != null ? prof.rankGapTB : prof.treeVGap;
  const pad = prof.padOuter + 2;

  function buildTree(raw, depth = 0) {
    const label = String(raw.label || raw.title || raw.name || raw.text || '模块').trim();
    const subtitle = String(raw.subtitle || raw.desc || '').trim();
    const tPt = depth === 0 ? prof.titleSizePt + 0.5 : prof.titleSizePt;
    const tPx = (tPt * 96) / 72;
    const sPx = (prof.subSizePt * 96) / 72;
    const maxW = depth === 0 ? 150 : 112;
    const titleLines = wrapTextLines(label, maxW, tPx);
    const subLines = subtitle ? wrapTextLines(subtitle, maxW, sPx) : [];
    const textW = Math.max(
      ...titleLines.map(l => estimateTextWidthPx(l, tPx)),
      ...(subLines.length ? subLines.map(l => estimateTextWidthPx(l, sPx)) : [32]),
    );
    const width = Math.max(depth === 0 ? prof.minBoxW + 14 : prof.minBoxW, Math.ceil(textW + prof.boxPadX));
    const height = Math.max(
      depth === 0 ? prof.minBoxH + 4 : prof.minBoxH,
      Math.ceil(titleLines.length * (tPx * 1.28) + (subLines.length ? 2 + subLines.length * (sPx * 1.25) : 0) + prof.boxPadY),
    );
    const kids = (Array.isArray(raw.children) ? raw.children : []).slice(0, 24).map(c => buildTree(c, depth + 1));
    const childrenSpan = kids.length ? kids.reduce((s, k) => s + k.subtreeW, 0) + (kids.length - 1) * hGap : 0;
    return { depth, titleLines, subLines, width, height, children: kids, subtreeW: Math.max(width, childrenSpan), x: 0, y: 0 };
  }

  const tree = buildTree(rootObj, 0);
  const depthHeights = [];
  function collectDepthHeights(node) {
    depthHeights[node.depth] = Math.max(depthHeights[node.depth] || 0, node.height);
    node.children.forEach(collectDepthHeights);
  }
  collectDepthHeights(tree);

  const depthTops = [pad];
  for (let d = 1; d < depthHeights.length; d++) {
    depthTops[d] = depthTops[d - 1] + depthHeights[d - 1] + vGap;
  }

  function assignCoords(node, leftX) {
    node.y = depthTops[node.depth];
    if (!node.children.length) {
      node.x = leftX + (node.subtreeW - node.width) / 2;
      return;
    }
    const kidsSpan = node.children.reduce((s, k) => s + k.subtreeW, 0) + (node.children.length - 1) * hGap;
    let childLeft = leftX + (node.subtreeW - kidsSpan) / 2;
    for (const k of node.children) {
      assignCoords(k, childLeft);
      childLeft += k.subtreeW + hGap;
    }
    const firstCx = node.children[0].x + node.children[0].width / 2;
    const lastCx = node.children.at(-1).x + node.children.at(-1).width / 2;
    node.x = (firstCx + lastCx) / 2 - node.width / 2;
  }

  assignCoords(tree, pad);

  const primitives = [];
  function emitTree(node) {
    if (node.children.length) {
      const pCx = node.x + node.width / 2;
      const pBottom = node.y + node.height;
      const cTop = node.children[0].y;
      const busY = Math.round((pBottom + cTop) / 2);
      if (node.children.length === 1) {
        const kCx = node.children[0].x + node.children[0].width / 2;
        pushPolylineSegments(primitives, [{ x: pCx, y: pBottom }, { x: kCx, y: cTop }], { color: theme.lineColor, width: 1.2, arrowAtEnd: true });
      } else {
        pushPolylineSegments(primitives, [{ x: pCx, y: pBottom }, { x: pCx, y: busY }], { color: theme.lineColor, width: 1.2, arrowAtEnd: false });
        const firstCx = node.children[0].x + node.children[0].width / 2;
        const lastCx = node.children.at(-1).x + node.children.at(-1).width / 2;
        pushPolylineSegments(primitives, [{ x: firstCx, y: busY }, { x: lastCx, y: busY }], { color: theme.lineColor, width: 1.2, arrowAtEnd: false });
        for (const k of node.children) {
          const kCx = k.x + k.width / 2;
          pushPolylineSegments(primitives, [{ x: kCx, y: busY }, { x: kCx, y: k.y }], { color: theme.lineColor, width: 1.2, arrowAtEnd: true });
        }
      }
    }
    const pal = node.depth === 0 ? theme.terminator : node.depth === 1 ? theme.highlight : theme.process;
    primitives.push({
      kind: 'shape',
      shapeType: 'roundRect',
      x: node.x,
      y: node.y,
      width: node.width,
      height: node.height,
      fill: pal.fill,
      stroke: pal.stroke,
      strokeWidth: 1.15,
      titleLines: node.titleLines,
      subLines: node.subLines,
      titleColor: pal.title,
      subColor: pal.sub,
      titleSizePt: node.depth === 0 ? prof.titleSizePt + 0.5 : prof.titleSizePt,
      subSizePt: prof.subSizePt,
      bold: true,
      shadow: true,
    });
    node.children.forEach(emitTree);
  }
  emitTree(tree);

  const totalW = tree.subtreeW + pad * 2;
  const totalH = (depthTops.at(-1) || pad) + (depthHeights.at(-1) || prof.minBoxH) + pad;
  return applySceneScaleAndBounds({ width: totalW, height: totalH, primitives, theme }, spec);
}

/**
 * @brief 支持任意自定义 scale 缩放倍率、maxWidth 最大宽度与 maxHeight 最大高度约束，等比例缩放几何与字号。
 */
function applySceneScaleAndBounds(scene, spec = {}) {
  let ratio = spec.scale != null && Number.isFinite(Number(spec.scale)) && Number(spec.scale) > 0
    ? clampNum(spec.scale, 0.3, 1.6, 1)
    : 1;

  const effectiveMaxW = Math.min(
    MAX_PAGE_DIAGRAM_WIDTH,
    spec.maxWidth != null && Number(spec.maxWidth) > 80 ? Number(spec.maxWidth) : MAX_PAGE_DIAGRAM_WIDTH,
  );
  if (scene.width * ratio > effectiveMaxW) {
    ratio = effectiveMaxW / scene.width;
  }
  if (spec.maxHeight != null && Number(spec.maxHeight) > 40 && scene.height * ratio > Number(spec.maxHeight)) {
    ratio = Number(spec.maxHeight) / scene.height;
  }

  if (Math.abs(ratio - 1) < 0.01) return scene;

  const scaled = scene.primitives.map(p => {
    if (p.kind === 'line') {
      return {
        ...p,
        x: p.x * ratio,
        y: p.y * ratio,
        width: p.width * ratio,
        height: p.height * ratio,
        x1: p.x1 * ratio,
        y1: p.y1 * ratio,
        x2: p.x2 * ratio,
        y2: p.y2 * ratio,
        strokeWidth: Math.max(0.75, Math.round((p.strokeWidth || 1.2) * Math.max(0.7, ratio) * 100) / 100),
      };
    }
    const pad = p.padding || { top: 2, right: 3, bottom: 2, left: 3 };
    return {
      ...p,
      x: p.x * ratio,
      y: p.y * ratio,
      width: p.width * ratio,
      height: p.height * ratio,
      strokeWidth: Math.max(0.75, Math.round((p.strokeWidth || 1.15) * Math.max(0.7, ratio) * 100) / 100),
      padding: {
        top: Math.max(1, Math.round(pad.top * ratio * 10) / 10),
        right: Math.max(1.5, Math.round(pad.right * ratio * 10) / 10),
        bottom: Math.max(1, Math.round(pad.bottom * ratio * 10) / 10),
        left: Math.max(1.5, Math.round(pad.left * ratio * 10) / 10),
      },
      titleSizePt: Math.max(5.5, Math.round((p.titleSizePt || 9) * ratio * 10) / 10),
      subSizePt: Math.max(5, Math.round((p.subSizePt || 7.5) * ratio * 10) / 10),
    };
  });
  return {
    ...scene,
    width: Math.max(40, Math.round(scene.width * ratio)),
    height: Math.max(24, Math.round(scene.height * ratio)),
    primitives: scaled,
  };
}

/* ============================================================================
 * 3A. 开放式自由画布引擎 (Custom Freeform Canvas — 支持泳道/四象限/闭环框图/任意拓扑)
 * ============================================================================ */
function resolveShapePort(shape, portName, otherShape) {
  const cx = shape.x + shape.width / 2;
  const cy = shape.y + shape.height / 2;
  let side = String(portName || 'auto').toLowerCase().trim();
  if (!['top', 'bottom', 'left', 'right', 'center'].includes(side)) {
    if (otherShape) {
      const ocx = otherShape.x + otherShape.width / 2;
      const ocy = otherShape.y + otherShape.height / 2;
      const dx = ocx - cx;
      const dy = ocy - cy;
      if (Math.abs(dx) >= Math.abs(dy)) side = dx >= 0 ? 'right' : 'left';
      else side = dy >= 0 ? 'bottom' : 'top';
    } else {
      side = 'bottom';
    }
  }
  if (side === 'top') return { x: cx, y: shape.y, side };
  if (side === 'bottom') return { x: cx, y: shape.y + shape.height, side };
  if (side === 'left') return { x: shape.x, y: cy, side };
  if (side === 'right') return { x: shape.x + shape.width, y: cy, side };
  return { x: cx, y: cy, side: 'center' };
}

function routePortConnector(p1, p2, routing = 'orthogonal') {
  if (routing === 'straight' || Math.abs(p1.x - p2.x) < 1.5 || Math.abs(p1.y - p2.y) < 1.5) {
    return [{ x: p1.x, y: p1.y }, { x: p2.x, y: p2.y }];
  }
  const h1 = p1.side === 'left' || p1.side === 'right';
  const h2 = p2.side === 'left' || p2.side === 'right';
  if (h1 && h2) {
    const midX = (p1.x + p2.x) / 2;
    return [{ x: p1.x, y: p1.y }, { x: midX, y: p1.y }, { x: midX, y: p2.y }, { x: p2.x, y: p2.y }];
  }
  if (!h1 && !h2) {
    const midY = (p1.y + p2.y) / 2;
    return [{ x: p1.x, y: p1.y }, { x: p1.x, y: midY }, { x: p2.x, y: midY }, { x: p2.x, y: p2.y }];
  }
  if (h1 && !h2) {
    return [{ x: p1.x, y: p1.y }, { x: p2.x, y: p1.y }, { x: p2.x, y: p2.y }];
  }
  return [{ x: p1.x, y: p1.y }, { x: p1.x, y: p2.y }, { x: p2.x, y: p2.y }];
}

function layoutCustomDiagram(spec, theme, prof) {
  const rawElements = [
    ...(Array.isArray(spec.elements) ? spec.elements : []),
    ...(Array.isArray(spec.shapes) ? spec.shapes.map(s => ({ ...s, kind: 'shape' })) : []),
    ...(Array.isArray(spec.connectors) ? spec.connectors.map(c => ({ ...c, kind: 'connector' })) : []),
  ];

  const shapePrims = [];
  const shapeById = new Map();
  const connectorSpecs = [];

  rawElements.forEach((el, idx) => {
    if (!el || typeof el !== 'object') return;
    const k = String(el.kind || (el.points || el.from || el.x1 != null ? 'connector' : 'shape')).toLowerCase();
    if (k === 'connector' || k === 'line' || k === 'arrow' || k === 'edge') {
      connectorSpecs.push(el);
      return;
    }

    const label = String(el.text ?? el.label ?? el.title ?? '').trim();
    const subtitle = String(el.subtitle ?? el.desc ?? '').trim();
    const { prst, role } = mapSemanticShape(el.shapeType || el.shape || el.type, label);
    const basePal = theme[role] || theme.process;

    const titlePt = Number.isFinite(Number(el.fontSize)) ? clampNum(el.fontSize, 5, 32, prof.titleSizePt) : prof.titleSizePt;
    const subPt = Number.isFinite(Number(el.subFontSize)) ? clampNum(el.subFontSize, 5, 24, prof.subSizePt) : Math.max(5, titlePt - 1.4);
    const titlePx = (titlePt * 96) / 72;
    const subPx = (subPt * 96) / 72;

    const hasExplicitW = Number.isFinite(Number(el.width)) && Number(el.width) > 4;
    const hasExplicitH = Number.isFinite(Number(el.height)) && Number(el.height) > 4;
    const wrapW = hasExplicitW ? Math.max(16, Number(el.width) - 10) : prof.maxInnerWTB;

    const titleLines = label ? wrapTextLines(label, wrapW, titlePx) : [];
    const subLines = subtitle ? wrapTextLines(subtitle, wrapW, subPx) : [];
    const textW = Math.max(
      20,
      ...titleLines.map(l => estimateTextWidthPx(l, titlePx)),
      ...(subLines.length ? subLines.map(l => estimateTextWidthPx(l, subPx)) : [0]),
    );
    const textH = titleLines.length * Math.ceil(titlePx * 1.28) + (subLines.length ? 2 + subLines.length * Math.ceil(subPx * 1.25) : 0);

    const w = hasExplicitW ? Number(el.width) : Math.max(prof.minBoxW, Math.ceil(textW + prof.boxPadX));
    const h = hasExplicitH ? Number(el.height) : Math.max(prof.minBoxH, Math.ceil(textH + prof.boxPadY));
    const x = Number.isFinite(Number(el.x)) ? Number(el.x) : 0;
    const y = Number.isFinite(Number(el.y)) ? Number(el.y) : 0;

    const prim = {
      id: el.id != null ? String(el.id) : `el_${idx + 1}`,
      kind: 'shape',
      shapeType: prst,
      x,
      y,
      width: w,
      height: h,
      fill: el.fill ?? basePal.fill,
      stroke: el.borderColor ?? el.stroke ?? basePal.stroke,
      strokeWidth: Number.isFinite(Number(el.borderWidth)) ? Number(el.borderWidth) : (Number.isFinite(Number(el.strokeWidth)) ? Number(el.strokeWidth) : 1.15),
      borderStyle: el.borderStyle || (el.dashed ? 'dashed' : 'solid'),
      padding: el.padding || { top: 2, right: 3, bottom: 2, left: 3 },
      noText: !label && !subtitle,
      titleLines,
      subLines,
      titleColor: el.textColor || el.color || basePal.title,
      subColor: el.subColor || basePal.sub,
      titleSizePt: titlePt,
      subSizePt: subPt,
      bold: el.bold !== undefined ? Boolean(el.bold) : true,
      align: el.align || 'center',
      verticalAlign: el.verticalAlign || 'center',
      shadow: el.shadow !== undefined ? Boolean(el.shadow) : (el.fill !== 'transparent'),
      zOrder: Number.isFinite(Number(el.zIndex)) ? Number(el.zIndex) : 0,
    };
    shapePrims.push(prim);
    shapeById.set(prim.id, prim);
  });

  const linePrims = [];
  const badgePrims = [];

  for (const c of connectorSpecs) {
    let pts = null;
    if (Array.isArray(c.points) && c.points.length >= 2) {
      pts = c.points
        .map(pt => (Array.isArray(pt) ? { x: Number(pt[0]) || 0, y: Number(pt[1]) || 0 } : { x: Number(pt?.x) || 0, y: Number(pt?.y) || 0 }))
        .filter(pt => Number.isFinite(pt.x) && Number.isFinite(pt.y));
    } else if (c.x1 != null && c.y1 != null && c.x2 != null && c.y2 != null) {
      pts = [{ x: Number(c.x1) || 0, y: Number(c.y1) || 0 }, { x: Number(c.x2) || 0, y: Number(c.y2) || 0 }];
    } else if (c.from && c.to && shapeById.has(String(c.from)) && shapeById.has(String(c.to))) {
      const sA = shapeById.get(String(c.from));
      const sB = shapeById.get(String(c.to));
      const p1 = resolveShapePort(sA, c.fromPort || c.sourcePort, sB);
      const p2 = resolveShapePort(sB, c.toPort || c.targetPort, sA);
      pts = routePortConnector(p1, p2, String(c.routing || 'orthogonal').toLowerCase());
    }
    if (!pts || pts.length < 2) continue;

    const arrowEnd = c.tailEnd ? c.tailEnd !== 'none' : (c.arrowAtEnd !== false);
    const arrowStart = c.headEnd ? c.headEnd !== 'none' : Boolean(c.arrowAtStart || c.bidirectional);
    pushPolylineSegments(linePrims, pts, {
      color: c.color || c.stroke || theme.lineColor,
      width: Number.isFinite(Number(c.strokeWidth)) ? Number(c.strokeWidth) : 1.25,
      dashed: Boolean(c.dashed || c.borderStyle === 'dashed'),
      arrowAtEnd: arrowEnd,
      arrowAtStart: arrowStart,
    });

    const lbl = String(c.label || c.text || '').trim();
    if (lbl) {
      const midIdx = Math.floor((pts.length - 1) / 2);
      const mx = (pts[midIdx].x + pts[midIdx + 1].x) / 2;
      const my = (pts[midIdx].y + pts[midIdx + 1].y) / 2;
      const bw = Math.max(26, Math.ceil(estimateTextWidthPx(lbl, 10) + 12));
      const bh = 17;
      badgePrims.push({
        kind: 'shape',
        shapeType: 'roundRect',
        x: mx - bw / 2,
        y: my - bh / 2,
        width: bw,
        height: bh,
        fill: theme.edgeBadgeBg,
        stroke: theme.edgeBadgeBorder,
        strokeWidth: 0.9,
        padding: { top: 1, right: 2, bottom: 1, left: 2 },
        titleLines: [lbl],
        subLines: [],
        titleColor: theme.edgeBadgeText,
        titleSizePt: prof.badgeSizePt,
        bold: true,
      });
    }
  }

  // 背景框（如无文字容器底框、包含内部线条/子元素的徽标底板或大尺寸泳道底框）排在最底层，确保内部绘制的图标线条与前景文字绝不被底框遮盖
  const bgShapes = shapePrims.filter(s => (
    s.zOrder < 0
    || (s.noText && (
      s.width * s.height > 12000
      || linePrims.some(ln => ln.x1 >= s.x - 2 && ln.x1 <= s.x + s.width + 2 && ln.y1 >= s.y - 2 && ln.y1 <= s.y + s.height + 2)
      || shapePrims.some(other => other !== s && other.x >= s.x - 1 && other.y >= s.y - 1 && other.x + other.width <= s.x + s.width + 1 && other.y + other.height <= s.y + s.height + 1)
    ))
  ));
  const fgShapes = shapePrims.filter(s => !bgShapes.includes(s));
  const primitives = [...bgShapes, ...linePrims, ...fgShapes, ...badgePrims];

  let minX = Infinity;
  let minY = Infinity;
  let maxX = 0;
  let maxY = 0;
  for (const p of primitives) {
    minX = Math.min(minX, p.x);
    minY = Math.min(minY, p.y);
    maxX = Math.max(maxX, p.x + (p.width || 0));
    maxY = Math.max(maxY, p.y + (p.height || 0));
  }
  const hasCanvasW = Number.isFinite(Number(spec.canvasWidth || spec.width)) && Number(spec.canvasWidth || spec.width) > 20;
  const hasCanvasH = Number.isFinite(Number(spec.canvasHeight || spec.height)) && Number(spec.canvasHeight || spec.height) > 20;
  const pad = prof.padOuter;

  if (!hasCanvasW && !hasCanvasH && primitives.length && Number.isFinite(minX) && (minX < 0 || minY < 0 || minX > 24 || minY > 24)) {
    const dx = pad - minX;
    const dy = pad - minY;
    for (const p of primitives) {
      p.x += dx;
      p.y += dy;
      if (p.kind === 'line') {
        p.x1 += dx;
        p.y1 += dy;
        p.x2 += dx;
        p.y2 += dy;
      }
    }
    maxX += dx;
    maxY += dy;
  }

  const totalW = hasCanvasW ? Number(spec.canvasWidth || spec.width) : Math.max(60, Math.ceil(maxX + pad));
  const totalH = hasCanvasH ? Number(spec.canvasHeight || spec.height) : Math.max(32, Math.ceil(maxY + pad));
  return applySceneScaleAndBounds({ width: totalW, height: totalH, primitives, theme }, spec);
}

/**
 * @brief 根据结构化描述计算流程图/框架图/自由画布统一几何场景。
 */
export function buildDiagramScene(spec = {}) {
  const theme = resolveDiagramTheme(spec.theme);
  const prof = resolveDensityProfile(spec);
  const type = String(spec.diagramType || '').toLowerCase().trim();
  if (
    type === 'custom'
    || type === 'freeform'
    || type === 'canvas'
    || (Array.isArray(spec.elements) && spec.elements.length)
    || (Array.isArray(spec.shapes) && spec.shapes.length)
  ) {
    return layoutCustomDiagram(spec, theme, prof);
  }
  if (type === 'architecture' || type === 'framework' || (Array.isArray(spec.layers) && spec.layers.length)) {
    return layoutArchitecture(spec, theme, prof);
  }
  if (type === 'hierarchy' || type === 'tree' || type === 'org' || spec.root) {
    return layoutHierarchy(spec, theme, prof);
  }
  return layoutFlowchart(spec, theme, prof);
}

/* ============================================================================
 * 3B. 存量 Word 原生组合流程图/图片流程图信息提取与原地紧凑缩放器
 * ============================================================================ */
export function describeExistingDiagramNode(childNode) {
  if (!childNode) return null;
  if (childNode.type.name === 'wordGroup') {
    const w = Math.round(Number(childNode.attrs?.width) || 0);
    const h = Math.round(Number(childNode.attrs?.height) || 0);
    const objs = Array.isArray(childNode.attrs?.objects) ? childNode.attrs.objects : [];
    const labels = [];
    for (const obj of objs) {
      const st = obj?.attrs?.shapeType || 'rect';
      if (st === 'line' || st === 'straightConnector1') continue;
      const t = String(obj?.attrs?.text || '').replace(/\s+/g, ' ').trim();
      if (t) labels.push(t);
    }
    return {
      kind: 'wordGroup',
      title: childNode.attrs?.objectName || childNode.attrs?.alt || '流程图/框架图',
      width: w,
      height: h,
      shapeCount: labels.length,
      labels,
    };
  }
  if (childNode.type.name === 'image' || childNode.type.name === 'wordChart') {
    return {
      kind: childNode.type.name,
      title: childNode.attrs?.chartModel?.title || childNode.attrs?.alt || childNode.attrs?.objectName || (childNode.type.name === 'wordChart' ? '图表' : '图片'),
      width: Math.round(Number(childNode.attrs?.width) || 0),
      height: Math.round(Number(childNode.attrs?.height) || 0),
      shapeCount: 0,
      labels: [],
    };
  }
  return null;
}

function buildAxisGapCompressor(intervals, totalSpan, targetGap) {
  if (!intervals.length || !(targetGap >= 4)) return v => v;
  const sorted = intervals
    .map(([a, b]) => [Math.min(a, b), Math.max(a, b)])
    .sort((u, v) => u[0] - v[0]);
  const merged = [sorted[0]];
  for (let i = 1; i < sorted.length; i++) {
    const prev = merged.at(-1);
    if (sorted[i][0] <= prev[1] + 0.5) prev[1] = Math.max(prev[1], sorted[i][1]);
    else merged.push([...sorted[i]]);
  }

  // 构建分段线性单调映射：形状占用区间斜率恒为 1（绝不压扁框体），纯连接线空白区间 > targetGap 时压缩至 targetGap
  const knots = [];
  let srcPrev = 0;
  let dstPrev = 0;
  knots.push({ src: 0, dst: 0 });
  for (let i = 0; i < merged.length; i++) {
    const [bStart, bEnd] = merged[i];
    const gap = Math.max(0, bStart - srcPrev);
    const newGap = i === 0 ? Math.min(gap, 3) : Math.min(gap, targetGap);
    dstPrev += newGap;
    knots.push({ src: bStart, dst: dstPrev });
    dstPrev += (bEnd - bStart);
    knots.push({ src: bEnd, dst: dstPrev });
    srcPrev = bEnd;
  }
  const tailGap = Math.max(0, totalSpan - srcPrev);
  dstPrev += Math.min(tailGap, 3);
  knots.push({ src: Math.max(totalSpan, srcPrev + 0.01), dst: dstPrev });

  return val => {
    if (val <= knots[0].src) return knots[0].dst + (val - knots[0].src);
    for (let i = 0; i < knots.length - 1; i++) {
      const a = knots[i];
      const b = knots[i + 1];
      if (val <= b.src) {
        const span = b.src - a.src;
        if (span < 1e-6) return b.dst;
        return a.dst + ((val - a.src) / span) * (b.dst - a.dst);
      }
    }
    const last = knots.at(-1);
    return last.dst + (val - last.src);
  };
}

function scaleWordContentFontJson(wordContent, ratio) {
  if (!Array.isArray(wordContent)) return wordContent;
  return wordContent.map(para => {
    if (!para || typeof para !== 'object') return para;
    const nextAttrs = { ...(para.attrs || {}) };
    if (Number.isFinite(Number(nextAttrs.lineSpacingPoints)) && Number(nextAttrs.lineSpacingPoints) > 0) {
      nextAttrs.lineSpacingPoints = Math.max(6.8, Math.round(Number(nextAttrs.lineSpacingPoints) * ratio * 10) / 10);
    }
    const nextContent = Array.isArray(para.content)
      ? para.content.map(run => {
        if (!run || typeof run !== 'object' || !Array.isArray(run.marks)) return run;
        const nextMarks = run.marks.map(mk => {
          if (mk?.type !== 'textStyle' || !mk.attrs?.fontSize) return mk;
          const m = String(mk.attrs.fontSize).match(/^([\d.]+)\s*(pt|px)?$/i);
          if (!m) return mk;
          const num = parseFloat(m[1]);
          const unit = (m[2] || 'pt').toLowerCase();
          const minVal = unit === 'px' ? 7.5 : 5.5;
          const scaledVal = Math.max(minVal, Math.round(num * ratio * 10) / 10);
          return { ...mk, attrs: { ...mk.attrs, fontSize: `${scaledVal}${unit}` } };
        });
        return { ...run, marks: nextMarks };
      })
      : para.content;
    return { ...para, attrs: nextAttrs, content: nextContent };
  });
}

/**
 * @brief 原地紧凑化并等比例缩放已有的 wordGroup 或 image 流程图节点（无需重新生成，保留原图全部内容与连接拓扑）。
 */
export function transformExistingDiagramNode(inlineNode, schema, options = {}) {
  if (!inlineNode) return null;
  const compactGaps = options.compactGaps !== false;
  const targetGap = clampNum(options.targetGap ?? 15, 6, 48, 15);

  if (inlineNode.type.name === 'image' || inlineNode.type.name === 'wordChart') {
    let w = Math.max(40, Number(inlineNode.attrs?.width) || 400);
    let h = Math.max(24, Number(inlineNode.attrs?.height) || 240);
    let ratio = options.scale != null && Number.isFinite(Number(options.scale)) && Number(options.scale) > 0
      ? clampNum(options.scale, 0.25, 1.8, 1)
      : (options.maxWidth || options.maxHeight ? 1 : 0.75);
    if (options.maxWidth != null && Number(options.maxWidth) > 60 && w * ratio > Number(options.maxWidth)) {
      ratio = Number(options.maxWidth) / w;
    }
    if (options.maxHeight != null && Number(options.maxHeight) > 40 && h * ratio > Number(options.maxHeight)) {
      ratio = Number(options.maxHeight) / h;
    }
    const nextW = Math.max(48, Math.round(w * ratio));
    const nextH = Math.max(28, Math.round(h * ratio));
    return inlineNode.type.create({
      ...inlineNode.attrs,
      width: nextW,
      height: nextH,
    });
  }

  if (inlineNode.type.name !== 'wordGroup') return null;
  const rawObjects = JSON.parse(JSON.stringify(inlineNode.attrs?.objects || []));
  if (!rawObjects.length) return null;

  const gt = inlineNode.attrs?.groupTransform;
  const baseOffsetX = Number(gt?.childOffset?.x) || 0;
  const baseOffsetY = Number(gt?.childOffset?.y) || 0;
  const extW = Number(gt?.childExtent?.width) || Number(inlineNode.attrs?.width) || 300;
  const extH = Number(gt?.childExtent?.height) || Number(inlineNode.attrs?.height) || 300;
  const normX = (Number(inlineNode.attrs?.width) || extW) / Math.max(1, extW);
  const normY = (Number(inlineNode.attrs?.height) || extH) / Math.max(1, extH);

  // 1. 归一化到 (0,0) 局部像素坐标并裁去多余外框空白
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (const obj of rawObjects) {
    const a = obj.attrs || {};
    const gx = ((Number(a.groupPosition?.x) || 0) - baseOffsetX) * normX;
    const gy = ((Number(a.groupPosition?.y) || 0) - baseOffsetY) * normY;
    const gw = Math.max(0, (Number(a.width) || 0) * normX);
    const gh = Math.max(0, (Number(a.height) || 0) * normY);
    a.groupPosition = { x: gx, y: gy };
    a.width = gw;
    a.height = gh;
    minX = Math.min(minX, gx);
    minY = Math.min(minY, gy);
    maxX = Math.max(maxX, gx + gw);
    maxY = Math.max(maxY, gy + gh);
  }
  const padTrim = 3;
  for (const obj of rawObjects) {
    obj.attrs.groupPosition.x = obj.attrs.groupPosition.x - minX + padTrim;
    obj.attrs.groupPosition.y = obj.attrs.groupPosition.y - minY + padTrim;
  }
  let groupW = Math.max(24, maxX - minX + padTrim * 2);
  let groupH = Math.max(24, maxY - minY + padTrim * 2);

  // 2. 压缩框体之间过长的纯连接线间距（如将 42px 长箭头压缩至 15px，保持框体高度与连接端点 100% 严丝合缝）
  if (compactGaps) {
    const yIntervals = [];
    const xIntervals = [];
    for (const obj of rawObjects) {
      const st = obj.attrs?.shapeType || 'rect';
      if (st === 'line' || st === 'straightConnector1') continue;
      const { x, y } = obj.attrs.groupPosition;
      yIntervals.push([y, y + obj.attrs.height]);
      xIntervals.push([x, x + obj.attrs.width]);
    }
    const mapY = buildAxisGapCompressor(yIntervals, groupH, targetGap);
    const mapX = buildAxisGapCompressor(xIntervals, groupW, targetGap + 2);
    let nMaxX = 0;
    let nMaxY = 0;
    for (const obj of rawObjects) {
      const a = obj.attrs;
      const x1 = mapX(a.groupPosition.x);
      const y1 = mapY(a.groupPosition.y);
      const x2 = mapX(a.groupPosition.x + a.width);
      const y2 = mapY(a.groupPosition.y + a.height);
      a.groupPosition = { x: x1, y: y1 };
      a.width = Math.max(0, x2 - x1);
      a.height = Math.max(0, y2 - y1);
      nMaxX = Math.max(nMaxX, x2);
      nMaxY = Math.max(nMaxY, y2);
    }
    groupW = Math.max(24, nMaxX + padTrim);
    groupH = Math.max(24, nMaxY + padTrim);
  }

  // 3. 按 scale / maxWidth / maxHeight 等比例缩放整体与内部字号
  let ratio = options.scale != null && Number.isFinite(Number(options.scale)) && Number(options.scale) > 0
    ? clampNum(options.scale, 0.3, 1.8, 1)
    : 1;
  if (options.maxWidth != null && Number(options.maxWidth) > 60 && groupW * ratio > Number(options.maxWidth)) {
    ratio = Number(options.maxWidth) / groupW;
  }
  if (options.maxHeight != null && Number(options.maxHeight) > 40 && groupH * ratio > Number(options.maxHeight)) {
    ratio = Number(options.maxHeight) / groupH;
  }

  for (const obj of rawObjects) {
    const a = obj.attrs;
    const isLine = a.shapeType === 'line' || a.shapeType === 'straightConnector1';
    a.groupPosition = {
      x: Math.round(a.groupPosition.x * ratio * 100) / 100,
      y: Math.round(a.groupPosition.y * ratio * 100) / 100,
    };
    a.width = isLine ? Math.round(a.width * ratio * 100) / 100 : Math.max(4, Math.round(a.width * ratio * 100) / 100);
    a.height = isLine ? Math.round(a.height * ratio * 100) / 100 : Math.max(4, Math.round(a.height * ratio * 100) / 100);
    if (Math.abs(ratio - 1) > 0.01) {
      a.borderWidth = Math.max(0.75, Math.round((Number(a.borderWidth) || 1.2) * Math.max(0.7, ratio) * 100) / 100);
      if (a.padding && typeof a.padding === 'object') {
        a.padding = {
          top: Math.max(1, Math.round((Number(a.padding.top) || 2) * ratio * 10) / 10),
          right: Math.max(1.5, Math.round((Number(a.padding.right) || 3) * ratio * 10) / 10),
          bottom: Math.max(1, Math.round((Number(a.padding.bottom) || 2) * ratio * 10) / 10),
          left: Math.max(1.5, Math.round((Number(a.padding.left) || 3) * ratio * 10) / 10),
        };
      }
      if (a.wordContent) {
        a.wordContent = scaleWordContentFontJson(a.wordContent, ratio);
      }
    }
  }

  const finalW = Math.max(32, Math.round(groupW * ratio));
  const finalH = Math.max(24, Math.round(groupH * ratio));
  return schema.nodes.wordGroup.create({
    ...inlineNode.attrs,
    width: finalW,
    height: finalH,
    groupPosition: { x: 0, y: 0 },
    groupTransform: {
      childOffset: { x: 0, y: 0 },
      childExtent: { width: finalW, height: finalH },
    },
    objects: rawObjects,
  });
}

/* ============================================================================
 * 4A. Word 原生可编辑组件生成器 (<wpg:wgp> 组合 + <wps:wsp> 形状与连接线)
 * ============================================================================ */
function makeBoxContentJson(prim) {
  const paras = [];
  const align = ['left', 'center', 'right'].includes(prim.align) ? prim.align : 'center';
  const makePara = (line, sizePt, color, bold) => ({
    type: 'paragraph',
    attrs: {
      textAlign: align,
      spaceBefore: 0,
      spaceAfter: 0,
      lineSpacingPoints: Math.round(sizePt * 1.24 * 10) / 10,
      lineSpacingRule: 'exact',
    },
    content: line ? [{
      type: 'text',
      text: line,
      marks: [
        ...(bold ? [{ type: 'bold' }] : []),
        {
          type: 'textStyle',
          attrs: {
            fontFamily: 'Microsoft YaHei',
            fontSize: `${sizePt}pt`,
            color,
          },
        },
      ],
    }] : [],
  });
  for (const line of prim.titleLines || []) {
    paras.push(makePara(line, prim.titleSizePt || 9.5, prim.titleColor || '#0f172a', prim.bold !== false));
  }
  for (const line of prim.subLines || []) {
    paras.push(makePara(line, prim.subSizePt || 8, prim.subColor || '#475569', false));
  }
  return paras;
}

export function buildNativeWordDiagramGroup(schema, scene, { title = '流程图', objectId = crypto.randomUUID() } = {}) {
  const objects = [];
  const w = Math.round(scene.width);
  const h = Math.round(scene.height);

  for (const [idx, prim] of scene.primitives.entries()) {
    if (prim.kind === 'line') {
      objects.push({
        type: 'wordTextBox',
        attrs: {
          objectId: crypto.randomUUID(),
          objectName: `连接线 ${idx + 1}`,
          shapeType: 'line',
          noTextBox: true,
          text: '',
          groupPosition: { x: Math.round(prim.x * 100) / 100, y: Math.round(prim.y * 100) / 100 },
          width: Math.round(prim.width * 100) / 100,
          height: Math.round(prim.height * 100) / 100,
          flipHorizontal: Boolean(prim.flipH),
          flipVertical: Boolean(prim.flipV),
          fill: 'transparent',
          borderColor: prim.stroke || '#475569',
          borderWidth: prim.strokeWidth || 1.35,
          borderStyle: prim.borderStyle || 'solid',
          headEnd: prim.headEnd || 'none',
          tailEnd: prim.tailEnd || 'none',
        },
      });
    } else {
      const allLines = [...(prim.titleLines || []), ...(prim.subLines || [])];
      const plainText = allLines.join('\n');
      const hasText = Boolean(plainText.trim()) && !prim.noText;
      const wordContent = hasText ? makeBoxContentJson(prim) : null;
      objects.push({
        type: 'wordTextBox',
        attrs: {
          objectId: crypto.randomUUID(),
          objectName: plainText ? plainText.split('\n')[0].slice(0, 20) : `框体 ${idx + 1}`,
          shapeType: prim.shapeType || 'roundRect',
          noTextBox: !hasText,
          text: plainText,
          wordBaselineText: hasText ? plainText : null,
          wordContent,
          groupPosition: { x: Math.round(prim.x * 100) / 100, y: Math.round(prim.y * 100) / 100 },
          width: Math.max(4, Math.round(prim.width * 100) / 100),
          height: Math.max(4, Math.round(prim.height * 100) / 100),
          fill: prim.fill || '#ffffff',
          borderColor: prim.stroke || '#64748b',
          borderWidth: prim.strokeWidth ?? 1.2,
          borderStyle: prim.borderStyle || 'solid',
          verticalAlign: ['top', 'center', 'bottom'].includes(prim.verticalAlign) ? prim.verticalAlign : 'center',
          padding: prim.padding || { top: 4, right: 6, bottom: 4, left: 6 },
        },
      });
    }
  }

  return schema.nodes.wordGroup.create({
    objectId,
    objectName: title,
    alt: title,
    width: w,
    height: h,
    groupPosition: { x: 0, y: 0 },
    groupTransform: {
      childOffset: { x: 0, y: 0 },
      childExtent: { width: w, height: h },
    },
    objects,
  });
}

/* ============================================================================
 * 4B. 3× Retina 高清抗锯齿图片生成器 (HTMLCanvasElement -> PNG DataURL)
 * ============================================================================ */
function drawCanvasShapePath(ctx, shapeType, x, y, w, h) {
  ctx.beginPath();
  if (shapeType === 'flowChartTerminator') {
    const r = Math.min(w, h) / 2;
    ctx.roundRect(x, y, w, h, r);
  } else if (shapeType === 'roundRect' || shapeType === 'flowChartAlternateProcess') {
    ctx.roundRect(x, y, w, h, Math.min(8, w / 4, h / 4));
  } else if (shapeType === 'ellipse') {
    ctx.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, 0, 0, Math.PI * 2);
  } else if (shapeType === 'diamond' || shapeType === 'flowChartDecision') {
    ctx.moveTo(x + w / 2, y);
    ctx.lineTo(x + w, y + h / 2);
    ctx.lineTo(x + w / 2, y + h);
    ctx.lineTo(x, y + h / 2);
    ctx.closePath();
  } else if (shapeType === 'parallelogram' || shapeType === 'flowChartInputOutput') {
    const skew = Math.min(w * 0.16, 18);
    ctx.moveTo(x + skew, y);
    ctx.lineTo(x + w, y);
    ctx.lineTo(x + w - skew, y + h);
    ctx.lineTo(x, y + h);
    ctx.closePath();
  } else if (shapeType === 'can' || shapeType === 'flowChartMagneticDisk') {
    const ry = Math.min(10, Math.max(5, h * 0.14));
    const rx = w / 2;
    ctx.ellipse(x + rx, y + ry, rx, ry, 0, Math.PI, 0, false);
    ctx.lineTo(x + w, y + h - ry);
    ctx.ellipse(x + rx, y + h - ry, rx, ry, 0, 0, Math.PI, false);
    ctx.closePath();
  } else {
    ctx.roundRect(x, y, w, h, shapeType === 'flowChartPredefinedProcess' ? 4 : 0);
  }
}

export function renderDiagramToPngDataUrl(scene, { scale = 3 } = {}) {
  const pad = 10;
  const logicalW = Math.round(scene.width + pad * 2);
  const logicalH = Math.round(scene.height + pad * 2);
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(logicalW * scale);
  canvas.height = Math.round(logicalH * scale);
  const ctx = canvas.getContext('2d');
  ctx.scale(scale, scale);

  // Clean white background for crisp Word print & dark-mode immunity
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, logicalW, logicalH);
  ctx.translate(pad, pad);

  for (const prim of scene.primitives) {
    if (prim.kind === 'line') {
      const { x1, y1, x2, y2 } = prim;
      const len = Math.hypot(x2 - x1, y2 - y1);
      if (len < 0.5) continue;
      const ux = (x2 - x1) / len;
      const uy = (y2 - y1) / len;
      const px = -uy;
      const py = ux;
      const sw = prim.strokeWidth || 1.35;
      const arrowLen = Math.min(8.5, Math.max(5.8, sw * 4.8), len * 0.48);
      const arrowHalf = arrowLen * 0.52;
      const trimStart = prim.headEnd === 'triangle' ? arrowLen * 0.75 : 0;
      const trimEnd = prim.tailEnd === 'triangle' ? arrowLen * 0.75 : 0;

      ctx.save();
      ctx.strokeStyle = prim.stroke || '#475569';
      ctx.fillStyle = prim.stroke || '#475569';
      ctx.lineWidth = sw;
      ctx.lineCap = 'round';
      if (prim.borderStyle === 'dashed') ctx.setLineDash([5, 3.5]);
      else if (prim.borderStyle === 'dotted') ctx.setLineDash([2, 2.5]);

      ctx.beginPath();
      ctx.moveTo(x1 + ux * trimStart, y1 + uy * trimStart);
      ctx.lineTo(x2 - ux * trimEnd, y2 - uy * trimEnd);
      ctx.stroke();
      ctx.setLineDash([]);

      if (prim.tailEnd === 'triangle') {
        const bx = x2 - ux * arrowLen;
        const by = y2 - uy * arrowLen;
        ctx.beginPath();
        ctx.moveTo(x2, y2);
        ctx.lineTo(bx + px * arrowHalf, by + py * arrowHalf);
        ctx.lineTo(bx - px * arrowHalf, by - py * arrowHalf);
        ctx.closePath();
        ctx.fill();
      }
      if (prim.headEnd === 'triangle') {
        const bx = x1 + ux * arrowLen;
        const by = y1 + uy * arrowLen;
        ctx.beginPath();
        ctx.moveTo(x1, y1);
        ctx.lineTo(bx + px * arrowHalf, by + py * arrowHalf);
        ctx.lineTo(bx - px * arrowHalf, by - py * arrowHalf);
        ctx.closePath();
        ctx.fill();
      }
      ctx.restore();
      continue;
    }

    // Shape primitive
    const { x, y, width: w, height: h, shapeType = 'roundRect' } = prim;
    ctx.save();
    if (prim.shadow) {
      ctx.shadowColor = 'rgba(15, 23, 42, 0.07)';
      ctx.shadowBlur = 6;
      ctx.shadowOffsetY = 2;
    }
    drawCanvasShapePath(ctx, shapeType, x, y, w, h);
    if (prim.fill && prim.fill !== 'transparent') {
      ctx.fillStyle = prim.fill;
      ctx.fill();
    }
    ctx.shadowColor = 'transparent';
    if (prim.stroke && prim.stroke !== 'transparent' && (prim.strokeWidth ?? 1) > 0) {
      ctx.strokeStyle = prim.stroke;
      ctx.lineWidth = prim.strokeWidth ?? 1.2;
      if (prim.borderStyle === 'dashed') ctx.setLineDash([5, 3.5]);
      ctx.stroke();
      ctx.setLineDash([]);
    }

    if (shapeType === 'can' || shapeType === 'flowChartMagneticDisk') {
      const ry = Math.min(10, Math.max(5, h * 0.14));
      ctx.beginPath();
      ctx.ellipse(x + w / 2, y + ry, w / 2, ry, 0, 0, Math.PI, false);
      ctx.strokeStyle = prim.stroke || '#64748b';
      ctx.lineWidth = prim.strokeWidth ?? 1.2;
      ctx.stroke();
    } else if (shapeType === 'flowChartPredefinedProcess') {
      const inset = Math.min(12, Math.max(6, w * 0.08));
      ctx.beginPath();
      ctx.moveTo(x + inset, y);
      ctx.lineTo(x + inset, y + h);
      ctx.moveTo(x + w - inset, y);
      ctx.lineTo(x + w - inset, y + h);
      ctx.strokeStyle = prim.stroke || '#64748b';
      ctx.lineWidth = prim.strokeWidth ?? 1.2;
      ctx.stroke();
    }

    // Centered multi-line title + subtitle text
    if (!prim.noText) {
      const tLines = prim.titleLines || [];
      const sLines = prim.subLines || [];
      const tPx = ((prim.titleSizePt || 9.5) * 96) / 72;
      const sPx = ((prim.subSizePt || 8) * 96) / 72;
      const tLh = tPx * 1.28;
      const sLh = sPx * 1.28;
      const gap = tLines.length && sLines.length ? 3 : 0;
      const blockH = tLines.length * tLh + gap + sLines.length * sLh;
      let curY = y + (h - blockH) / 2 + tLh * 0.78;
      const cx = x + w / 2;
      ctx.textAlign = 'center';
      ctx.textBaseline = 'alphabetic';

      if (tLines.length) {
        ctx.font = `${prim.bold !== false ? 600 : 400} ${tPx.toFixed(1)}px ${FONT_STACK}`;
        ctx.fillStyle = prim.titleColor || '#0f172a';
        for (const line of tLines) {
          ctx.fillText(line, cx, curY);
          curY += tLh;
        }
      }
      if (sLines.length) {
        curY += gap - (tLines.length ? (tLh - sLh) * 0.22 : 0);
        ctx.font = `400 ${sPx.toFixed(1)}px ${FONT_STACK}`;
        ctx.fillStyle = prim.subColor || '#475569';
        for (const line of sLines) {
          ctx.fillText(line, cx, curY);
          curY += sLh;
        }
      }
    }
    ctx.restore();
  }

  return {
    dataUrl: canvas.toDataURL('image/png'),
    width: logicalW,
    height: logicalH,
  };
}

/**
 * @brief 将 AI 直接编写的任意矢量 <svg> 源码按 3× Retina 高清光栅化为 PNG DataURL，用于复杂自定义架构图/示意图图片模式嵌入。
 */
export async function renderSvgToPngDataUrl(svgMarkup, { width, height, scale = 3, transparent = false } = {}) {
  const raw = String(svgMarkup || '').trim();
  const svgStart = raw.indexOf('<svg');
  const svgEnd = raw.lastIndexOf('</svg>');
  if (svgStart < 0 || svgEnd < svgStart) {
    throw new Error('无效的 SVG 源码：缺少 <svg>...</svg> 根元素');
  }
  const cleanSvg = raw.slice(svgStart, svgEnd + 6);
  const parser = new DOMParser();
  const doc = parser.parseFromString(cleanSvg, 'image/svg+xml');
  const root = doc.documentElement;
  if (!root || root.nodeName.toLowerCase() !== 'svg' || doc.querySelector('parsererror')) {
    throw new Error('SVG XML 解析失败，请检查标签闭合与特殊字符转义');
  }

  let vbW = 0;
  let vbH = 0;
  const vb = (root.getAttribute('viewBox') || '').trim().split(/[\s,]+/).map(Number);
  if (vb.length === 4 && vb[2] > 0 && vb[3] > 0) {
    vbW = vb[2];
    vbH = vb[3];
  }
  const attrW = parseFloat(root.getAttribute('width') || '0');
  const attrH = parseFloat(root.getAttribute('height') || '0');
  const srcW = vbW > 0 ? vbW : (attrW > 0 ? attrW : 0);
  const srcH = vbH > 0 ? vbH : (attrH > 0 ? attrH : 0);

  let logicalW = Number(width) > 8 ? Number(width) : (attrW > 8 ? attrW : (vbW > 8 ? vbW : 520));
  let logicalH = Number(height) > 8 ? Number(height) : (attrH > 8 ? attrH : (vbH > 8 ? vbH : 300));
  if (Number(width) > 8 && !(Number(height) > 8) && srcW > 0 && srcH > 0) {
    logicalH = Math.max(8, Math.round(logicalW * (srcH / srcW)));
  } else if (Number(height) > 8 && !(Number(width) > 8) && srcW > 0 && srcH > 0) {
    logicalW = Math.max(8, Math.round(logicalH * (srcW / srcH)));
  }
  if (logicalW > MAX_PAGE_DIAGRAM_WIDTH) {
    const r = MAX_PAGE_DIAGRAM_WIDTH / logicalW;
    logicalW = MAX_PAGE_DIAGRAM_WIDTH;
    logicalH = Math.max(12, Math.round(logicalH * r));
  }
  logicalW = Math.max(8, Math.round(logicalW));
  logicalH = Math.max(8, Math.round(logicalH));

  if (!root.getAttribute('xmlns')) {
    root.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
  }
  if (!vbW || !vbH) {
    root.setAttribute('viewBox', `0 0 ${attrW > 0 ? attrW : logicalW} ${attrH > 0 ? attrH : logicalH}`);
  }
  root.setAttribute('width', String(Math.round(logicalW * scale)));
  root.setAttribute('height', String(Math.round(logicalH * scale)));

  const serialized = new XMLSerializer().serializeToString(root);
  const svgDataUrl = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(serialized)}`;

  const img = new Image();
  await new Promise((resolve, reject) => {
    img.onload = resolve;
    img.onerror = () => reject(new Error('SVG 图像光栅化加载失败'));
    img.src = svgDataUrl;
  });

  const canvas = document.createElement('canvas');
  canvas.width = Math.round(logicalW * scale);
  canvas.height = Math.round(logicalH * scale);
  const ctx = canvas.getContext('2d');
  if (!transparent) {
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
  }
  ctx.drawImage(img, 0, 0, canvas.width, canvas.height);

  return {
    dataUrl: canvas.toDataURL('image/png'),
    width: logicalW,
    height: logicalH,
  };
}
