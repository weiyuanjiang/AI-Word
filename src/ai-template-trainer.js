/** @file ai-template-trainer.js
 *  @brief AI Word 模版训练与系统模版引擎：从历史 Word 文档或当前文档深度提取页面版式、富页眉 Logo、分节拓扑、样式表与各级排版参数，
 *         通过统计众数聚类 + AI 智能整理自动修复原文档中少量不一致格式，支持自定义命名保存到系统模版库并驱动高保真文档生成。
 */
import { makeDocument, normalizeLayout, paragraph } from './model.js';
import { extractStoryRichConfig } from './header-footer-story.js';
import { runApiStream } from './ai-engine.js';

function modeOf(values, fallback = null) {
  const counts = new Map();
  for (const raw of values) {
    if (raw === undefined || raw === null || raw === '') continue;
    const key = typeof raw === 'object' ? JSON.stringify(raw) : String(raw);
    const entry = counts.get(key) || { count: 0, value: raw };
    entry.count++;
    counts.set(key, entry);
  }
  if (!counts.size) return { value: fallback, count: 0, total: 0, ratio: 1, outliers: [] };
  const sorted = [...counts.values()].sort((a, b) => b.count - a.count);
  const total = sorted.reduce((s, e) => s + e.count, 0);
  const top = sorted[0];
  const outliers = sorted.slice(1).map(e => ({ value: e.value, count: e.count }));
  return {
    value: top.value,
    count: top.count,
    total,
    ratio: total > 0 ? top.count / total : 1,
    outliers,
  };
}

function parsePtValue(val) {
  if (val == null || val === '') return null;
  if (typeof val === 'number' && Number.isFinite(val)) return Math.round(val * 2) / 2;
  const s = String(val).trim();
  const pt = s.match(/^(\d+(?:\.\d+)?)\s*pt$/i);
  if (pt) return Math.round(Number(pt[1]) * 2) / 2;
  const px = s.match(/^(\d+(?:\.\d+)?)\s*px$/i);
  if (px) return Math.round(Number(px[1]) * 0.75 * 2) / 2;
  const num = Number(s);
  return Number.isFinite(num) && num > 0 ? Math.round(num * 2) / 2 : null;
}

function extractNodeRunMetrics(node, styleDefaults = {}) {
  const fonts = [];
  const sizes = [];
  const colors = [];
  let boldChars = 0;
  let totalChars = 0;

  const walk = n => {
    if (!n || typeof n !== 'object') return;
    if (n.type === 'text' && typeof n.text === 'string') {
      const len = n.text.trim().length;
      if (!len) return;
      totalChars += len;
      const marks = Array.isArray(n.marks) ? n.marks : [];
      if (marks.some(m => m.type === 'bold')) boldChars += len;
      const ts = marks.find(m => m.type === 'textStyle')?.attrs || {};
      const ff = ts.fontFamily || styleDefaults.fontFamily || null;
      const fs = parsePtValue(ts.fontSize) || styleDefaults.fontSizePt || null;
      const col = ts.color || styleDefaults.color || null;
      for (let k = 0; k < Math.min(len, 12); k++) {
        if (ff) fonts.push(String(ff).replace(/\s*\(中文正文\)$/, ''));
        if (fs) sizes.push(fs);
        if (col) colors.push(String(col).toLowerCase());
      }
      return;
    }
    if (Array.isArray(n.content)) n.content.forEach(walk);
  };
  walk(node);

  return {
    fontFamily: modeOf(fonts, styleDefaults.fontFamily || null).value,
    fontSizePt: modeOf(sizes, styleDefaults.fontSizePt || null).value,
    color: modeOf(colors, styleDefaults.color || '#111827').value,
    bold: totalChars > 0 ? boldChars / totalChars >= 0.6 : Boolean(styleDefaults.bold),
  };
}

function extractNodeText(node) {
  if (!node || typeof node !== 'object') return '';
  if (node.type === 'text') return node.text || '';
  if (Array.isArray(node.content)) return node.content.map(extractNodeText).join('');
  return '';
}

function resolveManagedStyleDefaults(layout, styleKey) {
  const entries = layout?.styleManagement?.entries || {};
  const normal = entries.Normal || {};
  const dtf = layout?.defaultTextFormat || {};
  const entry = entries[styleKey] || {};
  const font = entry.font || {};
  const para = entry.paragraph || {};
  const baseFont = normal.font || {};
  const basePara = normal.paragraph || {};
  return {
    fontFamily: font.eastAsia || font.ascii || font.family || baseFont.eastAsia || baseFont.ascii || dtf.fontFamily || '宋体',
    fontSizePt: parsePtValue(font.sizePt ?? font.size ?? baseFont.sizePt ?? baseFont.size ?? dtf.fontSize) || null,
    color: font.color || baseFont.color || '#111827',
    bold: Boolean(font.bold),
    align: para.align || basePara.align || null,
    firstLine: para.firstLine ?? basePara.firstLine ?? null,
    lineHeight: para.lineHeight ?? basePara.lineHeight ?? null,
    lineSpacingPoints: para.lineSpacingPoints ?? basePara.lineSpacingPoints ?? null,
    lineSpacingRule: para.lineSpacingRule ?? basePara.lineSpacingRule ?? null,
    spaceBefore: para.spaceBefore ?? basePara.spaceBefore ?? null,
    spaceAfter: para.spaceAfter ?? basePara.spaceAfter ?? null,
  };
}

function detectHeadingNumberScheme(texts) {
  if (!texts.length) return '';
  const patterns = [
    ['chinese_chapter', /^第[一二三四五六七八九十百\d]+章\s*\S/, '第X章（如「第一章 概述」）'],
    ['chinese_enum', /^[一二三四五六七八九十]+[、.．]\s*\S/, '中文数字序号（如「一、」「二、」）'],
    ['paren_chinese', /^[（(][一二三四五六七八九十]+[)）]\s*\S/, '括号中文序号（如「（一）」「（二）」）'],
    ['dotted_multi', /^\d+\.\d+\.\d+\s*\S/, '三级点分阿拉伯序号（如「1.1.1」）'],
    ['dotted_two', /^\d+\.\d+(?!\.)\s*\S/, '二级点分阿拉伯序号（如「1.1」「1.2」）'],
    ['arabic_dot', /^\d+[.、．]\s*\S/, '阿拉伯数字序号（如「1.」「2.」）'],
    ['article', /^第[一二三四五六七八九十百\d]+条\s*\S/, '条款编号（如「第一条」）'],
  ];
  for (const [, regex, desc] of patterns) {
    const hits = texts.filter(t => regex.test(t)).length;
    if (hits >= Math.ceil(texts.length * 0.5)) return desc;
  }
  return '';
}

function summarizeRoleCluster(roleName, samples, fallback) {
  if (!samples.length) return { spec: fallback, inconsistencies: [] };

  const ffMode = modeOf(samples.map(s => s.fontFamily), fallback.fontFamily);
  const fsMode = modeOf(samples.map(s => s.fontSizePt), fallback.fontSizePt);
  const colMode = modeOf(samples.map(s => s.color), fallback.color);
  const alignMode = modeOf(samples.map(s => s.align), fallback.align);
  const flMode = modeOf(samples.map(s => s.firstLine), fallback.firstLine);
  const lhMode = modeOf(samples.map(s => s.lineHeight), fallback.lineHeight);
  const lspMode = modeOf(samples.map(s => s.lineSpacingPoints), fallback.lineSpacingPoints);
  const lsrMode = modeOf(samples.map(s => s.lineSpacingRule), fallback.lineSpacingRule);
  const sbMode = modeOf(samples.map(s => s.spaceBefore), fallback.spaceBefore);
  const saMode = modeOf(samples.map(s => s.spaceAfter), fallback.spaceAfter);
  const boldRatio = samples.filter(s => s.bold).length / samples.length;

  const inconsistencies = [];
  if (samples.length >= 3) {
    if (ffMode.outliers.length && ffMode.ratio >= 0.55) {
      const driftCount = ffMode.outliers.reduce((s, o) => s + o.count, 0);
      inconsistencies.push(`${roleName}（共 ${samples.length} 处）：检测到 ${driftCount} 处字体偏差（${ffMode.outliers.map(o => o.value).slice(0, 2).join('/')}），已统一归一为主字体「${ffMode.value}」`);
    }
    if (fsMode.outliers.length && fsMode.ratio >= 0.55) {
      const driftCount = fsMode.outliers.reduce((s, o) => s + o.count, 0);
      inconsistencies.push(`${roleName}：检测到 ${driftCount} 处字号不一致（${fsMode.outliers.map(o => `${o.value}pt`).slice(0, 2).join('/')}），已统一归一为 ${fsMode.value}pt`);
    }
    if (flMode.outliers.length && flMode.ratio >= 0.55 && roleName === '正文段落') {
      const driftCount = flMode.outliers.reduce((s, o) => s + o.count, 0);
      inconsistencies.push(`正文段落：检测到 ${driftCount} 处首行缩进不一致，已统一归一为 ${flMode.value ? `首行缩进 ${flMode.value}pt` : '顶格无缩进'}`);
    }
    if (colMode.outliers.length && colMode.ratio >= 0.6) {
      const driftCount = colMode.outliers.reduce((s, o) => s + o.count, 0);
      inconsistencies.push(`${roleName}：检测到 ${driftCount} 处局部颜色漂移（${colMode.outliers.map(o => o.value).slice(0, 2).join('/')}），已统一归一为主色 ${colMode.value}`);
    }
    if (lhMode.outliers.length && lhMode.ratio >= 0.55 && !lspMode.value) {
      const driftCount = lhMode.outliers.reduce((s, o) => s + o.count, 0);
      inconsistencies.push(`${roleName}：检测到 ${driftCount} 处行距微差，已统一归一为 ${lhMode.value} 倍行距`);
    }
  }

  return {
    spec: {
      fontFamily: ffMode.value || fallback.fontFamily,
      fontSizePt: fsMode.value || fallback.fontSizePt,
      color: colMode.value || fallback.color || '#111827',
      bold: boldRatio >= 0.5 ? true : Boolean(fallback.bold),
      align: alignMode.value || fallback.align || 'left',
      firstLine: flMode.value != null ? Number(flMode.value) : (fallback.firstLine ?? 0),
      lineHeight: lspMode.value ? null : (Number(lhMode.value) || fallback.lineHeight || 1.5),
      lineSpacingPoints: lspMode.value ? Number(lspMode.value) : null,
      lineSpacingRule: lspMode.value ? (lsrMode.value || 'exact') : null,
      spaceBefore: sbMode.value != null ? Number(sbMode.value) : (fallback.spaceBefore ?? 0),
      spaceAfter: saMode.value != null ? Number(saMode.value) : (fallback.spaceAfter ?? 6),
    },
    inconsistencies,
  };
}

/**
 * @brief 从已解析的 Word 文档对象深度提取完整的模版特征、分节拓扑、富页眉 Logo 与归一化样式规范。
 */
export function extractTemplateFromDocument(docState, { sourceName = '' } = {}) {
  const layout = normalizeLayout(structuredClone(docState?.layout || {}));
  const topNodes = Array.isArray(docState?.content?.content) ? docState.content.content : [];

  const buckets = {
    title: [],
    subtitle: [],
    h1: [],
    h2: [],
    h3: [],
    body: [],
    caption: [],
  };
  const headingTexts = { h1: [], h2: [], h3: [] };
  const tableSamples = [];
  const sectionBreaks = [];
  let hasToc = false;
  let hasRedHeaderRule = false;
  let coverEndIdx = -1;
  let coverFormFields = [];
  const chapterOutline = [];

  for (let i = 0; i < topNodes.length; i++) {
    const node = topNodes[i];
    if (!node || typeof node !== 'object') continue;
    const attrs = node.attrs || {};

    if (node.type === 'pageBreak') {
      if (attrs.section) {
        sectionBreaks.push({
          afterNodeIndex: i,
          kind: attrs.kind || 'section',
          pageNumberFormat: attrs.section.pageNumberFormat || 'decimal',
          pageNumberStart: attrs.section.pageNumberStart ?? null,
          orientation: attrs.section.orientation || 'portrait',
          columns: attrs.section.columns || 1,
          hasHeader: Boolean(attrs.section.header || extractStoryRichConfig(attrs.section, 'header', 'default').hasLogo),
          hasPageNumber: Boolean(attrs.section.pageNumber),
        });
      }
      if (i <= 10 && coverEndIdx < 0 && !chapterOutline.length && !hasToc) {
        coverEndIdx = i;
      }
      continue;
    }

    if (node.type === 'tableOfContents') {
      hasToc = true;
      continue;
    }

    if (node.type === 'table') {
      const rows = Array.isArray(node.content) ? node.content : [];
      const firstRow = rows[0]?.content || [];
      const isHeaderRow = firstRow.some(c => c.type === 'tableHeader');
      const headerShades = firstRow.map(c => c.attrs?.background || c.attrs?.backgroundColor).filter(Boolean);
      const cellFonts = [];
      const cellSizes = [];
      rows.slice(0, 6).forEach(r => {
        (r.content || []).forEach(cell => {
          (cell.content || []).forEach(p => {
            const m = extractNodeRunMetrics(p, resolveManagedStyleDefaults(layout, 'Normal'));
            if (m.fontFamily) cellFonts.push(m.fontFamily);
            if (m.fontSizePt) cellSizes.push(m.fontSizePt);
          });
        });
      });

      // 识别封面/文首双列或四列元信息表单表（如「版本 / 编写人 / 审核日期 / 项目编号」）
      if (i <= 8 && !chapterOutline.length && rows.length >= 2 && rows.length <= 10 && firstRow.length >= 2 && firstRow.length <= 4) {
        const labels = [];
        for (const r of rows) {
          const cells = r.content || [];
          if (cells.length === 2 || cells.length === 4) {
            const c0 = extractNodeText(cells[0]).replace(/[:：\s]+$/g, '').trim();
            if (c0 && c0.length <= 14) labels.push(c0);
            if (cells.length === 4) {
              const c2 = extractNodeText(cells[2]).replace(/[:：\s]+$/g, '').trim();
              if (c2 && c2.length <= 14) labels.push(c2);
            }
          }
        }
        if (labels.length >= 2 && !coverFormFields.length) {
          coverFormFields = labels.slice(0, 10);
        }
      }

      tableSamples.push({
        tableStyle: attrs.tableStyle || (headerShades.length ? 'clean_classic' : 'TableGrid'),
        headerFill: modeOf(headerShades, null).value,
        hasHeaderRow: isHeaderRow,
        fontFamily: modeOf(cellFonts, '宋体').value,
        fontSizePt: modeOf(cellSizes, 10.5).value,
        cols: firstRow.length || 3,
      });
      continue;
    }

    if (node.type === 'heading' || node.type === 'paragraph') {
      const txt = extractNodeText(node).replace(/\s+/g, ' ').trim();
      const bdrBottom = attrs.paragraphBorders?.bottom;
      if (bdrBottom && /dc2626|c00000|ff0000|e11d48/i.test(String(bdrBottom.color || ''))) {
        hasRedHeaderRule = true;
      }

      let role = 'body';
      let styleKey = 'Normal';
      if (node.type === 'heading') {
        const lvl = Math.min(3, Math.max(1, Number(attrs.level) || 1));
        role = `h${lvl}`;
        styleKey = `Heading${lvl}`;
      } else if (attrs.paragraphStyle === 'title' || (i <= 4 && !buckets.title.length && txt && (attrs.textAlign === 'center' || attrs.wordDistributed) && (parsePtValue(extractNodeRunMetrics(node).fontSizePt) || 0) >= 18)) {
        role = 'title';
        styleKey = 'Title';
      } else if (attrs.paragraphStyle === 'subtitle' || (i <= 5 && buckets.title.length && !buckets.subtitle.length && !chapterOutline.length && txt && attrs.textAlign === 'center' && txt.length <= 60)) {
        role = 'subtitle';
        styleKey = 'Subtitle';
      } else if (txt && attrs.textAlign === 'center' && /^(?:表|图|Table|Figure|Fig\.)\s*\d+/i.test(txt) && txt.length <= 80) {
        role = 'caption';
        styleKey = 'Caption';
      }

      if (!txt) continue;

      const defaults = resolveManagedStyleDefaults(layout, styleKey);
      const runMetrics = extractNodeRunMetrics(node, defaults);
      const sample = {
        fontFamily: runMetrics.fontFamily,
        fontSizePt: runMetrics.fontSizePt,
        color: runMetrics.color,
        bold: runMetrics.bold,
        align: attrs.wordDistributed ? 'distributed' : (attrs.textAlign || defaults.align || (role === 'body' ? 'justify' : 'left')),
        firstLine: attrs.firstLine != null ? Math.round(Number(attrs.firstLine)) : (defaults.firstLine != null ? Math.round(Number(defaults.firstLine)) : null),
        lineHeight: attrs.lineHeight != null ? Number(attrs.lineHeight) : defaults.lineHeight,
        lineSpacingPoints: attrs.lineSpacingPoints != null ? Number(attrs.lineSpacingPoints) : defaults.lineSpacingPoints,
        lineSpacingRule: attrs.lineSpacingRule || defaults.lineSpacingRule,
        spaceBefore: attrs.spaceBefore != null ? Math.round(Number(attrs.spaceBefore)) : defaults.spaceBefore,
        spaceAfter: attrs.spaceAfter != null ? Math.round(Number(attrs.spaceAfter)) : defaults.spaceAfter,
      };
      buckets[role].push(sample);

      if (role === 'h1' || role === 'h2' || role === 'h3') {
        headingTexts[role].push(txt);
        if (chapterOutline.length < 18 && (role === 'h1' || role === 'h2')) {
          chapterOutline.push(`${role === 'h2' ? '  ' : ''}${txt.slice(0, 42)}`);
        }
      }
    }
  }

  const titleRes = summarizeRoleCluster('文档主标题', buckets.title, {
    fontFamily: '黑体', fontSizePt: 22, color: '#111827', bold: true, align: 'center', firstLine: 0, lineHeight: 1.35, spaceBefore: 12, spaceAfter: 12,
  });
  const subtitleRes = summarizeRoleCluster('副标题', buckets.subtitle, {
    fontFamily: '楷体', fontSizePt: 13, color: '#374151', bold: false, align: 'center', firstLine: 0, lineHeight: 1.4, spaceBefore: 0, spaceAfter: 14,
  });
  const h1Res = summarizeRoleCluster('一级标题', buckets.h1, {
    fontFamily: '黑体', fontSizePt: 16, color: '#111827', bold: true, align: 'left', firstLine: 0, lineHeight: 1.4, spaceBefore: 14, spaceAfter: 6,
  });
  const h2Res = summarizeRoleCluster('二级标题', buckets.h2, {
    fontFamily: '黑体', fontSizePt: 14, color: '#111827', bold: true, align: 'left', firstLine: 0, lineHeight: 1.4, spaceBefore: 10, spaceAfter: 4,
  });
  const h3Res = summarizeRoleCluster('三级标题', buckets.h3, {
    fontFamily: '黑体', fontSizePt: 12, color: '#111827', bold: true, align: 'left', firstLine: 0, lineHeight: 1.45, spaceBefore: 6, spaceAfter: 3,
  });
  const bodyRes = summarizeRoleCluster('正文段落', buckets.body, {
    fontFamily: resolveManagedStyleDefaults(layout, 'Normal').fontFamily || '宋体',
    fontSizePt: resolveManagedStyleDefaults(layout, 'Normal').fontSizePt || 12,
    color: '#111827',
    bold: false,
    align: 'justify',
    firstLine: 24,
    lineHeight: 1.5,
    spaceBefore: 0,
    spaceAfter: 6,
  });
  const captionRes = summarizeRoleCluster('图表题注', buckets.caption, {
    fontFamily: bodyRes.spec.fontFamily, fontSizePt: 10.5, color: '#111827', bold: true, align: 'center', firstLine: 0, lineHeight: 1.35, spaceBefore: 4, spaceAfter: 4,
  });

  const tableStyleMode = modeOf(tableSamples.map(t => t.tableStyle), 'clean_classic');
  const tableFillMode = modeOf(tableSamples.map(t => t.headerFill), null);
  const tableFontMode = modeOf(tableSamples.map(t => t.fontFamily), bodyRes.spec.fontFamily);
  const tableSizeMode = modeOf(tableSamples.map(t => t.fontSizePt), 10.5);
  const tableInconsistencies = [];
  if (tableSamples.length >= 2 && tableStyleMode.outliers.length && tableStyleMode.ratio >= 0.5) {
    tableInconsistencies.push(`文档表格（共 ${tableSamples.length} 张）：检测到表格样式与字号局部不统一，已归一为主表格风格「${tableStyleMode.value}」（${tableFontMode.value} ${tableSizeMode.value}pt）`);
  }

  const inconsistenciesOptimized = [
    ...titleRes.inconsistencies,
    ...h1Res.inconsistencies,
    ...h2Res.inconsistencies,
    ...h3Res.inconsistencies,
    ...bodyRes.inconsistencies,
    ...tableInconsistencies,
  ];

  const headerRich = extractStoryRichConfig(layout, 'header', 'default');
  const footerRich = extractStoryRichConfig(layout, 'footer', 'default');

  const numberingScheme = {
    h1: detectHeadingNumberScheme(headingTexts.h1),
    h2: detectHeadingNumberScheme(headingTexts.h2),
    h3: detectHeadingNumberScheme(headingTexts.h3),
  };

  const rawTitle = String(sourceName || docState?.title || '自定义模版')
    .replace(/\.(?:doc[xm]?|rtf|odt|pdf|txt)$/i, '')
    .replace(/[_\-\s]*(?:v\d+(?:\.\d+)*|\d{6,8}|定稿|终稿|副本)$/i, '')
    .trim();
  const suggestedName = rawTitle ? `${rawTitle.slice(0, 24)}模版` : '企业标准文档模版';

  const styleSpec = {
    title: titleRes.spec,
    subtitle: subtitleRes.spec,
    h1: h1Res.spec,
    h2: h2Res.spec,
    h3: h3Res.spec,
    body: bodyRes.spec,
    caption: captionRes.spec,
    numberingScheme,
    table: {
      style: tableStyleMode.value || 'clean_classic',
      headerFill: tableFillMode.value || null,
      fontFamily: tableFontMode.value || bodyRes.spec.fontFamily,
      fontSizePt: tableSizeMode.value || 10.5,
    },
  };

  const structureBlueprint = {
    hasCoverPage: coverEndIdx >= 0 || coverFormFields.length > 0 || Boolean(layout.differentFirstPage && buckets.title.length),
    hasRedHeaderRule,
    coverFormFields,
    hasToc,
    sectionCount: sectionBreaks.length + 1,
    sections: sectionBreaks,
    hasHeaderLogo: Boolean(headerRich.hasLogo),
    headerText: layout.header || headerRich.text || '',
    headerIncludeChapter: Boolean(headerRich.includeChapter),
    footerText: layout.footer || footerRich.text || '',
    pageNumber: layout.pageNumber || '',
    pageNumberFormat: layout.pageNumberFormat || 'decimal',
    pageNumberStyle: footerRich.pageNumberStyle || headerRich.pageNumberStyle || 'plain',
    differentFirstPage: Boolean(layout.differentFirstPage),
    chapterOutline,
  };

  const draft = {
    name: suggestedName,
    badge: hasRedHeaderRule ? '公文红头' : structureBlueprint.hasHeaderLogo ? '含徽标版式' : hasToc ? '标准长文' : '精排模版',
    description: buildDefaultTemplateDescription(layout, styleSpec, structureBlueprint),
    sourceFileName: sourceName || docState?.title || '',
    defaultOpenMode: 'blank_styled', // 'blank_styled' | 'with_skeleton'
    layout,
    nativeStyles: docState?.nativeStyles || null,
    nativeTheme: docState?.nativeTheme || null,
    styleSpec,
    structureBlueprint,
    inconsistenciesOptimized,
    aiCustomGuidance: '',
  };
  draft.starterContent = buildTemplateStarterContent(draft);
  draft.aiRules = compileTemplateAiRules(draft);
  return draft;
}

function buildDefaultTemplateDescription(layout, styleSpec, bp) {
  const parts = [
    `${layout.size || 'A4'}${layout.orientation === 'landscape' ? '横向' : ''}`,
    `正文${styleSpec.body.fontFamily} ${styleSpec.body.fontSizePt}pt`,
    `标题${styleSpec.h1.fontFamily} ${styleSpec.h1.fontSizePt}pt`,
  ];
  if (bp.hasHeaderLogo) parts.push('含原版页眉徽标');
  else if (bp.headerText) parts.push('含页眉');
  if (bp.hasCoverPage) parts.push('含封面规范');
  if (bp.hasToc) parts.push('含目录规范');
  return parts.join(' · ');
}

function formatRoleRuleLine(label, s, extra = '') {
  if (!s) return '';
  const spacing = s.lineSpacingPoints
    ? `lineSpacingPoints:${s.lineSpacingPoints}, lineSpacingRule:"${s.lineSpacingRule || 'exact'}"`
    : `lineHeight:${s.lineHeight || 1.5}`;
  return `- ${label}：fontFamily:"${s.fontFamily}", fontSize:"${s.fontSizePt}pt", color:"${s.color || '#111827'}", bold:${Boolean(s.bold)}, align:"${s.align || 'left'}", firstLine:${s.firstLine || 0}, ${spacing}, spaceBefore:${s.spaceBefore || 0}, spaceAfter:${s.spaceAfter || 0}${extra ? `（${extra}）` : ''}`;
}

/**
 * @brief 将系统模版的精确版式、页眉徽标保护、分节拓扑、各级字号行距与结构规范编译为 AI 智能体强制排版指令。
 */
export function compileTemplateAiRules(tpl) {
  const layout = tpl?.layout || {};
  const m = layout.margins || {};
  const sp = tpl?.styleSpec || {};
  const bp = tpl?.structureBlueprint || {};
  const lines = [
    `【当前激活已训练的专属系统模版：「${tpl?.name || '自定义模版'}」—— 必须与原模版保持高度一致】`,
    '1. 页面版式与原版页眉徽标锁定规则：',
    `   - 纸张与边距：${layout.size || 'A4'} ${layout.orientation === 'landscape' ? '横向' : '纵向'}，页边距 { top:${m.top ?? 25.4}, bottom:${m.bottom ?? 25.4}, left:${m.left ?? 31.8}, right:${m.right ?? 31.8} } (mm)，首页不同 differentFirstPage:${Boolean(layout.differentFirstPage)}，页码位置:${layout.pageNumber || '无'}（格式:${bp.pageNumberFormat || 'decimal'}，样式:${bp.pageNumberStyle || 'plain'}）。`,
  ];

  if (bp.hasHeaderLogo) {
    lines.push('   - 【重要】当前模版页眉已内嵌原版专属徽标/Logo 图片与版式！起草或排版时请保留现有页眉 Logo（切勿传 clearHeaderLogo:true，除非用户明确要求更换页眉图片）；若当前文档尚未套用该版式，仅更新页眉文字而不破坏徽标。');
  } else if (bp.headerText) {
    lines.push(`   - 页眉规范：默认页眉文字风格参考「${bp.headerText.slice(0, 36)}」（可根据用户当前文档新主题同步替换为对应标题文字，或保持企业固定台头）。`);
  }

  lines.push(
    '2. 经模版训练归一化后的各级精确排版参数（调用 word_insert_section / word_format_blocks 时严格按以下数值传入）：',
    formatRoleRuleLine('文档主标题 (title)', sp.title, bp.hasRedHeaderRule ? '搭配公文双红底线 borderBottom:"double:#dc2626"' : ''),
    formatRoleRuleLine('副标题/元信息 (subtitle)', sp.subtitle),
    formatRoleRuleLine('一级标题 (heading level:1)', sp.h1, sp.numberingScheme?.h1 ? `序号体系：${sp.numberingScheme.h1}` : ''),
    formatRoleRuleLine('二级标题 (heading level:2)', sp.h2, sp.numberingScheme?.h2 ? `序号体系：${sp.numberingScheme.h2}` : ''),
    formatRoleRuleLine('三级标题 (heading level:3)', sp.h3, sp.numberingScheme?.h3 ? `序号体系：${sp.numberingScheme.h3}` : ''),
    formatRoleRuleLine('正文段落 (paragraph)', sp.body),
    formatRoleRuleLine('图表题注 (caption)', sp.caption),
    `- 表格规范 (word_insert_table / word_format_table)：优先使用 style:"${sp.table?.style || 'clean_classic'}"，单元格字体 ${sp.table?.fontFamily || sp.body?.fontFamily || '宋体'} ${sp.table?.fontSizePt || 10.5}pt${sp.table?.headerFill ? `，表头底色 ${sp.table.headerFill}` : ''}。`,
  );

  const structHints = [];
  if (bp.hasCoverPage) {
    structHints.push(`原模版包含独立首页封面区${bp.coverFormFields?.length ? `（含「${bp.coverFormFields.join(' / ')}」对齐信息表，可使用 style:"cover_form" 或双列细线表重现）` : ''}`);
  }
  if (bp.hasToc) {
    structHints.push('原模版包含自动目录（起草完整多章节文档时应调用 word_insert_toc 插入原生目录并保持独立分页）');
  }
  if (bp.sectionCount > 1 && bp.sections?.length) {
    structHints.push(`原模版采用 ${bp.sectionCount} 节分节结构（含独立页码格式切换：${bp.sections.map(s => s.pageNumberFormat).join(' → ')} → ${bp.pageNumberFormat}），起草完整长文档时可调用 word_manage_pagination(action:"section_break") 复刻分节页码体系`);
  }
  if (bp.chapterOutline?.length) {
    structHints.push(`原模版典型章节骨架参考（请按用户实际主题拟定新章节内容，严禁照抄原模版旧业务文本）：\n     ${bp.chapterOutline.slice(0, 10).join(' | ')}`);
  }
  if (structHints.length) {
    lines.push('3. 模版文档结构与组件复刻指引：', ...structHints.map(h => `   - ${h}`));
  }
  if (tpl?.aiCustomGuidance?.trim()) {
    lines.push(`4. AI 模版整理补充规范：\n   ${tpl.aiCustomGuidance.trim()}`);
  }
  return lines.filter(Boolean).join('\n');
}

function makeStyledParagraphJSON(text, spec = {}, extraAttrs = {}) {
  const tsAttrs = {};
  if (spec.fontFamily) tsAttrs.fontFamily = spec.fontFamily;
  if (spec.fontSizePt) tsAttrs.fontSize = `${spec.fontSizePt}pt`;
  if (spec.color) tsAttrs.color = spec.color;
  const marks = [];
  if (spec.bold) marks.push({ type: 'bold' });
  if (Object.keys(tsAttrs).length) marks.push({ type: 'textStyle', attrs: tsAttrs });

  const attrs = {
    ...(spec.align === 'distributed'
      ? { textAlign: 'justify', wordDistributed: true }
      : (spec.align ? { textAlign: spec.align } : {})),
    ...(spec.firstLine ? { firstLine: spec.firstLine } : {}),
    ...(spec.lineSpacingPoints
      ? { lineSpacingPoints: spec.lineSpacingPoints, lineSpacingRule: spec.lineSpacingRule || 'exact' }
      : (spec.lineHeight ? { lineHeight: String(spec.lineHeight) } : {})),
    ...(spec.spaceBefore ? { spaceBefore: spec.spaceBefore } : {}),
    ...(spec.spaceAfter != null ? { spaceAfter: spec.spaceAfter } : {}),
    ...extraAttrs,
  };

  return {
    type: 'paragraph',
    attrs,
    ...(text ? { content: [{ type: 'text', text, ...(marks.length ? { marks } : {}) }] } : {}),
  };
}

function makeStyledHeadingJSON(text, level, spec = {}) {
  const tsAttrs = {};
  if (spec.fontFamily) tsAttrs.fontFamily = spec.fontFamily;
  if (spec.fontSizePt) tsAttrs.fontSize = `${spec.fontSizePt}pt`;
  if (spec.color) tsAttrs.color = spec.color;
  const marks = [{ type: 'bold' }];
  if (Object.keys(tsAttrs).length) marks.push({ type: 'textStyle', attrs: tsAttrs });
  return {
    type: 'heading',
    attrs: {
      level,
      ...(spec.align && spec.align !== 'left' ? { textAlign: spec.align } : {}),
      ...(spec.spaceBefore != null ? { spaceBefore: spec.spaceBefore } : {}),
      ...(spec.spaceAfter != null ? { spaceAfter: spec.spaceAfter } : {}),
    },
    content: [{ type: 'text', text, marks }],
  };
}

/**
 * @brief 为模版生成干净无旧业务脏文本的结构骨架节点（保留封面红头线、封面元信息表字段名、目录与首章样式）。
 */
export function buildTemplateStarterContent(tpl) {
  const sp = tpl?.styleSpec || {};
  const bp = tpl?.structureBlueprint || {};
  const nodes = [];

  if (bp.hasCoverPage || bp.hasRedHeaderRule) {
    const bdr = bp.hasRedHeaderRule
      ? { paragraphBorders: { bottom: { style: 'double', size: 12, space: 6, color: 'dc2626' } } }
      : {};
    nodes.push(makeStyledParagraphJSON(tpl?.name?.replace(/模版$/, '') || '文档标题', sp.title, { paragraphStyle: 'title', ...bdr }));
    if (sp.subtitle) {
      nodes.push(makeStyledParagraphJSON('副标题或版本说明', sp.subtitle, { paragraphStyle: 'subtitle' }));
    }
    if (Array.isArray(bp.coverFormFields) && bp.coverFormFields.length >= 2) {
      const rows = bp.coverFormFields.slice(0, 6).map(label => ({
        type: 'tableRow',
        content: [
          {
            type: 'tableCell',
            attrs: { colwidth: [150] },
            content: [makeStyledParagraphJSON(`${label}：`, { ...sp.body, bold: true, align: 'right', firstLine: 0, spaceAfter: 2 })],
          },
          {
            type: 'tableCell',
            attrs: { colwidth: [300] },
            content: [makeStyledParagraphJSON('', { ...sp.body, align: 'left', firstLine: 0, spaceAfter: 2 })],
          },
        ],
      }));
      nodes.push({
        type: 'table',
        attrs: { tableStyle: 'PlainTable1', tableAlign: 'center' },
        content: rows,
      });
    }
    if (bp.hasToc || bp.hasCoverPage) {
      nodes.push({ type: 'pageBreak', attrs: { kind: 'page' } });
    }
  }

  if (bp.hasToc) {
    nodes.push({ type: 'tableOfContents', attrs: { settings: { title: '目  录', levels: 3, pageNumbers: true, rightAligned: true, leader: 'dot', hyperlinks: true } } });
    nodes.push({ type: 'pageBreak', attrs: { kind: 'page' } });
  }

  const h1Prefix = /第X章/.test(sp.numberingScheme?.h1 || '')
    ? '第一章 '
    : /中文数字/.test(sp.numberingScheme?.h1 || '')
      ? '一、'
      : /阿拉伯/.test(sp.numberingScheme?.h1 || '')
        ? '1. '
        : '';
  nodes.push(makeStyledHeadingJSON(`${h1Prefix}章节标题`, 1, sp.h1));
  nodes.push(makeStyledParagraphJSON('', sp.body));
  return nodes;
}

/**
 * @brief 调用当前配置的 AI 模型对提取的模版特征做进一步智能整理、异常格式收敛确认与文体规范提炼（无模型配置时平滑退回离线确定性结果）。
 */
export async function refineTemplateWithAi({ desktop, endpoint, draft, userInstruction = '', signal }) {
  if (!desktop || !endpoint) return draft;

  const compactPayload = {
    sourceFileName: draft.sourceFileName,
    currentSuggestedName: draft.name,
    pageSetup: {
      size: draft.layout?.size,
      orientation: draft.layout?.orientation,
      margins: draft.layout?.margins,
      differentFirstPage: draft.layout?.differentFirstPage,
      hasHeaderLogo: draft.structureBlueprint?.hasHeaderLogo,
      headerText: draft.structureBlueprint?.headerText,
      pageNumber: draft.structureBlueprint?.pageNumber,
      pageNumberFormat: draft.structureBlueprint?.pageNumberFormat,
    },
    extractedStyleSpec: draft.styleSpec,
    detectedInconsistencies: draft.inconsistenciesOptimized,
    structureBlueprint: {
      hasCoverPage: draft.structureBlueprint?.hasCoverPage,
      hasRedHeaderRule: draft.structureBlueprint?.hasRedHeaderRule,
      coverFormFields: draft.structureBlueprint?.coverFormFields,
      hasToc: draft.structureBlueprint?.hasToc,
      sectionCount: draft.structureBlueprint?.sectionCount,
      chapterOutline: draft.structureBlueprint?.chapterOutline?.slice(0, 12),
    },
  };

  const messages = [
    {
      role: 'system',
      content: [
        '你是专业的 Microsoft Word 模版样式架构师。用户导入了一份历史 Word 文档用于「模版训练」。',
        '请仔细审查系统已统计提取的物理排版参数（extractedStyleSpec）与检测到的局部不一致项（detectedInconsistencies）：',
        '1. 保持与原文档整体格式高度一致（严禁擅自更改原文档原本统一的字体、字号、页边距、标题色彩或页眉版式）；',
        '2. 对少量偶发不一致或明显不合理的细微异常（如个别字号跳跃、意外粘贴的杂色、行距段距轻微冲突）做合理微调收敛；',
        '3. 提炼该模版的文体特征、标题层级序号规律、表格与结构撰写规范（aiCustomGuidance，控制在 180 字以内，精确可执行，绝不包含原文档具体业务数据）。',
        '请严格只输出一个合法 JSON 对象（不要包裹无关解释）：',
        '{"name":"简明专业的模版名","badge":"4~6字标签","description":"一句话版式摘要","stylePatches":{"body":{"firstLine":24},"h1":{}},"extraOptimizationNotes":["已优化的格式细节说明"],"aiCustomGuidance":"针对该模版生成新文档时的结构与排版补充规范"}',
      ].join('\n'),
    },
    {
      role: 'user',
      content: `【历史文档提取特征】\n${JSON.stringify(compactPayload, null, 2)}${userInstruction ? `\n\n【用户附加要求】\n${userInstruction}` : ''}`,
    },
  ];

  const raw = await runApiStream(desktop, endpoint, messages, { fastMode: true, signal });
  const cleaned = String(raw || '').trim();
  const jsonMatch = cleaned.match(/\{[\s\S]*\}/);
  if (!jsonMatch) return draft;

  let parsed;
  try {
    parsed = JSON.parse(jsonMatch[0]);
  } catch {
    return draft;
  }

  const next = structuredClone(draft);
  if (typeof parsed.name === 'string' && parsed.name.trim()) {
    next.name = parsed.name.trim().slice(0, 48);
  }
  if (typeof parsed.badge === 'string' && parsed.badge.trim()) {
    next.badge = parsed.badge.trim().slice(0, 12);
  }
  if (typeof parsed.description === 'string' && parsed.description.trim()) {
    next.description = parsed.description.trim().slice(0, 160);
  }
  if (parsed.stylePatches && typeof parsed.stylePatches === 'object') {
    for (const role of ['title', 'subtitle', 'h1', 'h2', 'h3', 'body', 'caption', 'table']) {
      const patch = parsed.stylePatches[role];
      if (patch && typeof patch === 'object' && next.styleSpec[role]) {
        for (const [k, v] of Object.entries(patch)) {
          if (v !== undefined && v !== null && v !== '') {
            next.styleSpec[role][k] = v;
          }
        }
      }
    }
  }
  if (Array.isArray(parsed.extraOptimizationNotes)) {
    for (const note of parsed.extraOptimizationNotes) {
      const s = String(note || '').trim();
      if (s && !next.inconsistenciesOptimized.includes(s)) {
        next.inconsistenciesOptimized.push(s);
      }
    }
  }
  if (typeof parsed.aiCustomGuidance === 'string' && parsed.aiCustomGuidance.trim()) {
    next.aiCustomGuidance = parsed.aiCustomGuidance.trim().slice(0, 500);
  }
  next.aiOrganized = true;
  next.starterContent = buildTemplateStarterContent(next);
  next.aiRules = compileTemplateAiRules(next);
  return next;
}

/**
 * @brief 基于已保存的系统模版创建一份完整继承页面版式、页眉徽标、原生样式表、主题与默认段落格式的新 Word 文档。
 */
export function createDocumentFromSystemTemplate(tpl, docTitle = '文档1', { useSkeleton } = {}) {
  const layout = normalizeLayout(structuredClone(tpl?.layout || {}));
  // 同步正文主样式到 defaultTextFormat，使手动输入也天然沿用模版正文字体字号
  const bodySpec = tpl?.styleSpec?.body;
  if (bodySpec?.fontFamily || bodySpec?.fontSizePt) {
    layout.defaultTextFormat = {
      ...(layout.defaultTextFormat || {}),
      ...(bodySpec.fontFamily ? { fontFamily: bodySpec.fontFamily } : {}),
      ...(bodySpec.fontSizePt ? { fontSize: bodySpec.fontSizePt } : {}),
    };
  }
  const wantSkeleton = useSkeleton !== undefined
    ? Boolean(useSkeleton)
    : tpl?.defaultOpenMode === 'with_skeleton';
  const contentNodes = wantSkeleton && Array.isArray(tpl?.starterContent) && tpl.starterContent.length
    ? structuredClone(tpl.starterContent)
    : [makeStyledParagraphJSON('', bodySpec || {})];

  const doc = makeDocument(docTitle, contentNodes, layout);
  if (tpl?.nativeStyles) doc.nativeStyles = tpl.nativeStyles;
  if (tpl?.nativeTheme) doc.nativeTheme = structuredClone(tpl.nativeTheme);
  doc.systemTemplateId = tpl?.id || '';
  doc.systemTemplateName = tpl?.name || '';
  return doc;
}

/**
 * @brief 将已保存的系统模版包装为 AI 助手可直接选用和 `/模版名` 斜杠唤起的动态排版技能。
 */
export function systemTemplateToSkill(tpl) {
  const cleanName = String(tpl?.name || '系统模版').trim();
  const slashToken = cleanName.replace(/\s+/g, '');
  return {
    id: `tpl:${tpl.id}`,
    templateId: tpl.id,
    isSystemTemplate: true,
    slash: `/${slashToken}`,
    name: cleanName,
    badge: tpl?.badge || '系统模版',
    description: tpl?.description || '已训练保存的自定义 Word 系统模版',
    rules: tpl?.aiRules || compileTemplateAiRules(tpl),
    template: tpl,
  };
}
