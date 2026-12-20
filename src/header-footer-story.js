/** @file header-footer-story.js
 *  @brief 原生 Word 页眉/页脚（w:hdr / w:ftr）富媒体图文混排构建器。
 *  @details 支持在页眉或页脚中嵌入 Logo 图片/矢量光栅图、左图右文双栏布局、底部分隔细线与动态页码域（PAGE），
 *           同时与 page-appearance.js 多页画布渲染及 word-sections.js / word-format.js 的 OOXML .docx 导入导出保持 1:1 双向无损兼容。
 */

const NIL_BORDER = { style: 'nil', size: 0, space: 0, color: 'auto' };
const RULE_BORDER = { style: 'single', size: 6, space: 2, color: 'cbd5e1' };

/**
 * @brief 识别并剥离 AI 或用户输入中误写的文本域占位符（如 "第 {PAGE} 页 共 {NUMPAGES} 页"、"{{PAGE}}"、"{STYLEREF}"），
 *        自动映射为真实动态 Word 域开关，彻底杜绝字面量 "{PAGE}" 与动态页码重复拼接。
 */
function sanitizeStoryFieldTokens(rawStr) {
  let s = String(rawStr ?? '');
  let hasPage = false;
  let hasNumPages = false;
  let hasStyleRef = false;

  const fullXofY = /第\s*(?:\{+\s*PAGE\s*\}+|\[\s*PAGE\s*\])\s*页\s*(?:[/／·|\s]|共)*\s*(?:\{+\s*(?:NUMPAGES|SECTIONPAGES)\s*\}+|\[\s*(?:NUMPAGES|SECTIONPAGES)\s*\])\s*页?/gi;
  if (fullXofY.test(s)) {
    hasPage = true;
    hasNumPages = true;
    s = s.replace(fullXofY, '');
  }
  const enXofY = /\bPage\s*(?:\{+\s*PAGE\s*\}+|\[\s*PAGE\s*\])\s*of\s*(?:\{+\s*(?:NUMPAGES|SECTIONPAGES)\s*\}+|\[\s*(?:NUMPAGES|SECTIONPAGES)\s*\])/gi;
  if (enXofY.test(s)) {
    hasPage = true;
    hasNumPages = true;
    s = s.replace(enXofY, '');
  }
  const singlePageZh = /第\s*(?:\{+\s*PAGE\s*\}+|\[\s*PAGE\s*\])\s*页/gi;
  if (singlePageZh.test(s)) {
    hasPage = true;
    s = s.replace(singlePageZh, '');
  }
  if (/\{+\s*(?:NUMPAGES|SECTIONPAGES)\s*\}+|\[\s*(?:NUMPAGES|SECTIONPAGES)\s*\]/i.test(s)) {
    hasNumPages = true;
    hasPage = true;
    s = s.replace(/(?:共\s*)?(?:\{+\s*(?:NUMPAGES|SECTIONPAGES)\s*\}+|\[\s*(?:NUMPAGES|SECTIONPAGES)\s*\])(?:\s*页)?/gi, '');
  }
  if (/\{+\s*PAGE\s*\}+|\[\s*PAGE\s*\]/i.test(s)) {
    hasPage = true;
    s = s.replace(/\{+\s*PAGE\s*\}+|\[\s*PAGE\s*\]/gi, '');
  }
  if (/\{+\s*STYLEREF[^}]*\}+|\[\s*STYLEREF[^\]]*\]/i.test(s)) {
    hasStyleRef = true;
    s = s.replace(/\{+\s*STYLEREF[^}]*\}+|\[\s*STYLEREF[^\]]*\]/gi, '');
  }

  s = s.replace(/^[\s·|—\-/／]+|[\s·|—\-/／]+$/g, '').trim();
  return { text: s, hasPage, hasNumPages, hasStyleRef };
}

function makeStoryTextNodes(str, { fontSize = '9.5pt', color = '#475569', bold = false } = {}) {
  const clean = String(str || '').trim();
  if (!clean) return [];
  const marks = [{ type: 'textStyle', attrs: { fontSize, color } }];
  if (bold) marks.push({ type: 'bold' });
  return [{ type: 'text', text: clean, marks }];
}

function makePageFieldNodes({ prefix = '', style = 'plain', fontSize = '9.5pt', color = '#475569' } = {}) {
  const marks = [{ type: 'textStyle', attrs: { fontSize, color } }];
  const out = [];
  if (prefix) out.push({ type: 'text', text: prefix, marks });
  if (style === 'page_x' || style === 'page_x_of_y') {
    out.push({ type: 'text', text: '第\u00A0', marks });
  }
  out.push({
    type: 'wordField',
    attrs: { instruction: ' PAGE ', value: '1' },
    marks,
  });
  if (style === 'page_x') {
    out.push({ type: 'text', text: '\u00A0页', marks });
  } else if (style === 'page_x_of_y') {
    out.push({ type: 'text', text: '\u00A0页\u00A0共\u00A0', marks });
    out.push({
      type: 'wordField',
      attrs: { instruction: ' NUMPAGES ', value: '1' },
      marks,
    });
    out.push({ type: 'text', text: '\u00A0页', marks });
  }
  return out;
}

function makeStyleRefFieldNodes({ prefix = '', level = 1, fontSize = '9.5pt', color = '#475569' } = {}) {
  const marks = [{ type: 'textStyle', attrs: { fontSize, color } }];
  const out = [];
  if (prefix) out.push({ type: 'text', text: prefix, marks });
  out.push({
    type: 'wordField',
    attrs: { instruction: ` STYLEREF "Heading ${Math.max(1, Math.min(6, Number(level) || 1))}" `, value: '' },
    marks,
  });
  return out;
}

/**
 * @brief 从当前节版式 layout 中提取指定页眉/页脚（default / first / even）的图文结构信息。
 */
export function extractStoryRichConfig(layout = {}, kind = 'header', variant = 'default') {
  const native = layout?.nativeSection || {};
  const story = Array.isArray(native.stories)
    ? native.stories.find(s => s?.kind === kind && s?.variant === variant)
    : null;
  const fallbackText = variant === 'default'
    ? String(layout?.[kind] || '')
    : String(layout?.[`${kind}Variants`]?.[variant]?.text || '');
  const fallbackPage = variant === 'default'
    ? layout?.pageNumber === kind
    : Boolean(layout?.[`${kind}Variants`]?.[variant]?.pageNumber);

  let logoSrc = '';
  let logoWidth = 0;
  let logoHeight = 0;
  let logoAlt = 'Logo';
  let logoPosition = story?.logoPosition || 'left';
  let divider = Boolean(story?.divider);
  let mainText = story?.mainText !== undefined ? String(story.mainText) : fallbackText;
  let rightText = story?.rightText !== undefined ? String(story.rightText) : '';
  let pageNumberStyle = story?.pageNumberStyle || 'plain';
  let includeChapter = Boolean(story?.includeChapter);

  const walk = (nodes, colIdx = null) => {
    if (!Array.isArray(nodes)) return;
    for (const n of nodes) {
      if (!n || typeof n !== 'object') continue;
      if (n.type === 'wordField') {
        const instr = String(n.attrs?.instruction || '').toUpperCase();
        if (instr.includes('NUMPAGES')) pageNumberStyle = 'page_x_of_y';
        if (instr.includes('STYLEREF')) includeChapter = true;
      }
      if (n.type === 'image' && n.attrs?.src && !logoSrc) {
        logoSrc = n.attrs.src;
        logoWidth = Number(n.attrs.width) || 0;
        logoHeight = Number(n.attrs.height) || 24;
        logoAlt = n.attrs.alt || 'Logo';
        if (!story?.logoPosition) {
          if (colIdx === 1) logoPosition = 'right';
          else if (n.attrs?.align === 'center') logoPosition = 'center';
          else logoPosition = 'left';
        }
      }
      if (n.type === 'paragraph' && n.attrs?.paragraphBorders) {
        const b = n.attrs.paragraphBorders;
        if ((kind === 'header' && b.bottom && b.bottom.style !== 'nil') || (kind === 'footer' && b.top && b.top.style !== 'nil')) {
          divider = true;
        }
      }
      if (n.type === 'table') {
        const tb = n.attrs?.wordBorders;
        if (tb && ((kind === 'header' && tb.bottom && tb.bottom.style !== 'nil') || (kind === 'footer' && tb.top && tb.top.style !== 'nil'))) {
          divider = true;
        }
        for (const row of (n.content || [])) {
          (row.content || []).forEach((cell, cIdx) => walk(cell.content, cIdx));
        }
        continue;
      }
      if (Array.isArray(n.content)) walk(n.content, colIdx);
    }
  };

  if (Array.isArray(story?.content)) {
    walk(story.content);
  }

  return {
    hasRichStory: Boolean(story?.content?.length),
    hasLogo: Boolean(logoSrc),
    logoSrc,
    logoWidth,
    logoHeight: logoHeight || 24,
    logoAlt,
    logoPosition,
    divider,
    text: mainText,
    rightText,
    combinedText: story?.text !== undefined ? String(story.text) : fallbackText,
    pageNumber: fallbackPage,
    pageNumberStyle,
    includeChapter,
  };
}

/**
 * @brief 构建页眉/页脚富媒体 ProseMirror 节点树与同步版式补丁（支持 Logo 图片、左图右文双栏无框表、底部分隔线、章节标题 STYLEREF 与页码域）。
 */
export function buildRichHeaderFooterPatch(layout = {}, {
  kind = 'header',
  variant = 'default',
  text,
  rightText,
  align,
  logoSrc,
  logoWidth,
  logoHeight,
  logoAlt = 'Logo',
  logoPosition,
  divider,
  pageNumber,
  pageNumberStyle,
  includeChapter,
  clearLogo = false,
} = {}) {
  const prev = extractStoryRichConfig(layout, kind, variant);

  const effLogoSrc = clearLogo ? '' : (logoSrc !== undefined ? String(logoSrc || '') : prev.logoSrc);
  const effLogoPos = ['left', 'center', 'right'].includes(logoPosition) ? logoPosition : (prev.logoPosition || 'left');
  const parsedLeft = sanitizeStoryFieldTokens(text !== undefined ? String(text ?? '') : prev.text);
  const parsedRight = sanitizeStoryFieldTokens(rightText !== undefined ? String(rightText ?? '') : prev.rightText);
  const effText = parsedLeft.text;
  const effRightText = parsedRight.text;
  const tokenWantsNumPages = parsedLeft.hasNumPages || parsedRight.hasNumPages;
  const tokenWantsPage = parsedLeft.hasPage || parsedRight.hasPage || tokenWantsNumPages;
  const tokenWantsChapter = parsedLeft.hasStyleRef || parsedRight.hasStyleRef;
  const effDivider = divider !== undefined ? Boolean(divider) : (effLogoSrc ? (prev.hasRichStory ? prev.divider : kind === 'header') : prev.divider);
  const effPageNum = pageNumber !== undefined ? Boolean(pageNumber) : (tokenWantsPage || pageNumberStyle ? true : prev.pageNumber);
  const inferredTokenStyle = tokenWantsNumPages ? 'page_x_of_y' : (tokenWantsPage ? 'page_x' : null);
  const effPageStyle = ['plain', 'page_x', 'page_x_of_y'].includes(pageNumberStyle)
    ? pageNumberStyle
    : (inferredTokenStyle || prev.pageNumberStyle || 'plain');
  const effChapter = includeChapter !== undefined ? Boolean(includeChapter) : (tokenWantsChapter || prev.includeChapter);

  let effH = Number(logoHeight) > 0 ? Math.min(72, Math.max(12, Math.round(Number(logoHeight)))) : (prev.logoHeight || 24);
  let effW = Number(logoWidth) > 0 ? Math.round(Number(logoWidth)) : prev.logoWidth;
  if (effLogoSrc) {
    if (effW > 0 && prev.logoHeight > 0 && logoHeight !== undefined && logoWidth === undefined) {
      effW = Math.max(12, Math.round(effH * (prev.logoWidth / prev.logoHeight)));
    }
    if (!(effW > 0)) effW = effH;
    if (effW > 240) {
      const r = 240 / effW;
      effW = 240;
      effH = Math.max(12, Math.round(effH * r));
    }
  }

  const combinedText = [effText.trim(), effRightText.trim()].filter(Boolean).join('  ');
  const needsRichContent = Boolean(
    effLogoSrc || effRightText.trim() || effDivider || effChapter
    || (Boolean(effText.trim()) && effPageNum)
    || (effPageNum && effPageStyle !== 'plain') || (align && align !== 'left')
  );

  const native = layout?.nativeSection || {};
  const otherStories = (Array.isArray(native.stories) ? native.stories : [])
    .filter(s => !(s?.kind === kind && s?.variant === variant));

  const prevKindVariants = {
    default: { text: String(layout?.[kind] || ''), pageNumber: layout?.pageNumber === kind },
    first: { text: '', pageNumber: false, ...(layout?.[`${kind}Variants`]?.first || {}) },
    even: { text: '', pageNumber: false, ...(layout?.[`${kind}Variants`]?.even || {}) },
  };
  prevKindVariants[variant] = { text: combinedText, pageNumber: effPageNum };

  const nextPageNumberSetting = variant === 'default'
    ? (effPageNum ? kind : (layout?.pageNumber === kind ? '' : (layout?.pageNumber || '')))
    : (layout?.pageNumber || '');

  if (!needsRichContent) {
    const nextNative = {
      ...native,
      stories: otherStories,
      variants: {
        ...(native.variants || {}),
        [`${kind}Variants`]: prevKindVariants,
      },
      baseline: {
        ...(native.baseline || {}),
        ...(variant === 'default' ? { [kind]: combinedText, pageNumber: nextPageNumberSetting } : {}),
      },
    };
    return {
      ...(variant === 'default' ? { [kind]: combinedText, pageNumber: nextPageNumberSetting } : {}),
      [`${kind}Variants`]: prevKindVariants,
      nativeSection: nextNative,
    };
  }

  const imageNode = effLogoSrc
    ? {
        type: 'image',
        attrs: {
          src: effLogoSrc,
          width: effW,
          height: effH,
          alt: logoAlt || prev.logoAlt || 'Logo',
          objectName: logoAlt || 'HeaderLogo',
        },
      }
    : null;

  const useTwoColTable = (Boolean(imageNode) && effLogoPos !== 'center' && Boolean(effText.trim() || effRightText.trim() || effPageNum || effChapter))
    || (!imageNode && Boolean(effText.trim()) && Boolean(effRightText.trim() || effPageNum || effChapter));

  let content = [];
  if (useTwoColTable) {
    let leftInline = [];
    let rightInline = [];

    if (imageNode && effLogoPos === 'left') {
      leftInline.push(imageNode);
      if (effText.trim() && (effRightText.trim() || effChapter)) {
        leftInline.push(...makeStoryTextNodes(`  ${effText.trim()}`, { bold: true, color: '#334155' }));
        if (effRightText.trim()) rightInline.push(...makeStoryTextNodes(effRightText.trim()));
      } else if (effRightText.trim()) {
        rightInline.push(...makeStoryTextNodes(effRightText.trim()));
      } else if (effText.trim()) {
        rightInline.push(...makeStoryTextNodes(effText.trim()));
      }
      if (effChapter) {
        rightInline.push(...makeStyleRefFieldNodes({ prefix: rightInline.length ? '  ·  ' : '' }));
      }
      if (effPageNum) {
        rightInline.push(...makePageFieldNodes({ prefix: rightInline.length ? '  ·  ' : '', style: effPageStyle }));
      }
    } else if (imageNode && effLogoPos === 'right') {
      const leftLabel = effText.trim() || effRightText.trim();
      if (leftLabel) leftInline.push(...makeStoryTextNodes(leftLabel));
      if (effChapter) leftInline.push(...makeStyleRefFieldNodes({ prefix: leftInline.length ? '  ·  ' : '' }));
      if (effPageNum) leftInline.push(...makePageFieldNodes({ prefix: leftInline.length ? '  ·  ' : '', style: effPageStyle }));
      if (effText.trim() && effRightText.trim()) {
        rightInline.push(...makeStoryTextNodes(`${effRightText.trim()}  `));
      }
      rightInline.push(imageNode);
    } else {
      leftInline.push(...makeStoryTextNodes(effText.trim()));
      if (effRightText.trim()) rightInline.push(...makeStoryTextNodes(effRightText.trim()));
      if (effChapter) rightInline.push(...makeStyleRefFieldNodes({ prefix: rightInline.length ? '  ·  ' : '' }));
      if (effPageNum) rightInline.push(...makePageFieldNodes({ prefix: rightInline.length ? '  ·  ' : '', style: effPageStyle }));
    }

    const tblBorders = {
      top: kind === 'footer' && effDivider ? RULE_BORDER : NIL_BORDER,
      bottom: kind === 'header' && effDivider ? RULE_BORDER : NIL_BORDER,
      left: NIL_BORDER,
      right: NIL_BORDER,
      insideH: NIL_BORDER,
      insideV: NIL_BORDER,
    };

    content = [{
      type: 'table',
      attrs: {
        nativeTable: true,
        layout: 'fixed',
        explicitLayout: 'fixed',
        preferredWidth: { value: 100, unit: 'pct' },
        alignment: 'center',
        cellMargins: { top: kind === 'footer' && effDivider ? 4 : 0, right: 2, bottom: kind === 'header' && effDivider ? 4 : 0, left: 2 },
        wordBorders: tblBorders,
      },
      content: [{
        type: 'tableRow',
        attrs: { cantSplit: true },
        content: [
          {
            type: 'tableCell',
            attrs: {
              colspan: 1,
              rowspan: 1,
              colwidth: [335],
              verticalAlign: 'center',
              wordBorders: { top: NIL_BORDER, bottom: NIL_BORDER, left: NIL_BORDER, right: NIL_BORDER },
            },
            content: [{
              type: 'paragraph',
              attrs: { textAlign: 'left', spaceBefore: 0, spaceAfter: 0, lineHeight: 1.15 },
              ...(leftInline.length ? { content: leftInline } : {}),
            }],
          },
          {
            type: 'tableCell',
            attrs: {
              colspan: 1,
              rowspan: 1,
              colwidth: [215],
              verticalAlign: 'center',
              wordBorders: { top: NIL_BORDER, bottom: NIL_BORDER, left: NIL_BORDER, right: NIL_BORDER },
            },
            content: [{
              type: 'paragraph',
              attrs: { textAlign: 'right', spaceBefore: 0, spaceAfter: 0, lineHeight: 1.15 },
              ...(rightInline.length ? { content: rightInline } : {}),
            }],
          },
        ],
      }],
    }];
  } else {
    const pAlign = align || (imageNode ? effLogoPos : (kind === 'footer' && effPageNum && !effText.trim() ? 'center' : 'left'));
    const inline = [];
    if (imageNode) inline.push(imageNode);
    const labelStr = [effText.trim(), effRightText.trim()].filter(Boolean).join('  ');
    if (labelStr) {
      inline.push(...makeStoryTextNodes(imageNode ? `  ${labelStr}` : labelStr));
    }
    if (effChapter) {
      inline.push(...makeStyleRefFieldNodes({ prefix: inline.length ? '  ·  ' : '' }));
    }
    if (effPageNum) {
      inline.push(...makePageFieldNodes({ prefix: inline.length ? '  ' : '', style: effPageStyle }));
    }
    const pBorders = effDivider
      ? (kind === 'header' ? { bottom: RULE_BORDER } : { top: RULE_BORDER })
      : null;
    content = [{
      type: 'paragraph',
      attrs: {
        textAlign: pAlign,
        spaceBefore: 0,
        spaceAfter: 0,
        lineHeight: 1.15,
        ...(pBorders ? { paragraphBorders: pBorders } : {}),
      },
      ...(inline.length ? { content: inline } : {}),
    }];
  }

  const richStoryEntry = {
    kind,
    variant,
    text: combinedText,
    pageNumber: effPageNum,
    pageNumberStyle: effPageStyle,
    includeChapter: effChapter,
    mainText: effText,
    rightText: effRightText,
    logoPosition: effLogoPos,
    divider: effDivider,
    content,
  };

  const nextNative = {
    ...native,
    stories: [...otherStories, richStoryEntry],
    variants: {
      ...(native.variants || {}),
      [`${kind}Variants`]: prevKindVariants,
    },
    baseline: {
      ...(native.baseline || {}),
      ...(variant === 'default' ? { [kind]: combinedText, pageNumber: nextPageNumberSetting } : {}),
    },
  };

  return {
    ...(variant === 'default' ? { [kind]: combinedText, pageNumber: nextPageNumberSetting } : {}),
    [`${kind}Variants`]: prevKindVariants,
    nativeSection: nextNative,
  };
}
