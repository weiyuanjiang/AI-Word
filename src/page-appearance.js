import { dimensions, effectiveMargins, lineNumberSettings, pageBorderSettings, pageSides } from './model.js';
import { DOMSerializer, Fragment } from '@tiptap/pm/model';
import { fieldName } from './word-fields.js';
import { formatWordOrdinal } from './word-numbering.js';

const mmToPx = 96/25.4;
const ptToPx = 96/72;
const measuredNumbers=new WeakMap();

export const lineGrid = layout => ['lines','linesAndChars','snapToChars'].includes(layout.documentGrid);
export const characterGrid = layout => ['linesAndChars','snapToChars'].includes(layout.documentGrid);
export const asianGridRuns = text => String(text).matchAll(/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\u3000-\u303f\uff01-\uff60\uffe0-\uffe6]+/gu);

/**
 * @brief 返回原生节方向对应的 CSS 排版轴和字形方向。
 * @param {object} layout 当前节的版式。
 * @returns {object|null} 显式纵向排版或文档默认横排。
 */
export function wordSectionFlow(layout) {
  /// 竖排混合直立东亚字形和侧向西文字形，也保留导入文件的旋转方向。
  const modes={tbRl:['vertical-rl','mixed'],tbRlV:['vertical-rl','sideways'],
    btLr:['sideways-lr','sideways'],tbLrV:['vertical-lr','mixed']};
  const mode=modes[layout.textDirection];
  return mode?{writingMode:mode[0],textOrientation:mode[1]}:null;
}

/**
 * @brief 生成单字旋转和连续大写单词的显示区间。
 * @param {string} text 节内的正文文字。
 * @param {object} layout 当前节的文字方向与断字选项。
 * @returns {Array} 互不重叠的排版装饰区间。
 */
export function wordInlineLayoutRuns(text,layout) {
  /// 中文字符在横排旋转模式下保持逐字定位；大写单词整词应用断字规则。
  const runs=[];
  if (layout.textDirection==='lrTbV') {
    for (const run of asianGridRuns(text)) {
      let offset=run.index;
      for (const glyph of run[0]) {
        runs.push([offset,offset+glyph.length,'word-cjk-rotated']);
        offset+=glyph.length;
      }
    }
  }
  if (layout.hyphens&&!layout.hyphenateCaps) {
    for (const match of text.matchAll(/(?<!\p{L})\p{Lu}{2,}(?!\p{L})/gu)) {
      runs.push([match.index,match.index+match[0].length,'word-hyphenate-manual']);
    }
  }
  return runs;
}

const borderStroke = {
  single:'solid', thick:'solid', double:'double', triple:'double',
  dotted:'dotted', dashed:'dashed', dashSmallGap:'dashed', dotDash:'dashed', dotDotDash:'dashed',
  wave:'solid', doubleWave:'double',
};

export function borderCss(edge) {
  return `${edge.width}pt ${borderStroke[edge.style]||'solid'} ${edge.color||'#000000'}`;
}

export function borderForPage(layout,index,margins) {
  if (!layout.border) return null;
  const { sides,offset,display,zOrder }=pageBorderSettings(layout);
  if (!Object.keys(sides).length || (display==='firstPage'&&index>1) || (display==='notFirstPage'&&index===1)) return null;
  const insets={};
  for (const side of pageSides) {
    const space=sides[side]?.spacing??0;
    insets[side]=offset==='text' ? Math.max(0,margins[side]*mmToPx-space*ptToPx) : space*ptToPx;
  }
  return {sides,insets,zOrder};
}

function visualLines(element) {
  const doc=element.ownerDocument;
  const walker=doc.createTreeWalker(element,NodeFilter.SHOW_TEXT);
  const range=doc.createRange();
  const rects=[];
  const floating='[data-word-object]:not([data-word-wrap="inline"])';
  if (element.hasAttribute('data-word-toc-row')) {
    const rect=element.getBoundingClientRect();
    return rect.height>0 ? [rect] : [];
  }
  for (let text=walker.nextNode();text;text=walker.nextNode()) {
    if (!text.nodeValue || text.parentElement.closest(`.page-spacer,${floating}`)) continue;
    range.selectNodeContents(text);
    for (const rect of range.getClientRects()) if (rect.height>0) rects.push(rect);
  }
  for (const item of element.querySelectorAll('br:not(.ProseMirror-trailingBreak), img, .word-field')) {
    if (item.closest(`.word-wrap-flow,.page-spacer,${floating}`)) continue;
    const rect=item.getBoundingClientRect();
    if (rect.height>0) rects.push(rect);
  }
  if (!rects.length) {
    const rect=element.getBoundingClientRect();
    if (rect.height>0) rects.push(rect);
  }
  rects.sort((a,b)=>a.top-b.top);
  const lines=[];
  for (const rect of rects) {
    const previous=lines.at(-1);
    const overlap=previous && Math.min(rect.bottom,previous.bottom)-Math.max(rect.top,previous.top);
    if (previous&&overlap>Math.min(rect.height,previous.height)*0.42) {
      if (rect.height<previous.height) lines[lines.length-1]=rect;
    } else lines.push(rect);
  }
  return lines;
}

export function numberedLines(editor, root, sections, metrics) {
  if (!sections.some(section=>section.layout.lineNumbers)) return [];
  const origin=root.getBoundingClientRect();
  if (!origin.width) return measuredNumbers.get(editor)||[];
  const zoom=metrics?.zoom||1;
  const pageStep=metrics ? (metrics.pageHeight+metrics.gap)*zoom : Infinity;
  const positions=[];
  let sectionIndex=0;
  let priorSection=-1;
  let priorPage=-1;
  let currentNumber=null;
  editor.state.doc.descendants((node,pos,parent)=>{
    if (['table','wordTextBox','image','wordGroup'].includes(node.type.name)) return false;
    const pageBreak=node.type.name==='pageBreak' && node.attrs.kind==='page' && !node.attrs.section;
    if ((!node.isTextblock&&!pageBreak) || node.attrs.suppressLineNumbers || parent?.type.name==='tableCell') return;
    while (sections[sectionIndex]?.pos<pos && sectionIndex+1<sections.length) sectionIndex++;
    const layout=sections[sectionIndex]?.layout;
    if (!layout?.lineNumbers) return;
    const settings=lineNumberSettings(layout);
    if (pageBreak) {
      if (settings.restart!=='newPage') {
        if (currentNumber==null || settings.restart==='newSection' && sectionIndex!==priorSection) currentNumber=settings.start;
        currentNumber++;
        priorSection=sectionIndex;
      }
      return false;
    }
    const element=editor.view.nodeDOM(pos);
    if (!element?.getBoundingClientRect) return;
    const lines=visualLines(element);
    const blockTop=element.getBoundingClientRect().top;
    for (const [index,line] of lines.entries()) {
      const page=1+Math.max(0,Math.floor((line.top-origin.top)/pageStep));
      if (currentNumber==null || settings.restart==='newSection' && sectionIndex!==priorSection ||
          settings.restart==='newPage' && page!==priorPage) currentNumber=settings.start;
      priorPage=page;
      priorSection=sectionIndex;
      const value=currentNumber++;
      if (value%settings.countBy!==0) continue;
      const margin=effectiveMargins(layout,page);
      const distance=settings.distance==null?5:settings.distance*ptToPx;
      const left=margin.left*mmToPx-distance;
      positions.push({ value, pos, index, page, left, distance, top:(line.top-origin.top)/zoom,
        blockTop:(line.top-blockTop)/zoom });
    }
    return false;
  });
  measuredNumbers.set(editor,positions);
  return positions;
}

function sectionHasHeaderOrFooter(secLayout) {
  if (!secLayout) return false;
  if (secLayout.nativeSection?.stories?.length) return true;
  if (secLayout.header || secLayout.footer || secLayout.pageNumber) return true;
  for (const key of ['headerVariants', 'footerVariants']) {
    const v = secLayout[key];
    if (v && Object.values(v).some(it => it?.text || it?.pageNumber)) return true;
  }
  return false;
}

export function renderPageAppearance(editor, sheet, sections, layout, metrics, count) {
  const classes='.word-page-appearance';
  let overlay=sheet.querySelector(`:scope > ${classes}`);
  const display=Boolean(metrics && count);
  const hasStory=sections.some(section=>sectionHasHeaderOrFooter(section.layout));
  sheet.classList.toggle('word-native-stories',display && hasStory);
  if (!display) {
    overlay?.remove();
    return;
  }
  const step=metrics.pageHeight+metrics.gap;
  const origin=sheet.getBoundingClientRect().top;
  const starts=[{page:1,layout:sections[0].layout,docSectionIdx:0}];
  for (const [index,section] of sections.slice(0,-1).entries()) {
    const marker=editor.view.nodeDOM(section.pos);
    if (!marker?.getBoundingClientRect) continue;
    const following=Math.floor((marker.getBoundingClientRect().bottom-origin)/metrics.zoom/step)+1;
    const page=Math.max(starts.at(-1).page,following);
    if (page>starts.at(-1).page) starts.push({page,layout:sections[index+1].layout,docSectionIdx:index+1});
    else starts[starts.length-1]={page,layout:sections[index+1].layout,docSectionIdx:index+1};
  }
  /// 预计算每一页所属分节的逻辑页码（支持 pgNumType 罗马数字、字母与重新起始编号）及节内总页数。
  const pageNumbers = new Array(count + 1);
  const sectionPageCounts = new Map();
  let runningPage = 0;
  for (let index = 1; index <= count; index++) {
    const sectionIdx = starts.findLastIndex(start => start.page <= index);
    const section = starts[sectionIdx];
    const startOverride = section.layout.pageNumberStart;
    if (index === section.page && startOverride != null && Number.isFinite(Number(startOverride))) {
      runningPage = Number(startOverride);
    } else {
      runningPage = index === 1 ? 1 : runningPage + 1;
    }
    const fmt = section.layout.pageNumberFormat || 'decimal';
    pageNumbers[index] = {
      text: formatWordOrdinal(runningPage, fmt),
      sectionIdx,
    };
    sectionPageCounts.set(sectionIdx, (sectionPageCounts.get(sectionIdx) || 0) + 1);
  }
  /// 预采集文档各级标题所在页，用于原样解析页眉/正文中的 STYLEREF 章节标题域。
  const headingPageEntries = [];
  for (const hEl of editor.view.dom.querySelectorAll('h1, h2, h3, h4, h5, h6')) {
    const txt = (hEl.textContent || '').replace(/\s+/g, ' ').trim();
    if (!txt) continue;
    const lvl = Number(hEl.tagName.slice(1)) || 1;
    const r = hEl.getBoundingClientRect();
    const p = r.height > 0
      ? 1 + Math.max(0, Math.min(count - 1, Math.floor((r.top - origin) / metrics.zoom / step)))
      : 1;
    headingPageEntries.push({ level: lvl, page: p, text: txt });
  }
  const resolveStyleRefForPage = (instr, pageIndex) => {
    const m = String(instr || '').match(/(?:Heading|标题|\bH?)\s*([1-6])/i);
    const level = m ? Number(m[1]) : 1;
    const candidates = headingPageEntries.filter(e => e.level === level);
    if (!candidates.length) return '';
    const onPage = candidates.find(e => e.page === pageIndex);
    if (onPage) return onPage.text;
    const prior = candidates.filter(e => e.page < pageIndex).at(-1);
    return prior ? prior.text : candidates[0].text;
  };
  /// 同步文档正文（如封面表格「共 X 页」）中的 NUMPAGES / PAGE / SECTIONPAGES / STYLEREF 域显示值，不触发脏标记。
  const fieldUpdates = [];
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name !== 'wordField') return;
    const name = fieldName(node.attrs.instruction);
    let nextVal = null;
    if (name === 'NUMPAGES') {
      nextVal = String(count);
    } else if (name === 'PAGE' || name === 'SECTIONPAGES' || name === 'STYLEREF') {
      const dom = editor.view.nodeDOM(pos);
      const p = dom?.getBoundingClientRect
        ? 1 + Math.max(0, Math.min(count - 1, Math.floor((dom.getBoundingClientRect().top - origin) / metrics.zoom / step)))
        : 1;
      const pInfo = pageNumbers[p];
      nextVal = name === 'PAGE'
        ? (pInfo?.text ?? String(p))
        : name === 'SECTIONPAGES'
          ? String(sectionPageCounts.get(pInfo?.sectionIdx) || count)
          : resolveStyleRefForPage(node.attrs.instruction, p);
    }
    if (nextVal !== null && nextVal !== '' && node.attrs.value !== nextVal) {
      fieldUpdates.push({ pos, attrs: { ...node.attrs, value: nextVal } });
    }
  });
  if (fieldUpdates.length) {
    const tr = editor.state.tr.setMeta('addToHistory', false).setMeta('preventUpdate', true).setMeta('skipRevision', true);
    for (const u of fieldUpdates) tr.setNodeMarkup(u.pos, undefined, u.attrs);
    editor.view.dispatch(tr);
  }
  const notes = Array.isArray(metrics?.notes) ? metrics.notes : [];
  const footnoteMap = new Map(notes.filter(n => n.kind === 'footnote').map(n => [n.id, n]));
  const endnoteMap = new Map(notes.filter(n => n.kind === 'endnote').map(n => [n.id, n]));
  const hasNotes = footnoteMap.size > 0 || endnoteMap.size > 0;
  const hasMultiPageWatermark = count > 1 && sections.some(section => Boolean(section.layout.watermark));
  if (!hasStory && !hasNotes && !hasMultiPageWatermark && !sections.some(section=>section.layout.border||section.layout.lineNumbers)) {
    overlay?.remove();
    return;
  }
  if (!overlay) {
    overlay=sheet.ownerDocument.createElement('div');
    overlay.className=classes.slice(1);
    overlay.setAttribute('aria-hidden','true');
    sheet.append(overlay);
  }
  const owner=overlay.ownerDocument;
  const content=owner.createDocumentFragment();
  const [width]=dimensions(layout);
  const serializer=hasStory ? DOMSerializer.fromSchema(editor.schema) : null;
  const prepared=new WeakMap();
  function storyTemplate(story) {
    if (prepared.has(story)) return prepared.get(story);
    const source=Fragment.fromArray(story.content.map(node=>editor.schema.nodeFromJSON(node)));
    const rendered=serializer.serializeFragment(source,{document:owner});
    for (const tbl of rendered.querySelectorAll('table')) {
      if (tbl.querySelector(':scope > colgroup')) continue;
      const firstRow = tbl.querySelector(':scope > tbody > tr, :scope > tr');
      if (!firstRow) continue;
      const widths = [];
      for (const cell of firstRow.children) {
        const raw = cell.getAttribute('colwidth');
        if (raw) {
          for (const part of raw.split(',')) {
            const w = parseFloat(part);
            widths.push(Number.isFinite(w) && w > 0 ? w : null);
          }
        } else {
          const span = Math.max(1, Number(cell.getAttribute('colspan')) || 1);
          for (let s = 0; s < span; s++) widths.push(null);
        }
      }
      if (widths.some(Boolean)) {
        const colgroup = owner.createElement('colgroup');
        for (const w of widths) {
          const col = owner.createElement('col');
          if (w) col.style.width = `${w}px`;
          colgroup.append(col);
        }
        tbl.prepend(colgroup);
      }
    }
    prepared.set(story,rendered);
    return rendered;
  }
  for (let index=1;index<=count;index++) {
    const section=starts.findLast(start=>start.page<=index);
    const pageInfo = pageNumbers[index];
    const formattedPage = pageInfo?.text ?? String(index);
    const sectionTotal = String(sectionPageCounts.get(pageInfo?.sectionIdx) || count);
    const variant=index===section.page && section.layout.differentFirstPage ? 'first' :
      section.layout.evenAndOdd && index%2===0 ? 'even' : 'default';
    if (hasStory) for (const kind of ['header','footer']) {
      const source=section.layout.nativeSection===null ? null :
        (section.layout.nativeSection?.stories?.some(s=>s.kind===kind && s.variant===variant)
          ? section
          : starts.filter(start=>start.page<=section.page).findLast(start=>start.layout.nativeSection?.stories?.some(story=>story.kind===kind && story.variant===variant)));
      const story=source?.layout.nativeSection?.stories?.find(story=>story.kind===kind && story.variant===variant);
      const visible=variant==='default' ? {text:section.layout[kind],pageNumber:section.layout.pageNumber===kind} :
        section.layout[`${kind}Variants`]?.[variant];
      const unchanged=story?.content?.length && visible?.text===story.text && visible?.pageNumber===story.pageNumber;
      if (!unchanged && !visible?.text && !visible?.pageNumber) continue;
      const label=owner.createElement('div');
      label.className=`word-native-page-story word-native-${kind} document`;
      label.dataset.storyKind=kind;
      label.dataset.storyVariant=variant;
      label.dataset.storySection=String(section.docSectionIdx??0);
      label.dataset.storyPage=String(index);
      label.title=`点击或双击编辑${kind==='header'?'页眉':'页脚'}`;
      const margin=effectiveMargins(section.layout,index);
      label.style.left=`${margin.left}mm`;
      label.style.right=`${margin.right}mm`;
      label.style.top=`${(index-1)*step+(kind==='header'?(section.layout.headerDistance??12.7)*mmToPx:metrics.pageHeight-(section.layout.footerDistance??12.7)*mmToPx)}px`;
      if (unchanged) {
        label.append(storyTemplate(story).cloneNode(true));
      } else if (!visible.text && visible.pageNumber) {
        const p=owner.createElement('p');
        p.style.cssText='text-align:center;margin:0;color:#606060;font-size:10pt;';
        p.textContent=formattedPage;
        label.append(p);
      } else if (visible.text && visible.pageNumber) {
        const p=owner.createElement('p');
        p.style.cssText=`display:flex;justify-content:space-between;align-items:baseline;margin:0;color:#606060;font-size:10pt;${kind==='header'?'border-bottom:0.5pt solid #cbd5e1;padding-bottom:3px;':''}`;
        const lSpan=owner.createElement('span');
        lSpan.textContent=visible.text;
        const rSpan=owner.createElement('span');
        rSpan.textContent=formattedPage;
        p.append(lSpan,rSpan);
        label.append(p);
      } else {
        const p=owner.createElement('p');
        p.style.cssText=`margin:0;color:#606060;font-size:10pt;${kind==='header'?'border-bottom:0.5pt solid #cbd5e1;padding-bottom:3px;':''}`;
        p.textContent=visible.text||'';
        label.append(p);
      }
      for (const token of label.querySelectorAll('[data-word-field]')) {
        const name=fieldName(token.dataset.wordField);
        if (name==='PAGE') token.textContent=formattedPage;
        else if (name==='SECTIONPAGES') token.textContent=sectionTotal;
        else if (name==='NUMPAGES') token.textContent=String(count);
        else if (name==='STYLEREF') token.textContent=resolveStyleRefForPage(token.dataset.wordField,index);
        else if (name==='DATE') token.textContent=new Date().toLocaleDateString('zh-CN');
        else if (name==='TIME') token.textContent=new Date().toLocaleTimeString('zh-CN',{hour:'2-digit',minute:'2-digit'});
        else if (name==='TITLE' && metrics?.title) token.textContent=String(metrics.title);
      }
      content.append(label);
    }
    if (index > 1 && section.layout.watermark) {
      const wm = owner.createElement('div');
      wm.className = 'watermark word-page-watermark';
      wm.style.top = `${(index - 1) * step + metrics.pageHeight * 0.5}px`;
      wm.textContent = section.layout.watermark;
      content.append(wm);
    }
    const style=borderForPage(section.layout,index-section.page+1,effectiveMargins(section.layout,index));
    if (!style) continue;
    const frame=owner.createElement('div');
    frame.className='word-page-outline';
    frame.dataset.zOrder=style.zOrder;
    frame.style.top=`${(index-1)*step+style.insets.top}px`;
    frame.style.left=`${style.insets.left}px`;
    frame.style.width=`${Math.max(0,width*mmToPx-style.insets.left-style.insets.right)}px`;
    frame.style.height=`${Math.max(0,metrics.pageHeight-style.insets.top-style.insets.bottom)}px`;
    for (const side of pageSides) if (style.sides[side]) frame.style.setProperty('border-'+side,borderCss(style.sides[side]));
    if (Object.values(style.sides).some(edge=>edge.shadow)) frame.classList.add('shadow');
    content.append(frame);
  }
  for (const number of numberedLines(editor,sheet,sections,metrics)) {
    const label=owner.createElement('span');
    label.className='word-line-number';
    label.style.left=`${number.left}px`;
    label.style.top=`${number.top}px`;
    label.textContent=number.value;
    content.append(label);
  }
  if (hasNotes) {
    const pageFootnotes = new Map();
    const collectedEndnotes = [];
    const seenFn = new Set();
    const seenEn = new Set();
    for (const ref of editor.view.dom.querySelectorAll('sup[data-footnote]')) {
      const id = ref.getAttribute('data-footnote');
      if (footnoteMap.has(id) && !seenFn.has(id)) {
        seenFn.add(id);
        const rect = ref.getBoundingClientRect();
        const p = rect.height > 0
          ? 1 + Math.max(0, Math.min(count - 1, Math.floor((rect.top - origin) / metrics.zoom / step)))
          : 1;
        if (!pageFootnotes.has(p)) pageFootnotes.set(p, []);
        pageFootnotes.get(p).push(footnoteMap.get(id));
      } else if (endnoteMap.has(id) && !seenEn.has(id)) {
        seenEn.add(id);
        collectedEndnotes.push(endnoteMap.get(id));
      }
    }
    for (const [p, fnList] of pageFootnotes) {
      const sec = starts.findLast(start => start.page <= p) || starts[0];
      const margin = effectiveMargins(sec.layout, p);
      const box = owner.createElement('div');
      box.className = 'word-page-footnotes document';
      box.style.left = `${margin.left}mm`;
      box.style.right = `${margin.right}mm`;
      box.style.top = `${(p - 1) * step + metrics.pageHeight - margin.bottom * mmToPx - 4}px`;
      const sep = owner.createElement('div');
      sep.className = 'word-note-separator';
      box.append(sep);
      for (const fn of fnList) {
        const item = owner.createElement('div');
        item.className = 'word-page-note-item';
        item.dataset.footnote = fn.id;
        item.title = '点击编辑此脚注';
        const sup = owner.createElement('sup');
        sup.textContent = fn.label || '1';
        item.append(sup, ' ' + (fn.text || ''));
        box.append(item);
      }
      content.append(box);
    }
    if (collectedEndnotes.length) {
      const lastPage = count;
      const sec = starts.findLast(start => start.page <= lastPage) || starts[0];
      const margin = effectiveMargins(sec.layout, lastPage);
      const proseChildren = [...editor.view.dom.children].filter(el => !el.classList.contains('page-spacer') && !el.classList.contains('paginated-break'));
      const lastEl = proseChildren.at(-1);
      const lastBottom = lastEl?.getBoundingClientRect
        ? (lastEl.getBoundingClientRect().bottom - origin) / metrics.zoom
        : ((lastPage - 1) * step + margin.top * mmToPx + 40);
      const maxEndTop = (lastPage - 1) * step + metrics.pageHeight - margin.bottom * mmToPx - (24 + collectedEndnotes.length * 28);
      const box = owner.createElement('div');
      box.className = 'word-page-endnotes document';
      box.style.left = `${margin.left}mm`;
      box.style.right = `${margin.right}mm`;
      box.style.top = `${Math.max((lastPage - 1) * step + margin.top * mmToPx, Math.min(lastBottom + 14, maxEndTop))}px`;
      const sep = owner.createElement('div');
      sep.className = 'word-note-separator';
      box.append(sep);
      for (const en of collectedEndnotes) {
        const item = owner.createElement('div');
        item.className = 'word-page-note-item';
        item.dataset.footnote = en.id;
        item.title = '点击编辑此尾注';
        const sup = owner.createElement('sup');
        sup.textContent = en.label || 'i';
        item.append(sup, ' ' + (en.text || ''));
        box.append(item);
      }
      content.append(box);
    }
  }
  overlay.replaceChildren(content);
}
