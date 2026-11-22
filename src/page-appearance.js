import { dimensions, effectiveMargins, lineNumberSettings, pageBorderSettings, pageSides } from './model.js';
import { DOMSerializer, Fragment } from '@tiptap/pm/model';
import { fieldName } from './word-fields.js';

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
  for (let text=walker.nextNode();text;text=walker.nextNode()) {
    if (!text.nodeValue || text.parentElement.closest(`.page-spacer,${floating}`)) continue;
    range.selectNodeContents(text);
    for (const rect of range.getClientRects()) if (rect.height>0) rects.push(rect);
  }
  for (const item of element.querySelectorAll('br, img, .word-field')) {
    if (item.closest(`.word-wrap-flow,${floating}`)) continue;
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

export function renderPageAppearance(editor, sheet, sections, layout, metrics, count) {
  const classes='.word-page-appearance';
  let overlay=sheet.querySelector(`:scope > ${classes}`);
  const display=Boolean(metrics && count);
  const hasStory=sections.some(section=>section.layout.nativeSection?.stories?.length);
  sheet.classList.toggle('word-native-stories',display && hasStory);
  if (!display || !hasStory && !sections.some(section=>section.layout.border||section.layout.lineNumbers)) {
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
  const step=metrics.pageHeight+metrics.gap;
  const [width]=dimensions(layout);
  const origin=sheet.getBoundingClientRect().top;
  const starts=[{page:1,layout:sections[0].layout}];
  const serializer=hasStory ? DOMSerializer.fromSchema(editor.schema) : null;
  const prepared=new WeakMap();
  function storyTemplate(story) {
    if (prepared.has(story)) return prepared.get(story);
    const source=Fragment.fromArray(story.content.map(node=>editor.schema.nodeFromJSON(node)));
    const rendered=serializer.serializeFragment(source,{document:owner});
    prepared.set(story,rendered);
    return rendered;
  }
  for (const [index,section] of sections.slice(0,-1).entries()) {
    const marker=editor.view.nodeDOM(section.pos);
    if (!marker?.getBoundingClientRect) continue;
    const following=Math.floor((marker.getBoundingClientRect().bottom-origin)/metrics.zoom/step)+1;
    const page=Math.max(starts.at(-1).page,following);
    if (page>starts.at(-1).page) starts.push({page,layout:sections[index+1].layout});
  }
  for (let index=1;index<=count;index++) {
    const section=starts.findLast(start=>start.page<=index);
    const variant=index===section.page && section.layout.differentFirstPage ? 'first' :
      section.layout.evenAndOdd && index%2===0 ? 'even' : 'default';
    if (hasStory) for (const kind of ['header','footer']) {
      const source=starts.filter(start=>start.page<=section.page).findLast(start=>start.layout.nativeSection?.stories?.some(story=>story.kind===kind && story.variant===variant));
      const story=source?.layout.nativeSection.stories.find(story=>story.kind===kind && story.variant===variant);
      const visible=variant==='default' ? {text:section.layout[kind],pageNumber:section.layout.pageNumber===kind} :
        section.layout[`${kind}Variants`]?.[variant];
      const unchanged=story?.content?.length && visible?.text===story.text && visible?.pageNumber===story.pageNumber;
      if (!unchanged && !visible?.text && !visible?.pageNumber) continue;
      const label=owner.createElement('div');
      label.className=`word-native-page-story word-native-${kind} document`;
      const margin=effectiveMargins(section.layout,index);
      label.style.left=`${margin.left}mm`;
      label.style.right=`${margin.right}mm`;
      label.style.top=`${(index-1)*step+(kind==='header'?(section.layout.headerDistance??12.7)*mmToPx:metrics.pageHeight-(section.layout.footerDistance??12.7)*mmToPx)}px`;
      if (unchanged) label.append(storyTemplate(story).cloneNode(true));
      else label.textContent=[visible.text,visible.pageNumber?String(index):''].filter(Boolean).join('\n');
      for (const token of label.querySelectorAll('[data-word-field]')) {
        const name=fieldName(token.dataset.wordField);
        if (name==='PAGE') token.textContent=String(index);
        if (name==='NUMPAGES') token.textContent=String(count);
      }
      content.append(label);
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
  overlay.replaceChildren(content);
}
