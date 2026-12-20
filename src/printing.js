import DOMPurify from 'dompurify';
import { dimensions, effectiveMargins, escapeHtml as h, facingPages, isBookFold, lineNumberSettings, normalizeLayout, pageSides, sheetDimensions, splitSheets } from './model.js';
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import objectStyles from './object-layout.css?raw';
import importedWordStyles from './word-import-layout.css?raw';
import tableDesignStyles from './table-design.css?raw';
import { copyObjectLayout } from './object-layout.js';
import { copyPositionedColumnPages } from './column-layout.js';
import { columnDefinition, noColumnBalance } from './column-settings.js';
import { asianGridRuns, borderCss, borderForPage, characterGrid, lineGrid, numberedLines, wordInlineLayoutRuns, wordSectionFlow } from './page-appearance.js';
import { wordDesignRules } from './word-design.js';
import { wordManagedStyleRules } from './word-style-management.js';
import { wordReviewNotes,wordReviewStoryLayout } from './word-reference-comparison.js';
import { wordDirectorySettings } from './word-toc.js';
import { normalizeNoteSettings } from './word-notes.js';
import { extractStoryRichConfig } from './header-footer-story.js';
import { wordReviewAppearance, wordReviewRules } from './word-review-options.js';

const quoteCss = value => `"${String(value).replace(/["\\]/g, character => `\\${character}`).replace(/\r?\n/g, '\\a ').replace(/[\u0000-\u0008\u000b-\u001f]/g, '')}"`;

function lineLabelGutter(layout) {
  if (!layout.lineNumbers) return 0;
  const {distance}=lineNumberSettings(layout);
  const width=(distance??3.75)+28;
  const available=[1,2,3].map(page=>{
    const margins=effectiveMargins(layout,page);
    const frame=borderForPage(layout,page,margins);
    const edge=frame?.sides.left;
    return margins.left*72/25.4-(edge?frame.insets.left*72/96+edge.width:0);
  });
  return Math.max(0,Math.min(width,...available));
}

function pageRules(name, source) {
  const layout = normalizeLayout(source);
  const [width,height] = dimensions(layout);
  const counterStyle = ({ upperRoman: 'upper-roman', lowerRoman: 'lower-roman', upperLetter: 'upper-alpha', lowerLetter: 'lower-alpha' })[layout.pageNumberFormat] || 'decimal';
  const pageCounter = counterStyle === 'decimal' ? 'counter(page)' : `counter(page, ${counterStyle})`;
  const margin = (position, value, pageNumberExpr = '') => {
    const distance=position.startsWith('top-') ? `vertical-align:top;padding-top:${layout.headerDistance??15}mm` : `vertical-align:bottom;padding-bottom:${layout.footerDistance??17.5}mm`;
    return `@${position} { content:${pageNumberExpr||(value?quoteCss(value):'none')}; ${distance}; white-space:pre-wrap; font:9pt DengXian, 'Microsoft YaHei', sans-serif; color:#444; }`;
  };
  const stories = variant => ['header','footer'].map(kind => {
    const edge = kind==='header'?'top':'bottom';
    const story = variant==='default' ? {text:layout[kind],pageNumber:layout.pageNumber===kind} : layout[`${kind}Variants`]?.[variant] || {};
    const rich = extractStoryRichConfig(layout, kind, variant);
    const numExpr = story.pageNumber
      ? (rich.pageNumberStyle === 'page_x_of_y'
          ? `"第 " ${pageCounter} " 页 共 " counter(pages) " 页"`
          : rich.pageNumberStyle === 'page_x'
            ? `"第 " ${pageCounter} " 页"`
            : pageCounter)
      : '';
    return margin(`${edge}-left`,story.text) + margin(`${edge}-center`,'',numExpr);
  }).join(' ');
  const selector = name?` ${name}`:'';
  const labelGutter=lineLabelGutter(layout);
  const settingsForPage=(page)=>{
    const margins=effectiveMargins(layout,page);
    const frame=borderForPage(layout,page,margins);
    return pageSides.map(side=>{
      const edge=frame?.sides[side];
      const points=margins[side]*72/25.4-(side==='left'?labelGutter:0);
      if (!edge) return `margin-${side}:${points}pt; border-${side}:0; padding-${side}:0;`;
      const inset=frame.insets[side]*72/96;
      return `margin-${side}:${inset}pt; border-${side}:${borderCss(edge)}; padding-${side}:${Math.max(0,points-inset-edge.width)}pt;`;
    }).join(' ');
  };
  return `@page${selector} { size:${width}mm ${height}mm; ${settingsForPage(3)} ${stories('default')} }
    ${layout.evenAndOdd||facingPages(layout)?`@page${selector}:left { ${settingsForPage(2)} ${layout.evenAndOdd?stories('even'):''} }`:''}
    ${layout.differentFirstPage||layout.border?`@page${selector}:first { ${settingsForPage(1)} ${layout.differentFirstPage?stories('first'):''} }`:''}`;
}

function applyPrintGrid(element,layout) {
  if (lineGrid(layout)) {
    const pitchMm = layout.gridLinePitch || 5.5033;
    element.style.setProperty('--grid-pitch', `${pitchMm}mm`);
    element.style.setProperty('--word-line-base', `max(${pitchMm}mm, 1.32em)`);
    element.style.lineHeight = `calc(1.158333 * max(${pitchMm}mm, 1.32em))`;
  }
  /// 正文的字体选项决定是否沿字符网格对齐，行网格继续参与分页。
  const font=layout.styleManagement?.entries?.Normal?.font||layout.defaultTextFormat;
  if (!characterGrid(layout)||font?.snapToGrid===false) return;
  const spacing=`${layout.gridCharacterSpace||0}pt`;
  if (layout.documentGrid==='linesAndChars') {
    element.style.letterSpacing=spacing;
    return;
  }
  const owner=element.ownerDocument;
  const walker=owner.createTreeWalker(element,NodeFilter.SHOW_TEXT);
  const nodes=[];
  for (let source=walker.nextNode();source;source=walker.nextNode()) nodes.push(source);
  for (const source of nodes) {
    const text=source.nodeValue;
    let last=0;
    const parts=[];
    for (const run of asianGridRuns(text)) {
      parts.push(text.slice(last,run.index));
      const span=owner.createElement('span');
      span.style.letterSpacing=spacing;
      span.textContent=run[0];
      parts.push(span);
      last=run.index+run[0].length;
    }
    if (last) source.replaceWith(...parts,text.slice(last));
  }
}

function applyPrintLineSpace(element,layout) {
  const gutter=lineLabelGutter(layout);
  if (!gutter) return;
  element.classList.add('word-print-line-flow');
  element.style.setProperty('--word-print-line-gutter',`${gutter}pt`);
}

function printLineNumbers(editor, output, layout) {
  const sections=[];
  editor.state.doc.forEach((node,pos)=>{
    if (node.type.name==='pageBreak'&&node.attrs.section) sections.push({pos,layout:node.attrs.section});
  });
  sections.push({pos:Infinity,layout});
  if (!sections.some(section=>section.layout.lineNumbers)) return;
  const sheet=editor.view.dom.closest('.page');
  if (!sheet) return;
  const wrapper=sheet.closest('.sheet-wrap');
  const pageHeight=(parseFloat(wrapper?.style.getPropertyValue('--paper-height'))||dimensions(layout)[1])*96/25.4;
  const zoom=parseFloat(wrapper?.style.getPropertyValue('--zoom'))||1;
  const gap=sheet.closest('.page-segmented')?16:0;
  const numbers=numberedLines(editor,sheet,sections,{pageHeight,zoom,gap});
  const positions=[];
  editor.state.doc.descendants((node,pos)=>{
    if (['table','wordTextBox','image','wordGroup','pageBreak'].includes(node.type.name)) return false;
    if (node.isTextblock) {
      positions.push(pos);
      return false;
    }
  });
  const paragraphs=[...output.body.querySelectorAll('p,h1,h2,h3,h4,h5,h6')].filter(element=>!element.closest('table,[data-word-textbox],.word-contour-continuation'));
  const byPosition=new Map(positions.map((pos,index)=>[pos,paragraphs[index]]));
  for (const line of numbers) {
    const target=byPosition.get(line.pos);
    if (!target) continue;
    const label=output.createElement('span');
    label.className='word-print-line-label';
    label.textContent=line.value;
    label.style.top=`${line.blockTop}px`;
    label.style.left=`${-line.distance}px`;
    target.classList.add('word-print-numbered-block');
    target.append(label);
  }
}

function applyPrintColumns(element,format,balance=false) {
  if (format.count<2) return;
  const runs=[[]];
  let breakAfterPrev = false;
  for (const node of element.childNodes) {
    if (node.dataset?.pageBreak==='page') {
      runs.push([]);
      breakAfterPrev = false;
      continue;
    }
    if (node.dataset?.pageBreakBefore==='true' || breakAfterPrev) {
      if (runs.at(-1).some(child=>child.nodeType===1)) runs.push([]);
      node.style?.removeProperty?.('break-before');
    }
    breakAfterPrev = node.dataset?.pageBreakAfter === 'true';
    if (breakAfterPrev) node.style?.removeProperty?.('break-after');
    runs.at(-1).push(node);
  }
  const apply=(target,fill)=>{
    target.style.columnCount=format.count;
    target.style.columnGap=`${format.gap}px`;
    target.style.columnRule=format.separator?'1px solid #222':'none';
    target.style.columnFill=fill?'balance':'auto';
  };
  if (runs.length===1) {
    apply(element,balance);
    return;
  }
  // A forced page break must live outside the column fragmentation context.
  const children=runs.map((nodes,index)=>{
    const run=element.ownerDocument.createElement('div');
    run.className='print-column-run';
    apply(run,balance&&index===runs.length-1);
    run.append(...nodes);
    return run;
  });
  element.replaceChildren(...children);
}

/**
 * @brief 为打印正文应用节方向和仅用于显示的文字装饰。
 * @param {HTMLElement} element 该节的打印根节点。
 * @param {object} layout 该节的页面设置。
 * @param {string} language 当前校对语言。
 */
function applyPrintTextFlow(element,layout,language) {
  /// 整张纸的有效高度决定竖排换栏位置，横排继续使用正常打印宽度。
  element.lang=language;
  const flow=wordSectionFlow(layout);
  if (flow) {
    const {top,bottom}=effectiveMargins(layout);
    Object.assign(element.style,flow,{height:`${Math.max(10,dimensions(layout)[1]-top-bottom-1)}mm`});
    element.classList.add('print-writing-flow');
  }
  if (layout.textDirection!=='lrTbV'&&(!layout.hyphens||layout.hyphenateCaps)) return;
  /// 使用相同的字形装饰生成打印内容，不在导出的文档正文插入修饰文本。
  const doc=element.ownerDocument;
  const walker=doc.createTreeWalker(element,NodeFilter.SHOW_TEXT);
  const nodes=[];
  for (let node=walker.nextNode();node;node=walker.nextNode()) nodes.push(node);
  for (const node of nodes) {
    if (node.parentElement.closest('.print-watermark,.word-object,.word-print-line-label')) continue;
    const value=node.nodeValue;
    const runs=wordInlineLayoutRuns(value,layout).sort((a,b)=>a[0]-b[0]);
    if (!runs.length) continue;
    const fragment=doc.createDocumentFragment();
    let offset=0;
    for (const [from,to,style] of runs) {
      const span=doc.createElement('span');
      span.className=style;
      span.textContent=value.slice(from,to);
      fragment.append(value.slice(offset,from),span);
      offset=to;
    }
    fragment.append(value.slice(offset));
    node.replaceWith(fragment);
  }
}

function printSections(editor,output,lastLayout,language) {
  const boundaries=[];
  editor.state.doc.forEach(node => {
    if (node.type.name==='pageBreak' && node.attrs.section) boundaries.push(node.attrs);
  });
  if (!boundaries.length) return pageRules('',lastLayout);
  const sections=[];
  let content=[];
  let index=0;
  for (const node of Array.from(output.body.childNodes)) {
    if (index<boundaries.length && ['section','continuousSection'].includes(node.dataset?.pageBreak)) {
      const boundary=boundaries[index];
      sections.push({layout:boundary.section,following:boundary.followingSectionType||boundary.section.followingSectionType,content});
      index++;
      content=[];
    } else content.push(node);
  }
  if (!sections.length) return pageRules('',lastLayout);
  sections.push({layout:lastLayout,content});
  output.body.replaceChildren();
  const rules=[];
  let pageName;
  sections.forEach(({layout,content},i) => {
    if (!i || sections[i-1].following!=='continuous') {
      pageName=`word-section-${i+1}`;
      rules.push(pageRules(pageName,layout));
    }
    const section=output.createElement('section');
    section.className='print-section';
    section.style.setProperty('page',pageName);
    if (layout.pageNumberStart != null && Number.isFinite(Number(layout.pageNumberStart))) {
      section.style.setProperty('counter-reset', `page ${Math.max(1, Number(layout.pageNumberStart))}`);
    }
    const columnFormat=columnDefinition(normalizeLayout(layout));
    const columns=columnFormat.count;
    if (columns===1 && ['center','bottom','justify'].includes(layout.verticalAlign)) {
      const { top,bottom }=effectiveMargins(layout);
      section.style.setProperty('--print-flow-height',`${Math.max(10,dimensions(layout)[1]-top-bottom-1)}mm`);
      section.style.setProperty('--print-vertical',({center:'center',bottom:'flex-end',justify:'space-between'})[layout.verticalAlign]);
      section.classList.add('print-vertical-flow');
    }
    section.append(...content);
    applyPrintTextFlow(section,layout,language);
    applyPrintColumns(section,columnFormat,sections[i].following==='continuous'&&!noColumnBalance(layout));
    applyPrintGrid(section,layout);
    applyPrintLineSpace(section,layout);
    output.body.append(section);
  });
  return rules.join('\n');
}

export function printContent(editor, document, review, value = editor.getHTML(), preferences = {}) {
  /// 打印原始视图时使用同一份原始注释定义和文末页眉页脚。
  const changes=document.content?.attrs?.wordReferenceChanges;
  let layout=wordReviewStoryLayout(document.layout,changes,review,'last');
  /// 审阅打印的方向可与编辑版式分开使用，保存的数据仍保留原有方向。
  const reviewOrientation=wordReviewAppearance(preferences.reviewAppearance).paperOrientation;
  if (review==='all'&&reviewOrientation!=='keep'&&value.includes('data-revision')) layout={...layout,orientation:reviewOrientation};
  const [width, height] = dimensions(layout);
  const { top,bottom } = effectiveMargins(layout);
  const output = new DOMParser().parseFromString(DOMPurify.sanitize(value),'text/html');
  /// 打印使用当前视角的栅格图，移除可交互的手柄和网格数据。
  for (const model of output.querySelectorAll('[data-word-object="wordModel3D"]')) {
    model.removeAttribute('data-model-glb');
    model.removeAttribute('data-native-preview');
    model.querySelector('[data-model-orbit]')?.remove();
  }
  /// 显示选项可以关闭打印 Word 原生绘图，文档内容保留原样。
  if (preferences.printDrawings===false) {
    output.querySelectorAll('[data-word-object]:not([data-word-object="image"])').forEach(node=>node.remove());
  }
  copyObjectLayout(editor.view.dom,output.body);
  printLineNumbers(editor,output,layout);
  const positionedColumns=copyPositionedColumnPages(editor,output.body);
  for (const table of output.querySelectorAll('table')) {
    const repeated = [];
    for (const row of Array.from(table.tBodies[0]?.rows || [])) {
      if (row.dataset.wordRepeatHeader!=='true') break;
      repeated.push(row);
    }
    if (repeated.length) table.createTHead().append(...repeated);
  }
  if (review === 'final' || review === 'original') {
    const hide = review === 'final' ? 'delete' : 'insert';
    output.querySelectorAll(`[data-kind="${hide}"]`).forEach(node => node.remove());
  }
  const headings = [...output.querySelectorAll('h1,h2,h3,h4,h5,h6,[data-word-outline-level]')].map((node,index) => {
    node.id = `outline-${index + 1}`;
    return { id: node.id, text: node.textContent, level: Number(node.dataset.wordOutlineLevel||node.tagName.at(-1)),node };
  });
  /// 目录打印使用正文相同的级别、前导符、页码及链接。
  const liveTocPages = [...editor.view.dom.querySelectorAll('.word-toc')].map(tocEl =>
    [...tocEl.querySelectorAll('.word-toc-page')].map(p => p.textContent?.trim()).filter(Boolean)
  );
  output.querySelectorAll('[data-toc]').forEach((node, tocIdx) => {
    let parsed=null;
    try { parsed=JSON.parse(node.dataset.tocSettings||'null'); } catch { /* 旧目录使用默认设置。 */ }
    const settings=wordDirectorySettings(parsed);
    node.dataset.directoryFormat=settings.format;
    const pages=[...output.querySelectorAll('[data-page-break]:not([data-page-break="column"],[data-page-break="continuousSection"]),[data-page-break-before="true"]')];
    const visibleHeadings = headings.filter(heading=>heading.level>0&&heading.level<=settings.levels);
    const cachedPages = liveTocPages[tocIdx] || [];
    node.innerHTML=`<strong class="word-toc-heading">${h(settings.title)}</strong>${visibleHeadings.map((heading, rowIdx)=>{
      const title=settings.hyperlinks?`<a class="print-toc-link" href="#${heading.id}">${h(heading.text)}</a>`:`<span>${h(heading.text)}</span>`;
      const fallbackPage=1+pages.filter(mark=>mark === heading.node || (mark.compareDocumentPosition(heading.node)&4)).length;
      const page = cachedPages[rowIdx] || fallbackPage;
      const padLeft = heading.level > 1 ? `padding-left:${(heading.level-1)*12}pt;` : '';
      return `<p class="print-toc-row" data-toc-level="${heading.level}" style="${padLeft}">${title}${settings.pageNumbers?
        `<i data-leader="${settings.rightAligned?settings.leader:'near'}"></i><span class="print-toc-page">${h(String(page))}</span>`:''}</p>`;
    }).join('')}`;
  });
  const notes=wordReviewNotes(document.notes,changes,review);
  for (const kind of ['footnote','endnote']) {
    /// 区分脚注与尾注的栏数，保持脚注和尾注各自的编号次序。
    const group=notes.filter(note=>note.kind===kind);
    if (!group.length) continue;
    const options=normalizeNoteSettings(kind,layout.noteSettings?.[kind]);
    const section = output.createElement('section');
    section.className = 'print-notes';
    if (kind==='footnote') section.style.columnCount=options.columns||columnDefinition(layout).count;
    section.innerHTML=group.map(note=>`<p><sup>${h(note.label)}</sup> ${h(note.text)}</p>`).join('');
    output.body.append(section);
  }
  if (layout.watermark) {
    const mark = output.createElement('div');
    mark.className = 'print-watermark';
    mark.textContent = layout.watermark;
    output.body.prepend(mark);
  }
  /// 语言和方向分别应用于每个节，单一节使用正文容器设置。
  const language=preferences.language||'zh-CN';
  const pages=positionedColumns?pageRules('',layout):printSections(editor,output,layout,language);
  const hasSections = positionedColumns||Boolean(output.body.querySelector('.print-section'));
  const columnFormat=columnDefinition(layout);
  if (!hasSections && layout.columns===1 && ['center','bottom','justify'].includes(layout.verticalAlign)) {
    const section=output.createElement('div');
    section.className='print-vertical-flow';
    section.style.setProperty('--print-flow-height',`${Math.max(10,height-top-bottom-1)}mm`);
    section.style.setProperty('--print-vertical',({center:'center',bottom:'flex-end',justify:'space-between'})[layout.verticalAlign]);
    section.append(...Array.from(output.body.childNodes));
    output.body.append(section);
  }
  const wrapped=!hasSections&&(lineGrid(layout)||layout.lineNumbers||columnFormat.count>1);
  if (wrapped) {
    const content=output.createElement('div');
    content.append(...output.body.childNodes);
    applyPrintGrid(content,layout);
    applyPrintLineSpace(content,layout);
    applyPrintColumns(content,columnFormat);
    output.body.append(content);
  }
  if (!hasSections||positionedColumns) {
    const flow=output.createElement('div');
    flow.append(...output.body.childNodes);
    applyPrintTextFlow(flow,layout,language);
    output.body.append(flow);
  }
  const themedHeading = layout.theme === 'elegant' ? '#365f44' : layout.theme === 'simple' ? '#333333' : '#000000';
  const css = `
    ${pages}
    * { box-sizing:border-box; -webkit-print-color-adjust:exact; }
    html,body { margin:0; color:#202020; background:${layout.color}; }
    .document { --word-line-base:1.28em; font:11pt/1.48 DengXian, "Microsoft YaHei", sans-serif; line-height:calc(1.158333 * var(--word-line-base, 1.28em)); white-space:pre-wrap; text-align:left; text-autospace:normal; overflow-wrap:break-word; ${layout.hyphens ? 'hyphens:auto;' : ''} }
    .print-column-run { min-height:1px; }
    .print-column-run + .print-column-run { break-before:page; }
    .print-column-page { position:relative; box-sizing:border-box; }
    .print-column-page + .print-column-page { break-before:page; }
    .word-positioned-block { position:absolute; top:var(--word-column-top); left:var(--word-column-left); width:var(--word-column-width); }
    .document .word-justify-fit { word-spacing:-.15em; }
    .word-column-divider { position:absolute; border-inline-start:1px solid #222; }
    .word-print-numbered-block { position:relative; }
    .word-print-line-flow { padding-left:var(--word-print-line-gutter); box-decoration-break:clone; }
    .word-print-line-label { position:absolute; transform:translateX(-100%); font:8pt 'Segoe UI', sans-serif; color:#555; white-space:nowrap; }
    .print-vertical-flow { display:flex; flex-direction:column; min-height:var(--print-flow-height); justify-content:var(--print-vertical); }
    .print-writing-flow { text-align:start; }
    .print-writing-flow > :is(p,h1,h2,h3,h4,h5,h6) { margin-block:0 8pt; margin-inline:0; }
    .word-cjk-rotated { display:inline-block; transform:rotate(-90deg); }
    .word-hyphenate-manual { hyphens:manual; }
    h1,h2,h3,h4,h5,h6 { margin:12pt 0 5pt; line-height:1.33; color:${themedHeading}; break-after:avoid; }
    h1 { font-size:20pt; } h2 { font-size:16pt; } h3 { font-size:14pt; } h4 { font-size:12pt; } h5 { font-size:11pt; } h6 { font-size:10.5pt; }
    p { margin:0 0 8pt; orphans:2; widows:2; } p:empty { min-height:calc(1.158333 * var(--word-line-base, 1.28em)); }
    [data-paragraph-style="title"] { font-size:28pt; line-height:1.3; } [data-paragraph-style="subtitle"] { font-size:14pt; color:#666; }
    [data-paragraph-style="caption"] { font-size:9pt; color:#595959; }
    [data-paragraph-style="quote"], blockquote { margin:8pt 20pt; font-style:italic; color:#404040; }
    [data-paragraph-style="dropcap"]::first-letter { float:left; font-size:3em; margin-right:.1em; line-height:.84; }
    [data-word-drop-cap="drop"] { float:left; line-height:.86; margin:0 var(--word-drop-cap-hspace,5pt) 0 0 !important; padding:0 !important; text-indent:0 !important; }
    [data-word-drop-cap="margin"] { float:left; line-height:.86; margin:0 var(--word-drop-cap-hspace,5pt) 0 -0.9em !important; padding:0 !important; text-indent:0 !important; }
    [data-word-distributed="true"] { text-align:justify !important; text-align-last:justify !important; }
    [data-word-character-border] { border:.5pt solid currentColor; box-decoration-break:clone; }
    table { border-collapse:collapse; table-layout:fixed; width:100%; margin:4pt 0 8pt; }
    th,td { --word-line-base:1.28em; line-height:calc(1.158333 * 1.28em); border:1px solid #a0a0a0; padding:3pt 5pt; vertical-align:top; } th { background:#eef2f5; } tr { break-inside:avoid; }
    .document :is(td,th):not([data-word-cell-margins]) { padding:var(--word-table-padding-top,3pt) var(--word-table-padding-right,5pt) var(--word-table-padding-bottom,3pt) var(--word-table-padding-left,5pt); }
    th p,td p { margin-bottom:0; } ul,ol { padding-left:2em; margin:4pt 0 6pt; } li p { margin-bottom:3pt; }
    a { color:#0563c1; text-decoration:underline; } img { max-width:100%; max-height:${Math.max(50,height-top-bottom)}mm; object-fit:contain; }
    [data-page-break] { display:block; break-after:page; height:0; } [data-page-break="column"] { break-after:column; }
    [data-page-break="continuousSection"] { break-after:auto; }
    .word-toc { margin:0; padding:0; break-inside:avoid; color:#111827; }
    .word-toc .word-toc-heading { display:block; text-align:center; font-size:16pt; font-weight:700; line-height:1.44; color:#111827; letter-spacing:6pt; padding:0 0 7pt 6pt; margin:6pt 0 10pt; border-bottom:1pt solid #1f2937; }
    .word-toc .print-toc-row { display:flex; gap:3px; align-items:baseline; margin:2pt 0; line-height:calc(1.291667 * var(--grid-pitch, 15.6pt)); color:#111827; }
    .word-toc .print-toc-row[data-toc-level="1"] { font-size:11.5pt; font-weight:700; color:#111827; margin-top:6pt; margin-bottom:2.5pt; }
    .word-toc .print-toc-row[data-toc-level="2"] { font-size:10.5pt; font-weight:400; color:#1f2937; }
    .word-toc .print-toc-row[data-toc-level="3"], .word-toc .print-toc-row[data-toc-level="4"] { font-size:10pt; font-weight:400; color:#374151; }
    .word-toc .print-toc-row:last-of-type { padding-bottom:10pt; border-bottom:0.75pt solid #d1d5db; }
    .word-toc .print-toc-link { color:inherit; text-decoration:none; }
    .print-toc-row i { flex:1; }
    .print-toc-row i[data-leader="dot"] { border-bottom:0; height:2px; background:radial-gradient(circle, #374151 0.72px, transparent 0.96px) left bottom / 3.4px 2px repeat-x; align-self:baseline; margin-bottom:2.5px; }
    .print-toc-row i[data-leader="hyphen"] { border-bottom:1px dashed; }
    .print-toc-row i[data-leader="underscore"] { border-bottom:1px solid; } .print-toc-row i[data-leader="near"] { flex:0 0 4pt; }
    .print-notes { margin-top:18pt; padding-top:7pt; border-top:1px solid #777; font-size:9pt; }
    .print-watermark { position:fixed; z-index:-1; top:40%; left:50%; transform:translateX(-50%) rotate(-36deg); color:#0002; font-size:50pt; white-space:nowrap; }
    ${review === 'all' ? wordReviewRules(preferences.reviewAppearance,'.document') : ''}
    ${objectStyles}
    ${importedWordStyles}
    ${tableDesignStyles}
    ${wordDesignRules(layout,'.document')}
    ${wordManagedStyleRules('.document',layout.styleManagement)}`;
  return { html: output.body.innerHTML, css };
}

export async function openPdf(bytes) {
  const pdfjs = await import('pdfjs-dist/build/pdf.mjs');
  pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
  return pdfjs.getDocument({ data: new Uint8Array(bytes), isEvalSupported: false, useSystemFonts: true });
}

export function sheetOrder(count,layout) {
  const sheets=[];
  if (!isBookFold(layout)) {
    for (let page=1;page<=count;page+=2) sheets.push([page,page<count?page+1:null]);
    return sheets;
  }
  const capacity=Math.max(4,4*Math.floor((layout.bookFoldPages||Math.ceil(count/4)*4)/4));
  const pair=(left,right)=>layout.multiplePages==='reverseBook'?[right,left]:[left,right];
  for (let start=1;start<=count;start+=capacity) {
    const limit=Math.min(count,start+capacity-1);
    const end=start+4*Math.ceil((limit-start+1)/4)-1;
    const index=page=>page<=limit?page:null;
    for (let offset=0;offset<(end-start+1)/2;offset+=2) {
      sheets.push(pair(index(end-offset),index(start+offset)));
      sheets.push(pair(index(start+offset+1),index(end-offset-1)));
    }
  }
  return sheets;
}

export async function sheetPrintPayload(logical,layout,preview,{background,final=false}={}) {
  if (!splitSheets(layout)) return logical;
  const bytes=await preview(logical.html,logical.css,background);
  const task=await openPdf(bytes);
  try {
    const pdf=await task.promise;
    const canvas=document.createElement('canvas');
    const context=canvas.getContext('2d');
    const [width,height]=sheetDimensions(layout);
    const [cellWidth,cellHeight]=dimensions(layout);
    const order=sheetOrder(pdf.numPages,layout);
    const rasterScale=final?3:1.45;
    const slot=async index=>{
      if (!index) return '<div class="imposed-slot"></div>';
      const page=await pdf.getPage(index);
      const viewport=page.getViewport({scale:rasterScale});
      canvas.width=Math.ceil(viewport.width);
      canvas.height=Math.ceil(viewport.height);
      await page.render({canvas,canvasContext:context,viewport}).promise;
      const source=canvas.toDataURL();
      page.cleanup();
      return `<div class="imposed-slot"><img src="${source}" alt="第 ${index} 页"></div>`;
    };
    const sheets=[];
    for (const [first,second] of order) sheets.push(`<div class="imposed-sheet">${await slot(first)}${await slot(second)}</div>`);
    const css=`@page { size:${width}mm ${height}mm; margin:0; }
      html,body { margin:0; padding:0; }
      .imposed-sheet { width:${width}mm; height:${height-0.06}mm; overflow:hidden; display:flex; flex-direction:${layout.orientation==='landscape'?'row':'column'}; break-inside:avoid; }
      .imposed-sheet + .imposed-sheet { break-before:page; }
      .imposed-slot { flex:0 0 auto; width:${cellWidth}mm; height:${cellHeight}mm; overflow:hidden; }
      .imposed-slot img { display:block; width:100%; height:100%; object-fit:contain; object-position:top left; }`;
    return {html:sheets.join(''),css,pageSize:{width:Math.round(width*1000),height:Math.round(height*1000)}};
  } finally {
    await task.destroy();
  }
}

export async function renderPdf(container,bytes,{pageWidth,attachPage}={}) {
  const task=await openPdf(bytes);
  try {
    const document = await task.promise;
    if (!container.isConnected) return document.numPages;
    container.replaceChildren();
    const availableWidth = Math.max(240, Math.min(container.clientWidth - 32, 585));
    const width = pageWidth || (container.classList.contains('multi') ? availableWidth * 0.46 : availableWidth);
    for (let pageNumber = 1; pageNumber <= document.numPages && container.isConnected; pageNumber++) {
      const page = await document.getPage(pageNumber);
      const raw = page.getViewport({ scale: 1 });
      const ratio = Math.min(devicePixelRatio || 1, 1.6);
      const viewport = page.getViewport({ scale: width / raw.width * ratio });
      const canvas = container.ownerDocument.createElement('canvas');
      canvas.style.width = `${width}px`;
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      canvas.setAttribute('aria-label', `打印预览第 ${pageNumber} 页`);
      await page.render({ canvas, canvasContext: canvas.getContext('2d'), viewport }).promise;
      page.cleanup();
      if(attachPage)attachPage(canvas,pageNumber);
      else container.append(canvas);
    }
    return document.numPages;
  } finally {
    await task.destroy();
  }
}
