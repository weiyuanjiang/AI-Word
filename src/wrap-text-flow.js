import { PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { contourModes, freeWrapIntervals } from './wrap-contour.js';

const wrapFlowKey=new PluginKey('wordWrapFlow');
const blankFlow={decorations:DecorationSet.empty,signature:''};
const textBlocks=new Set(['paragraph','heading']);
const unsupportedText=/[\u0009\r\n\p{Script=Arabic}\p{Script=Hebrew}]/u;
const eastAsian=/^[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u;
const closing=/^[，。、：；？！）〕］】》〉」』”’％‰…]/u;
const opening=/[（〔［【《〈「『“‘]$/u;
const wordPieces=/[^\S\u00a0]+|[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}][\ufe00-\ufe0f]?|[^\s\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\-\u2010]+[\-\u2010]?|[\u00a0\-\u2010]/gu;
const hyphenEnd=/[-\u2010]$/u;
const graphemes=new Intl.Segmenter(undefined,{granularity:'grapheme'});
const pixels=value => parseFloat(value)||0;
const columnStarts=new WeakMap();

export const wrapFlowPlugin={
  key:wrapFlowKey,
  state:{
    init:() => blankFlow,
    apply(transaction, flow) {
      return transaction.getMeta(wrapFlowKey) ?? (transaction.docChanged
        ? {decorations:flow.decorations.map(transaction.mapping,transaction.doc),signature:null} : flow);
    },
  },
  props:{ decorations:state => wrapFlowKey.getState(state).decorations },
};

function textMeasurements(root, scale) {
  const doc=root.ownerDocument;
  const pen=doc.createElement('canvas').getContext('2d');
  const styles=new WeakMap(), cache=new Map();
  return (element,text) => {
    let type=styles.get(element);
    if (!type) {
      const style=doc.defaultView.getComputedStyle(element);
      const font=`${style.fontStyle} ${style.fontWeight} ${style.fontSize} ${style.fontFamily}`;
      const letter=style.letterSpacing==='normal'?'0px':style.letterSpacing;
      const word=style.wordSpacing==='normal'?'0px':style.wordSpacing;
      type={font,letter,word,id:[font,letter,word].join('|')};
      styles.set(element,type);
    }
    let widths=cache.get(type.id);
    if (!widths) { widths=new Map(); cache.set(type.id,widths); }
    if (!widths.has(text)) {
      pen.font=type.font;
      pen.letterSpacing=type.letter;
      pen.wordSpacing=type.word;
      widths.set(text,pen.measureText(text).width*scale);
    }
    return widths.get(text);
  };
}

function makeTokens(view,block,measure,availableWidth,scale) {
  const tokens=[];
  const win=view.dom.ownerDocument.defaultView;
  block.node.forEach((child,offset) => {
    const start=block.pos+1+offset;
    if (child.type.name==='hardBreak') { tokens.push({lineBreak:true,pos:start}); return; }
    if (!child.isText) {
      if (child.type.name==='bookmark' || child.attrs?.floating) return;
      if (child.type.name==='image' || child.type.name==='footnote') {
        const dom=view.nodeDOM(start);
        const box=dom?.getBoundingClientRect?.();
        const w=box?.width>0 ? box.width : (Number(child.attrs?.width)||12)*scale;
        const h=box?.height>0 ? box.height : (Number(child.attrs?.height)||14)*scale;
        tokens.push({pos:start,end:start+child.nodeSize,width:w,height:h,space:false,chinese:false,last:'\ufffc'});
      }
      return;
    }
    const location=view.domAtPos(start+(child.nodeSize>1?1:0),1);
    const element=location.node.nodeType===3 ? location.node.parentElement : location.node;
    const style=win.getComputedStyle(element);
    const height=(pixels(style.lineHeight)||pixels(style.fontSize)*1.2)*scale;
    const width=value => measure(element,value);
    const text=child.text;
    for (const token of text.matchAll(wordPieces)) {
      const value=token[0], pos=start+token.index;
      const space=/^\s+$/u.test(value) && !value.includes('\u00a0');
      const tokenWidth=width(value);
      if (!space && tokenWidth>availableWidth) {
        for (const {segment,index} of graphemes.segment(value)) tokens.push({pos:pos+index,width:width(segment),height,space:false});
        continue;
      }
      const prior=tokens.at(-1);
      const chinese=eastAsian.test(value);
      const joined=prior?.end===pos && !prior.space && !space && !hyphenEnd.test(prior.last)
        && (closing.test(value) || opening.test(prior.last) || !prior.chinese&&!chinese);
      if (joined && prior.width+tokenWidth<availableWidth) {
        prior.width+=tokenWidth;
        prior.height=Math.max(prior.height,height);
        prior.end=pos+value.length;
        prior.last=value;
        prior.chinese ||= chinese;
      } else tokens.push({pos,end:pos+value.length,width:tokenWidth,height,space,chinese,last:value});
    }
  });
  return tokens;
}

function configureBlock(view, block, layout, measure) {
  const style=view.dom.ownerDocument.defaultView.getComputedStyle(block.dom);
  const {scale}=layout;
  const insetLeft=(pixels(style.paddingLeft)+pixels(style.borderLeftWidth))*scale;
  const insetRight=(pixels(style.paddingRight)+pixels(style.borderRightWidth))*scale;
  const insetTop=(pixels(style.paddingTop)+pixels(style.borderTopWidth))*scale;
  const fragments=block.fragments.map(bounds=>({
    left:bounds.left+insetLeft,right:bounds.right-insetRight,top:bounds.top+insetTop,bottom:bounds.bottom,
  }));
  const width=Math.min(...fragments.map(fragment=>fragment.right-fragment.left));
  const baseHeight=pixels(style.lineHeight) || pixels(style.fontSize)*1.2;
  const indent=pixels(style.textIndent)*scale;
  if (style.direction!=='ltr' || !style.writingMode.startsWith('horizontal') || width<20*scale || indent<0 || baseHeight<1) return null;
  const tokens=makeTokens(view,block,measure,Math.max(width-1,1),scale);
  if (tokens.some(token=>!token.space&&token.width>width)) return null;
  const starts=block.offsets.map(({offset})=>block.pos+1+offset);
  const boundaries=starts.map(pos=>tokens.findIndex(token=>token.pos>=pos));
  const track=boundaries.length===fragments.length-1&&boundaries.every((value,index)=>
    value>0&&(!index||value>boundaries[index-1]));
  return { tokens,fragments,boundaries:track?boundaries:[],height:baseHeight*scale,indent,align:block.node.attrs.textAlign,scale };
}

function planLine(tokens, start, stop, outlines, {left,right,y,height}) {
  const intervals=freeWrapIntervals(outlines.filter(outline=>outline.left<right&&outline.right>left),y,y+height,left,right);
  const segments=[];
  let cursor=left, slot=0, end=start, lineHeight=0, explicitBreak=false;
  for (;end<stop;end++) {
    const token=tokens[end];
    if (token.lineBreak) { end++; explicitBreak=true; break; }
    if (token.space) { cursor+=token.width; lineHeight=Math.max(lineHeight,token.height); continue; }
    while (slot<intervals.length) {
      const [from,to]=intervals[slot];
      const x=Math.max(from,cursor);
      if (x+token.width>to+.02) {
        slot++;
        continue;
      }
      const prior=segments.at(-1);
      let segment=prior;
      if (prior?.slot!==slot) {
        const cumulative=prior?.cumulative||0;
        segment={slot,pos:token.pos,start:x,right:to,natural:cursor-cumulative,width:0,cumulative:cumulative+x-cursor};
        segments.push(segment);
      }
      segment.width=x+token.width-segment.start;
      cursor=x+token.width;
      lineHeight=Math.max(lineHeight,token.height);
      break;
    }
    if (slot>=intervals.length) break;
  }
  return {end,segments,lineHeight,explicitBreak};
}

function planBlock({tokens,fragments,boundaries,height,indent,align,scale}, outlines) {
  const operations=new Map();
  let fragmentIndex=0, y=fragments[0].top, offset=0, needsBreak=false;
  const advance=(pos,kind,value=0) => {
    const op=operations.get(pos)||[];
    op.push([kind,value]);
    operations.set(pos,op);
  };
  for (let index=0;offset<tokens.length;index++) {
    if (index>4096) return null;
    let fragment=fragments[fragmentIndex];
    const reached=boundaries.length?offset>=boundaries[fragmentIndex]:y+height*.45>fragment.bottom;
    if (fragmentIndex+1<fragments.length && reached) {
      fragment=fragments[++fragmentIndex];
      y=fragment.top;
    }
    const left=fragment.left+(index===0?indent:0);
    const line={left,right:fragment.right,y,height};
    const stop=boundaries[fragmentIndex]??tokens.length;
    let plan=planLine(tokens,offset,stop,outlines,line);
    while (plan.lineHeight>line.height+.01) {
      line.height=plan.lineHeight;
      plan=planLine(tokens,offset,stop,outlines,line);
    }
    if (plan.end <= offset) return null;
    if (needsBreak) advance(tokens[offset].pos,'break');
    let already=0;
    for (const run of plan.segments) {
      const spare=Math.max(0,run.right-run.start-run.width);
      const offset=align==='right'?spare:align==='center'?spare/2:0;
      const gap=run.start+offset-run.natural-already;
      if (gap>.04) {
        advance(run.pos,'space',Math.round(gap/scale*100)/100);
        already+=gap;
      }
    }
    offset=plan.end;
    needsBreak=!plan.explicitBreak;
    y+=Math.max(height,plan.lineHeight);
  }
  return operations;
}

function widget(view, operations) {
  const doc=view.dom.ownerDocument;
  const span=doc.createElement('span');
  span.className='word-wrap-flow';
  span.setAttribute('aria-hidden','true');
  for (const [kind,amount] of operations) {
    if (kind==='break') span.append(doc.createElement('br'));
    else {
      const spacer=doc.createElement('span');
      spacer.className='word-wrap-gap';
      spacer.style.width=`${amount}px`;
      span.append(spacer);
    }
  }
  return span;
}

const overlap=(a,b) => a.top<b.bottom && a.bottom>b.top && a.left<b.right && a.right>b.left;

function affectsBlock(item,block,outline=item.outline) {
  if (item.syntheticBlockFloat && block.pos <= item.entry.pos) return false;
  if (item.cell && block.cell!==item.cell) return false;
  if (!item.cell && item.anchorTable && block.table===item.anchorTable) return false;
  return block.fragments.some(bounds=>overlap(outline,bounds));
}

function acceptsBlock(block) {
  if (!block.node.textContent || block.node.attrs.paragraphStyle==='dropcap' || block.node.attrs.wordDropCap
    || block.node.content.size>16000 || unsupportedText.test(block.node.textContent)) return false;
  let simple=true;
  block.node.forEach(node=>{
    if (!node.isText && !['hardBreak','bookmark','footnote','image'].includes(node.type.name) && !node.attrs.floating) simple=false;
    if (node.marks.some(mark=>['subscript','superscript','revision'].includes(mark.type.name))) simple=false;
  });
  return simple;
}

function descendants(root,selector) {
  return Array.from(root.querySelectorAll(selector)).filter(item=>!item.closest('[data-word-object],.word-table-repeat-row'));
}

function previousRowGap(row) {
  return row.previousElementSibling?.classList.contains('word-wrap-row-gap')?row.previousElementSibling:null;
}

function tableGapDecorations(view,items) {
  const rows=new Map();
  for (const item of items) {
    if (item.cell || !item.anchorTable) continue;
    const anchor=item.entry.wrapper.closest('tr');
    let upcoming=anchor?.nextElementSibling;
    while (upcoming?.matches('.word-table-page-gap,.word-table-repeat-row')) upcoming=upcoming.nextElementSibling;
    const row=upcoming?.classList.contains('word-wrap-row-gap')?upcoming.nextElementSibling:upcoming;
    if (!row || !item.anchorTable.contains(row)) continue;
    const spans=Array.from(item.anchorTable.querySelectorAll('td[rowspan],th[rowspan]'))
      .some(cell=>cell.closest('table')===item.anchorTable && cell.rowSpan>1);
    if (spans || !overlap(item.outline,item.anchorTable.getBoundingClientRect())) continue;
    const prior=previousRowGap(row)?.getBoundingClientRect().height||0;
    const minimum=row.getBoundingClientRect().top-prior;
    const distance=Math.max(0,item.outline.bottom-minimum);
    if (distance<.25) continue;
    const width=Array.from(row.cells).reduce((total,cell)=>total+cell.colSpan,0);
    const height=Math.ceil(distance/item.page.scale*10)/10;
    const pos=view.posAtDOM(row,0,-1)-1;
    if (view.state.doc.nodeAt(pos)?.type.name!=='tableRow') continue;
    const old=rows.get(pos);
    if (!old || height>old.height) rows.set(pos,{height,width});
  }
  return rows;
}

function makeRowGap(view,{height,width}) {
  const doc=view.dom.ownerDocument;
  const row=doc.createElement('tr');
  const empty=doc.createElement('td');
  row.className='word-wrap-row-gap';
  row.setAttribute('aria-hidden','true');
  empty.colSpan=width;
  empty.style.height=`${height}px`;
  row.append(empty);
  return row;
}

function cellMinimums(view,items) {
  const cells=new Map();
  for (const {cell,entry,outline,page} of items) {
    if (!cell || cell.rowSpan>1 || cell.parentElement.dataset.wordRowHeightRule==='exact' ||
        getComputedStyle(cell).verticalAlign!=='top') continue;
    const resolved=view.state.doc.resolve(entry.pos);
    let depth=resolved.depth;
    while (depth>0&&!['tableCell','tableHeader'].includes(resolved.node(depth).type.name)) depth--;
    if (!depth) continue;
    const pos=resolved.before(depth);
    const cellHeight=Math.max(0,(outline.bottom-cell.getBoundingClientRect().top)/page.scale);
    const height=Math.ceil(cellHeight*10)/10;
    if (height>(cells.get(pos)?.height||0)) cells.set(pos,{height,size:resolved.node(depth).nodeSize});
  }
  return cells;
}

export function createWrapFlow(view, layouts) {
  for (const item of layouts) item.anchorTable=item.entry.wrapper.closest('table') || item.entry.wrapper.querySelector?.('table') || null;
  const drafts=layouts.filter(item=>Boolean(item.outline));
  if (!drafts.length) return {positions:new Set(),flow:blankFlow};
  const root=view.dom;
  if (view.composing) return {positions:new Set(),flow:blankFlow};
  const blocks=[];
  view.state.doc.descendants((node,pos) => {
    if (!textBlocks.has(node.type.name)) return;
    const dom=view.nodeDOM(pos);
    if (dom?.nodeType!==1 || !dom.offsetHeight) return false;
    const fragments=Array.from(dom.getClientRects()).filter(rect=>rect.width>1&&rect.height>1);
    const block={node,pos,dom,fragments,cell:dom.closest('td,th'),table:dom.closest('table')};
    if (drafts.some(item=>affectsBlock(item,block))) {
      block.offsets=fragmentOffsets(dom,fragments);
      blocks.push(block);
    }
    return false;
  });
  const measure=textMeasurements(root,drafts[0].page.scale);
  for (const block of blocks) if (acceptsBlock(block)) block.setup=configureBlock(view,block,drafts[0].page,measure);
  const otherFloats=layouts.filter(item=>!item.outline && ['square','topAndBottom'].includes(item.entry.f.wrap));
  let active=drafts.filter(item=>(item.syntheticBlockFloat || item.entry.wrapper.closest('p,h1,h2,h3,h4,h5,h6'))
    && !blocks.some(block=>block.node.textContent && affectsBlock(item,block) &&
      (!block.setup || otherFloats.some(other=>affectsBlock(other,block,other.rect)))));
  const fallback=drafts.filter(item=>!active.includes(item));
  while (fallback.length) {
    const failed=fallback.pop();
    const affected=active.filter(item=>blocks.some(block=>affectsBlock(item,block)&&affectsBlock(failed,block)));
    active=active.filter(item=>!affected.includes(item));
    fallback.push(...affected);
  }
  const positions=new Set(active.map(item => item.entry.pos));
  if (!positions.size) return {positions,flow:blankFlow};
  const rendered=[];
  const signatures=[];
  for (const block of blocks) {
    const influence=active.filter(item=>affectsBlock(item,block));
    if (!influence.length || !block.node.textContent) continue;
    const operations=block.setup && planBlock(block.setup,influence.map(item=>item.outline));
    if (!operations) return {positions:new Set(),flow:blankFlow};
    if (!operations.size) continue;
    if (block.dom.classList.contains('word-contour-paragraph')) {
      columnStarts.set(block.dom,block.offsets);
    }
    rendered.push(Decoration.node(block.pos,block.pos+block.node.nodeSize,{class:'word-contour-paragraph'}));
    for (const [pos,edits] of operations) {
      const key=JSON.stringify(edits);
      signatures.push(`${pos}:${key}`);
      rendered.push(Decoration.widget(pos,activeView=>widget(activeView,edits),{key,side:-1,marks:[],ignoreSelection:true}));
    }
  }
  for (const [pos,space] of tableGapDecorations(view,active)) {
    const key=`row:${space.height}:${space.width}`;
    signatures.push(`${pos}:${key}`);
    rendered.push(Decoration.widget(pos,activeView=>makeRowGap(activeView,space),{key,side:-1,ignoreSelection:true}));
  }
  for (const [pos,{height,size}] of cellMinimums(view,active)) {
    signatures.push(`${pos}:cell:${height}`);
    rendered.push(Decoration.node(pos,pos+size,{class:'word-wrap-sized-cell',style:`height:${height}px`}));
  }
  const signature=signatures.join(';');
  const current=wrapFlowKey.getState(view.state);
  const flow=current.signature===signature?current:{decorations:DecorationSet.create(view.state.doc,rendered),signature};
  return {positions,flow};
}

export function updateWrapFlow(view, flow) {
  if (wrapFlowKey.getState(view.state).signature===flow.signature) return;
  view.dispatch(view.state.tr.setMeta(wrapFlowKey,flow).setMeta('addToHistory',false));
  view.dom.ownerDocument.defaultView?.dispatchEvent(new CustomEvent('word-wrap-flow-updated'));
}

function inlineLocations(block) {
  const controls=[], content=[];
  let offset=0;
  function scan(container) {
    for (const node of container.childNodes) {
      if (node.nodeType===3) {
        content.push({node,offset,length:node.length});
        offset+=node.length;
        continue;
      }
      if (node.nodeType!==1 || node.matches('.ProseMirror-trailingBreak,.ProseMirror-separator')) continue;
      if (node.classList.contains('word-wrap-flow')) {
        controls.push({node,offset});
      } else if (node.matches('[data-word-object],br')) {
        content.push({node,offset,length:1});
        offset++;
      } else scan(node);
    }
  }
  scan(block);
  return {controls,content,length:offset};
}

function fragmentOffsets(block,fragments) {
  if (fragments.length<2 || block.tagName!=='P') return [];
  const {content}=inlineLocations(block);
  const text=content.filter(item=>item.node.nodeType===3&&item.length);
  const range=block.ownerDocument.createRange();
  const coordinate=(node,index)=>{
    range.setStart(node,index);
    range.setEnd(node,index+1);
    const box=range.getBoundingClientRect();
    const x=(box.left+box.right)/2,y=(box.top+box.bottom)/2;
    const exact=fragments.findIndex(part=>x>=part.left-1&&x<=part.right+1&&y>=part.top-1&&y<=part.bottom+1);
    if (exact>=0) return exact;
    let best=0,distance=Infinity;
    for (const [position,part] of fragments.entries()) {
      const gap=Math.max(0,part.top-y,y-part.bottom)*4+Math.max(0,part.left-x,x-part.right);
      if (gap<distance) {best=position;distance=gap;}
    }
    return best;
  };
  const offsets=[];
  for (let slice=1;slice<fragments.length;slice++) {
    const first=text.find(item=>coordinate(item.node,item.length-1)>=slice);
    if (!first) continue;
    let lo=0,hi=first.length-1;
    while (lo<hi) {
      const mid=(lo+hi)>>1;
      if (coordinate(first.node,mid)>=slice) hi=mid;
      else lo=mid+1;
    }
    const axis=fragments[slice].left<=fragments[slice-1].left+1&&fragments[slice].top>fragments[slice-1].top+5?'page':'column';
    offsets.push({offset:first.offset+lo,axis});
  }
  return offsets;
}

function startRange(range,item,offset) {
  if (item.node.nodeType===3) range.setStart(item.node,offset-item.offset);
  else if (offset===item.offset) range.setStartBefore(item.node);
  else range.setStartAfter(item.node);
}

function splitTail(target,item,offset,control) {
  const range=target.ownerDocument.createRange();
  const inner=control?.parentElement || item.node.parentElement;
  if (control) range.setStartBefore(control);
  else startRange(range,item,offset);
  range.setEnd(target,target.childNodes.length);
  const tail=range.extractContents();
  // Range extraction may leave an empty styled span whose metrics would create a blank line.
  let ancestor=inner;
  while (ancestor && ancestor!==target && ancestor.childNodes.length<=1 &&
         (!ancestor.firstChild || ancestor.firstChild.nodeType===3&&!ancestor.firstChild.length)) {
    const parent=ancestor.parentElement;
    ancestor.remove();
    ancestor=parent;
  }
  return tail;
}

function keepColumnBreaks(target,offsets) {
  for (const {offset,axis} of offsets.slice().reverse()) {
    const {controls,content}=inlineLocations(target);
    const item=content.find(node=>offset>=node.offset&&offset<node.offset+node.length);
    if (!item) continue;
    const control=controls.find(node=>node.offset===offset)?.node;
    const next=target.cloneNode(false);
    next.removeAttribute('id');
    next.classList.add('word-contour-continuation');
    next.style.breakBefore=axis;
    next.style.marginTop='0';
    next.style.textIndent='0';
    next.append(splitTail(target,item,offset,control));
    if (control?.firstChild?.nodeName==='BR') control.firstChild.remove();
    target.style.marginBottom='0';
    target.after(next);
  }
}

export function copyWrapFlow(source,destination) {
  const selector='p,h1,h2,h3,h4,h5,h6';
  const sourceBlocks=descendants(source,selector);
  const targetBlocks=descendants(destination,selector);
  if (sourceBlocks.length!==targetBlocks.length) return false;
  const placements=[];
  for (const [index,block] of sourceBlocks.entries()) {
    if (!block.classList.contains('word-contour-paragraph')) continue;
    const target=targetBlocks[index];
    if (block.textContent!==target.textContent) return false;
    const live=inlineLocations(block), printable=inlineLocations(target);
    if (live.length!==printable.length) return false;
    placements.push({target,controls:live.controls,content:printable.content,offsets:columnStarts.get(block)||[]});
  }
  const doc=destination.ownerDocument;
  const sourceTables=descendants(source,'table');
  const targetTables=descendants(destination,'table');
  if (sourceTables.length!==targetTables.length) return false;
  const rowPlacements=[];
  const tablePlacements=[];
  const cellPlacements=[];
  for (const [index,table] of sourceTables.entries()) {
    const rows=Array.from(table.rows).filter(row=>!row.matches('.word-wrap-row-gap,.word-table-page-gap,.word-table-repeat-row'));
    const target=targetTables[index];
    const targetRows=Array.from(target.rows);
    if (rows.length!==targetRows.length) return false;
    if (table.querySelector('.word-wrap-row-gap,.word-contour-positioned,.word-contour-paragraph')) tablePlacements.push({table,target});
    for (const [rowIndex,row] of rows.entries()) {
      const rowGap=previousRowGap(row);
      if (rowGap) rowPlacements.push({rowGap,target:targetRows[rowIndex]});
      if (row.cells.length!==targetRows[rowIndex].cells.length) return false;
      for (const [cellIndex,cell] of Array.from(row.cells).entries()) {
        if (cell.classList.contains('word-wrap-sized-cell')) cellPlacements.push({cell,target:targetRows[rowIndex].cells[cellIndex]});
      }
    }
  }
  for (const {table,target} of tablePlacements) {
    const sourceColumns=table.querySelector(':scope > colgroup');
    const targetColumns=target.querySelector(':scope > colgroup');
    if (sourceColumns) {
      const copy=doc.importNode(sourceColumns,true);
      if (targetColumns) targetColumns.replaceWith(copy);
      else target.prepend(copy);
    }
    for (const prop of ['width','min-width','table-layout','--word-table-padding-top','--word-table-padding-right',
      '--word-table-padding-bottom','--word-table-padding-left']) {
      const value=table.style.getPropertyValue(prop);
      if (value) target.style.setProperty(prop,value);
    }
  }
  for (const {rowGap,target} of rowPlacements) {
    const spacer=doc.importNode(rowGap,true);
    spacer.classList.remove('ProseMirror-widget');
    spacer.removeAttribute('contenteditable');
    target.before(spacer);
  }
  for (const {cell,target} of cellPlacements) target.style.height=cell.style.height;
  for (const {target,controls,content,offsets} of placements) {
    target.classList.add('word-contour-paragraph');
    let index=content.length-1;
    for (const control of controls.slice().reverse()) {
      while (index>=0 && content[index].offset>control.offset) index--;
      const item=content[index];
      if (!item || control.offset>item.offset+item.length) continue;
      const spacer=doc.importNode(control.node,true);
      spacer.classList.remove('ProseMirror-widget');
      spacer.removeAttribute('contenteditable');
      target.append(spacer,splitTail(target,item,control.offset));
    }
    keepColumnBreaks(target,offsets);
  }
  return true;
}
