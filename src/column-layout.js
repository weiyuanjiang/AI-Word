import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { columnDefinition, columnSlots, noColumnBalance } from './column-settings.js';
import { planColumns } from './column-planner.js';
import { dimensions, effectiveMargins } from './model.js';
import './column-layout.css';

const columnKey=new PluginKey('wordColumns');
const empty={signature:'',decorations:DecorationSet.empty,skips:new Map()};
const decorations=(doc,parts)=>DecorationSet.create(doc,parts);
const round=value=>Math.round(value*100)/100;
const positionedPlans=new WeakMap();

export const WordColumns = Extension.create({
  name:'wordColumns',
  addProseMirrorPlugins() {
    return [new Plugin({
      key:columnKey,
      state:{
        init:()=>empty,
        apply(transaction,value) {
          return transaction.getMeta(columnKey) || (transaction.docChanged
            ? {...value,signature:null,decorations:value.decorations.map(transaction.mapping,transaction.doc)} : value);
        },
      },
      props:{decorations:state=>columnKey.getState(state).decorations},
    })];
  },
});

function renderPlan(view,signature,parts,skips=new Map()) {
  if (columnKey.getState(view.state).signature!==signature) view.dispatch(view.state.tr.setMeta(columnKey,{
    signature,decorations:decorations(view.state.doc,parts),skips,
  }).setMeta('addToHistory',false));
}

function makeSkips(view,count) {
  const doc=view.dom.ownerDocument;
  const marker=doc.createElement('div');
  marker.className='word-column-skips';
  marker.setAttribute('aria-hidden','true');
  for (let index=0;index<count;index++) {
    const skip=doc.createElement('div');
    skip.className='word-column-skip';
    marker.append(skip);
  }
  return marker;
}

function flowBreaks(view) {
  const breaks=[];
  let prevBreakAfter = false;
  view.state.doc.forEach((node,pos)=>{
    if (node.type.name==='pageBreak') {
      breaks.push({pos,end:pos+node.nodeSize,kind:node.attrs.kind});
      prevBreakAfter = false;
    } else {
      if (node.attrs.pageBreakBefore || prevBreakAfter) breaks.push({pos,end:pos,kind:'beforeBlock'});
      prevBreakAfter = Boolean(node.attrs.pageBreakAfter);
    }
  });
  return breaks;
}

function setMetric(style,name,value) {
  if (style.getPropertyValue(name)!==value) style.setProperty(name,value);
}

function spanColumn(view,definition,metrics) {
  const root=view.dom;
  root.classList.remove('word-column-positioned');
  root.classList.add('word-column-flow');
  const height=Math.max(20,metrics.pageHeight-metrics.top-metrics.bottom);
  const step=metrics.pageHeight+metrics.gap;
  const gap=Math.min(definition.gap,Math.max(0,root.offsetWidth-definition.count*12)/Math.max(1,definition.count-1));
  setMetric(root.style,'--word-column-count',String(definition.count));
  setMetric(root.style,'--word-column-gap',`${gap}px`);
  setMetric(root.style,'--word-column-rule',definition.separator?'1px solid #222':'none');
  setMetric(root.style,'--word-column-height',`${height}px`);
  setMetric(root.style,'--word-column-row-gap',`${step-height}px`);
  const breaks=flowBreaks(view);
  const skips=new Map(columnKey.getState(view.state).skips);
  const draw=()=>{
    const parts=[];
    for (const marker of breaks) {
      const count=skips.get(marker.pos)||0;
      if (marker.kind==='beforeBlock') {
        parts.push(Decoration.widget(marker.pos,active=>makeSkips(active,count+1),{
          key:`column-paragraph-page-${count}`,side:-1,ignoreSelection:true,
        }));
      } else {
        parts.push(Decoration.node(marker.pos,marker.end,{class:'word-column-jump'}));
        if (count) parts.push(Decoration.widget(marker.end,active=>makeSkips(active,count),{
          key:`column-skips-${count}`,side:-1,ignoreSelection:true,
        }));
      }
    }
    renderPlan(view,JSON.stringify(['flow',breaks,[...skips]]),parts,new Map(skips));
  };
  for (const pos of skips.keys()) if (!breaks.some(mark=>mark.pos===pos&&mark.kind!=='column')) skips.delete(pos);
  draw();
  for (const marker of breaks) {
    if (marker.kind==='column') continue;
    const node=view.nodeDOM(marker.pos);
    const target=marker.kind==='beforeBlock' ? node?.previousElementSibling?.firstElementChild : node;
    const bounds=target?.getBoundingClientRect?.();
    if (!bounds) continue;
    const body=root.getBoundingClientRect();
    const scale=root.offsetWidth?body.width/root.offsetWidth:metrics.zoom;
    const lane=(root.offsetWidth+gap)/definition.count;
    const column=Math.max(0,Math.min(definition.count-1,Math.round((bounds.left-body.left)/scale/lane)));
    const count=definition.count-column-1;
    if (count!==(skips.get(marker.pos)||0)) {
      skips.set(marker.pos,count);
      draw();
    }
  }
  const visibleHeight=root.getBoundingClientRect().height/metrics.zoom;
  return Math.max(1,Math.ceil((visibleHeight-.5)/step));
}

function clear(view) {
  view.dom.classList.remove('word-column-flow','word-column-positioned');
  positionedPlans.delete(view.dom);
  renderPlan(view,'',[]);
}

const mmToPx = 96 / 25.4;

function sectionHorizontalGeometry(layout) {
  const margins=effectiveMargins(layout);
  return JSON.stringify([...dimensions(layout),margins.right,margins.left]);
}

function groupBlocks(view,sections,width,metrics) {
  const groups=sections.map(({layout})=>{
    const format=columnDefinition(layout);
    const m=effectiveMargins(layout);
    const maxHeight=metrics ? Math.max(20,metrics.pageHeight-(m.top+m.bottom)*mmToPx) : null;
    return {layout,slots:columnSlots(layout,width),separator:format.separator,unequal:Boolean(format.widths),maxHeight,blocks:[],after:null};
  });
  const markers=[];
  let current=0;
  let childCount=0;
  let complete=true;
  view.state.doc.forEach((node,pos)=>{
    const index=childCount++;
    const group=groups[current];
    if (node.type.name==='pageBreak') {
      markers.push({pos,end:pos+node.nodeSize});
      if (node.attrs.section&&current+1<groups.length) {
        group.after=node.attrs.followingSectionType||node.attrs.section.followingSectionType||
          groups[current+1].layout.sectionType||(node.attrs.kind==='continuousSection'?'continuous':'nextPage');
        current++;
      } else group.blocks.push({break:node.attrs.kind==='column'?'column':'page'});
      return;
    }
    const source=view.nodeDOM(pos);
    if (source?.nodeType!==1) {
      complete=false;
      return;
    }
    const justifyFit=group.unequal&&node.type.name==='paragraph'&&node.attrs.textAlign==='justify'&&
      /^[\x20-\x7e]+$/.test(node.textContent)&&node.content.content.every(child=>child.isText);
    group.blocks.push({source,pos,index,end:pos+node.nodeSize,keepNext:node.attrs.keepNext,pageBreakBefore:node.attrs.pageBreakBefore,justifyFit});
  });
  return {groups,markers,childCount,complete};
}

const measureStyles=['font-family','font-size','font-weight','font-style','line-height','white-space','text-align',
  'letter-spacing','word-spacing','tab-size','direction','overflow-wrap','--heading-color','--grid-character-space'];

function measureGroups(view,groups) {
  const doc=view.dom.ownerDocument;
  const host=doc.createElement('div');
  host.className='document word-column-measure';
  host.setAttribute('aria-hidden','true');
  const style=doc.defaultView.getComputedStyle(view.dom);
  for (const name of measureStyles) {
    const value=style.getPropertyValue(name);
    if (value) host.style.setProperty(name,value);
  }
  const pending=[];
  for (const group of groups) {
    for (const block of group.blocks) {
      if (!block.source) continue;
      const sizes=new Map();
      for (const {width} of group.slots) {
        const key=round(width);
        if (sizes.has(key)) continue;
        const variant=compact=>{
          const slot=doc.createElement('div');
          slot.className='word-column-measure-slot';
          slot.style.width=`${key}px`;
          const element=block.source.cloneNode(true);
          element.classList.remove('word-positioned-block','word-even-page');
          element.classList.toggle('word-justify-fit',compact);
          slot.append(element);
          host.append(slot);
          return slot;
        };
        sizes.set(key,{normal:variant(false),compact:block.justifyFit?variant(true):null});
      }
      pending.push({block,slots:group.slots,sizes});
    }
  }
  doc.body.append(host);
  try {
    const win = doc.defaultView;
    for (const {block,slots,sizes} of pending) {
      block.compact=[];
      block.topMargin = parseFloat(win.getComputedStyle(block.source).marginTop) || 0;
      block.heights=slots.map(({width},index)=>{
        const {normal,compact}=sizes.get(round(width));
        const ordinary=normal.getBoundingClientRect().height;
        const adjusted=compact?.getBoundingClientRect().height??ordinary;
        // Word allows some inter-word space compression before wrapping
        // justified Latin text. Use it only when it avoids an extra line.
        block.compact[index]=adjusted+.5<ordinary;
        return block.compact[index]?adjusted:ordinary;
      });
    }
  } finally { host.remove(); }
}

function drawDividers(view,dividers,step,evenOffset) {
  const doc=view.dom.ownerDocument;
  const group=doc.createElement('div');
  group.className='word-column-divider-group';
  group.setAttribute('aria-hidden','true');
  for (const divider of dividers) {
    const rule=doc.createElement('span');
    rule.className='word-column-divider';
    rule.style.left=`${divider.left+(divider.page%2===1?evenOffset:0)}px`;
    rule.style.top=`${divider.y+divider.page*step}px`;
    rule.style.height=`${divider.height}px`;
    group.append(rule);
  }
  return group;
}

function positionColumns(view,sections,metrics) {
  if (!sections.every(section=>sectionHorizontalGeometry(section.layout)===sectionHorizontalGeometry(sections[0].layout))) return null;
  const root=view.dom;
  const width=root.getBoundingClientRect().width/metrics.zoom;
  const height=metrics.pageHeight-metrics.top-metrics.bottom;
  if (width<=0||height<=20) return null;
  const step=metrics.pageHeight+metrics.gap;
  const wrapSig=Array.from(root.querySelectorAll('.word-wrap-flow'),el=>`${el.childNodes.length}:${el.firstElementChild?.style?.width||''}`).join('|');
  const signature=JSON.stringify([round(width),round(height),step,wrapSig,sections.map(({layout})=>{
    const m=effectiveMargins(layout);
    return [columnDefinition(layout),noColumnBalance(layout),round(m.top),round(m.bottom)];
  }),
    getComputedStyle(root).lineHeight,getComputedStyle(root).letterSpacing,metrics.evenOffset||0]);
  const current=positionedPlans.get(root);
  if (current?.doc===view.state.doc&&current.signature===signature&&root.classList.contains('word-column-positioned')) return current.plan.pages;
  const {groups,markers,childCount,complete}=groupBlocks(view,sections,width,metrics);
  if (!complete) return null;
  measureGroups(view,groups);
  const plan=planColumns(groups,width,height);
  if (!plan) return null;
  root.classList.remove('word-column-flow');
  root.classList.add('word-column-positioned');
  const maxBottom=plan.placements.reduce((bottom,item)=>Math.max(bottom,item.page*step+item.y+item.height),0);
  setMetric(root.style,'--word-column-document-height',`${Math.max(maxBottom,(plan.pages-1)*step+1)}px`);
  const parts=markers.map(marker=>Decoration.node(marker.pos,marker.end,{class:'word-column-hidden'}));
  for (const item of plan.placements) {
    const mirror=item.page%2===1?(metrics.evenOffset||0):0;
    const topSuppress=item.suppressTopMargin ? ';margin-top:0' : '';
    parts.push(Decoration.node(item.pos,item.end,{
      class:item.compact?'word-positioned-block word-justify-fit':'word-positioned-block','data-word-column-lane':String(item.column),
      style:`--word-column-top:${item.page*step+item.y}px;--word-column-left:${item.left+mirror}px;--word-column-width:${item.width}px${topSuppress}`,
    }));
  }
  if (plan.dividers.length) {
    const evenOffset=metrics.evenOffset||0;
    parts.push(Decoration.widget(view.state.doc.content.size,active=>drawDividers(active,plan.dividers,step,evenOffset),{
      key:JSON.stringify([plan.dividers,step,evenOffset]),side:1,ignoreSelection:true,
    }));
  }
  renderPlan(view,JSON.stringify(['placed',plan,signature]),parts);
  positionedPlans.set(root,{signature,doc:view.state.doc,plan,childCount,height});
  return plan.pages;
}

export function paginateColumns(editor,sections,metrics) {
  const view=editor.view;
  const wordColumns=sections.find(section=>section.layout.columns>1);
  if (!metrics||!wordColumns||view.composing||!view.dom.offsetWidth) {
    if (!view.composing) clear(view);
    return null;
  }
  const definition=columnDefinition(wordColumns.layout);
  if (sections.length===1&&!definition.widths&&CSS.supports('column-wrap','wrap')) {
    positionedPlans.delete(view.dom);
    return spanColumn(view,definition,metrics);
  }
  const positioned=positionColumns(view,sections,metrics);
  if (positioned!=null) return positioned;
  clear(view);
  return null;
}

export function copyPositionedColumnPages(editor,body) {
  const snapshot=positionedPlans.get(editor.view.dom);
  if (!snapshot||snapshot.doc!==editor.state.doc||body.children.length!==snapshot.childCount) return false;
  const {plan,height}=snapshot;
  const nodes=Array.from(body.children);
  const pages=Array.from({length:plan.pages},()=>{
    const section=body.ownerDocument.createElement('section');
    section.className='print-column-page';
    section.style.height=`${height}px`;
    return section;
  });
  for (const placement of plan.placements) {
    const node=nodes[placement.index];
    node.classList.add('word-positioned-block');
    node.classList.toggle('word-justify-fit',placement.compact);
    node.style.setProperty('--word-column-top',`${placement.y}px`);
    node.style.setProperty('--word-column-left',`${placement.left}px`);
    node.style.setProperty('--word-column-width',`${placement.width}px`);
    pages[placement.page].append(node);
  }
  for (const divider of plan.dividers) {
    const rule=body.ownerDocument.createElement('span');
    rule.className='word-column-divider';
    rule.style.left=`${divider.left}px`;
    rule.style.top=`${divider.y}px`;
    rule.style.height=`${divider.height}px`;
    pages[divider.page].append(rule);
  }
  body.replaceChildren(...pages);
  return true;
}
