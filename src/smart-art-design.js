import { NodeSelection } from '@tiptap/pm/state';
import { closeHistory } from '@tiptap/pm/history';
import { strToU8, zipSync } from 'fflate';
import { dialog, field, prompt } from './dialogs.js';
import { colorIsValid, escapeHtml as h } from './model.js';
import { icon, menuItems, paintIcons } from './ui.js';
import { readDocx } from './word-format.js';
import { attr, child, elements } from './word-xml.js';
import {
  changeSmartArtNodes, createSmartArtData, currentSmartArtLibrary, editSmartArtData, isOrganizationChart,
  loadSmartArtLibrary, presetArtwork, smartArtCategories, smartArtNodeControls,
} from './smart-art-model.js';
import './smart-art-design.css';

const sessions=new WeakMap();
const packageNamespace='http://schemas.microsoft.com/office/2006/xmlPackage';
const contentTypesNamespace='http://schemas.openxmlformats.org/package/2006/content-types';
const galleryNames={layout:['layouts','布局'],color:['colors','更改颜色'],style:['styles','SmartArt 样式']};
const quickStyleNames={simple:'最适合文档', '3D':'三维'};
const paletteNames={mainScheme:'主要主题颜色',colorful:'彩色',accent1:'个性色 1',accent2:'个性色 2',accent3:'个性色 3',accent4:'个性色 4',accent5:'个性色 5',accent6:'个性色 6'};
const shapeKinds=[['rect','矩形'],['roundRect','圆角矩形'],['ellipse','椭圆'],['diamond','菱形']];
const poly={
  chevron:'polygon(0 0,73% 0,100% 50%,73% 100%,0 100%,27% 50%)',
  rightArrow:'polygon(0 26%,60% 26%,60% 0,100% 50%,60% 100%,60% 74%,0 74%)',
  leftArrow:'polygon(100% 26%,40% 26%,40% 0,0 50%,40% 100%,40% 74%,100% 74%)',
  diamond:'polygon(50% 0,100% 50%,50% 100%,0 50%)',
  triangle:'polygon(50% 0,100% 100%,0 100%)',
  hexagon:'polygon(25% 0,75% 0,100% 50%,75% 100%,25% 100%,0 50%)',
};

const session=app=>sessions.get(app);
function selection(app) {
  const selection=app.editor?.state.selection;
  if (!(selection instanceof NodeSelection)||selection.node.type.name!=='wordSmartArt') return null;
  return {pos:selection.from,node:selection.node,id:selection.node.attrs.objectId,design:selection.node.attrs.smartDesign};
}

function findSmartArt(editor,id) {
  if(!editor||!id) return null;
  let result;
  editor.state.doc.descendants((node,pos)=>{
    if(result) return false;
    if(node.type.name==='wordSmartArt'&&node.attrs.objectId===id) result={node,pos,id};
  });
  return result;
}

function selectedMember(app,record) {
  const state=session(app);
  const id=state?.activeNode;
  return record?.design?.nodes.find(node=>node.id===id)||record?.design?.nodes[0];
}

export function smartArtRibbonState(app) {
  const record=selection(app);
  if(!record?.design) return null;
  const design=record.design;
  const node=selectedMember(app,record);
  const controls=smartArtNodeControls(design,node?.id);
  return {design,node,pane:session(app)?.paneObject===record.id,editable:app.isEditable(),
    canPromote:controls.parent>=0,canDemote:controls.previous>=0,canUp:controls.previous>=0,canDown:controls.next>=0,
    canBranch:isOrganizationChart(design.layout)&&controls.end>controls.index+1,
    catalog:currentSmartArtLibrary(),
  };
}

const drawColor=value=>colorIsValid(value)?value:'transparent';
export function smartArtThumb(item,lib,kind='layout',design) {
  const layout=kind==='layout'?item:lib.layoutsById.get(design?.layout)||lib.layouts[0];
  const palette=kind==='color'?item:lib.colorsById.get(design?.color);
  const style=kind==='style'?item:lib.stylesById.get(design?.style);
  const shapes=presetArtwork(layout,lib,[],palette,style).map(shape=>{
    const styleText=[
      `left:${shape.left/lib.width*100}%`,`top:${shape.top/lib.height*100}%`,
      `width:${Math.max(.1,shape.width/lib.width*100)}%`,`height:${Math.max(.4,shape.height/lib.height*100)}%`,
      `background:${drawColor(shape.fill)}`,`border-color:${drawColor(shape.stroke)}`,
      `transform:rotate(${shape.rotation||0}deg)`,
    ];
    if(Object.hasOwn(poly,shape.kind)) styleText.push(`clip-path:${poly[shape.kind]}`);
    if(shape.kind==='ellipse'||shape.kind==='roundRect') styleText.push(`border-radius:${shape.kind==='ellipse'?'50%':'15%'}`);
    return `<i class="${shape.effect||''}" style="${styleText.join(';')}"></i>`;
  }).join('');
  return `<span class="word-smartart-thumb" aria-hidden="true">${shapes}</span>`;
}

export function smartArtRibbonGallery(items,lib,kind,design) {
  if(!lib||!items.length) return '';
  return `<div class="word-smartart-ribbon-gallery">${items.map(item=>`<button type="button" class="${item.id===design[kind]?'current':''}" title="${h(item.name)}"
    aria-label="${h(item.name)}" data-action="smartArtPreset" data-arg="${kind}|${h(item.id)}">${smartArtThumb(item,lib,kind,design)}</button>`).join('')}</div>`;
}

function galleryDialog(lib,current) {
  const layout=lib.layoutsById.get(current?.layout)||lib.layoutsById.get(lib.defaultLayout)||lib.layouts[0];
  const content=`<div class="word-smartart-chooser">
      <div class="word-smartart-categories" role="listbox" aria-label="SmartArt 类别">
        ${smartArtCategories.filter(([category])=>category==='all'||lib.layouts.some(item=>item.category===category)).map(([category,label])=>
          `<button type="button" role="option" aria-selected="false" data-category="${category}">${icon(category==='hierarchy'?'Network':category==='cycle'?'RefreshCw':category==='picture'?'Image':'LayoutGrid')}<span>${h(label)}</span></button>`).join('')}
      </div>
      <div class="word-smartart-options" role="listbox" aria-label="SmartArt 图形"></div>
      <div class="word-smartart-detail" aria-live="polite"></div>
      <input type="hidden" name="layout" value="${h(layout.id)}">
    </div>`;
  return dialog('选择 SmartArt 图形',content,{accept:'确定',cancel:'取消',className:'office-native-dialog word-smartart-dialog',setup(form){
    const options=form.querySelector('.word-smartart-options');
    const details=form.querySelector('.word-smartart-detail');
    const input=form.elements.layout;
    let category='all';
    const choose=(item,focus=false)=>{
      if(!item) return;
      input.value=item.id;
      for(const button of options.querySelectorAll('button')) {
        const current=button.dataset.preset===item.id;
        button.setAttribute('aria-selected',String(current));
        button.tabIndex=current?0:-1;
        if(current&&focus) button.focus();
      }
      details.innerHTML=`${smartArtThumb(item,lib,'layout',current)}<strong>${h(item.name)}</strong><p>${h(item.description)}</p>`;
    };
    const show=(name,focus=false)=>{
      category=name;
      const entries=lib.layouts.filter(item=>name==='all'||item.category===name);
      for(const button of form.querySelectorAll('[data-category]')) button.setAttribute('aria-selected',String(button.dataset.category===name));
      options.innerHTML=smartArtCategories.filter(([key])=>name==='all'?key!=='all':key===name).map(([key,label])=>{
        const layouts=entries.filter(item=>item.category===key);
        if(!layouts.length) return '';
        return `<h4>${h(label)}</h4>${layouts.map(item=>`<button type="button" role="option" tabindex="-1" title="${h(item.name)}" aria-label="${h(item.name)}"
          data-preset="${h(item.id)}">${smartArtThumb(item,lib,'layout',current)}</button>`).join('')}`;
      }).join('');
      choose(entries.find(item=>item.id===input.value)||entries[0],focus);
    };
    form.addEventListener('click',event=>{
      const button=event.target.closest('[data-category],[data-preset]');
      if(button?.dataset.category) show(button.dataset.category);
      if(button?.dataset.preset) choose(lib.layoutsById.get(button.dataset.preset));
    });
    form.addEventListener('dblclick',event=>{
      if(event.target.closest('[data-preset]')) form.requestSubmit(form.querySelector('button[type=submit]'));
    });
    form.addEventListener('keydown',event=>{
      if(!['ArrowUp','ArrowDown','ArrowLeft','ArrowRight'].includes(event.key)) return;
      const target=event.target;
      const delta=event.key==='ArrowUp'||event.key==='ArrowLeft'?-1:1;
      if(target.matches('[data-category]')) {
        const categories=[...form.querySelectorAll('[data-category]')];
        const next=categories[Math.max(0,Math.min(categories.length-1,categories.indexOf(target)+delta))];
        if(next) {show(next.dataset.category);next.focus();}
      } else if(target.matches('[data-preset]')) {
        const items=[...options.querySelectorAll('[data-preset]')];
        const stride=event.key==='ArrowUp'||event.key==='ArrowDown'?4:1;
        const next=items[Math.max(0,Math.min(items.length-1,items.indexOf(target)+delta*stride))];
        if(next) choose(lib.layoutsById.get(next.dataset.preset),true);
      } else return;
      event.preventDefault();
    });
    show(category,true);
  }});
}

const item=(label,action,arg,glyph,disabled=false)=>({label,action,arg,glyph,disabled});

export function smartArtMenu(name,app) {
  if(!['smartArtAdd','smartArtLayouts','smartArtColors','smartArtStyles','smartArtShape','smartArtOrganization'].includes(name)) return null;
  const context=smartArtRibbonState(app);
  if(name==='smartArtAdd') {
    return menuItems([
      item('在后面添加形状','smartArtNode','after','Plus'),item('在前面添加形状','smartArtNode','before','Plus'),
      item('在上方添加形状','smartArtNode','above','ArrowUp',context?.design.category!=='hierarchy'),
      item('在下方添加形状','smartArtNode','below','ArrowDown',context?.design.category!=='hierarchy'),
      item('添加助理','smartArtNode','assistant','UserRoundPlus',!isOrganizationChart(context?.design.layout)),
    ]);
  }
  if(name==='smartArtOrganization') return menuItems(['标准','两边','左悬挂','右悬挂'].map((label,index)=>({
    ...item(label,'smartArtOrganization',index+1,'Network'),active:(context?.node?.orgLayout||1)===index+1,
  })));
  if(name==='smartArtShape') return menuItems(shapeKinds.map(([kind,label])=>item(label,'smartArtShape',kind,'Shapes')));
  const lib=context?.catalog;
  if(!lib||!context) return menuItems([item('选择 SmartArt 图形…','smartArtChoose',null,'Workflow')]);
  const kind=name==='smartArtColors'?'color':name==='smartArtStyles'?'style':'layout';
  const [key,title]=galleryNames[kind];
  const byCategory=new Map();
  for(const item of lib[key]) {
    if(kind==='layout'&&item.category!==context.design.category) continue;
    if(!byCategory.has(item.category)) byCategory.set(item.category,[]);
    byCategory.get(item.category).push(item);
  }
  return `<div class="word-smartart-popup" aria-label="${h(title)}">${[...byCategory].map(([category,entries])=>{
    const headings=kind==='color'?paletteNames:kind==='style'?quickStyleNames:Object.fromEntries(smartArtCategories);
    return `<section><h4>${h(headings[category]||title)}</h4>${smartArtRibbonGallery(entries,lib,kind,context.design)}</section>`;
  }).join('')}${kind==='layout'?menuItems([item('其他布局…','smartArtChoose',null,'LayoutGrid')]):''}</div>`;
}

function flatWordDocument(source) {
  if(typeof source!=='string'||/<!DOCTYPE|<!ENTITY/i.test(source)) return null;
  const root=new DOMParser().parseFromString(source,'application/xml').documentElement;
  if(root?.namespaceURI!==packageNamespace||root.localName!=='package') return null;
  const parts={}, overrides=[];
  const serializer=new XMLSerializer();
  for(const part of elements(root)) {
    const file=attr(part,'name')?.replace(/^\//,'');
    const type=attr(part,'contentType');
    if(!file||!type||!(/^(word\/|_rels\/|docProps\/)/.test(file))||file.includes('..')) continue;
    const xml=elements(child(part,'xmlData'))[0];
    const binary=child(part,'binaryData')?.textContent.replace(/\s+/g,'');
    if(xml) parts[file]=strToU8(serializer.serializeToString(xml));
    else if(binary) parts[file]=Uint8Array.from(atob(binary),code=>code.charCodeAt(0));
    else continue;
    if(!file.endsWith('.rels')) overrides.push(`<Override PartName="/${h(file)}" ContentType="${h(type)}"/>`);
  }
  parts['[Content_Types].xml']=strToU8(`<Types xmlns="${contentTypesNamespace}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${overrides.join('')}</Types>`);
  const doc=readDocx(zipSync(parts),'SmartArt');
  for(const block of doc.content.content||[]) {
    const object=(block.content||[]).find(node=>node.type==='wordSmartArt');
    if(object?.attrs.smartDesign) return object.attrs;
  }
  return null;
}

function nativeInput(attrs) {
  const {width,height,smartDesign}=attrs;
  return {width,height,layout:smartDesign.layout,style:smartDesign.style,color:smartDesign.color,reverse:smartDesign.reverse,
    nodes:smartDesign.nodes};
}

function needsNativePreview(attrs) {
  if(attrs.smartDesign.local) return true;
  if(attrs.nativeDrawing.assets.some(part=>/^image\//i.test(part.type))) return false;
  const design=attrs.smartDesign;
  return Boolean(currentSmartArtLibrary()?.layoutsById.has(design.layout));
}

function finishNativePreview(app,job,response) {
  const editor=app.editor;
  const current=findSmartArt(editor,job.objectId);
  if(current?.node.attrs.smartDesign!==job.design||!response?.xml||!app.isEditable()) return;
  const updated=flatWordDocument(response.xml);
  if(!updated||updated.smartDesign.nodes.length!==job.design.nodes.length||updated.smartDesign.layout!==job.design.layout) return;
  if(job.design.reverse&&!response.reverse) return;
  const remap=new Map(updated.smartDesign.nodes.map((item,index)=>[item.id,job.design.nodes[index].id]));
  const artwork={...updated.artwork,shapes:updated.artwork.shapes.map(shape=>({...shape,nodeId:remap.get(shape.nodeId)||null}))};
  const attrs={...current.node.attrs,nativeDrawing:updated.nativeDrawing,artwork};
  const tx=editor.state.tr.setNodeMarkup(current.pos,undefined,attrs).setMeta('skipRevision',true).setMeta('addToHistory',false);
  if(selection(app)?.pos===current.pos) tx.setSelection(NodeSelection.create(tx.doc,current.pos));
  editor.view.dispatch(tx);
  app.syncRibbon();
}

function queueNativePreview(app,objectId,attrs) {
  const state=session(app);
  if(!state||!app.desktop.renderSmartArt||!needsNativePreview(attrs)) return;
  const prior=state.jobs.get(objectId);
  if(prior?.timeout) clearTimeout(prior.timeout);
  const job={objectId,design:attrs.smartDesign,editor:app.editor,timeout:null,promise:null};
  const start=()=>{
    if(job.promise) return job.promise;
    clearTimeout(job.timeout);
    job.timeout=null;
    const waiting=state.inFlight.get(objectId)||Promise.resolve();
    job.promise=waiting.then(()=>{
      if(app.editor!==job.editor||state.jobs.get(objectId)!==job) return null;
      const render=app.desktop.renderSmartArt(nativeInput(attrs));
      state.inFlight.set(objectId,render);
      return render.finally(()=>{if(state.inFlight.get(objectId)===render) state.inFlight.delete(objectId);});
    }).then(response=>{
      if(app.editor===job.editor&&state.jobs.get(objectId)===job) finishNativePreview(app,job,response);
    }).catch(()=>{}).finally(()=>{if(state.jobs.get(objectId)===job) state.jobs.delete(objectId);});
    return job.promise;
  };
  job.start=start;
  job.timeout=setTimeout(start,280);
  state.jobs.set(objectId,job);
}

export async function flushSmartArt(app) {
  const state=session(app);
  if(!state) return;
  const jobs=[...state.jobs.values()].filter(job=>job.editor===app.editor&&findSmartArt(app.editor,job.objectId)?.node.attrs.smartDesign===job.design);
  if(!jobs.length) return;
  let timer;
  try { await Promise.race([Promise.allSettled(jobs.map(job=>job.start())),new Promise(resolve=>{timer=setTimeout(resolve,6500);})]); }
  finally {clearTimeout(timer);}
}

function dispatchSmartArt(app,record,design,{history=true,activeNode,focus=false}={}) {
  if(!record||!design||!app.isEditable()||!currentSmartArtLibrary()) return false;
  const editor=app.editor;
  if(editor.state.doc.nodeAt(record.pos)!==record.node) return false;
  const attrs=editSmartArtData(record.node.attrs,design,currentSmartArtLibrary());
  const state=session(app);
  if(activeNode) state.activeNode=activeNode;
  let tx=editor.state.tr.setNodeMarkup(record.pos,undefined,attrs).setMeta('skipRevision',true);
  if(history) tx=closeHistory(tx);
  tx.setSelection(NodeSelection.create(tx.doc,record.pos));
  editor.view.dispatch(tx);
  queueNativePreview(app,record.id,attrs);
  app.syncRibbon();
  if(focus) requestAnimationFrame(()=>focusPaneNode(state));
  return true;
}

function focusPaneNode(state) {
  const focus=state?.pane.querySelector(`textarea[data-smart-text="${CSS.escape(state.activeNode||'')}"]`);
  if(focus&&state.pane.contains(focus)&&!state.pane.hidden) focus.focus({preventScroll:true});
}

function positionPane(app,record,state) {
  const frame=app.editor.view.nodeDOM(record.pos)?.querySelector('.word-object-frame');
  if(!frame) return;
  const bounds=frame.getBoundingClientRect();
  const viewport=frame.closest('.canvas')?.getBoundingClientRect()||{left:0,top:0,bottom:innerHeight};
  const node=frame.querySelector(`[data-smart-art-node="${CSS.escape(state.activeNode||'')}"]`);
  const nodeBounds=node?.getBoundingClientRect();
  state.widgets.hidden=!app.isEditable()||!nodeBounds||nodeBounds.top<viewport.top||nodeBounds.bottom>viewport.bottom;
  if(!state.widgets.hidden) {
    state.widgets.style.left=`${nodeBounds.left}px`;
    state.widgets.style.top=`${nodeBounds.top}px`;
    state.widgets.style.setProperty('--smart-node-w',`${nodeBounds.width}px`);
    state.widgets.style.setProperty('--smart-node-h',`${nodeBounds.height}px`);
  }
  if(state.pane.hidden) return;
  if(bounds.bottom<viewport.top||bounds.top>viewport.bottom) {
    state.pane.style.visibility='hidden';
    return;
  }
  const left=bounds.left-state.pane.offsetWidth-4;
  const fallback=bounds.right+state.pane.offsetWidth<=innerWidth-5?bounds.right-2:14;
  state.pane.style.visibility='';
  state.pane.style.left=`${Math.max(5,Math.round(left<viewport.left?fallback:left))}px`;
  state.pane.style.top=`${Math.max(viewport.top+2,Math.min(innerHeight-state.pane.offsetHeight-5,Math.round(bounds.top)))}px`;
}

export function syncSmartArtPane(app) {
  const state=session(app);
  if(!state) return;
  const record=selection(app);
  const active=record?.design&&!app.state.backstage;
  if(active&&!currentSmartArtLibrary()&&!state.loading) {
    state.loading=true;
    loadSmartArtLibrary().then(()=>app.syncRibbon()).catch(()=>{}).finally(()=>{state.loading=false;});
  }
  if(state.lastObject!==record?.id) {
    state.lastObject=record?.id;
    state.activeNode=record?.design?.nodes[0]?.id;
  }
  state.pane.hidden=!active||state.paneObject!==record.id;
  if(!active) {state.widgets.hidden=true;return;}
  const marker=app.editor.view.nodeDOM(record.pos);
  for(const shape of marker?.querySelectorAll('[data-smart-art-node]')||[]) {
    shape.classList.toggle('current',state.activeNode===shape.dataset.smartArtNode);
  }
  marker?.querySelector('[data-action="smartArtPane"]')?.setAttribute('aria-expanded',String(!state.pane.hidden));
  const nodeControl=smartArtNodeControls(record.design,state.activeNode);
  state.widgets.querySelector('[data-arg="up"]').disabled=nodeControl.previous<0;
  state.widgets.querySelector('[data-arg="down"]').disabled=nodeControl.next<0;
  positionPane(app,record,state);
  if(state.pane.hidden) return;
  const nodes=record.design.nodes;
  const signature=nodes.map(node=>`${node.id}:${node.level}:${node.assistant}`).join(',');
  if(state.signature!==signature) {
    state.signature=signature;
    state.rows.innerHTML=nodes.map((node,index)=>`<div class="word-smartart-text-row" data-node-row="${h(node.id)}" style="--smart-level:${Math.min(node.level,12)}">
      <span class="word-smartart-bullet" aria-hidden="true">${node.assistant?'◇':'•'}</span>
      <textarea data-smart-text="${h(node.id)}" aria-label="SmartArt 节点 ${index+1}" rows="1" placeholder="[文本]" spellcheck="false"></textarea></div>`).join('');
  }
  for(const input of state.rows.querySelectorAll('textarea')) {
    const node=nodes.find(item=>item.id===input.dataset.smartText);
    if(!node) continue;
    input.readOnly=!app.isEditable();
    if(input.value!==node.text) {
      const caret=input===document.activeElement?input.selectionStart:null;
      input.value=node.text;
      if(caret!=null) input.setSelectionRange(Math.min(caret,input.value.length),Math.min(caret,input.value.length));
    }
    input.parentElement.classList.toggle('current',input.dataset.smartText===state.activeNode);
    input.style.height='auto';
    input.style.height=`${Math.max(22,input.scrollHeight)}px`;
  }
  const preset=currentSmartArtLibrary()?.layoutsById.get(record.design.layout);
  if(state.footer.dataset.layout!==(preset?.id||'')) {
    state.footer.dataset.layout=preset?.id||'';
    state.footer.innerHTML=preset?`<strong>${h(preset.name)}</strong><span>${h(preset.description)}</span>`:'';
  }
  positionPane(app,record,state);
}

function showPane(app,open) {
  const record=selection(app);
  if(!record?.design) return;
  const state=session(app);
  state.paneObject=(open??(state.paneObject!==record.id))?record.id:null;
  app.syncRibbon();
  if(state.paneObject) requestAnimationFrame(()=>focusPaneNode(state));
}

function updateNodeText(app,id,text) {
  const record=selection(app);
  if(!record?.design||!app.isEditable()) return;
  if(!currentSmartArtLibrary()) {
    const editor=app.editor;
    loadSmartArtLibrary().then(()=>{if(app.editor===editor&&selection(app)?.id===record.id) updateNodeText(app,id,text);}).catch(app.report);
    return;
  }
  const nodes=record.design.nodes.map(node=>node.id===id?{...node,text}:node);
  dispatchSmartArt(app,record,{...record.design,nodes},{history:false,activeNode:id});
}

function editNodes(app,operation,id,splitAt) {
  const record=selection(app);
  if(!record?.design||!app.isEditable()) return;
  if(!currentSmartArtLibrary()) {
    const editor=app.editor;
    return loadSmartArtLibrary().then(()=>{if(app.editor===editor&&selection(app)?.id===record.id) return editNodes(app,operation,id,splitAt);});
  }
  const active=id||selectedMember(app,record)?.id;
  const result=changeSmartArtNodes(record.design,active,operation);
  if(!result) return;
  if(splitAt&&operation==='after') {
    const [start,end]=splitAt;
    const previous=result.design.nodes.find(item=>item.id===active);
    const created=result.design.nodes.find(item=>item.id===result.id);
    if(previous&&created) {
      const text=previous.text;
      result.design.nodes=result.design.nodes.map(item=>item===previous?{...item,text:text.slice(0,start)}:
        item===created?{...item,text:text.slice(end)}:item);
    }
  }
  dispatchSmartArt(app,record,result.design,{activeNode:result.id,focus:true});
}

function installPane(app) {
  const pane=document.createElement('aside');
  pane.className='word-smartart-text-pane';
  pane.setAttribute('aria-label','SmartArt 文本窗格');
  pane.hidden=true;
  pane.innerHTML=`<header>在此处键入文字<button type="button" aria-label="关闭文本窗格">${icon('X')}</button></header>
    <div class="word-smartart-text-rows"></div><footer></footer>`;
  document.body.append(pane);
  paintIcons(pane);
  const widgets=document.createElement('div');
  widgets.className='word-smartart-widgets';
  widgets.hidden=true;
  function tool(label,glyph,operation,classes='') {
    return `<button type="button" class="${classes}" title="${label}" aria-label="${label}" data-action="smartArtNode" data-arg="${operation}">${icon(glyph)}</button>`;
  }
  widgets.innerHTML=`<div>${tool('移到前面','ArrowUp','up')}${tool('移到后面','ArrowDown','down')}${tool('删除形状','Trash2','delete')}</div>
    ${tool('在前面添加形状','Plus','before','before')}${tool('在后面添加形状','Plus','after','after')}`;
  document.body.append(widgets);
  paintIcons(widgets);
  const state={pane,rows:pane.querySelector('.word-smartart-text-rows'),footer:pane.querySelector('footer'),widgets,paneObject:null,
    activeNode:null,jobs:new Map(),inFlight:new Map()};
  sessions.set(app,state);
  pane.querySelector('header button').onclick=()=>showPane(app,false);
  pane.addEventListener('focusin',event=>{
    if(event.target.dataset.smartText) {
      state.activeNode=event.target.dataset.smartText;
      state.visualNode=null;
      app.syncRibbon();
    }
  });
  pane.addEventListener('input',event=>{
    if(event.target.dataset.smartText) updateNodeText(app,event.target.dataset.smartText,event.target.value);
  });
  pane.addEventListener('keydown',event=>{
    const field=event.target;
    const id=field.dataset.smartText;
    if(!id||!app.isEditable()) return;
    const operation=event.key==='Tab'?(event.shiftKey?'promote':'demote'):
      event.key==='Enter'&&!event.shiftKey?'after':
      event.key==='Backspace'&&!field.value?'delete':
      event.altKey&&event.shiftKey&&event.key==='ArrowUp'?'up':
      event.altKey&&event.shiftKey&&event.key==='ArrowDown'?'down':null;
    if(operation) {
      event.preventDefault();
      event.stopPropagation();
      editNodes(app,operation,id,operation==='after'?[field.selectionStart,field.selectionEnd]:null);
    }
    if(event.key==='Escape') {event.stopPropagation();showPane(app,false);app.editor.view.focus();}
    if(event.key==='F2') {event.preventDefault();app.editor.view.focus();}
  });
  document.addEventListener('mousedown',event=>{
    if(event.button!==0||event.ctrlKey||event.metaKey||event.shiftKey||!app.isEditable()) return;
    const shape=event.target.closest('[data-smart-art-node]');
    const wrapper=shape?.closest('[data-word-object="wordSmartArt"]');
    if(!wrapper||!app.editor?.view.dom.contains(wrapper)) return;
    const record=findSmartArt(app.editor,wrapper.dataset.objectId);
    if(!record) return;
    event.preventDefault();
    event.stopPropagation();
    if(!selection(app)||selection(app).id!==record.id) {
      app.state.selectedObjectIds=[record.id];
      app.editor.view.dispatch(app.editor.state.tr.setSelection(NodeSelection.create(app.editor.state.doc,record.pos)));
    }
    state.activeNode=shape.dataset.smartArtNode;
    state.visualNode=shape.dataset.smartArtNode;
    if(event.detail===2) showPane(app,true);
    else app.editor.view.focus();
    app.syncRibbon();
  },true);
  document.addEventListener('keydown',event=>{
    if(event.key!=='Delete'||event.ctrlKey||event.metaKey||!app.isEditable()||!app.editor?.view.dom.contains(event.target)) return;
    const record=selection(app);
    if(!record?.design||!state.visualNode||state.visualNode!==state.activeNode) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    editNodes(app,'delete',state.activeNode);
  },true);
  const frame=()=>{
    const record=selection(app);
    if(record) positionPane(app,record,state);
  };
  document.addEventListener('scroll',frame,true);
  window.addEventListener('resize',frame);
  return state;
}

export function smartArtActions(app) {
  const state=session(app)||installPane(app);
  async function choose(insert) {
    const editor=app.editor;
    if(!app.isEditable()||!editor) return;
    const original=selection(app);
    const lib=await loadSmartArtLibrary();
    const result=await galleryDialog(lib,insert?null:original?.design);
    const preset=lib.layoutsById.get(result?.layout);
    if(!preset||app.editor!==editor||!app.isEditable()) return;
    if(!insert) {
      const record=selection(app);
      if(record?.id===original?.id&&record.design.layout!==preset.id) {
        dispatchSmartArt(app,record,{...record.design,layout:preset.id,category:preset.category});
      }
      return;
    }
    const id=crypto.randomUUID();
    const raw=createSmartArtData(preset,lib);
    const width=editor.view.dom.clientWidth>100?editor.view.dom.clientWidth:raw.width;
    const attrs={...raw,width,height:width*.58,objectId:id,objectName:'SmartArt 图形'};
    editor.chain().focus().command(({tr})=>{closeHistory(tr);return true;}).insertContent({type:'wordSmartArt',attrs}).run();
    const inserted=findSmartArt(editor,id);
    if(!inserted) return;
    app.state.selectedObjectIds=[id];
    app.state.tab='smartArtDesign';
    state.paneObject=id;
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc,inserted.pos)));
    queueNativePreview(app,id,inserted.node.attrs);
    app.syncRibbon();
    requestAnimationFrame(()=>focusPaneNode(state));
  }
  async function appearance(key) {
    const record=selection(app);
    const node=selectedMember(app,record);
    if(!node||!record?.design||!app.isEditable()) return;
    const color=await prompt(key==='fill'?'形状填充色':key==='stroke'?'形状轮廓色':'文字填充色','颜色',node[key]||'#4472c4',{type:'color'});
    if(!color||selection(app)?.id!==record.id) return;
    await loadSmartArtLibrary();
    updateSelected(key,color);
  }
  function updateSelected(key,value) {
    const record=selection(app);
    const node=selectedMember(app,record);
    if(!node) return;
    const nodes=record.design.nodes.map(item=>item.id===node.id?{...item,[key]:value}:item);
    dispatchSmartArt(app,record,{...record.design,nodes},{activeNode:node.id});
  }
  return {
    diagram:()=>choose(true),smartArtChoose:()=>choose(false),smartArtPane:()=>showPane(app),
    smartArtNode:arg=>editNodes(app,arg),
    smartArtPreset:async arg=>{
      const [kind,id]=String(arg).split('|');
      const key=galleryNames[kind]?.[0];
      const lib=await loadSmartArtLibrary();
      const record=selection(app);
      const preset=key&&lib[key+'ById'].get(id);
      if(!record?.design||!preset||record.design[kind]===id) return;
      dispatchSmartArt(app,record,{...record.design,[kind]:id,...(kind==='layout'?{category:preset.category}:{})});
    },
    smartArtReverse:async ()=>{
      await loadSmartArtLibrary();
      const record=selection(app);
      if(record?.design) dispatchSmartArt(app,record,{...record.design,reverse:!record.design.reverse});
    },
    smartArtReset:async ()=>{
      const lib=await loadSmartArtLibrary();
      const record=selection(app);
      if(!record?.design) return;
      const nodes=record.design.nodes.map(({id,text,level,assistant})=>({id,text,level,assistant}));
      dispatchSmartArt(app,record,{...record.design,nodes,color:lib.defaultColor,style:lib.defaultStyle,reverse:false});
    },
    smartArtFormat:arg=>appearance(arg),
    smartArtShape:async kind=>{
      await loadSmartArtLibrary();
      if(shapeKinds.some(([valid])=>valid===kind)) updateSelected('kind',kind);
    },
    smartArtOrganization:async arg=>{
      await loadSmartArtLibrary();
      const kind=Number(arg);
      if([1,2,3,4].includes(kind)&&isOrganizationChart(selection(app)?.design?.layout)) updateSelected('orgLayout',kind);
    },
    smartArtScale:async arg=>{
      await loadSmartArtLibrary();
      const node=selectedMember(app,selection(app));
      if(node) updateSelected('size',Math.max(-4,Math.min(4,(node.size||0)+(arg==='larger'?1:-1))));
    },
    smartArtSize:async ()=>{
      const record=selection(app);
      if(!record) return;
      const settings=await dialog('大小',field('高度（厘米）','height',Math.round(record.node.attrs.height*2.54/96*100)/100,{type:'number',min:0.32,max:84,step:.01})+
        field('宽度（厘米）','width',Math.round(record.node.attrs.width*2.54/96*100)/100,{type:'number',min:.32,max:84,step:.01}));
      if(!settings||selection(app)?.id!==record.id||!app.isEditable()) return;
      const editor=app.editor;
      const current=selection(app);
      const attrs={...current.node.attrs,width:Number(settings.width)*96/2.54,height:Number(settings.height)*96/2.54};
      const tx=closeHistory(editor.state.tr).setNodeMarkup(current.pos,undefined,attrs).setMeta('skipRevision',true);
      editor.view.dispatch(tx.setSelection(NodeSelection.create(tx.doc,current.pos)));
      queueNativePreview(app,current.id,attrs);
      app.syncRibbon();
    },
  };
}
