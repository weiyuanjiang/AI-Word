import { NodeSelection, TextSelection } from '@tiptap/pm/state';
import { closeHistory } from '@tiptap/pm/history';
import { checkbox, dialog, field, prompt } from './dialogs.js';
import { positionUngroupedChild } from './group-geometry.js';
import { clamp, escapeHtml as h } from './model.js';
import { objectBox, objectFloating, objectGeometry, objectSides, objectTypes, screenObjectSize, wrappingMode } from './object-layout.js';
import { icon } from './ui.js';
import { textBoxContent } from './word-objects.js';
import { createEditor } from './editor.js';
import { editWrapPoints, objectWrapContour } from './wrap-point-tools.js';
import './object-tools.css';

const pixelsPerCm=96/2.54;
const toCm=value=>Number((value/pixelsPerCm).toFixed(2));
const fromCm=value=>Number(value)*pixelsPerCm;
const numeric=(min,max,step=.01)=>({type:'number',min,max,step});
const wrapChoices=[['inline','嵌入型'],['square','四周型'],['tight','紧密型'],['through','穿越型'],['topAndBottom','上下型'],['behind','衬于文字下方'],['inFront','浮于文字上方']];
const wrapSideChoices=[['bothSides','两边'],['left','只在左侧'],['right','只在右侧'],['largest','只在最大一侧']];
const horizontalReferences=[['character','字符'],['column','栏'],['insideMargin','内侧边距'],['leftMargin','左边距'],['margin','边距'],['outsideMargin','外侧边距'],['page','页面'],['rightMargin','右边距']];
const verticalReferences=[['bottomMargin','下边距'],['insideMargin','内侧边距'],['line','行'],['margin','边距'],['outsideMargin','外侧边距'],['page','页面'],['paragraph','段落'],['topMargin','上边距']];
const horizontalAlignment=[['left','左对齐'],['center','居中'],['right','右对齐'],['inside','内侧'],['outside','外侧']];
const verticalAlignment=[['top','顶端对齐'],['center','居中'],['bottom','底端对齐'],['inside','内侧'],['outside','外侧']];
const sideLabels={top:'上',right:'右',bottom:'下',left:'左'};
const detachedGroups=new WeakMap();
/// 三维模型在选择窗格中可独立选取和重新定位。
const objectKinds={image:'图片',wordTextBox:'文本框',wordGroup:'组合',wordSmartArt:'SmartArt',wordOle:'嵌入对象',wordChart:'图表',wordModel3D:'3D 模型'};
const objectIcons={image:'Image',wordTextBox:'TextCursorInput',wordGroup:'Group',wordSmartArt:'Workflow',wordOle:'SquareStack',wordChart:'ChartColumn',wordModel3D:'Box'};

function getObjects(editor) {
  const entries=[];
  editor?.state.doc.descendants((node,pos)=>{
    if (!objectTypes.has(node.type.name)) return;
    const {objectId,objectName,alt,floating}=node.attrs;
    const kind=objectKinds[node.type.name];
    entries.push({node,pos,id:objectId,name:objectName||alt||`${kind} ${entries.length+1}`,floating:objectFloating(floating)});
    return false;
  });
  return entries;
}

function currentSelection(app, entries=getObjects(app.editor)) {
  const selected=app.editor?.state.selection;
  if (!(selected instanceof NodeSelection) || !objectTypes.has(selected.node.type.name)) return [];
  const primary=entries.find(entry=>entry.pos===selected.from);
  if (!primary) return [];
  const other=app.state.selectedObjectIds || [];
  return other.includes(primary.id) ? entries.filter(entry=>other.includes(entry.id)) : [primary];
}

function groupingGeometry(editor,entries) {
  if (entries.length<2||entries.some(({floating,node})=>!floating||node.attrs.hidden||['wordOle','wordChart'].includes(node.type.name)
      ||(node.type.name==='image'&&/^data:image\/gif;/i.test(node.attrs.src||'')))) return null;
  const shapes=entries.map(entry=>({...entry,rect:objectGeometry(editor,entry.pos)}));
  const page=shapes[0].rect?.index;
  return shapes.every(({rect})=>rect?.width>0&&rect.height>0&&rect.index===page)?shapes:null;
}

function regroupEntries(editor,entries,selected) {
  const previous=detachedGroups.get(editor)||[];
  if (!selected.length||!selected.every(entry=>previous.includes(entry.id))) return [];
  const restored=entries.filter(entry=>previous.includes(entry.id));
  return previous.length===restored.length?restored:[];
}

export function objectGroupAvailability(editor,selectedObjectIds) {
  /// 组合和排列菜单共享选中的浮动对象数量。
  const availability={group:false,ungroup:false,regroup:false,floatingCount:0};
  const selected=editor?.state.selection;
  if (!editor?.isEditable||!(selected instanceof NodeSelection)||!objectTypes.has(selected.node.type.name)) return availability;
  const entries=getObjects(editor);
  const active=currentSelection({editor,state:{selectedObjectIds}},entries);
  return {
    group:Boolean(groupingGeometry(editor,active)),
    ungroup:active.length===1&&active[0].node.type.name==='wordGroup'&&!active[0].node.attrs.hidden,
    regroup:Boolean(groupingGeometry(editor,regroupEntries(editor,entries,active))),
    floatingCount:active.filter(entry=>entry.floating&&!entry.node.attrs.hidden).length,
  };
}

function paintObjectSelection(app) {
  const selected=new Set(currentSelection(app).map(entry=>entry.id));
  for (const wrapper of app.editor?.view.dom.querySelectorAll('[data-word-object]')||[]) {
    wrapper.classList.toggle('word-object-selected',selected.has(wrapper.dataset.objectId));
  }
}

function selectInPane(app,id,additive) {
  const editor=app.editor;
  const entries=getObjects(editor);
  const row=entries.find(entry=>entry.id===id);
  if (!row) return;
  const active=currentSelection(app,entries).map(entry=>entry.id);
  const ids=additive ? active.includes(id)?active.filter(value=>value!==id):[...active,id] : [id];
  const focus=entries.find(entry=>entry.id===ids.at(-1))||row;
  const paneFocus=document.activeElement?.matches('[data-object-select]');
  app.state.selectedObjectIds=ids;
  const selection=ids.length?NodeSelection.create(editor.state.doc,focus.pos):TextSelection.near(editor.state.doc.resolve(focus.pos));
  editor.view.dispatch(editor.state.tr.setSelection(selection).scrollIntoView());
  app.syncRibbon();
  app.updatePane();
  paintObjectSelection(app);
  if (paneFocus) document.querySelector(`[data-object-select="${CSS.escape(id)}"]`)?.focus({preventScroll:true});
}

/**
 * @brief 将编辑器中的图形对象同步到当前对象选择。
 * @param {object} app 当前文档窗口及编辑器。
 * @param {MouseEvent} event 编辑区鼠标事件。
 */
export function selectObjectOnCanvas(app,event) {
  if (event.button!==0||!app.isEditable()||!app.editor?.view.dom.contains(event.target)) return;
  if (event.target.closest('[data-word-resize]')) return;
  const frame=event.target.closest('.word-object-frame');
  const id=frame?.closest('[data-object-id]')?.dataset.objectId;
  /// 对象选择模式只接收图形，选择完成后恢复常规正文光标。
  if (app.state.selectingObjects) {
    event.preventDefault();
    event.stopPropagation();
    if (!id) return;
    selectInPane(app,id,event.ctrlKey||event.shiftKey);
    app.state.selectingObjects=false;
    event.target.closest('#workspace')?.classList.remove('selecting-objects');
    app.editor.view.focus();
    return;
  }
  if (!(event.ctrlKey||event.metaKey||event.shiftKey)) {
    if (event.detail===2&&id) {
      const editor=app.editor;
      const entry=getObjects(editor).find(item=>item.id===id);
      if (entry) {
        const nodeType=entry.node.type.name;
        if (nodeType==='wordTextBox') {
          if (!['line','straightConnector1','bentConnector3'].includes(entry.node.attrs?.shapeType)) {
            event.preventDefault();
            event.stopPropagation();
            selectInPane(app,id,false);
            void editTextBoxContent(app,editor,entry,null).catch(app.report);
            return;
          }
        } else if (nodeType==='wordGroup') {
          const path=groupMemberPath(event.target,frame);
          const member=path.length?groupMember(entry.node.attrs,path):null;
          if (member?.type==='wordTextBox'&&!['line','straightConnector1','bentConnector3'].includes(member.attrs?.shapeType)) {
            event.preventDefault();
            event.stopPropagation();
            selectInPane(app,id,false);
            void editTextBoxContent(app,editor,entry,null,path).catch(app.report);
            return;
          }
        } else if (nodeType==='wordChart') {
          event.preventDefault();
          event.stopPropagation();
          selectInPane(app,id,false);
          app.selectRibbonTab?.('chartDesign');
          void app.dispatch?.('selectChartData');
          return;
        } else if (nodeType==='wordSmartArt') {
          event.preventDefault();
          event.stopPropagation();
          selectInPane(app,id,false);
          app.selectRibbonTab?.('smartArtDesign');
          void app.dispatch?.('smartArtPane');
          return;
        } else if (nodeType==='image') {
          selectInPane(app,id,false);
          app.selectRibbonTab?.('picture');
          return;
        }
      }
    }
    if (app.state.selectedObjectIds?.length>1) {
      app.state.selectedObjectIds=[];
      queueMicrotask(()=>{app.syncRibbon();app.updatePane();paintObjectSelection(app);});
    }
    return;
  }
  if (!id) return;
  event.preventDefault();
  event.stopPropagation();
  selectInPane(app,id,true);
  app.editor.view.focus();
}

export function objectPane(app) {
  const entries=getObjects(app.editor).sort((a,b)=>(b.floating?.relativeHeight||0)-(a.floating?.relativeHeight||0)||b.pos-a.pos);
  const selected=new Set(currentSelection(app,entries).map(entry=>entry.id));
  const disabled=app.isEditable()?'':' disabled';
  const heading=`<div class="object-pane-actions"><button type="button" data-action="objectShowAll"${disabled}>全部显示</button><button type="button" data-action="objectHideAll"${disabled}>全部隐藏</button></div>`;
  const items=entries.map(({id,name,node})=>{
    const hidden=node.attrs.hidden;
    const type=objectIcons[node.type.name];
    return `<div class="object-pane-row${selected.has(id)?' selected':''}" data-object-row="${h(id)}"><button class="object-pane-name" type="button" data-object-select="${h(id)}" aria-pressed="${selected.has(id)}" title="${h(name)}">${icon(type)}<span>${h(name)}</span></button>
      <button type="button" class="object-pane-eye" title="${hidden?'显示':'隐藏'} ${h(name)}" aria-label="${hidden?'显示':'隐藏'} ${h(name)}" data-action="objectVisibility" data-arg="${h(id)}"${disabled}>${icon(hidden?'EyeOff':'Eye')}</button></div>`;
  }).join('');
  return heading+items+(entries.length?'':'<p>此文档暂无绘图对象。</p>');
}

export function bindObjectPane(app,pane) {
  pane.onclick=event=>{
    const id=event.target.closest('[data-object-select]')?.dataset.objectSelect;
    if (!id) return;
    event.stopPropagation();
    selectInPane(app,id,event.ctrlKey||event.metaKey||event.shiftKey);
  };
  pane.ondblclick=event=>{
    const id=event.target.closest('[data-object-select]')?.dataset.objectSelect;
    if (id && app.isEditable()) void renameObject(app,id);
  };
  pane.onkeydown=event=>{
    const id=event.target.closest('[data-object-select]')?.dataset.objectSelect;
    if (!id||event.key!=='F2'||!app.isEditable()) return;
    event.preventDefault();
    void renameObject(app,id);
  };
  paintObjectSelection(app);
}

function applyChanges(app, editor, changes, {focus=true}={}) {
  if (editor!==app.editor||!app.isEditable()||!changes.length) return false;
  const active=editor.state.selection;
  const tx=closeHistory(editor.state.tr).setMeta('skipRevision',true);
  for (const {entry,attrs} of changes) {
    if (editor.state.doc.nodeAt(entry.pos)!==entry.node) continue;
    tx.setNodeMarkup(entry.pos,undefined,{...entry.node.attrs,...attrs});
  }
  if (!tx.docChanged) return false;
  if (active instanceof NodeSelection && objectTypes.has(active.node.type.name)) tx.setSelection(NodeSelection.create(tx.doc,active.from));
  editor.view.dispatch(tx);
  if (focus) editor.view.focus();
  app.updatePane();
  app.syncRibbon();
  return true;
}

async function renameObject(app,id) {
  const editor=app.editor;
  const entry=getObjects(editor).find(item=>item.id===id);
  if (!entry) return;
  const name=await prompt('重命名对象','名称',entry.name,{required:true});
  if (name?.trim()) applyChanges(app,editor,[{entry,attrs:{objectName:name.trim().slice(0,256)}}],{focus:false});
}

function placement(editor,entry) {
  if (entry.floating) return entry.floating;
  const geometry=objectGeometry(editor,entry.pos);
  return objectFloating({horizontal:{relative:'page',offset:geometry?.left||0},vertical:{relative:'paragraph',offset:0},wrap:'square'});
}

function wrapping(f,mode) {
  if (mode==='inline') return null;
  if (mode==='behind'||mode==='inFront') return {...f,wrap:'none',behindDoc:mode==='behind'};
  return {...f,wrap:mode};
}

function fixedPosition(x,y) {
  const positions={left:'left',center:'center',right:'right',top:'top',middle:'center',bottom:'bottom'};
  return {horizontal:{relative:'margin',align:positions[x]},vertical:{relative:'margin',align:positions[y]},simplePosition:null};
}

function formatTabs(panels) {
  const tabs=panels.map(([label],index)=>`<button role="tab" type="button" data-object-tab="${index}" aria-controls="object-tab-${index}" aria-selected="${index===0}">${label}</button>`).join('');
  const entries=panels.map(([label,markup],index)=>`<section role="tabpanel" id="object-tab-${index}" aria-label="${label}"${index===0?'':' hidden'}>${markup}</section>`).join('');
  return `<div class="object-tabs" role="tablist">${tabs}</div>${entries}`;
}

function activateTabs(form) {
  const tabs=Array.from(form.querySelectorAll('[data-object-tab]'));
  const select=index=>{
    tabs.forEach((tab,i)=>{
      tab.setAttribute('aria-selected',String(index===i));
      tab.tabIndex=index===i?0:-1;
      form.querySelector(`#object-tab-${i}`).hidden=index!==i;
    });
  };
  for (const [index,tab] of tabs.entries()) {
    tab.onclick=()=>select(index);
    tab.onkeydown=event=>{
      if (!['ArrowLeft','ArrowRight','Home','End'].includes(event.key)) return;
      event.preventDefault();
      const next=event.key==='Home'?0:event.key==='End'?tabs.length-1:(index+(event.key==='ArrowLeft'?-1:1)+tabs.length)%tabs.length;
      select(next);
      tabs[next].focus();
    };
  }
  select(0);
}

function axisControls(axis,key,alignments,origins) {
  return field('位置方式',`${key}Mode`,axis.align?'align':Number.isFinite(axis.percent)?'percent':'offset',{options:[['align','对齐方式'],['offset','绝对位置'],['percent','相对位置']]})+
    field('对齐方式',`${key}Align`,axis.align||alignments[0][0],{options:alignments})+
    field('绝对位置（厘米）',`${key}Offset`,toCm(axis.offset||0),numeric(-500,500))+
    field('相对位置（%）',`${key}Percent`,axis.percent||0,numeric(-1000,1000))+
    field('相对于',`${key}Relative`,axis.relative,{options:origins});
}

function layoutFields(f,attrs,mode) {
  const size=screenObjectSize(attrs);
  const position=`<div class="object-setting-columns"><fieldset><legend>水平</legend>${axisControls(f.horizontal,'horizontal',horizontalAlignment,horizontalReferences)}</fieldset>
    <fieldset><legend>垂直</legend>${axisControls(f.vertical,'vertical',verticalAlignment,verticalReferences)}</fieldset></div>
    <fieldset class="object-layout-options"><legend>选项</legend>${checkbox('对象随文字移动','moveWithText',['line','paragraph'].includes(f.vertical.relative))}
      ${checkbox('锁定标记','locked',f.locked)}${checkbox('允许重叠','allowOverlap',f.allowOverlap)}${checkbox('在表格单元格中布局','layoutInCell',f.layoutInCell)}</fieldset>`;
  const wrap=`<fieldset><legend>环绕方式</legend><div class="object-wrap-gallery">${wrapChoices.map(([id,label])=>`<label class="object-wrap-preset"><input type="radio" name="wrap" value="${id}"${id===mode?' checked':''}><span class="object-wrap-preview ${id}" aria-hidden="true"></span><span>${label}</span></label>`).join('')}</div></fieldset>
    <fieldset><legend>环绕文字</legend>${field('环绕两侧','wrapSide',f.wrapSide,{options:wrapSideChoices})}</fieldset>
    <fieldset><legend>距正文</legend><div class="object-setting-columns">${objectSides.map(side=>field(`${sideLabels[side]}（厘米）`,side,toCm(f.distance[side]),numeric(0,42))).join('')}</div></fieldset>`;
  const dimensions=`<fieldset><legend>高度和宽度</legend>${field('高度（厘米）','height',toCm(size.height),numeric(.32,84.66))}${field('宽度（厘米）','width',toCm(size.width),numeric(.32,84.66))}</fieldset>
    <fieldset><legend>旋转和缩放</legend>${field('旋转（度）','rotation',attrs.rotation||0,numeric(-360,360,.1))}${checkbox('锁定纵横比','lockAspect',true)}</fieldset>`;
  return formatTabs([['位置',position],['文字环绕',wrap],['大小',dimensions]]);
}

function installLayout(form,changed,size) {
  activateTabs(form);
  const ratio=size.width/size.height;
  const reflect=()=>{
    const mode=form.elements.wrap.value;
    const inline=mode==='inline';
    for (const key of ['horizontal','vertical']) {
      const setting=form.elements[`${key}Mode`].value;
      form.elements[`${key}Mode`].disabled=inline;
      form.elements[`${key}Align`].disabled=inline||setting!=='align';
      form.elements[`${key}Offset`].disabled=inline||setting!=='offset';
      form.elements[`${key}Percent`].disabled=inline||setting!=='percent';
      form.elements[`${key}Relative`].disabled=inline;
    }
    for (const name of ['moveWithText','locked','allowOverlap','layoutInCell']) form.elements[name].disabled=inline;
    form.elements.wrapSide.disabled=!['square','tight','through'].includes(mode);
    for (const side of objectSides) form.elements[side].disabled=inline||mode==='behind'||mode==='inFront';
    form.elements.moveWithText.checked=['line','paragraph'].includes(form.elements.verticalRelative.value);
  };
  form.querySelector('.dialog-body').addEventListener('input',event=>{
    const name=event.target.name;
    if (!name) return;
    changed.add(name);
    if (name==='moveWithText') {
      form.elements.verticalRelative.value=event.target.checked?'paragraph':'page';
      changed.add('verticalRelative');
    }
    if (form.elements.lockAspect.checked&&['height','width'].includes(name)) {
      const other=name==='height'?'width':'height';
      const projected=name==='height'?Number(event.target.value)*ratio:Number(event.target.value)/ratio;
      form.elements[other].value=clamp(projected,.32,84.66).toFixed(2);
      changed.add(other);
    }
    reflect();
  });
  reflect();
}

async function showLayout(app,editor,entry) {
  const attrs=entry.node.attrs;
  const mode=wrappingMode(attrs);
  const location=placement(editor,entry);
  const changed=new Set();
  const result=await dialog('布局',layoutFields(location,attrs,mode),{className:'office-native-dialog word-object-layout',setup:form=>installLayout(form,changed,screenObjectSize(attrs))});
  if (!result||!changed.size) return;
  const patch={};
  const position=wrapping(location,result.wrap);
  if (position) {
    const next={...position};
    for (const key of ['horizontal','vertical']) {
      if (![...changed].some(name=>name.startsWith(key))) continue;
      const relative=result[`${key}Relative`];
      const choice=result[`${key}Mode`];
      next[key]=choice==='align' ? {relative,align:result[`${key}Align`]} : choice==='percent'?{relative,percent:Number(result[`${key}Percent`])}:{relative,offset:fromCm(result[`${key}Offset`])};
      next.simplePosition=null;
    }
    next.distance={...position.distance};
    for (const side of objectSides) if (changed.has(side)&&result[side]!==undefined) next.distance[side]=fromCm(result[side]);
    if (changed.has('wrapSide')&&result.wrapSide) next.wrapSide=result.wrapSide;
    for (const prop of ['locked','allowOverlap','layoutInCell']) if (changed.has(prop)) next[prop]=Boolean(result[prop]);
    patch.floating=objectWrapContour(editor,entry,objectFloating(next));
  } else if (changed.has('wrap')) patch.floating=null;
  for (const key of ['width','height']) if (changed.has(key)) patch[key]=clamp(fromCm(result[key]),12,3200);
  if (changed.has('rotation')) patch.rotation=(Number(result.rotation)+360)%360;
  if (Object.keys(patch).length) applyChanges(app,editor,[{entry,attrs:patch}]);
}

function reorder(entries,selected,operation) {
  const order=entries.slice();
  const targets=new Set(selected.map(entry=>entry.id));
  const marked=entry=>targets.has(entry.id);
  if (operation==='front') return [...order.filter(entry=>!marked(entry)),...order.filter(marked)];
  if (operation==='back') return [...order.filter(marked),...order.filter(entry=>!marked(entry))];
  if (operation==='forward') {
    for (let i=order.length-2;i>=0;i--) if (marked(order[i])&&!marked(order[i+1])) [order[i],order[i+1]]=[order[i+1],order[i]];
  } else {
    for (let i=1;i<order.length;i++) if (marked(order[i])&&!marked(order[i-1])) [order[i],order[i-1]]=[order[i-1],order[i]];
  }
  return order;
}

function pagePlacement(floating,left,top,relativeHeight,keepShape=false) {
  return objectFloating({...floating,horizontal:{relative:'page',offset:left},vertical:{relative:'page',offset:top},
    relativeHeight,simplePosition:null,relativeSize:null,layoutInCell:false,allowOverlap:true,
    ...(keepShape?{}:{polygon:null,effectExtent:null}),
  });
}

function finishGrouping(app,editor,tx,pos,ids) {
  app.state.selectedObjectIds=ids;
  editor.view.dispatch(tx.setSelection(NodeSelection.create(tx.doc,pos)));
  editor.view.focus();
  app.updatePane();
  app.syncRibbon();
  paintObjectSelection(app);
}

function groupObjects(app,editor,entries) {
  const items=groupingGeometry(editor,entries);
  if (!items) { app.notify('请选择同一页上的两个或更多浮动对象。'); return; }
  const first=items[0];
  const left=Math.min(...items.map(({rect})=>rect.left));
  const top=Math.min(...items.map(({rect})=>rect.top));
  const width=Math.max(...items.map(({rect})=>rect.left+rect.width))-left;
  const height=Math.max(...items.map(({rect})=>rect.top+rect.height))-top;
  const ordered=items.slice().sort((a,b)=>a.floating.relativeHeight-b.floating.relativeHeight||a.pos-b.pos);
  const topmost=ordered.at(-1).floating;
  const sameWrap=ordered.every(({floating})=>floating.wrap===topmost.wrap&&floating.behindDoc===topmost.behindDoc);
  const floating=pagePlacement(sameWrap?topmost:{...topmost,wrap:'none',behindDoc:false},left,top,topmost.relativeHeight);
  const objects=ordered.map(({node,rect})=>{
    const {width,height}=screenObjectSize(node.attrs,node.type.name);
    return {type:node.type.name,attrs:{...node.attrs,width,height,
      groupPosition:{x:rect.left+(rect.width-width)/2-left,y:rect.top+(rect.height-height)/2-top},
    }};
  });
  const objectId=crypto.randomUUID();
  const objectName=`组合 ${getObjects(editor).filter(entry=>entry.node.type.name==='wordGroup').length+1}`;
  const group=editor.schema.nodes.wordGroup.create({objectId,objectName,objects,width,height,floating,
    groupTransform:{childOffset:{x:0,y:0},childExtent:{width,height}}});
  const tx=closeHistory(editor.state.tr).setMeta('skipRevision',true);
  for (const item of items.slice(1).reverse()) tx.delete(item.pos,item.pos+item.node.nodeSize);
  tx.replaceWith(first.pos,first.pos+first.node.nodeSize,group);
  finishGrouping(app,editor,tx,first.pos,[objectId]);
}

function ungroupObjects(app,editor,entries) {
  const group=entries[0];
  if (entries.length!==1||group.node.type.name!=='wordGroup'||group.node.attrs.hidden) return;
  const frame=objectGeometry(editor,group.pos);
  if (!frame?.width||!frame.height) return;
  const activeIds=new Set(getObjects(editor).map(entry=>entry.id));
  const children=[];
  const ids=[];
  const attrs=group.node.attrs;
  const members=Array.isArray(attrs.objects)?attrs.objects:[];
  for (const [index,child] of members.entries()) {
    if (!objectTypes.has(child?.type)||!child.attrs) continue;
    const {left,top,...sizeAndTransform}=positionUngroupedChild(attrs,child.attrs,frame);
    const own=objectFloating(child.attrs.floating);
    const layer=own?.relativeHeight??Math.max(0,(group.floating?.relativeHeight||0)-members.length+1+index);
    const floating=pagePlacement(own||group.floating,left,top,layer,Boolean(own));
    const objectId=child.attrs.objectId&&!activeIds.has(child.attrs.objectId)?child.attrs.objectId:crypto.randomUUID();
    activeIds.add(objectId);
    ids.push(objectId);
    children.push(editor.schema.nodes[child.type].create({...child.attrs,...sizeAndTransform,groupPosition:null,objectId,floating}));
  }
  if (!children.length) return;
  const tx=closeHistory(editor.state.tr).setMeta('skipRevision',true).replaceWith(group.pos,group.pos+group.node.nodeSize,children);
  detachedGroups.set(editor,ids);
  finishGrouping(app,editor,tx,group.pos,ids);
}

function alignObjects(app,editor,entries,alignment) {
  const scope=app.state.objectAlignScope || (entries.length>1?'selected':'margin');
  const distribute=alignment.startsWith('distribute-');
  const horizontal=['left','center','right','distribute-horizontal'].includes(alignment);
  const anchored=entries.filter(entry=>entry.floating);
  if (!anchored.length) { app.notify('选择其它环绕方式后即可排列对象。'); return; }
  if (!distribute && (scope!=='selected'||anchored.length===1)) {
    const relative=scope==='page'?'page':'margin';
    const align=alignment==='middle'?'center':alignment;
    return applyChanges(app,editor,anchored.map(entry=>({entry,attrs:{floating:{...entry.floating,simplePosition:null,[horizontal?'horizontal':'vertical']:{relative,align}}}})));
  }
  if (distribute&&anchored.length<3) { app.notify('请选择至少三个浮动对象。'); return; }
  const geometry=anchored.map(entry=>({entry,rect:objectGeometry(editor,entry.pos)})).filter(item=>item.rect);
  if (!geometry.length) return;
  if (geometry.some(item=>item.rect.index!==geometry[0].rect.index)) { app.notify('请选择同一页上的对象。'); return; }
  const main=horizontal?'left':'top',ext=horizontal?'width':'height';
  const left=Math.min(...geometry.map(item=>item.rect[main]));
  const right=Math.max(...geometry.map(item=>item.rect[main]+item.rect[ext]));
  const mean=(left+right)/2;
  let start=left;
  const gap=distribute ? (right-left-geometry.reduce((sum,item)=>sum+item.rect[ext],0))/(geometry.length-1) : 0;
  if (distribute) geometry.sort((a,b)=>a.rect[main]-b.rect[main]);
  const changes=geometry.map(({entry,rect})=>{
    let offset=left;
    if (distribute) { offset=start; start+=rect[ext]+gap; }
    else if (alignment==='right'||alignment==='bottom') offset=right-rect[ext];
    else if (alignment==='center'||alignment==='middle') offset=mean-rect[ext]/2;
    return {entry,attrs:{floating:{...entry.floating,simplePosition:null,[horizontal?'horizontal':'vertical']:{relative:'page',offset}}}};
  });
  return applyChanges(app,editor,changes);
}

function wordTextBoxBody(attrs) {
  return {type:'doc',content:textBoxContent(attrs)};
}

function groupMemberPath(target,frame) {
  const path=[];
  for (let member=target.closest('[data-group-member]');member&&frame.contains(member);member=member.parentElement.closest('[data-group-member]')) {
    path.unshift(Number(member.dataset.groupMember));
  }
  return path;
}

function groupMember(attrs,path) {
  let member;
  for (const index of path) {
    member=attrs?.objects?.[index];
    attrs=member?.attrs;
  }
  return member;
}

function updateGroupMember(attrs,path,changes) {
  const [index,...rest]=path;
  const objects=attrs.objects.slice();
  const member=objects[index];
  objects[index]={...member,attrs:{...member.attrs,...(rest.length?updateGroupMember(member.attrs,rest,changes):changes)}};
  return {objects};
}

async function editTextBoxContent(app,editor,entry,template,path=[]) {
  let textEditor;
  let result;
  const attrs=(path.length?groupMember(entry.node.attrs,path)?.attrs:entry?.node.attrs)||{};
  const controls=[['toggleBold','加粗','B'],['toggleItalic','倾斜','I'],['toggleUnderline','下划线','U'],['toggleBulletList','项目符号','•']];
  try {
    result=await dialog(entry?'编辑文本':'插入文本框',`<div class="word-text-box-tools">${controls.map(([action,label,caption])=>`<button type="button" data-box-format="${action}" title="${label}" aria-label="${label}">${caption}</button>`).join('')}</div>
      <div class="word-text-box-editor" aria-label="文本框内容"></div>`,{className:'office-native-dialog word-text-box-dialog',setup(form){
      const container=form.querySelector('.word-text-box-editor');
      const toolbar=form.querySelector('.word-text-box-tools');
      const callbacks={editable:()=>true,trackTyping:()=>false,openLink(){},update(){},selection(){}};
      textEditor=createEditor(container,wordTextBoxBody(attrs),callbacks);
      toolbar.addEventListener('mousedown',event=>{if (event.target.closest('[data-box-format]')) event.preventDefault();});
      toolbar.addEventListener('click',event=>{
        const action=event.target.closest('[data-box-format]')?.dataset.boxFormat;
        if (controls.some(([key])=>key===action)) textEditor.chain().focus()[action]().run();
      });
      textEditor.commands.focus('end');
    }});
    if (!result||!textEditor||editor!==app.editor||!app.isEditable()) return;
    const text=textEditor.getText({blockSeparator:'\n'});
    const wordContent=textEditor.getJSON().content;
    if (entry) {
      const changes={text,wordContent,wordBaselineText:text,...(text.trim()?{noTextBox:false}:{})};
      applyChanges(app,editor,[{entry,attrs:path.length?updateGroupMember(entry.node.attrs,path,changes):changes}]);
    }
    else {
      const id=crypto.randomUUID();
      const box={type:'wordTextBox',attrs:{text,wordContent,wordBaselineText:text,objectId:id,
        width:template==='quote'?265:230,height:96,fill:template==='quote'?'#eef2f7':'#ffffff',borderColor:'#333333',borderWidth:1,
        floating:objectFloating({horizontal:{relative:'column',align:'left'},vertical:{relative:'paragraph',offset:0},wrap:'square'})}};
      editor.chain().focus().command(({tr})=>{closeHistory(tr);return true;}).insertContent(box).run();
      selectInPane(app,id,false);
    }
  } finally { textEditor?.destroy(); }
}

async function textBoxFormat(app,editor,entry) {
  const attrs=entry.node.attrs;
  const pad=objectBox(attrs.padding,{top:5,right:9.6,bottom:5,left:9.6});
  const body=`<fieldset><legend>填充和线条</legend>${checkbox('填充','fillEnabled',Boolean(attrs.fill))}${field('填充颜色','fill',attrs.fill||'#ffffff',{type:'color'})}
    ${checkbox('线条','borderEnabled',Boolean(attrs.borderColor))}${field('线条颜色','borderColor',attrs.borderColor||'#333333',{type:'color'})}${field('线条宽度（磅）','borderWidth',(attrs.borderWidth||0)*.75,numeric(0,24,.25))}</fieldset>
    <fieldset><legend>文本框</legend>${field('垂直对齐','verticalAlign',attrs.verticalAlign||'top',{options:verticalAlignment.slice(0,3)})}
      <div class="object-setting-columns">${objectSides.map(side=>field(`${sideLabels[side]}边距（厘米）`,side,toCm(pad[side]),numeric(0,20))).join('')}</div></fieldset>`;
  const result=await dialog('设置形状格式',body,{className:'office-native-dialog word-object-layout'});
  if (!result) return;
  applyChanges(app,editor,[{entry,attrs:{fill:result.fillEnabled?result.fill:null,borderColor:result.borderEnabled?result.borderColor:null,borderWidth:Number(result.borderWidth)/.75,
    verticalAlign:result.verticalAlign,padding:Object.fromEntries(objectSides.map(side=>[side,fromCm(result[side])]))}}]);
}

export function objectActions(app) {
  const focused=action=>(...args)=>{
    if (!app.isEditable()||!app.editor) return;
    const entries=currentSelection(app);
    if (entries.length) return action(app.editor,entries,...args);
  };
  const layout=focused((editor,entries)=>showLayout(app,editor,entries[0]));
  const wrap=focused((editor,entries,mode)=>{
    if (!wrapChoices.some(([value])=>value===mode)) return;
    return applyChanges(app,editor,entries.map(entry=>({entry,attrs:{floating:objectWrapContour(editor,entry,wrapping(placement(editor,entry),mode))}})));
  });
  const rotate=focused((editor,entries,mode)=>{
    const mirror=['flipHorizontal','flipVertical'].includes(mode);
    const angle=Number(mode);
    if (!mirror&&!Number.isFinite(angle)) return;
    applyChanges(app,editor,entries.map(entry=>({entry,attrs:mirror?{[mode]:!entry.node.attrs[mode]}:{rotation:((entry.node.attrs.rotation||0)+angle+3600)%360}})));
  });
  return {
    objects:()=>app.openPane('objects'),
    selectObject:id=>selectInPane(app,id,false),
    objectRename:id=>renameObject(app,id||currentSelection(app)[0]?.id),
    objectVisibility:id=>{
      const entry=getObjects(app.editor).find(item=>item.id===id);
      if (entry) applyChanges(app,app.editor,[{entry,attrs:{hidden:!entry.node.attrs.hidden}}],{focus:false});
    },
    objectShowAll:()=>applyChanges(app,app.editor,getObjects(app.editor).filter(entry=>entry.node.attrs.hidden).map(entry=>({entry,attrs:{hidden:false}})),{focus:false}),
    objectHideAll:()=>applyChanges(app,app.editor,getObjects(app.editor).filter(entry=>!entry.node.attrs.hidden).map(entry=>({entry,attrs:{hidden:true}})),{focus:false}),
    objectLayout:layout,
    editWrapPoints:focused((editor,entries)=>editWrapPoints(editor,entries[0],entries[0].floating)),
    wrapObject:wrap,
    groupObjects:focused((editor,entries)=>groupObjects(app,editor,entries)),
    ungroupObjects:focused((editor,entries)=>ungroupObjects(app,editor,entries)),
    regroupObjects:focused((editor,entries)=>groupObjects(app,editor,regroupEntries(editor,getObjects(editor),entries))),
    objectPosition:focused((editor,entries,position)=>{
      if (!/^(top|middle|bottom)-(left|center|right)$/.test(position||'')) return showLayout(app,editor,entries[0]);
      const [y,x]=position.split('-');
      applyChanges(app,editor,entries.map(entry=>({entry,attrs:{floating:{...placement(editor,entry),...fixedPosition(x,y)}}})));
    }),
    objectAlignScope:scope=>{
      if (!['page','margin','selected'].includes(scope)) return;
      app.state.objectAlignScope=scope;
      app.syncRibbon();
    },
    objectAlign:focused((editor,entries,alignment)=>{
      if (['left','center','right','top','middle','bottom','distribute-horizontal','distribute-vertical'].includes(alignment)) alignObjects(app,editor,entries,alignment);
    }),
    objectNudge:focused((editor,entries,direction)=>{
      const offset={left:[-1,0],right:[1,0],up:[0,-1],down:[0,1]}[direction];
      if (!offset) return;
      const changes=[];
      for (const entry of entries) {
        if (!entry.floating) continue;
        const rect=objectGeometry(editor,entry.pos);
        if (!rect) continue;
        changes.push({entry,attrs:{floating:{...entry.floating,simplePosition:null,horizontal:{relative:'page',offset:rect.left+offset[0]},vertical:{relative:'page',offset:rect.top+offset[1]}}}});
      }
      return applyChanges(app,editor,changes);
    }),
    objectLayer:focused((editor,selected,direction)=>{
      if (direction==='frontText') return wrap('inFront');
      if (direction==='behindText') return wrap('behind');
      if (!['front','back','forward','backward'].includes(direction)) return;
      const ordered=getObjects(editor).filter(entry=>entry.floating).sort((a,b)=>a.floating.relativeHeight-b.floating.relativeHeight||a.pos-b.pos);
      const targets=selected.filter(entry=>entry.floating);
      if (!targets.length) { app.notify('选择其它环绕方式后即可调整对象顺序。'); return; }
      const next=reorder(ordered,targets,direction);
      if (next.every((entry,index)=>entry.id===ordered[index].id)) return;
      applyChanges(app,editor,next.map((entry,index)=>({entry,attrs:{floating:{...entry.floating,relativeHeight:(index+1)*1024}}})));
    }),
    rotateObject:rotate,
    rotateImage:rotate,
    textBox:template=>{ if (app.isEditable()) return editTextBoxContent(app,app.editor,null,template); },
    editTextBox:focused((editor,[entry])=>{
      if (entry.node.type.name==='wordTextBox') return editTextBoxContent(app,editor,entry);
      if (entry.node.type.name!=='wordGroup') return;
      const paths=(entry.node.attrs.objects||[]).flatMap((member,index)=>member?.type==='wordTextBox'?[[index]]:[]);
      if (paths.length===1) return editTextBoxContent(app,editor,entry,null,paths[0]);
      app.notify('双击组合中的文本框以编辑文字。');
    }),
    textBoxFormat:focused((editor,entries)=>{ if (entries[0].node.type.name==='wordTextBox') return textBoxFormat(app,editor,entries[0]); }),
  };
}
