import { dialog } from './dialogs.js';
import { decodeImage } from './graphics.js';
import { escapeHtml as h } from './model.js';
import { $, icon, paintIcons } from './ui.js';

function screenshotCards(items) {
  return items.map((item,index)=>`<label class="screenshot-card"><input name="source" value="${h(item.id)}" type="radio" ${index===0?'checked':''} required><img src="${h(item.thumbnail)}" alt=""><span title="${h(item.name)}">${h(item.name)}</span></label>`).join('');
}

async function clipImage(file) {
  const url=URL.createObjectURL(new Blob([file.bytes],{type:'image/png'}));
  let selection;
  try {
    const result = await dialog('屏幕剪辑',`<p class="screenshot-hint">拖动以选择要插入的区域。</p><div class="screenshot-stage" tabindex="0"><img src="${h(url)}" alt="截图预览"><span class="screenshot-box" hidden></span></div>`,{
      accept:'插入',className:'office-native-dialog screenshot-dialog',setup(root) {
        const stage=$('.screenshot-stage',root);
        const image=$('img',stage);
        const outline=$('.screenshot-box',stage);
        let origin;
        const coordinate=event=>{
          const size=image.getBoundingClientRect();
          return {x:Math.max(0,Math.min(1,(event.clientX-size.left)/size.width)),y:Math.max(0,Math.min(1,(event.clientY-size.top)/size.height))};
        };
        const update=event=>{
          const point=coordinate(event);
          selection={x:Math.min(origin.x,point.x),y:Math.min(origin.y,point.y),width:Math.abs(origin.x-point.x),height:Math.abs(origin.y-point.y)};
          Object.assign(outline.style,{left:`${100*selection.x}%`,top:`${100*selection.y}%`,width:`${100*selection.width}%`,height:`${100*selection.height}%`});
        };
        stage.addEventListener('pointerdown',event=>{
          if (!image.complete) return;
          stage.setPointerCapture(event.pointerId); origin=coordinate(event); outline.hidden=false; update(event); event.preventDefault();
        });
        stage.addEventListener('pointermove',event=>{if(origin&&stage.hasPointerCapture(event.pointerId))update(event);});
        stage.addEventListener('pointerup',event=>{if(origin)update(event);origin=null;});
      },
    });
    if (!result) return null;
    if (!selection || selection.width<=.005 || selection.height<=.005) return file;
    const bitmap = await createImageBitmap(new Blob([file.bytes],{type:'image/png'}));
    try {
      const canvas=document.createElement('canvas');
      const x=Math.floor(selection.x*bitmap.width),y=Math.floor(selection.y*bitmap.height);
      canvas.width=Math.max(1,Math.round(selection.width*bitmap.width));
      canvas.height=Math.max(1,Math.round(selection.height*bitmap.height));
      canvas.getContext('2d').drawImage(bitmap,x,y,canvas.width,canvas.height,0,0,canvas.width,canvas.height);
      const png = await new Promise(resolve=>canvas.toBlob(resolve,'image/png'));
      return { name:file.name,bytes:new Uint8Array(await png.arrayBuffer()) };
    } finally { bitmap.close(); }
  } finally { URL.revokeObjectURL(url); }
}

export async function chooseScreenshot(desktop,notify) {
  const sources=await desktop.screenshotSources();
  if (!sources.length) { notify('当前没有可截取的窗口或屏幕。'); return null; }
  const windows=sources.filter(item=>!item.screen);
  const screens=sources.filter(item=>item.screen);
  const windowsBody=windows.length?`<h3>可用的视窗</h3><div class="screenshot-grid">${screenshotCards(windows)}</div>`:'';
  const screensBody=screens.length?`<h3>屏幕</h3><div class="screenshot-grid">${screenshotCards(screens.map((value,index)=>({...value,name:`显示器 ${index+1}`})))}</div>`:'';
  const values=await dialog('屏幕截图',`${windowsBody}${screensBody}<label class="screenshot-clip"><input type="checkbox" name="crop">屏幕剪辑</label>`,{accept:'插入',className:'office-native-dialog screenshot-dialog',setup(root){
    const first=$('[name="source"]',root);
    if(first)first.checked=true;
  }});
  if (!values?.source) return null;
  const screenshot = await desktop.screenshot(values.source);
  const source = values.crop ? await clipImage(screenshot) : screenshot;
  return source ? decodeImage(source) : null;
}

const drawingIcons=[['Star','星形'],['Heart','爱心'],['Flag','旗帜'],['CircleCheck','勾选'],['TriangleAlert','警示'],['Lightbulb','灯泡'],['House','房屋'],['Mail','信封'],['CalendarDays','日历'],['Clock','时钟'],['Monitor','显示器'],['Phone','电话'],['MapPin','位置'],['Users','人员'],['ArrowRight','右箭头'],['Cloud','云'],['BookOpen','书籍'],['FileText','文档']];

export async function chooseDocumentIcon() {
  const result=await dialog('插入图标',`<div class="insert-icon-grid">${drawingIcons.map(([key,label],index)=>`<label class="insert-icon-card"><input type="radio" name="glyph" value="${key}" ${index===0?'checked':''} required>${icon(key)}<span>${label}</span></label>`).join('')}</div>`,{accept:'插入',className:'office-native-dialog'});
  const selected=drawingIcons.find(([key])=>key===result?.glyph);
  if (!selected) return null;
  const [key,label]=selected;
  const host=document.createElement('div');
  host.innerHTML=icon(key);
  paintIcons(host);
  const svg=host.firstElementChild;
  svg.setAttribute('width','256');
  svg.setAttribute('height','256');
  svg.setAttribute('stroke','#242424');
  svg.setAttribute('stroke-width','1.4');
  const xml=new XMLSerializer().serializeToString(svg);
  const image=new Image();
  image.src=`data:image/svg+xml;charset=utf-8,${encodeURIComponent(xml)}`;
  await image.decode();
  const bitmap=document.createElement('canvas');
  bitmap.width=256;
  bitmap.height=256;
  bitmap.getContext('2d').drawImage(image,0,0);
  return {src:bitmap.toDataURL('image/png'),alt:label,width:48,height:48};
}

export function prepareInsertedDocument(editor,source) {
  const taken=new Set();
  const assigned=new Map();
  const noteIds=new Map(source.notes.map(note=>[note.id,crypto.randomUUID()]));
  const revisions=new Map();
  editor.state.doc.descendants(node=>{ if(node.type.name==='bookmark')taken.add(node.attrs.name); });

  function collect(node) {
    if (node.type==='bookmark' && !assigned.has(node.attrs.name)) {
      const original=node.attrs.name;
      let name=original;
      for (let number=2;taken.has(name);number++) name=`${original.slice(0,33)}_${number}`;
      assigned.set(original,name);
      taken.add(name);
    }
    for (const child of node.content||[]) collect(child);
  }
  collect(source.content);

  function transfer(node) {
    const output={...node};
    if (node.type==='bookmark') output.attrs={...node.attrs,name:assigned.get(node.attrs.name)};
    if (node.type==='footnote') output.attrs={...node.attrs,id:noteIds.get(node.attrs.id)||node.attrs.id};
    if (['image','wordTextBox'].includes(node.type)) output.attrs={...node.attrs,objectId:crypto.randomUUID()};
    const fields=/^(\s*(?:REF|PAGEREF|NOTEREF)\s+)("([^"]+)"|\S+)/i;
    if (node.type==='wordField') output.attrs={...node.attrs,instruction:node.attrs.instruction.replace(fields,(whole,op,value,quoted)=>{
      const name=assigned.get(quoted||value);
      return name?`${op}${quoted?`"${name}"`:name}`:whole;
    })};
    if (node.marks) output.marks=node.marks.map(mark=>{
      if (mark.type==='commentAnchor' && noteIds.has(mark.attrs.id)) return {...mark,attrs:{...mark.attrs,id:noteIds.get(mark.attrs.id)}};
      if (mark.type==='revision') {
        if(!revisions.has(mark.attrs.id))revisions.set(mark.attrs.id,crypto.randomUUID());
        return {...mark,attrs:{...mark.attrs,id:revisions.get(mark.attrs.id)}};
      }
      if (mark.type==='link' && mark.attrs.href?.startsWith('#') && assigned.has(mark.attrs.href.slice(1))) return {...mark,attrs:{...mark.attrs,href:`#${assigned.get(mark.attrs.href.slice(1))}`}};
      return mark;
    });
    if (node.content) output.content=node.content.map(transfer);
    return output;
  }
  return { content:source.content.content.map(transfer),notes:source.notes.map(note=>({...note,id:noteIds.get(note.id)})) };
}
