import { NodeSelection } from '@tiptap/pm/state';
import { checkbox, dialog, field } from './dialogs.js';
import { compressImage, cropRatio, normalizeCrop, readBitmap } from './graphics.js';
import { clamp, colorIsValid, escapeHtml as h } from './model.js';
import './picture-tools.css';

const sides = ['top','right','bottom','left'];
const labels = { top:'上方',right:'右侧',bottom:'下方',left:'左侧' };
const limits = (min,max,step=1) => ({type:'number',min,max,step});
const cssPixelsPerCm = 96 / 2.54;
const toCentimeters = value => Number((value / cssPixelsPerCm).toFixed(2));

function currentPicture(editor) {
  const { selection,doc } = editor.state;
  if (selection instanceof NodeSelection && selection.node.type.name==='image') return { pos:selection.from,node:selection.node };
  const image = doc.nodeAt(selection.from);
  return image?.type.name==='image' ? {pos:selection.from,node:image} : null;
}

function updateImage(editor, entry, attributes) {
  if (editor.isDestroyed || editor.state.doc.nodeAt(entry.pos)!==entry.node || !editor.isEditable) return;
  const transaction = editor.state.tr.setNodeMarkup(entry.pos,undefined,{...entry.node.attrs,...attributes});
  transaction.setSelection(NodeSelection.create(transaction.doc,entry.pos));
  editor.view.dispatch(transaction.scrollIntoView());
  editor.view.focus();
}

function previewMarkup(src) {
  return `<div class="word-picture-preview"><img src="${h(src)}" alt="图片预览"></div>`;
}

function reasonableDimensions(width,height) {
  const scale = Math.min(1,1600/Math.max(width,height));
  return { width:Math.max(12,Math.round(width*scale)),height:Math.max(12,Math.round(height*scale)) };
}

function cropFields(crop) {
  return sides.map(side=>field(`${labels[side]}裁剪 (%)`,side,Number((crop?.[side]||0).toFixed(2)),limits(0,99,.01))).join('');
}

function installCropPreview(form) {
  const stage = form.querySelector('.word-crop-stage');
  const selection = stage.querySelector('.word-crop-area');
  const values = () => Object.fromEntries(sides.map(side=>[side,Number(form.elements[side].value)]));
  function draw() {
    const input = values();
    const valid = input.left+input.right<100 && input.top+input.bottom<100;
    form.elements.right.setCustomValidity(valid?'':'相对两侧的裁剪百分比之和应小于 100。');
    if (valid) for (const side of sides) selection.style[side] = `${input[side]}%`;
  }
  let drag;
  selection.addEventListener('pointerdown', event=>{
    const corner = event.target.closest('[data-crop-handle]')?.dataset.cropHandle;
    if (!corner) return;
    drag = { pointer:event.pointerId,horizontal:corner.includes('left')?'left':'right',vertical:corner.includes('top')?'top':'bottom' };
    selection.setPointerCapture(event.pointerId);
    event.preventDefault();
  });
  selection.addEventListener('pointermove',event=>{
    if (drag?.pointer!==event.pointerId) return;
    const box = stage.getBoundingClientRect();
    const x = (event.clientX-box.left)*100/box.width;
    const y = (event.clientY-box.top)*100/box.height;
    const { horizontal,vertical } = drag;
    const oppositeX = horizontal==='left'?'right':'left';
    const oppositeY = vertical==='top'?'bottom':'top';
    form.elements[horizontal].value = clamp(horizontal==='left'?x:100-x,0,Math.max(0,99-Number(form.elements[oppositeX].value))).toFixed(2);
    form.elements[vertical].value = clamp(vertical==='top'?y:100-y,0,Math.max(0,99-Number(form.elements[oppositeY].value))).toFixed(2);
    draw();
  });
  selection.addEventListener('lostpointercapture',()=>{drag=null;});
  form.querySelector('.word-crop-fields').addEventListener('input',draw);
  draw();
}

async function cropPicture(editor, entry, aspectRatio) {
  const attrs = entry.node.attrs;
  const image = await readBitmap(attrs.src);
  const original = normalizeCrop(attrs.wordCrop);
  const visible = cropRatio(original);
  const fullWidth = (attrs.width||image.naturalWidth*visible.w)/visible.w;
  const fullHeight = (attrs.height||image.naturalHeight*visible.h)/visible.h;
  let nextCrop = original;
  if (/^\d+:\d+$/.test(aspectRatio||'')) {
    const [width,height] = aspectRatio.split(':').map(Number);
    const desired = width / height;
    const current = fullWidth/fullHeight;
    if (Number.isFinite(desired) && desired>0) {
      nextCrop = desired>current ? {top:50*(1-current/desired),bottom:50*(1-current/desired),left:0,right:0} : {left:50*(1-desired/current),right:50*(1-desired/current),top:0,bottom:0};
    }
  }
  const stageSize = Math.min(320/image.naturalWidth,195/image.naturalHeight);
  const handles = ['top-left','top-right','bottom-right','bottom-left'].map(corner=>`<span data-crop-handle="${corner}" class="${corner}"></span>`).join('');
  const markup = `<div class="word-crop-stage" style="width:${image.naturalWidth*stageSize}px;height:${image.naturalHeight*stageSize}px"><img src="${h(attrs.src)}" alt="图片预览"><div class="word-crop-area">${handles}</div></div><div class="word-crop-fields">${cropFields(nextCrop)}</div>`;
  const result = await dialog('裁剪',markup,{className:'word-crop-dialog',setup:installCropPreview});
  if (!result) return;
  nextCrop = normalizeCrop(result);
  const ratio = cropRatio(nextCrop);
  updateImage(editor,entry,{...reasonableDimensions(fullWidth*ratio.w,fullHeight*ratio.h),wordCrop:nextCrop});
}

function previewEffect(style) {
  return form=>{
    const content = form.querySelector('.word-picture-preview');
    const image = content.querySelector('img');
    const draw = ()=>Object.assign(image.style,style(Object.fromEntries(new FormData(form))));
    form.querySelector('.dialog-body').addEventListener('input',draw);
    draw();
  };
}

function effectDialog(editor,entry,title,fields,presentation,attributes) {
  return dialog(title,previewMarkup(entry.node.attrs.src)+fields,{className:'word-picture-dialog',setup:previewEffect(presentation)}).then(result=>{
    if (result) updateImage(editor,entry,attributes(result));
  });
}

async function sizePicture(editor,entry) {
  const image = entry.node.attrs;
  const width = image.width || 240, height = image.height || 180;
  const aspectRatio = width/height;
  const body = `<fieldset><legend>高度</legend>${field('绝对值（厘米）','height',toCentimeters(height),limits(.32,42,.01))}</fieldset>
    <fieldset><legend>宽度</legend>${field('绝对值（厘米）','width',toCentimeters(width),limits(.32,42,.01))}</fieldset>
    <fieldset><legend>缩放比例</legend>${checkbox('锁定纵横比','locked',true)}</fieldset>`;
  const result = await dialog('大小和位置',body,{className:'word-picture-dialog',setup(form){
    const changes = form.querySelector('.dialog-body');
    changes.addEventListener('input',event=>{
      if (!form.elements.locked.checked || !['width','height'].includes(event.target.name)) return;
      if (event.target.name==='width') form.elements.height.value=clamp(Number(event.target.value)/aspectRatio,.32,42).toFixed(2);
      else form.elements.width.value=clamp(Number(event.target.value)*aspectRatio,.32,42).toFixed(2);
    });
  }});
  if (result) updateImage(editor,entry,reasonableDimensions(Number(result.width)*cssPixelsPerCm,Number(result.height)*cssPixelsPerCm));
}

export function pictureActions(app) {
  const action = perform => (...args)=>{
    if (!app.isEditable() || !app.editor) return;
    const entry = currentPicture(app.editor);
    if (entry?.node.attrs.src) return perform(app.editor,entry,...args);
  };
  return {
    cropImage: action(cropPicture),
    imageSize: action(sizePicture),
    pictureCorrections: action((editor,entry,arg)=>{
      const attrs = entry.node.attrs;
      if (/^-?\d+,-?\d+$/.test(arg||'')) {
        const [brightness,contrast] = arg.split(',').map(value=>clamp(Number(value),-100,100));
        updateImage(editor,entry,{brightness,contrast});
        return;
      }
      return effectDialog(editor,entry,'图片更正',field('亮度 (%)','brightness',attrs.brightness??0,limits(-100,100))+field('对比度 (%)','contrast',attrs.contrast??0,limits(-100,100)),
        values=>({filter:`brightness(${1+Number(values.brightness)/100}) contrast(${1+Number(values.contrast)/100})`}),values=>({brightness:Number(values.brightness),contrast:Number(values.contrast)}));
    }),
    pictureColor: action((editor,entry,arg)=>{
      if (arg!=null && Number.isFinite(Number(arg))) return updateImage(editor,entry,{saturation:clamp(Number(arg),0,400)});
      return effectDialog(editor,entry,'图片颜色',field('饱和度 (%)','saturation',entry.node.attrs.saturation??100,limits(0,400)),
        values=>({filter:`saturate(${Number(values.saturation)/100})`}),values=>({saturation:Number(values.saturation)}));
    }),
    pictureTransparency: action((editor,entry,arg)=>{
      if (arg!=null && Number.isFinite(Number(arg))) return updateImage(editor,entry,{transparency:clamp(Number(arg),0,100)});
      return effectDialog(editor,entry,'图片透明度',field('透明度 (%)','transparency',entry.node.attrs.transparency??0,limits(0,100)),
        values=>({opacity:String(1-Number(values.transparency)/100)}),values=>({transparency:Number(values.transparency)}));
    }),
    pictureBorder: action((editor,entry,arg)=>{
      if (arg==='none' || colorIsValid(arg)) return updateImage(editor,entry,{borderColor:arg==='none'?null:arg,borderWidth:arg==='none'?null:entry.node.attrs.borderWidth||1});
      const attrs = entry.node.attrs;
      return effectDialog(editor,entry,'图片边框',field('颜色','borderColor',attrs.borderColor||'#000000',{type:'color'})+field('粗细（磅）','borderWidth',(attrs.borderWidth||1)*.75,limits(0,24,.25)),
        values=>({outline:`${Number(values.borderWidth)/.75}px solid ${values.borderColor}`}),values=>({borderColor:values.borderColor,borderWidth:Number(values.borderWidth)/.75}));
    }),
    pictureReset: action(async(editor,entry,arg)=>{
      const attrs = entry.node.attrs;
      const ratio = cropRatio(normalizeCrop(attrs.wordCrop));
      let size = reasonableDimensions((attrs.width||240)/ratio.w,(attrs.height||180)/ratio.h);
      if (arg==='size') {
        const image = await readBitmap(attrs.src);
        size = reasonableDimensions(image.naturalWidth,image.naturalHeight);
      }
      updateImage(editor,entry,{...size,wordCrop:null,brightness:null,contrast:null,saturation:null,transparency:null,borderColor:null,borderWidth:null});
    }),
    pictureCompress: action(async(editor,entry)=>{
      const options = `<fieldset><legend>压缩选项</legend>${checkbox('仅应用于此图片','selected',true)}${checkbox('删除图片的剪裁区域','deleteCrop',true)}</fieldset>
        <fieldset><legend>分辨率</legend>${field('目标输出','dpi','220',{options:[['0','高保真（保留原图片分辨率）'],['330','高清 (330 ppi)'],['220','打印 (220 ppi)'],['150','网页 (150 ppi)'],['96','电子邮件 (96 ppi)']]})}</fieldset>`;
      const result = await dialog('压缩图片',options,{className:'word-picture-dialog'});
      if (!result || editor.isDestroyed || editor.state.doc.nodeAt(entry.pos)!==entry.node) return;
      const doc = editor.state.doc;
      const entries = [];
      if (result.selected) entries.push(entry);
      else doc.descendants((node,pos)=>{ if (node.type.name==='image' && node.attrs.src) entries.push({node,pos}); });
      const outputs = [];
      for (const item of entries) {
        const attributes = await compressImage(item.node.attrs,Number(result.dpi),Boolean(result.deleteCrop));
        if (attributes) outputs.push({...item,attributes});
      }
      if (editor.isDestroyed || editor.state.doc!==doc || !editor.isEditable) return;
      if (!outputs.length) { app.notify('所选图片已符合当前压缩设置。'); return; }
      const transaction = editor.state.tr;
      for (const { node,pos,attributes } of outputs) transaction.setNodeMarkup(pos,undefined,{...node.attrs,...attributes});
      transaction.setSelection(NodeSelection.create(transaction.doc,entry.pos));
      editor.view.dispatch(transaction.scrollIntoView());
      editor.view.focus();
    }),
  };
}
