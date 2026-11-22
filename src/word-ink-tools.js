/**
 * @file word-ink-tools.js
 * @brief 接收鼠标、触屏和笔输入，管理可编辑的文档墨迹。
 */
import { DOMSerializer } from '@tiptap/pm/model';
import { NodeSelection, TextSelection } from '@tiptap/pm/state';
import { dialog, field } from './dialogs.js';
import { clamp, colorIsValid } from './model.js';
import { icon, menuItems } from './ui.js';
import { normalizeWordInk, wordInkDrawing } from './word-ink.js';

const pixelsPerMillimeter=96/25.4;
/** @brief 与本机绘图工具对应的离线笔刷和宽度。 */
export const wordInkPens={
  black:{label:'黑色笔',color:'#000000',mm:.35,opacity:1},
  red:{label:'红色笔',color:'#c80025',mm:.35,opacity:1},
  highlight:{label:'黄色荧光笔',color:'#ffff00',mm:6,opacity:.37},
  blue:{label:'深蓝钢笔',color:'#005081',mm:1,opacity:1},
  green:{label:'绿色画笔',color:'#05713e',mm:1,opacity:1},
};

/**
 * @brief 生成按 Word 画笔轮廓绘制的清晰图标。
 * @param {object} pen 笔刷颜色和类型。
 * @returns {string} 用于高 DPI 功能区的矢量标记。
 */
export function wordInkPenIcon(pen) {
  /// 荧光笔使用斜切笔尖，细笔使用联接轮廓和独立的深色笔尖。
  const color=colorIsValid(pen.color)?pen.color:'#000000';
  const shape=pen.opacity<1?'M7 2h22v25l-3 9H10l-3-9z':'M10 2h16v27l-3 10-5 9-5-9-3-10z';
  const end=pen.opacity<1?'M14 36h9l-2 8h-7z':'M15 41h6l-3 8z';
  return '<svg viewBox="0 0 36 52" aria-hidden="true"><path d="'+shape+'" fill="'+color+'" stroke="#303030" stroke-width=".75"/>'+
    '<path d="'+(pen.opacity<1?'M8 28h20l-3 8H11z':'M11 30h14l-3 10h-8z')+'" fill="#eee" stroke="#303030" stroke-width=".75"/>'+
    '<path d="'+end+'" fill="'+color+'" stroke="#303030" stroke-width=".65"/></svg>';
}

/**
 * @brief 为绘图功能区生成画笔及独立选项按钮。
 * @param {object} context 绘图状态与编辑权限。
 * @returns {string} 可切换的画笔按钮组。
 */
export function wordInkPenRibbon({inkTool,inkPens,editor}) {
  /// 保持笔刷主按钮和参数下拉分别可达，切换时沿用自定义配置。
  const disabled=editor.isEditable?'':' disabled';
  return '<div class="word-draw-pens">'+Object.entries(wordInkPens).map(([key,declaration])=>{
    const pen={...declaration,...inkPens?.[key]};
    return '<div class="word-draw-pen"><button type="button" class="r-tool word-ink-choose" title="'+declaration.label+
      '" aria-label="'+declaration.label+'" data-action="inkTool" data-arg="'+key+'" aria-pressed="'+(inkTool===key)+'"'+disabled+'>'+
      wordInkPenIcon(pen)+'</button><button type="button" title="'+declaration.label+'选项" aria-label="'+
      declaration.label+'选项" data-menu="inkPen-'+key+'"'+disabled+'>'+icon('ChevronDown')+'</button></div>';
  }).join('')+'</div>';
}

/**
 * @brief 提供已选笔刷的颜色和笔尖宽度入口。
 * @param {string} key 附带笔刷标识的菜单名称。
 * @returns {string|null} 相应菜单的内容。
 */
export function wordInkMenu(key) {
  if(!String(key).startsWith('inkPen-')) return null;
  /// 从白名单取实际笔刷，参数编辑由绘图动作处理。
  const name=key.slice(7);
  if(!Object.hasOwn(wordInkPens,name)) return null;
  return menuItems([{label:'颜色和粗细…',action:'inkPenSettings',arg:name,glyph:'Palette'}]);
}

/**
 * @brief 根据当前文档对象计算画笔命中和套索包含情况。
 * @param {import('@tiptap/core').Editor} editor 当前正文编辑器。
 * @returns {object[]} 可见笔迹、模型位置、屏幕边界。
 */
function inkTargets(editor) {
  const targets=[];
  editor.state.doc.descendants((node,pos)=>{
    if(node.type.name!=='wordInk') return;
    /// 浮动对象的位置以实际布局后的画框作为依据。
    const element=editor.view.nodeDOM(pos);
    const frame=element?.querySelector('.word-object-frame');
    if(frame) targets.push({node,pos,element,frame,bounds:frame.getBoundingClientRect()});
  });
  return targets;
}

/**
 * @brief 判断点到笔迹折线的距离是否在橡皮擦范围内。
 * @param {object} target 一条已布局的笔迹。
 * @param {number} x 屏幕横坐标。
 * @param {number} y 屏幕纵坐标。
 * @returns {boolean} 墨迹命中状态。
 */
function inkHit(target,x,y) {
  const {bounds,node}=target;
  const ink=normalizeWordInk(node.attrs.ink);
  if(!ink||!bounds.width||!bounds.height) return false;
  const sx=bounds.width/ink.surfaceWidth,sy=bounds.height/ink.surfaceHeight;
  const radius=5+ink.width*Math.max(sx,sy)/2;
  if(x<bounds.left-radius||x>bounds.right+radius||y<bounds.top-radius||y>bounds.bottom+radius) return false;
  /// 沿线段投影处理稀疏的数位板采样。
  const points=ink.points.map(([px,py])=>[bounds.left+px*sx,bounds.top+py*sy]);
  return points.some(([px,py],i)=>{
    const [qx,qy]=points[i+1]||[px,py];
    const dx=qx-px,dy=qy-py;
    const t=clamp(((x-px)*dx+(y-py)*dy)/(dx*dx+dy*dy||1),0,1);
    return Math.hypot(x-px-t*dx,y-py-t*dy)<=radius;
  });
}

/**
 * @brief 判断画框中心是否在闭合套索内。
 * @param {number[][]} points 套索的屏幕轨迹。
 * @param {DOMRect} bounds 笔迹画框。
 * @returns {boolean} 是否选中该笔迹。
 */
function lassoContains(points,bounds) {
  const x=bounds.left+bounds.width/2,y=bounds.top+bounds.height/2;
  let inside=false;
  /// 计算水平射线与套索轮廓的交点奇偶性。
  for(let i=0,j=points.length-1;i<points.length;j=i++) {
    const [x1,y1]=points[i],[x2,y2]=points[j];
    if((y1>y)!==(y2>y) && x<(x2-x1)*(y-y1)/(y2-y1)+x1) inside=!inside;
  }
  return inside;
}

/**
 * @brief 按当前画笔收到的轨迹创建 Word 笔迹对象。
 * @param {object} stroke 结束绘制的轨迹和编辑器。
 */
function insertInkStroke(stroke) {
  const {editor,page,points,pen}=stroke;
  const view=editor.view;
  const surface=view.dom;
  const rectangle=surface.getBoundingClientRect();
  const scale=page.getBoundingClientRect().width/Math.max(1,page.clientWidth);
  const clicked=view.posAtCoords({left:clamp(points[0][0],rectangle.left+1,rectangle.right-1),
    top:clamp(points[0][1],rectangle.top+1,rectangle.bottom-1)});
  const position=TextSelection.near(editor.state.doc.resolve(clicked?.pos??editor.state.doc.content.size),-1);
  if(!position.$from.parent.isTextblock) return;
  const paragraph=view.nodeDOM(position.$from.before())?.getBoundingClientRect()||rectangle;
  const xs=points.map(point=>point[0]),ys=points.map(point=>point[1]);
  const left=Math.min(...xs),top=Math.min(...ys);
  const penWidth=pen.mm*pixelsPerMillimeter;
  const padding=penWidth/2;
  const width=Math.max(penWidth,(Math.max(...xs)-left)/scale+penWidth);
  const height=Math.max(penWidth,(Math.max(...ys)-top)/scale+penWidth);
  /// 坐标从屏幕转换成文档像素，画框锚定到笔迹起点所在段落。
  const ink=normalizeWordInk({points:points.map(([x,y,p])=>[(x-left)/scale+padding,(y-top)/scale+padding,p]),width:penWidth,
    color:pen.color,opacity:pen.opacity,surfaceWidth:width,surfaceHeight:height});
  if(!ink) return;
  const attributes={objectId:crypto.randomUUID(),objectName:'墨迹',width,height,ink,
    floating:{wrap:'none',behindDoc:false,relativeHeight:251659264,distance:{left:0,right:0,top:0,bottom:0},
      horizontal:{relative:'column',offset:(left-rectangle.left)/scale-padding},
      vertical:{relative:'paragraph',offset:(top-paragraph.top)/scale-padding}}};
  const transaction=editor.state.tr.insert(position.from,editor.schema.nodes.wordInk.create(attributes));
  view.dispatch(transaction);
}

/**
 * @brief 接入本地绘图工具、套索、橡皮擦和重播。
 * @param {object} app 当前 Word Electron 窗口。
 * @returns {object} 绘图功能区动作集合。
 */
export function wordInkActions(app) {
  const {state}=app;
  let stroke=null;
  let selected=new Set();
  const penFor=key=>Object.hasOwn(wordInkPens,key)?{...wordInkPens[key],...state.inkPens?.[key]}:null;

  /** @brief 重新绘制屏幕上的临时轨迹。 */
  function updatePreview() {
    const {points,pen,overlay,editor}=stroke;
    /// 反馈层坐标与浏览器指针一致，落笔时再转换成文档像素。
    const model={points,width:pen?pen.mm*pixelsPerMillimeter:1,color:pen?.color||'#1860ad',
      opacity:pen?.opacity??1,surfaceWidth:innerWidth,surfaceHeight:innerHeight};
    const svg=DOMSerializer.renderSpec(editor.view.dom.ownerDocument,wordInkDrawing(model)).dom;
    if(!pen) svg.querySelector('polyline')?.setAttribute('stroke-dasharray','4 3');
    overlay.replaceChildren(svg);
  }

  /** @brief 取消指针操作并移除临时图层。 */
  function endStroke() {
    /// pointercancel 与 Escape 共用取消流程。
    stroke?.overlay?.remove();
    stroke=null;
  }

  document.addEventListener('pointerdown',event=>{
    const editor=app.editor;
    const page=event.target.closest('.page');
    const tool=state.inkTool;
    if(!editor||!page||!page.contains(editor.view.dom)||event.button!==0||state.tab!=='draw'||!app.isEditable()||!tool||tool==='select') return;
    /// 绘制、套索和橡皮擦操作期间不触发正文选择与拖动。
    event.preventDefault();
    event.stopPropagation();
    endStroke();
    if(tool==='eraser') {
      const hit=inkTargets(editor).reverse().find(item=>inkHit(item,event.clientX,event.clientY));
      if(hit) editor.view.dispatch(editor.state.tr.delete(hit.pos,hit.pos+hit.node.nodeSize));
      return;
    }
    const pen=penFor(tool);
    if(!pen&&tool!=='lasso') return;
    const overlay=document.body.appendChild(document.createElement('div'));
    overlay.className='word-ink-overlay';
    stroke={editor,page,pen,tool,overlay,pointer:event.pointerId,points:[[event.clientX,event.clientY,event.pressure||.5]]};
    updatePreview();
  },true);
  document.addEventListener('pointermove',event=>{
    if(stroke?.pointer!==event.pointerId) return;
    /// 压力与路径点按原输入设备保存，过滤密集重复事件。
    const last=stroke.points.at(-1);
    if(Math.hypot(event.clientX-last[0],event.clientY-last[1])<1 || stroke.points.length>=8191) return;
    stroke.points.push([event.clientX,event.clientY,event.pressure||.5]);
    updatePreview();
  },true);
  document.addEventListener('pointerup',event=>{
    if(stroke?.pointer!==event.pointerId) return;
    const drawing=stroke;
    drawing.points.push([event.clientX,event.clientY,event.pressure||.5]);
    endStroke();
    if(drawing.editor!==app.editor||!app.isEditable()) return;
    if(drawing.tool==='lasso') {
      /// 使用实际浮动对象的位置选择套索内的多条笔迹。
      const targets=inkTargets(drawing.editor);
      selected=new Set(targets.filter(item=>lassoContains(drawing.points,item.bounds)).map(item=>item.node.attrs.objectId));
      for(const item of targets) item.frame.classList.toggle('word-ink-lasso-selection',selected.has(item.node.attrs.objectId));
      if(selected.size===1) {
        const target=targets.find(item=>selected.has(item.node.attrs.objectId));
        const view=drawing.editor.view;
        view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc,target.pos)));
      }
      app.syncRibbon();
    } else insertInkStroke(drawing);
  },true);
  document.addEventListener('pointercancel',endStroke,true);
  document.addEventListener('keydown',event=>{
    if(state.tab!=='draw' || !['Escape','Delete'].includes(event.key)) return;
    /// Escape 回到选择模式，Delete 可删除多笔套索选区。
    if(event.key==='Escape') {
      endStroke();
      state.inkTool='select';
      selected.clear();
      app.editor?.view.dom.querySelectorAll('.word-ink-lasso-selection').forEach(item=>item.classList.remove('word-ink-lasso-selection'));
      app.syncRibbon();
    } else if(selected.size&&app.isEditable()&&!document.querySelector('dialog[open]')) {
      const editor=app.editor;
      const transaction=editor.state.tr;
      for(const target of inkTargets(editor).filter(item=>selected.has(item.node.attrs.objectId)).reverse()) {
        transaction.delete(target.pos,target.pos+target.node.nodeSize);
      }
      selected.clear();
      if(transaction.docChanged) {
        event.preventDefault();
        event.stopImmediatePropagation();
        editor.view.dispatch(transaction);
      }
    }
  },true);
  return {
    /** @brief 选择绘图工具或颜色笔刷。 */
    inkTool(key) {
      if(!app.isEditable()||(!penFor(key)&&!['select','lasso','eraser'].includes(key))) return;
      /// 同一窗口内保持选择，切换工具清除上一项正在输入的轨迹。
      endStroke();
      state.inkTool=key;
      app.syncRibbon();
    },
    /** @brief 调节本地画笔的颜色和以毫米表示的粗细。 */
    async inkPenSettings(key) {
      const pen=penFor(key);
      if(!pen||!app.isEditable()) return;
      const result=await dialog(pen.label,field('颜色(C)','color',pen.color,{type:'color'})+
        field('粗细（毫米）','mm',pen.mm,{type:'number',min:.1,max:16,step:.05,required:true}));
      if(!result||!colorIsValid(result.color)||!app.isEditable()) return;
      /// 新的笔刷应用于后续轨迹，已有笔迹保留原有笔宽和颜色。
      state.inkPens={...state.inkPens,[key]:{color:result.color,mm:clamp(Number(result.mm),.1,16)}};
      state.inkTool=key;
      app.syncRibbon();
    },
    /** @brief 在文档中按笔迹原始路径进行本地重播。 */
    inkReplay() {
      const editor=app.editor;
      if(!editor) return;
      /// 套索选区优先，常规重播按正常文档顺序显示所有笔迹。
      let index=0;
      for(const item of inkTargets(editor)) {
        if(selected.size&&!selected.has(item.node.attrs.objectId)) continue;
        const path=item.frame.querySelector('polyline');
        const length=path?.getTotalLength();
        if(!length) continue;
        path.animate([{strokeDasharray:length,strokeDashoffset:length},{strokeDasharray:length,strokeDashoffset:0}],
          {duration:450,delay:index++*180,easing:'ease-out'});
      }
    },
    /** @brief 在审阅时控制正文中的墨迹可见性。 */
    inkVisibility() {
      /// 仅更改当前编辑视图的显示规则，文件中的笔迹保持可编辑。
      state.inkHidden=!state.inkHidden;
      document.body.classList.toggle('word-ink-hidden',state.inkHidden);
      app.syncRibbon();
    },
  };
}
