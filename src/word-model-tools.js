/** @file word-model-tools.js
 *  @brief 实现本地模型插入、拖动旋转、平移缩放和视图图库。
 */
import {NodeSelection,TextSelection} from '@tiptap/pm/state';
import {closeHistory} from '@tiptap/pm/history';
import {dialog,dismissDialog,prompt} from './dialogs.js';
import {clamp,escapeHtml as h} from './model.js';
import {objectFloating} from './object-layout.js';
import {icon,menuItems} from './ui.js';
import {isModelViewPreset,modelViewPreset,normalizeModelAppearance,normalizeModelView,wordModelViews} from './word-model-3d.js';
import {wordModelAxisIcon,wordModelPaneIcon} from './word-model-icons.js';
import './word-model-tools.css';

/** @brief 保存最近几个模型的真实视图缩略图，生成后供同一功能区重用。 */
const viewPreviews=new Map();
let modelModule;
const modelPanePages=[['fill','填充与线条'],['effects','效果'],['size','大小与属性'],['model','3D 模型']];

/**
 * @brief 加载较大的三维绘图模块。
 * @returns {Promise<object>} 支持三维网格的渲染与导入接口。
 */
function loadModelModule() {
  /// 新建空白文档时无需初始化显卡和解码器。
  modelModule??=import('./word-model-renderer.js');
  return modelModule;
}

/**
 * @brief 获取处于模型节点选择状态的对象。
 * @param {object} app 文档编辑窗口。
 * @returns {object|null} 编辑器、节点和位置。
 */
function currentModel(app) {
  /// 公共对象工具与三维控制均基于同一个节点选择。
  const editor=app.editor;
  const selection=editor?.state.selection;
  return selection?.node?.type.name==='wordModel3D'?{editor,node:selection.node,position:selection.from}:null;
}

/**
 * @brief 使用已保存视图绘制图库中的单个可操作按钮。
 * @param {object} attrs 模型属性。
 * @param {Array} entry 预设的标识、名称和角度。
 * @param {boolean} [disabled=false] 当前是否禁止编辑。
 * @returns {string} 对应视角按钮。
 */
function viewButton(attrs,[key,label],disabled=false) {
  /// 缩略图从当前文件网格生成，导入过程中的位置由模型图标占位。
  const poster=viewPreviews.get(attrs.model)?.get(key)||(key==='default'?attrs.preview:'');
  const content=poster&&/^data:image\/(?:png|jpeg|gif|bmp|webp);base64,/.test(poster)?
    `<img src="${h(poster)}" alt="">`:icon('Box');
  return `<button type="button" class="word-model-view" data-action="modelView" data-arg="${key}"
    title="${label}" aria-label="${label}" aria-pressed="${isModelViewPreset(attrs.modelView,key)}" ${disabled?'disabled':''}>${content}</button>`;
}

/**
 * @brief 显示模型视图库在功能区中的前六个快捷视角。
 * @param {object|null} attrs 已选模型。
 * @param {boolean} disabled 是否允许应用视图。
 * @returns {string} 视图条与展开按钮。
 */
export function modelViewStrip(attrs,disabled) {
  /// 展开按钮与原生的六个常用视角排列在同一条带中。
  return attrs?`<div class="word-model-views-strip"><div>${wordModelViews.slice(0,6).map(entry=>viewButton(attrs,entry,disabled)).join('')}</div>
    <button type="button" data-menu="modelViews" aria-label="视图" title="视图" ${disabled?'disabled':''}>${icon('ChevronDown')}</button></div>`:'';
}

/**
 * @brief 打开插入来源、重置或完整的三维视图库。
 * @param {string} key 当前菜单标识。
 * @param {object|null} attrs 当前模型。
 * @returns {string} 菜单标记。
 */
export function wordModelMenu(key,attrs) {
  /// 文件选择、视角和重置能力都对应独立动作。
  if (key==='modelSources') return '<div class="popup-title">插入 3D 模型，来自</div>'+menuItems([
    {label:'此设备…(D)',action:'insertModel3D',glyph:'Box'},
  ]);
  if (key==='modelReset') return menuItems([
    {label:'重置 3D 模型',action:'resetModel3D',glyph:'RotateCcw'},
    {label:'重置 3D 模型和大小',action:'resetModel3D',arg:'size',glyph:'Box'},
  ]);
  if (key==='modelViews'&&attrs) return `<div class="word-model-view-grid">${wordModelViews.map(entry=>viewButton(attrs,entry)).join('')}</div>`;
  return '';
}

/**
 * @brief 绘制设置 3D 模型格式窗格的原生旋转和摄影机控件。
 * @param {object} app 当前文档窗口。
 * @returns {string} 当前模型的可编辑字段。
 */
export function wordModelFormatPane(app) {
  /// 共用预设命令、精确角度和文字边框外的摄像机调节。
  const model=currentModel(app)?.node.attrs;
  if (!model) return '<p>请选择一个 3D 模型。</p>';
  const panel=app.state.modelPanePage||'model';
  const tabs=`<div class="word-model-format-tools" role="tablist" aria-label="设置 3D 模型格式">${modelPanePages.map(([key,label])=>
    `<button type="button" class="word-model-format-icon" role="tab" aria-label="${label}" title="${label}" aria-selected="${panel===key}"
      data-action="modelPanePage" data-arg="${key}">${wordModelPaneIcon(key)}</button>`).join('')}</div>`;
  if (panel!=='model') return tabs+modelAppearancePane(app,model,panel);
  const view=normalizeModelView(model.modelView);
  const numeric=(axis,label,limit,step=1)=>{
    /// 数字步进用于调节当前坐标轴或摄影机参数。
    const [min,max]=limit;
    const value=axis==='cameraZ'?(view.cameraZ??1.65):view[axis];
    return `<label class="word-model-field"><span>${label}</span><input type="number" min="${min}" max="${max}" step="${step}"
      data-change="modelField" data-model-field="${axis}" aria-label="${label}" value="${Math.round(value*1000)/1000}" ${app.isEditable()?'':'disabled'}></label>`;
  };
  const stepper=(axis,by,label,glyph)=>`<button type="button" data-action="modelStep" data-arg="${axis},${by}" aria-label="${label}" title="${label}">
    ${axis.length===1?wordModelAxisIcon(axis,by>0):icon(glyph)}</button>`;
  return tabs+`<details open class="word-model-settings"><summary>模型旋转</summary>
      <div class="word-model-preset"><span>预设(P)</span><button type="button" data-menu="modelViews" aria-label="预设">${wordModelPaneIcon('preset')}${icon('ChevronDown')}</button></div>
      ${['x','y','z'].map(axis=>`<div class="word-model-angle-row">${numeric(axis,`${axis.toUpperCase()} 旋转(${axis.toUpperCase()})`,[-360,360])}
        ${stepper(axis,-15,`${axis.toUpperCase()} 轴减小 15 度`,'RotateCcw')}
        ${stepper(axis,15,`${axis.toUpperCase()} 轴增大 15 度`,'RotateCw')}</div>`).join('')}
      <label class="word-model-fit-option"><input type="checkbox" data-toggle="modelFit" ${view.fit?'checked':''} ${app.isEditable()?'':'disabled'}>调整视图大小以适应 3D 模型(F)</label>
      <button class="word-model-fit" type="button" data-action="resetModel3D">重置(R)</button>
    </details>
    <details class="word-model-settings"${app.state.modelCameraExpanded?' open':''} data-model-camera>
      <summary>摄影机</summary><div class="word-model-camera-group">位置</div>
      ${['X','Y','Z'].map(axis=>`<div class="word-model-angle-row">${numeric('camera'+axis,`${axis} 位置(${axis})`,[axis==='Z'?.05:-50,50],.05)}
        ${stepper('camera'+axis,-.05,`${axis} 位置减小`,'ArrowLeft')}${stepper('camera'+axis,.05,`${axis} 位置增大`,'ArrowRight')}</div>`).join('')}
      <div class="word-model-camera-group">观察目标点</div>
      ${['X','Y','Z'].map(axis=>numeric('target'+axis,`${axis} 位置(${axis})`,[-50,50],.05)).join('')}
      ${numeric('fov','视野(V)',[5,120])}${numeric('zoom','缩放（%）',[20,400])}
      ${numeric('panX','水平平移',[-150,150])}${numeric('panY','垂直平移',[-150,150])}</details>`;
}

/**
 * @brief 显示与模型对象相符的填充、效果或文本框属性。
 * @param {object} app 当前窗口状态。
 * @param {object} model 模型绘图属性。
 * @param {string} panel 当前格式页签。
 * @returns {string} 原生排列中的可用控件。
 */
function modelAppearancePane(app,model,panel) {
  const value=normalizeModelAppearance(model.modelAppearance);
  const disabled=app.isEditable()?'':' disabled';
  const detail=(key,label,body)=>`<details class="word-model-settings" data-model-detail="${key}" ${app.state.modelDetails?.[key]?'open':''}>
    <summary>${label}</summary>${body}</details>`;
  const number=(key,label,min,max,step=1)=>`<label class="word-model-field"><span>${label}</span><input type="number" min="${min}" max="${max}" step="${step}"
    data-change="modelAppearance" data-model-appearance="${key}" value="${value[key]}" ${disabled}></label>`;
  const color=(key,label,fallback)=>{
    /// 用户可以通过原生颜色选择器设置填充或边框，也可恢复为空。
    return `<label class="word-model-style-choice"><input type="radio" name="model-${key}" data-action="modelAppearanceSet" data-arg="${key},none" ${value[key]?'':'checked'} ${disabled}>无${label}</label>
      <label class="word-model-style-choice"><input type="radio" name="model-${key}" data-action="modelAppearanceSet" data-arg="${key},${fallback}" ${value[key]?'checked':''} ${disabled}>${label}</label>
      <label class="word-model-field"><span>颜色(C)</span><input type="color" data-change="modelAppearance" data-model-appearance="${key}" value="${value[key]||fallback}" ${disabled} aria-label="${label}颜色"></label>`;
  };
  /** @brief 使用真实效果值生成颜色选择控件。 */
  const effectColor=(key,label,fallback)=>'<label class="word-model-field"><span>'+label+
    '</span><input type="color" data-change="modelAppearance" data-model-appearance="'+key+'" value="'+(value[key]||fallback)+'"'+disabled+' aria-label="'+label+'"></label>';
  if (panel==='fill') return detail('fill','填充',color('fill','填充','#ffffff'))+
    detail('line','线条',color('line','线条','#000000')+number('weight','宽度(W)',.5,20,.5));
  if (panel==='effects') return detail('shadow','阴影',color('shadow','阴影','#000000')+number('transparency','透明度(T)',0,100)+
    number('blur','模糊(B)',0,35)+number('angle','角度(A)',0,360)+number('distance','距离(D)',0,48))+
    detail('reflection','映像','<label class="word-model-style-choice"><input type="checkbox" data-change="modelAppearance" data-model-appearance="reflection"'+
      (value.reflection?' checked':'')+disabled+'>显示映像</label>'+
      number('reflectionAlpha','强度(A)',0,100)+number('reflectionSize','大小(S)',1,100)+
      number('reflectionBlur','模糊(B)',0,12,.5)+number('reflectionDistance','距离(D)',0,32,.5))+
    detail('glow','发光',color('glow','发光','#5b9bd5')+number('glowRadius','大小(S)',0,24))+
    detail('soft','柔化边缘',number('soft','大小(S)',0,12))+
    detail('shape3d','三维格式',number('bevel','顶部棱台(T)',0,32,.5)+number('depth','深度(D)',0,48,.5)+
      effectColor('depthColor','深度颜色','#52616a')+number('contour','轮廓(C)',0,16,.5)+effectColor('contourColor','轮廓颜色','#59636b'))+
    detail('rotation','三维旋转',
      `<button type="button" data-action="modelPanePage" data-arg="model">模型旋转</button>`);
  /// 原生模型没有形状内文字，本机 Word 的该页签也以禁用状态显示文本框属性。
  const check=label=>`<label class="word-model-style-choice"><input type="checkbox" disabled>${label}</label>`;
  return `<details open class="word-model-settings word-model-textbox"><summary>文本框</summary>
    ${['垂直对齐方式(V)','文字方向(X)'].map(label=>`<label class="word-model-field"><span>${label}</span><select disabled><option></option></select></label>`).join('')}
    ${check('根据文字调整形状大小(F)')}${check('允许文本溢出形状(O)')}
    ${['左边距(L)','右边距(R)','上边距(T)','下边距(B)'].map(label=>`<label class="word-model-field"><span>${label}</span><input disabled value="0 厘米"></label>`).join('')}
    ${check('形状中的文字自动换行(W)')}</details>`;
}

/**
 * @brief 创建三维模型的命令和单指针实时旋转处理。
 * @param {object} app 编辑器与本机桥接接口。
 * @returns {object} 三维模型的命令接口。
 */
export function wordModelActions(app) {
  /// 导入或重开时，只对每个选中的真实网格安排一次图库解码。
  const previewRequests=new Set();
  /**
   * @brief 生成六个常用和十二个可展开的真实视角缩略图。
   * @param {object} data 模型、几何数据和光照。
   * @param {string} key 文档中的真实模型。
   */
  async function prepareViews(data,key) {
    /// 大模型的预览分批生成，用户可以继续旋转当前模型。
    if (viewPreviews.has(key)) return;
    const views=new Map();
    viewPreviews.set(key,views);
    if (viewPreviews.size>3) viewPreviews.delete(viewPreviews.keys().next().value);
    const {wordModelThumbnail}=await loadModelModule();
    for (const [index,[preset]] of wordModelViews.entries()) {
      if (!viewPreviews.has(key)) return;
      if (index%3===0) await new Promise(resolve=>requestAnimationFrame(resolve));
      views.set(preset,wordModelThumbnail(data,modelViewPreset(preset)));
      if (index===5||index===17) app.syncRibbon();
    }
  }

  /**
   * @brief 以一次可撤消操作应用姿态和它的打印预览。
   * @param {object} target 延迟操作发起时的对象。
   * @param {object} view 新的三维视图。
   * @param {object|null} [size] 可选的新显示尺寸。
   * @returns {Promise<boolean>} 更新成功标记。
   */
  async function updateModel(target,view,size=null) {
    /// 模型在异步解码时可能已被撤消或替换，提交前检查节点仍为原对象。
    if (!target?.node.attrs.model||!app.isEditable()) return false;
    const {editor,node,position}=target;
    const renderer=await loadModelModule(),asset=await renderer.loadWordModel(node.attrs.model);
    if (app.editor!==editor||!app.isEditable()||editor.state.doc.nodeAt(position)!==node) return false;
    const previous=normalizeModelView(node.attrs.modelView);
    const next=normalizeModelView(view);
    /// 自动调整只作用于旋转后的画框，手工调节摄影机或大小保持各自的值。
    const shouldFit=next.fit&&['x','y','z'].some(axis=>previous[axis]!==next[axis]);
    const frame=size||(shouldFit?renderer.fittedWordModelFrame(asset,next,node.attrs):null);
    if (next.cameraZ==null) next.cameraZ=renderer.wordModelCameraDistance(asset,(frame?.width||node.attrs.width)/(frame?.height||node.attrs.height));
    const attrs={...node.attrs,...frame,modelView:next,modelBounds:asset.bounds};
    attrs.preview=renderer.wordModelPoster(asset,attrs.modelView,attrs.width/attrs.height);
    const transaction=closeHistory(editor.state.tr).setNodeMarkup(position,undefined,attrs);
    transaction.setSelection(NodeSelection.create(transaction.doc,position));
    editor.view.dispatch(transaction);
    app.updatePane();
    void prepareViews(asset,attrs.model).catch(app.report);
    return true;
  }

  /**
   * @brief 读取并插入真实模型，然后打开本机风格的上下文功能区。
   */
  async function insertModel() {
    /// 通过当前窗口读取文件，用户取消进度窗口时放弃插入结果。
    const editor=app.editor;
    if (!app.isEditable()) return;
    const record=await app.desktop.model3D();
    if (!record||app.editor!==editor||!app.isEditable()) return;
    const phase=dialog('插入','<p>正在插入 1 种 3D 模型，共 1 种…</p><progress aria-label="模型导入进度"></progress>',
      {accept:null,cancel:'取消',className:'office-native-dialog word-model-progress'});
    let canceled=false;
    void phase.then(()=>{ canceled=true; });
    let attrs;
    try {
      const renderer=await loadModelModule();
      attrs=await renderer.prepareWordModel(record);
      if (!canceled) void renderer.loadWordModel(attrs.model).then(asset=>prepareViews(asset,attrs.model)).catch(app.report);
    } finally {
      if (!canceled) dismissDialog();
    }
    if (canceled||app.editor!==editor||!app.isEditable()) return;
    const objectId=crypto.randomUUID();
    const floating=objectFloating({horizontal:{relative:'column',offset:0},vertical:{relative:'paragraph',offset:0},wrap:'none'});
    const placed=editor.chain().focus().command(({tr})=>{
      /// 选中已有模型时切换到紧随其后的插入点，保留已有网格。
      if (tr.selection.node?.type.name==='wordModel3D') tr.setSelection(TextSelection.create(tr.doc,tr.selection.to));
      closeHistory(tr);
      return true;
    }).insertContent({
      type:'wordModel3D',attrs:{...attrs,objectId,objectName:record.name.replace(/\.[^.]+$/,''),floating},
    }).run();
    if (!placed) return;
    editor.state.doc.descendants((node,pos)=>{
      if (node.attrs.objectId===objectId) editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc,pos)));
    });
    app.selectRibbonTab('model3D');
  }

  /**
   * @brief 在指针移动过程中渲染模型，在松开时保存单个撤消步骤。
   * @param {PointerEvent} event 中间手柄或平移模式上的指针事件。
   */
  function dragModel(event) {
    /// 三维手柄独立于公共对象的缩放和二维旋转点。
    const grip=event.target.closest?.('[data-model-orbit]');
    const surface=event.target.closest?.('.word-model-surface');
    const wrapper=surface?.closest('[data-word-object="wordModel3D"]');
    const target=currentModel(app);
    if (event.button!==0||!surface||!target||!app.isEditable()||target.editor.view.nodeDOM(target.position)!==wrapper) return;
    const pan=app.state.modelPan===target.node.attrs.objectId;
    if (!grip&&!pan) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    const pointer=grip||surface;
    const {pointerId,clientX,clientY}=event;
    const start=normalizeModelView(target.node.attrs.modelView);
    const buffer=document.createElement('canvas');
    const ratio=target.node.attrs.width/target.node.attrs.height;
    buffer.width=Math.round(450*Math.min(ratio,1));
    buffer.height=Math.round(450*Math.min(1/ratio,1));
    buffer.className='word-model-drag-preview';
    surface.appendChild(buffer);
    pointer.setPointerCapture(pointerId);
    let next=start,moved=false,done=false,scheduled=0,render,asset;
    const queue=()=>{
      /// 合并同一帧的指针事件，在采样之间保留实际三维角度。
      if (!asset||!moved||done||scheduled) return;
      scheduled=requestAnimationFrame(()=>{
        scheduled=0;
        render.paintWordModel(asset,next,buffer);
        buffer.classList.add('ready');
      });
    };
    void loadModelModule().then(async api=>{
      render=api;
      asset=await api.loadWordModel(target.node.attrs.model);
      if (!done) queue();
    }).catch(app.report);
    const move=value=>{
      /// 纵向移动控制俯仰，横向移动控制方位；平移模式移动模型中心。
      if (value.pointerId!==pointerId) return;
      const x=value.clientX-clientX,y=value.clientY-clientY;
      moved||=Math.hypot(x,y)>2;
      next=normalizeModelView(pan?{...start,panX:start.panX+x*.36,panY:start.panY+y*.36}:
        {...start,x:start.x+y*.7,y:start.y+x*.7});
      queue();
    };
    const end=async value=>{
      /// 取消拖动时恢复原有图片，只有结束操作会更改文档内容。
      if (value.pointerId!==pointerId||done) return;
      done=true;
      pointer.removeEventListener('pointermove',move);
      pointer.removeEventListener('pointerup',end);
      pointer.removeEventListener('pointercancel',end);
      pointer.removeEventListener('lostpointercapture',end);
      if (scheduled) cancelAnimationFrame(scheduled);
      try { if (moved&&value.type==='pointerup') await updateModel(target,next); }
      catch (error) { app.report(error); }
      finally { buffer.remove(); }
    };
    pointer.addEventListener('pointermove',move);
    pointer.addEventListener('pointerup',end);
    pointer.addEventListener('pointercancel',end);
    pointer.addEventListener('lostpointercapture',end);
  }

  document.addEventListener('pointerdown',dragModel,true);
  document.addEventListener('keydown',event=>{
    /// 手柄可用方向键操作，保留存档时与鼠标旋转一致的视角。
    if (!event.target.closest?.('[data-model-orbit]')) return;
    const change={ArrowLeft:['y',-10],ArrowRight:['y',10],ArrowUp:['x',-10],ArrowDown:['x',10]}[event.key];
    if (!change) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    const target=currentModel(app);
    if (!target) return;
    const view=normalizeModelView(target.node.attrs.modelView);
    void updateModel(target,{...view,[change[0]]:view[change[0]]+change[1]}).then(applied=>{
      if (applied) target.editor.view.nodeDOM(target.position)?.querySelector('[data-model-orbit]')?.focus();
    }).catch(app.report);
  },true);
  document.addEventListener('wheel',event=>{
    /// 只有激活平移与缩放时，滚轮才改变模型的画内比例。
    const wrapper=event.target.closest?.('.word-model-surface')?.closest('[data-word-object]');
    const target=currentModel(app);
    if (!wrapper||!target||!app.isEditable()||app.state.modelPan!==wrapper.dataset.objectId) return;
    event.preventDefault();
    event.stopPropagation();
    const view=normalizeModelView(target.node.attrs.modelView);
    void updateModel(target,{...view,zoom:view.zoom+(event.deltaY<0?12:-12)}).catch(app.report);
  },{capture:true,passive:false});
  document.addEventListener('toggle',event=>{
    /// 摄影机折叠状态跨窗格重绘保留。
    if (event.target.hasAttribute?.('data-model-camera')) app.state.modelCameraExpanded=event.target.open;
    if (event.target.dataset?.modelDetail) (app.state.modelDetails??={})[event.target.dataset.modelDetail]=event.target.open;
  },true);

  return {
    insertModel3D:()=>app.fileTask(insertModel),
    /** @brief 为直接从 DOCX 打开的模型自动生成真实视图缩略图。 */
    prepareModelViews:()=>{
      const model=currentModel(app)?.node.attrs.model;
      if (!model||viewPreviews.has(model)||previewRequests.has(model)) return;
      previewRequests.add(model);
      void loadModelModule().then(renderer=>renderer.loadWordModel(model)).then(asset=>prepareViews(asset,model))
        .catch(app.report).finally(()=>previewRequests.delete(model));
    },
    /** @brief 应用一个预设三维方向。 */
    modelView:key=>{
      const target=currentModel(app);
      if (!target) return;
      const view=modelViewPreset(key,target.node.attrs.modelView);
      return view?updateModel(target,view):undefined;
    },
    /** @brief 恢复视角与画内大小，可同时还原绘图框。 */
    resetModel3D:async mode=>{
      const target=currentModel(app);
      if (!target) return;
      if (mode!=='size') return updateModel(target,normalizeModelView());
      const asset=await (await loadModelModule()).loadWordModel(target.node.attrs.model);
      return updateModel(target,normalizeModelView(),{width:Math.round(250*Math.min(asset.ratio,1)),height:Math.round(250*Math.min(1/asset.ratio,1))});
    },
    /** @brief 将相机进入或退出平移与缩放模式。 */
    modelPanZoom:()=>{
      if (!app.isEditable()) return;
      const id=currentModel(app)?.node.attrs.objectId;
      if (!id) return;
      app.state.modelPan=app.state.modelPan===id?'':id;
      app.renderShell();
    },
    /** @brief 在右侧窗格中编辑模型旋转和摄影机。 */
    modelFormat:async()=>{
      const target=currentModel(app);
      if (!target) return;
      app.openPane('modelFormat');
      const asset=await (await loadModelModule()).loadWordModel(target.node.attrs.model);
      void prepareViews(asset,target.node.attrs.model).catch(app.report);
    },
    /** @brief 在格式窗格切换到所选的原生图标页签。 */
    modelPanePage:page=>{
      if (!modelPanePages.some(([key])=>key===page)) return;
      app.state.modelPanePage=page;
      app.updatePane();
    },
    /** @brief 应用当前模型的填充、描边和选中的效果。 */
    modelAppearanceSet:setting=>{
      const target=currentModel(app),[key,value]=setting.split(',');
      if (!target||!app.isEditable()) return;
      const {editor,node,position}=target;
      const appearance=normalizeModelAppearance(node.attrs.modelAppearance);
      if (!Object.hasOwn(appearance,key)) return;
      /// 用与其他模型属性相同的节点事务保存样式；选择状态与预览不丢失。
      if (key==='shadow'&&!appearance.shadow&&value!=='none') Object.assign(appearance,{distance:5,angle:45,blur:4});
      const modelAppearance=normalizeModelAppearance({...appearance,[key]:value==='none'?null:value});
      const transaction=closeHistory(editor.state.tr).setNodeMarkup(position,undefined,{...node.attrs,modelAppearance});
      editor.view.dispatch(transaction.setSelection(NodeSelection.create(transaction.doc,position)));
      app.updatePane();
    },
    /** @brief 接受旋转、摄影机或尺寸输入的合法数值。 */
    modelField:value=>{
      const target=currentModel(app),[axis,text]=value.split(',');
      const amount=Number(text);
      if (!target||text===''||!Number.isFinite(amount)) return;
      const model=target.node.attrs,view=normalizeModelView(model.modelView);
      if (axis==='width'||axis==='height') {
        /// 功能区尺寸以厘米显示，保持当前绘图的纵横比。
        const pixels=clamp(amount*96/2.54,24,1800);
        const scale=pixels/model[axis];
        return updateModel(target,view,{width:Math.round(model.width*scale),height:Math.round(model.height*scale)});
      }
      if (axis!=='fit'&&Object.hasOwn(view,axis)) return updateModel(target,{...view,[axis]:amount});
    },
    /** @brief 从格式窗格按固定角度微调模型。 */
    modelStep:value=>{
      const target=currentModel(app),[axis,amount]=value.split(',');
      if (!target||!['x','y','z','cameraX','cameraY','cameraZ'].includes(axis)) return;
      const view=normalizeModelView(target.node.attrs.modelView);
      return updateModel(target,{...view,[axis]:(view[axis]??1.65)+Number(amount)});
    },
    /** @brief 切换随旋转重新适配画框的设置。 */
    modelFit:()=>{
      const target=currentModel(app);
      if (!target) return;
      const view=normalizeModelView(target.node.attrs.modelView);
      return updateModel(target,{...view,fit:!view.fit});
    },
    /** @brief 编辑三维模型的可访问性描述。 */
    modelAlt:async()=>{
      const target=currentModel(app);
      if (!target||!app.isEditable()) return;
      const value=await prompt('替换文字','描述',target.node.attrs.alt||'',{type:'textarea'});
      const {editor,node,position}=target;
      if (value==null||!app.isEditable()||editor!==app.editor||editor.state.doc.nodeAt(position)!==node) return;
      editor.view.dispatch(editor.state.tr.setNodeMarkup(position,undefined,{...node.attrs,alt:value.slice(0,500)}));
    },
  };
}
