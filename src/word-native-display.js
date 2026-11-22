import { Node } from '@tiptap/core';
import { colorIsValid } from './model.js';
import { objectAttributes, renderObject, screenObjectSize } from './object-layout.js';
import { chartPreviewImage } from './chart-preview.js';
import {normalizeModelAppearance,normalizeModelBounds,normalizeModelView,wordModelLimit} from './word-model-3d.js';
import {normalizeWordInk,wordInkDrawing} from './word-ink.js';
import './word-native-drawings.css';

const number = (value,fallback) => Number.isFinite(Number(value))&&value!==null&&value!=='' ? Number(value) : fallback;
const data = (element,name,fallback=null) => {
  try { return JSON.parse(element.getAttribute(name)) ?? fallback; }
  catch { return fallback; }
};
const image = value => /^data:image\/(png|jpeg|gif|webp|bmp);base64,[A-Za-z0-9+/=]+$/.test(value||'');
const color = (value,fallback='transparent') => colorIsValid(value)?value:fallback;
const clips={
  rightArrow:'polygon(0 25%,65% 25%,65% 0,100% 50%,65% 100%,65% 75%,0 75%)',
  leftArrow:'polygon(100% 25%,35% 25%,35% 0,0 50%,35% 100%,35% 75%,100% 75%)',
  chevron:'polygon(0 0,73% 0,100% 50%,73% 100%,0 100%,27% 50%)',
  diamond:'polygon(50% 0,100% 50%,50% 100%,0 50%)',
};

function smartArt(attrs) {
  const size=screenObjectSize(attrs,'wordSmartArt');
  const art=attrs.artwork||{};
  const width=Math.max(1,number(art.width,size.width)),height=Math.max(1,number(art.height,size.height));
  const shapes=Array.isArray(art.shapes)?art.shapes.filter(shape=>shape&&typeof shape==='object'):[];
  if (!shapes.length) {
    const labels=Array.isArray(art.labels)?art.labels:[];
    return ['span',{class:'word-smart-art-labels'},...labels.map(label=>['span',{},String(label)])];
  }
  const items=shapes.map(shape=>{
    const font=Math.max(1,Math.min(300,number(shape.fontSize,18)));
    const style=[
      `left:${number(shape.left,0)}px`,`top:${number(shape.top,0)}px`,
      `width:${Math.max(0,number(shape.width,0))}px`,`height:${Math.max(0,number(shape.height,0))}px`,
      `transform:rotate(${number(shape.rotation,0)}deg)`,`background:${color(shape.fill)}`,
      `border:${Math.max(0,number(shape.strokeWidth,0))}px solid ${color(shape.stroke)}`,
      `color:${color(shape.color,'#000000')}`,`font-size:${font}px`,
    ];
    if (Object.hasOwn(clips,shape.kind)) style.push(`clip-path:${clips[shape.kind]}`);
    if (shape.kind==='ellipse') style.push('border-radius:50%');
    if (shape.kind==='roundRect') style.push('border-radius:12px');
    if(shape.effect==='shadow') style.push('box-shadow:1px 2px 3px #24384e80');
    if(shape.effect==='bevel') style.push('box-shadow:inset 0 3px 3px #ffffff99,inset 0 -3px 4px #111d4888,2px 3px 4px #26344680');
    const label=shape.text?String(shape.text):shape.nodeId?['span',{class:'word-smartart-placeholder',
      style:`font-size:${Math.max(font,Math.min(number(shape.width,15)*.27,number(shape.height,20)*.57,52))}px`},'[文本]']:'';
    return ['span',{class:'word-smart-art-shape',style:style.join(';'),...(shape.nodeId?{'data-smart-art-node':String(shape.nodeId)}:{})},label];
  });
  const canvas=['span',{class:'word-smart-art-canvas',style:`width:${width}px;height:${height}px;transform:scale(${size.width/width},${size.height/height})`},...items];
  return ['span',{class:'word-smart-art'},canvas];
}

function olePreview(attrs) {
  if (image(attrs.preview)) return ['img',{class:'word-ole-preview',src:attrs.preview,alt:attrs.alt||attrs.objectName||'嵌入对象'}];
  return ['span',{class:'word-ole-placeholder'},['span',{class:'word-ole-glyph','aria-hidden':'true'}],
    ['span',{},attrs.objectName||'嵌入对象'],...(attrs.programId?[['small',{},attrs.programId]]:[])];
}

/**
 * @brief 为原生图表显示缓存数据预览或图表占位视图。
 * @param {object} attrs 图表属性和缓存模型。
 * @returns {Array} 编辑器使用的 DOM 描述。
 */
function chartPreview(attrs) {
  /// 按对象当前版面面积重绘图表，保留已读取的原始数据。
  const source=chartPreviewImage(attrs.chartModel||attrs.chartPreview,screenObjectSize(attrs,'wordChart'));
  if (source) return ['img',{class:'word-chart-preview',src:source,alt:attrs.alt||attrs.objectName||'图表'}];
  /// 高级图表保留原始内容，并提供可识别的占位标签。
  return ['span',{class:'word-ole-placeholder'},['span',{class:'word-chart-placeholder-icon','aria-hidden':'true'},'▥'],['span',{},attrs.objectName||'图表']];
}

/**
 * @brief 生成模型画框中的光栅预览及三维旋转手柄。
 * @param {object} attrs Word 的三维对象属性。
 * @returns {Array} 用于公共绘图对象的 DOM 说明。
 */
function modelPreview(attrs) {
  /// 备用图跟随保存的视角，拖动手柄期间使用实时三维画布覆盖它。
  const poster=image(attrs.preview)?['img',{class:'word-model-poster',src:attrs.preview,alt:attrs.alt||attrs.objectName||'3D 模型'}]:
    ['span',{class:'word-model-empty'},'3D 模型'];
  const frame=normalizeModelAppearance(attrs.modelAppearance);
  const direction=frame.angle*Math.PI/180;
  const filters=[frame.soft?`blur(${frame.soft}px)`:'',
    frame.shadow?`drop-shadow(${Math.cos(direction)*frame.distance}px ${Math.sin(direction)*frame.distance}px ${frame.blur}px ${frame.shadow}${Math.round(255*(1-frame.transparency/100)).toString(16).padStart(2,'0')})`:'',
    frame.glow?`drop-shadow(0 0 ${frame.glowRadius}px ${frame.glow})`:'',
    frame.depth?'drop-shadow('+frame.depth*.38+'px '+frame.depth*.61+'px 0 '+(frame.depthColor||'#52616a')+')':'',
    frame.contour?'drop-shadow(0 0 '+frame.contour+'px '+(frame.contourColor||'#59636b')+')':''].filter(Boolean).join(' ');
  /// 只处理模型图层，让选中的旋转手柄始终保持清晰。
  const appearance=[frame.fill?`background:${frame.fill}`:'',frame.line?`box-shadow:inset 0 0 0 ${frame.weight}px ${frame.line}`:'',
    filters?`--word-model-filter:${filters}`:'',
    frame.bevel?'--word-model-bevel:'+frame.bevel+'px':''].filter(Boolean).join(';');
  /// 映像单独应用模糊和透明度，模型及旋转手柄保持清晰。
  const reflection=frame.reflection&&image(attrs.preview)?[['img',{class:'word-model-reflected',src:attrs.preview,alt:'',
    'aria-hidden':'true',style:'top:calc(100% + '+frame.reflectionDistance+'px);opacity:'+frame.reflectionAlpha/100+
    ';filter:blur('+frame.reflectionBlur+'px);mask-image:linear-gradient(to top,#000,transparent '+frame.reflectionSize+'%)'}]]:[];
  return ['span',{class:'word-model-surface',style:appearance},poster,...reflection,
    ['button',{type:'button',class:'word-model-orbit','data-model-orbit':'','aria-label':'旋转 3D 模型',title:'旋转 3D 模型'},
      ['http://www.w3.org/2000/svg svg',{viewBox:'0 0 48 48',width:48,height:48,'aria-hidden':'true'},
        ['circle',{cx:24,cy:24,r:22.5,fill:'#fffffff0',stroke:'#575757','stroke-width':1.4}],
        ['path',{d:'M11 27c-10-7 3-13 13-12 10 0 19 4 18 9-1 4-6 6-12 7M20 36c-6-3-5-14-3-20 1-6 4-10 7-10 4 0 6 7 6 14m-5 12c-1 5-3 9-6 9m16-6-6-4 5-5m-13-7 8 2 3-8m-9 24-5 5',fill:'none',stroke:'#435964','stroke-width':1.55,'stroke-linecap':'round','stroke-linejoin':'round'}]]]];
}

function nativeObject(name,label,render) {
  return Node.create({
    name,group:'inline',inline:true,atom:true,selectable:true,draggable:true,
    addAttributes() {
      return {
        ...objectAttributes(),
        width:{default:240,rendered:false,parseHTML:element=>number(element.getAttribute('data-object-width'),240)},
        height:{default:180,rendered:false,parseHTML:element=>number(element.getAttribute('data-object-height'),180)},
        ...(name==='wordSmartArt'?{smartDesign:{default:null,rendered:false,parseHTML:element=>data(element,'data-smart-design')}}:{}),
        /// 图表的可编辑数据及预览都参与复制和粘贴。
        ...(name==='wordInk'?{
          /// 复制和粘贴时保留独立的矢量画笔数据。
          ink:{default:null,rendered:false,parseHTML:element=>normalizeWordInk(data(element,'data-word-ink'))},
        }:{}),
        ...(name==='wordChart'?{
          chartPreview:{default:null,rendered:false,parseHTML:element=>data(element,'data-chart-preview')},
          chartModel:{default:null,rendered:false,parseHTML:element=>data(element,'data-chart-model')},
        }:{}),
        /// 写入节点的 GLB 和视图用于保存、复制及在不同文档窗口中同步。
        ...(name==='wordModel3D'?{
          model:{default:'',rendered:false,parseHTML:element=>{
            const encoded=element.getAttribute('data-model-glb');
            return encoded&&encoded.length<=Math.ceil(wordModelLimit/3)*4&&/^[A-Za-z0-9+/=]+$/.test(encoded)?encoded:'';
          }},
          modelView:{default:null,rendered:false,parseHTML:element=>normalizeModelView(data(element,'data-model-view'))},
          modelBounds:{default:null,rendered:false,parseHTML:element=>normalizeModelBounds(data(element,'data-model-bounds'))},
          modelAppearance:{default:null,rendered:false,parseHTML:element=>normalizeModelAppearance(data(element,'data-model-appearance'))},
        }:{}),
        alt:{default:'',rendered:false,parseHTML:element=>element.getAttribute('aria-label')||''},
        groupPosition:{default:null,rendered:false,parseHTML:element=>data(element,'data-group-position')},
        nativeDrawing:{default:null,rendered:false,parseHTML:element=>data(element,'data-native-drawing')},
        artwork:{default:null,rendered:false,parseHTML:element=>data(element,'data-native-artwork')},
        preview:{default:'',rendered:false,parseHTML:element=>element.getAttribute('data-native-preview')||''},
        programId:{default:'',rendered:false,parseHTML:element=>element.getAttribute('data-object-prog-id')||''},
        linked:{default:false,rendered:false,parseHTML:element=>element.hasAttribute('data-native-linked')},
        ...(name==='wordOle'?{oleZone:{default:null,rendered:false,parseHTML:element=>{
          const value=Number(element.getAttribute('data-ole-zone'));
          return element.hasAttribute('data-ole-zone')&&Number.isInteger(value)&&value>=0&&value<=4?value:null;
        }}}:{}),
      };
    },
    parseHTML:()=>[{tag:`span[data-word-object="${name}"]`}],
    renderHTML({node}) {
      const a=node.attrs;
      const spec=renderObject(name,a,render(a));
      Object.assign(spec[1],{
        'aria-label':a.alt||a.objectName||label,'data-object-width':a.width,'data-object-height':a.height,
        'data-native-drawing':JSON.stringify(a.nativeDrawing),'data-native-artwork':JSON.stringify(a.artwork),
        ...(a.groupPosition?{'data-group-position':JSON.stringify(a.groupPosition)}:{}),
        ...(a.preview&&image(a.preview)?{'data-native-preview':a.preview}:{}),
        ...(a.programId?{'data-object-prog-id':a.programId}:{}),
        ...(a.linked?{'data-native-linked':''}:{}),
        ...(Number.isInteger(a.oleZone)?{'data-ole-zone':a.oleZone}:{}),
      });
      if(name==='wordSmartArt'&&a.smartDesign) {
        spec[1]['data-smart-design']=JSON.stringify(a.smartDesign);
        spec[3].push(['button',{type:'button',class:'word-smartart-toggle','data-action':'smartArtPane',
          'aria-label':'SmartArt 文本窗格','aria-expanded':'false'},'‹']);
      }
      /// 将图表缓存模型保存在对象包装元素上，供编辑器重建节点。
      if(name==='wordChart'&&a.chartPreview) spec[1]['data-chart-preview']=JSON.stringify(a.chartPreview);
      if(name==='wordChart'&&a.chartModel) spec[1]['data-chart-model']=JSON.stringify(a.chartModel);
      /// 将可编辑笔迹随正文标记保存在剪贴板上。
      if(name==='wordInk') spec[1]['data-word-ink']=JSON.stringify(normalizeWordInk(a.ink));
      if (name==='wordModel3D') {
        /// 当前姿态通过独立属性携带，融合到公共对象布局时保持物理尺寸。
        spec[1]['data-model-glb']=a.model;
        spec[1]['data-model-view']=JSON.stringify(normalizeModelView(a.modelView));
        spec[1]['data-model-bounds']=JSON.stringify(a.modelBounds);
        if (a.modelAppearance) spec[1]['data-model-appearance']=JSON.stringify(normalizeModelAppearance(a.modelAppearance));
      }
      return spec;
    },
  });
}

export const WordSmartArt = nativeObject('wordSmartArt','SmartArt',smartArt);
export const WordOle = nativeObject('wordOle','嵌入对象',olePreview);
/** @brief 原生图表节点保留 Word 绘图部件并显示数据预览。 */
export const WordChart = nativeObject('wordChart','图表',chartPreview);
/** @brief 支持从文档中再次加载真实模型、旋转和重新生成预览。 */
export const WordModel3D = nativeObject('wordModel3D','3D 模型',modelPreview);
/** @brief 墨迹使用公共的文档对象模型，保留真实笔迹和浮动锚点。 */
export const WordInk = nativeObject('wordInk','墨迹',attrs=>wordInkDrawing(attrs.ink));
