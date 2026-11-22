/**
 * @file word-ink.js
 * @brief 将可编辑笔迹在文档模型、SVG 和 Word InkML 部件之间转换。
 */
import { clamp, colorIsValid } from './model.js';
import { all, attr, child, elements } from './word-xml.js';
import { objectSize, wrapDrawing } from './word-objects.js';

const inkNS='http://www.w3.org/2003/InkML';
const wordInkNS='http://schemas.microsoft.com/office/word/2010/wordprocessingInk';
const wordExtension='http://schemas.microsoft.com/office/word/2010/wordml';
const svgNS='http://www.w3.org/2000/svg';
const maxPoints=8192;
const maxCoordinate=40000;
/** @brief 原生 Word 以每厘米一千单位保存笔迹坐标。 */
const inkUnitsPerPixel=1000*2.54/96;

/**
 * @brief 校对墨迹尺寸、压力与渲染属性。
 * @param {object} value 墨迹属性。
 * @returns {object|null} 可放进文档的墨迹。
 */
export function normalizeWordInk(value) {
  if (!Array.isArray(value?.points) || !value.points.length || value.points.length>maxPoints) return null;
  /// 限制来自文件或剪贴板的几何点，并保留实际数位板压力。
  const points=value.points.filter(point=>Array.isArray(point)&&Number.isFinite(point[0])&&Number.isFinite(point[1])&&
    Math.abs(point[0])<=maxCoordinate&&Math.abs(point[1])<=maxCoordinate);
  if(!points.length) return null;
  return {
    points:points.map(([x,y,pressure])=>[Math.round(x*100)/100,Math.round(y*100)/100,clamp(Number(pressure)||.5,.05,1)]),
    color:colorIsValid(value.color)?value.color.toLowerCase():'#000000',
    width:clamp(Number(value.width)||1.32,.25,64),
    opacity:Number.isFinite(value.opacity)?clamp(value.opacity,.05,1):1,
    surfaceWidth:clamp(Number(value.surfaceWidth)||20,1,maxCoordinate),
    surfaceHeight:clamp(Number(value.surfaceHeight)||20,1,maxCoordinate),
  };
}

/**
 * @brief 为屏幕、剪贴板和打印生成同一矢量笔迹。
 * @param {object} value 已保存笔迹数据。
 * @returns {Array} 可以直接交给 DOMSerializer 的 SVG 描述。
 */
export function wordInkDrawing(value) {
  const ink=normalizeWordInk(value);
  if(!ink) return ['span',{},''];
  /// 点状笔迹也保存为有实际宽度的痕迹，细长笔迹适应绘图框伸缩。
  const style={stroke:ink.color,'stroke-width':String(ink.width),'stroke-linecap':'round','stroke-linejoin':'round',
    'stroke-opacity':String(ink.opacity),fill:'none'};
  const points=ink.points.map(([x,y])=>x+','+y);
  if(points.length===1) points.push((ink.points[0][0]+.01)+','+ink.points[0][1]);
  return [svgNS+' svg',{class:'word-ink-stroke',viewBox:'0 0 '+ink.surfaceWidth+' '+ink.surfaceHeight,
    width:'100%',height:'100%',preserveAspectRatio:'none','aria-hidden':'true'},['polyline',{...style,points:points.join(' ')}]];
}

/**
 * @brief 解码 InkML 的绝对值、一阶差分与二阶差分。
 * @param {string} source 轨迹的原始内容。
 * @returns {number[][]} 按坐标通道排列的样本。
 */
function readInkTrace(source) {
  const deltas=[0,0,0],last=[0,0,0],mode=['!','!','!'];
  /// Word 的差分方式按通道继承，遇到显式绝对值时开始新的速度计算。
  return source.trim().split(',').slice(0,maxPoints).map((sample,index)=>{
    const values=Array.from(sample.matchAll(/([!'"?]?)([-+]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?)/ig));
    return values.slice(0,3).map((value,axis)=>{
      const kind=value[1]||mode[axis];
      const amount=Number(value[2]);
      const previous=last[axis];
      if(kind==='"'&&index>1) deltas[axis]+=amount;
      else if(kind==="'"&&index>0) deltas[axis]=amount;
      else deltas[axis]=amount-previous;
      const current=kind==='!'||index===0?amount:previous+deltas[axis];
      mode[axis]=kind;
      last[axis]=current;
      return current;
    });
  });
}

/**
 * @brief 从原生绘图关联的墨迹部件恢复可编辑笔迹。
 * @param {Element} contentPart 原生内容部件引用。
 * @param {object} frame 图形的 Word 版式数据。
 * @param {object} options 当前作用域的 OPC 读取器。
 * @returns {object|null} 可编辑的墨迹对象。
 */
export function readWordInk(contentPart,frame,options) {
  if(contentPart.namespaceURI!==wordExtension) return null;
  const relationship=options.scope.rels.get(attr(contentPart,'id'));
  if(!relationship||relationship.external||!relationship.type?.endsWith('/customXml')) return null;
  const filename=options.normalizeTarget(relationship.target,options.scope.part);
  if(options.contentType(filename)!=='application/inkml+xml') return null;
  const root=options.read(filename);
  if(root?.namespaceURI!==inkNS) return null;
  const trace=all(root,'trace')[0];
  if(!trace || trace.textContent.length>800000) return null;
  /// 单笔的笔刷和采样通道从文档原始 InkML 取得。
  const brushId=(trace.getAttribute('brushRef')||'').slice(1);
  const brush=all(root,'brush').find(item=>attr(item,'id')===brushId) || all(root,'brush')[0];
  const values=Object.fromEntries(elements(brush).filter(item=>item.localName==='brushProperty')
    .map(item=>[attr(item,'name'),attr(item,'value')]));
  const metric=axis=>Number(all(root,'channelProperty').find(item=>attr(item,'channel')===axis&&attr(item,'name')==='resolution')?.getAttribute('value'))||1000;
  const pressureMax=Number(all(root,'channel').find(item=>attr(item,'name')==='F')?.getAttribute('max'))||32767;
  const xRatio=96/(2.54*metric('X')),yRatio=96/(2.54*metric('Y'));
  const points=readInkTrace(trace.textContent).filter(point=>point.length>=2);
  if(!points.length || all(root,'trace').length!==1) return null;
  const minX=Math.min(...points.map(point=>point[0]));
  const minY=Math.min(...points.map(point=>point[1]));
  const alpha=Number(values.transparency)||0;
  const ink=normalizeWordInk({points:points.map(([x,y,p])=>[(x-minX)*xRatio,(y-minY)*yRatio,p/pressureMax]),
    color:values.color,width:Number(values.width)*96/2.54,opacity:1-alpha/255,
    surfaceWidth:frame.width,surfaceHeight:frame.height});
  /// 多轨迹内容由原有后备图形继续呈现，单轨迹保持独立编辑能力。
  return ink ? {type:'wordInk',attrs:{...frame,ink}} : null;
}

/**
 * @brief 在 DOCX 中写入原生 InkML 及其绘图锚点。
 * @param {object} attrs 墨迹和版式属性。
 * @param {number} id 当前绘图编号。
 * @param {object} writer OPC 关系与部件写入器。
 * @returns {string} Word 识别的文档绘图元素。
 */
export function writeWordInk(attrs,id,writer) {
  const ink=normalizeWordInk(attrs.ink);
  if(!ink) return '';
  const basename='ink/ink'+id+'.xml';
  const relation=writer.addRel('customXml',basename);
  /// 笔尖尺寸使用厘米，点列使用原生坐标空间和 15 位压力量级。
  const width=(ink.width*2.54/96).toFixed(6);
  const trace=ink.points.map(([x,y,pressure])=>Math.round(x*inkUnitsPerPixel)+' '+Math.round(y*inkUnitsPerPixel)+' '+Math.round(pressure*32767)).join(',');
  const brush='<inkml:brush xml:id="br0"><inkml:brushProperty name="width" value="'+width+'" units="cm"/>'+
    '<inkml:brushProperty name="height" value="'+width+'" units="cm"/><inkml:brushProperty name="color" value="'+ink.color+'"/>'+
    '<inkml:brushProperty name="transparency" value="'+Math.round((1-ink.opacity)*255)+'"/></inkml:brush>';
  const channels=['X','Y'].map(axis=>'<inkml:channel name="'+axis+'" type="integer" min="-2147483647" max="2147483647" units="cm"/>').join('')+
    '<inkml:channel name="F" type="integer" max="32767" units="dev"/>';
  const resolutions=['X','Y'].map(axis=>'<inkml:channelProperty channel="'+axis+'" name="resolution" value="1000" units="1/cm"/>').join('');
  const context='<inkml:context xml:id="ctx0"><inkml:inkSource xml:id="inkSrc0"><inkml:traceFormat>'+channels+
    '</inkml:traceFormat><inkml:channelProperties>'+resolutions+'</inkml:channelProperties></inkml:inkSource></inkml:context>';
  writer.xml('word/'+basename,'<inkml:ink xmlns:inkml="'+inkNS+'"><inkml:definitions>'+context+brush+
    '</inkml:definitions><inkml:trace contextRef="#ctx0" brushRef="#br0">'+trace+'</inkml:trace></inkml:ink>','application/inkml+xml');
  /// 使用与本机 Word 一致的 contentPart URI 和几何变换。
  const size=objectSize(attrs);
  const content='<w14:contentPart xmlns:w14="'+wordExtension+'" bwMode="auto" r:id="'+relation+'">'+
    '<w14:nvContentPartPr><w14:cNvContentPartPr/></w14:nvContentPartPr><w14:xfrm><a:off x="0" y="0"/><a:ext cx="'+size.width+'" cy="'+size.height+'"/></w14:xfrm></w14:contentPart>';
  const graphic='<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="'+wordInkNS+'">'+content+'</a:graphicData></a:graphic>';
  return wrapDrawing(attrs,id,size,graphic);
}
