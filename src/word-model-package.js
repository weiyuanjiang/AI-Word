/** @file word-model-package.js
 *  @brief 读取和保存 Microsoft Word 原生的 DrawingML 三维模型与备用预览。
 */
/** @brief 三维预览的生成器信息随应用版本更新。 */
import { productName, version } from '../package.json';
import {R,attr,child,children,esc,float} from './word-xml.js';
import {objectSize,objectTransform,wrapDrawing} from './word-objects.js';
import {normalizeModelAppearance,normalizeModelBounds,normalizeModelView,wordModelLimit} from './word-model-3d.js';

/** @brief 三维绘图、关系和 GLB 部件的 Office 命名。 */
const modelNamespace='http://schemas.microsoft.com/office/drawing/2017/model3d';
const modelRelationship='http://schemas.microsoft.com/office/2017/06/relationships/model3d';
const drawingNamespace='http://schemas.openxmlformats.org/drawingml/2006/main';
const pictureNamespace='http://schemas.openxmlformats.org/drawingml/2006/picture';
const compatibilityNamespace='http://schemas.openxmlformats.org/markup-compatibility/2006';
const glbType='model/gltf.binary';
const modelSettingsNamespace='urn:word-electron:drawing:3d';
const modelSettingsExt='{A7B7229A-33E4-427C-AF2C-E3551A527858}';
const units=36000000;
const emu=value=>Math.round(value*units);
const rasterTypes={png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',gif:'image/gif',bmp:'image/bmp',webp:'image/webp'};

/**
 * @brief 查找当前文档中的内部模型部件或图像部件。
 * @param {Element} element 包含关系标识的原生节点。
 * @param {string} relationType 所需的关系类型。
 * @param {object} options 文档包以及当前关系范围。
 * @returns {object|null} 部件路径和字节。
 */
function embeddedModelPart(element,relationType,options) {
  /// 只读取文档包本身的关系，外部链接保持未加载状态。
  const relation=options.scope.rels.get(element?.getAttributeNS(R,'embed')||attr(element,'embed'));
  if (!relation||relation.external||relation.type!==relationType) return null;
  const path=options.normalizeTarget(relation.target,options.scope.part);
  return options.parts[path]?{path,bytes:options.parts[path]}:null;
}

/**
 * @brief 从 DrawingML 图形属性读取模型画框和渲染效果。
 * @param {Element} shape Word 模型节点。
 * @returns {object} 模型的可编辑格式。
 */
function modelAppearance(shape) {
  /// 使用和图片外框一致的颜色与 EMU、角度换算。
  const properties=child(shape,'spPr'),line=child(properties,'ln'),effects=child(properties,'effectLst');
  const shadow=child(effects,'outerShdw'),glow=child(effects,'glow'),solid=element=>child(child(element,'solidFill'),'srgbClr');
  /// 映像的可见长度与三维形状的深度使用独立原生元素。
  const reflection=child(effects,'reflection'),shape3d=child(properties,'sp3d');
  const pixel=(element,key)=>float(attr(element,key))==null?null:Number(attr(element,key))/9525;
  const percent=(element,key)=>float(attr(element,key))==null?null:Number(attr(element,key))/1000;
  const color=element=>attr(element)?`#${attr(element)}`:null;
  const direct=element=>child(element,'srgbClr');
  const ratio=float(attr(child(direct(shadow),'alpha')));
  return normalizeModelAppearance({fill:color(solid(properties)),line:color(solid(line)),weight:float(attr(line,'w'))==null?null:Number(attr(line,'w'))/9525,
    shadow:color(direct(shadow)),transparency:ratio==null?null:100-ratio/1000,blur:Number(attr(shadow,'blurRad'))/9525,
    angle:Number(attr(shadow,'dir'))/60000,distance:Number(attr(shadow,'dist'))/9525,glow:color(direct(glow)),
    glowRadius:Number(attr(glow,'rad'))/9525,soft:Number(attr(child(effects,'softEdge'),'rad'))/9525,
    reflection:Number(Boolean(reflection)),reflectionAlpha:percent(reflection,'stA'),
    reflectionSize:percent(reflection,'endPos'),reflectionBlur:pixel(reflection,'blurRad'),reflectionDistance:pixel(reflection,'dist'),
    bevel:pixel(child(shape3d,'bevelT'),'w'),depth:pixel(shape3d,'extrusionH'),contour:pixel(shape3d,'contourW'),
    depthColor:color(direct(child(shape3d,'extrusionClr'))),contourColor:color(direct(child(shape3d,'contourClr')))});
}

/**
 * @brief 从原生 Word DrawingML 中恢复真实模型、视角及备用图。
 * @param {Element} shape 三维对象的模型节点。
 * @param {object} frame 画框、排列和文字环绕。
 * @param {object} options 文件包读取接口。
 * @returns {object|null} 可在编辑器中旋转的三维节点。
 */
export function readWordModel3D(shape,frame,options) {
  /// 先验证三维部件，再读取旋转、缩放和兼容图像，交由渲染器延迟解码。
  if (shape.namespaceURI!==modelNamespace) return null;
  const model=embeddedModelPart(shape,modelRelationship,options);
  if (!model||model.bytes.length<20||model.bytes.length>wordModelLimit) return null;
  const header=new DataView(model.bytes.buffer,model.bytes.byteOffset,model.bytes.byteLength);
  if (header.getUint32(0,true)!==0x46546c67||header.getUint32(4,true)!==2) return null;
  const poster=embeddedModelPart(child(child(shape,'raster'),'blip'),R+'/image',options);
  const mime=rasterTypes[poster?.path.split('.').at(-1)?.toLowerCase()];
  const transform=child(shape,'trans'),rot=child(transform,'rot'),scale=child(child(transform,'scale'),'sx');
  const unit=child(transform,'meterPerModelUnit'),pre=child(transform,'preTrans'),post=child(transform,'postTrans');
  const camera=child(shape,'camera'),position=child(camera,'pos'),target=child(camera,'lookAt');
  const custom=children(child(shape,'extLst'),'ext').find(extension=>attr(extension,'uri')===modelSettingsExt);
  const settings=child(custom,'view');
  const extent=Math.max(.000001,Number(attr(unit,'d'))/Number(attr(unit,'n'))||1);
  const modelBounds=normalizeModelBounds({extent,center:['dx','dy','dz'].map(axis=>-(float(attr(pre,axis))||0)/units*extent)});
  const modelView=normalizeModelView({x:Number(attr(rot,'ax'))/60000,y:Number(attr(rot,'ay'))/60000,
    z:Number(attr(rot,'az'))/60000,zoom:Number(attr(scale,'n'))/Number(attr(scale,'d'))*100,
    panX:(float(attr(post,'dx'))||0)*100/units,panY:-(float(attr(post,'dy'))||0)*100/units,
    fit:settings?.namespaceURI!==modelSettingsNamespace||attr(settings,'fit')!=='0',
    cameraX:Number(attr(position,'x'))/units,cameraY:Number(attr(position,'y'))/units,
    cameraZ:attr(position,'z')==null?null:Number(attr(position,'z'))/units,
    targetX:Number(attr(target,'x'))/units,targetY:Number(attr(target,'y'))/units,targetZ:Number(attr(target,'z'))/units,
    fov:Number(attr(child(camera,'perspective'),'fov'))/60000});
  return {type:'wordModel3D',attrs:{...frame,model:options.base64(model.bytes),modelBounds,modelView,modelAppearance:modelAppearance(shape),
    preview:mime?'data:'+mime+';base64,'+options.base64(poster.bytes):''}};
}

/**
 * @brief 输出模型实际画框的填充、线条和图形效果。
 * @param {object} attrs 编辑器中的绘图属性。
 * @returns {string} 原生三维部件使用的 DrawingML 设置。
 */
function writeModelAppearance(attrs) {
  /// 保持没有设置的样式由模型自身渲染，已选样式写入标准形状属性。
  const a=normalizeModelAppearance(attrs.modelAppearance),color=value=>value.slice(1).toUpperCase();
  const size=value=>Math.round(value*9525);
  const fill=value=>`<a:solidFill><a:srgbClr val="${color(value)}"/></a:solidFill>`;
  const shadow=a.shadow?`<a:outerShdw blurRad="${size(a.blur)}" dist="${size(a.distance)}" dir="${Math.round(a.angle*60000)}" algn="ctr" rotWithShape="0"><a:srgbClr val="${color(a.shadow)}"><a:alpha val="${Math.round((100-a.transparency)*1000)}"/></a:srgbClr></a:outerShdw>`:'';
  const glow=a.glow?`<a:glow rad="${size(a.glowRadius)}"><a:srgbClr val="${color(a.glow)}"/></a:glow>`:'';
  const soft=a.soft?`<a:softEdge rad="${size(a.soft)}"/>`:'';
  /// 按 DrawingML 的效果顺序写出镜像、轮廓、倒角和深度。
  const reflection=a.reflection?'<a:reflection blurRad="'+size(a.reflectionBlur)+'" stA="'+Math.round(a.reflectionAlpha*1000)+
    '" endA="0" endPos="'+Math.round(a.reflectionSize*1000)+'" dist="'+size(a.reflectionDistance)+
    '" dir="5400000" fadeDir="5400000" sx="100000" sy="-100000" algn="bl" rotWithShape="0"/>':'';
  const bevel=a.bevel?'<a:bevelT w="'+size(a.bevel)+'" h="'+size(a.bevel)+'" prst="circle"/>':'';
  const depthColor=a.depthColor?'<a:extrusionClr><a:srgbClr val="'+color(a.depthColor)+'"/></a:extrusionClr>':'';
  const contourColor=a.contourColor?'<a:contourClr><a:srgbClr val="'+color(a.contourColor)+'"/></a:contourClr>':'';
  const shape3d=a.bevel||a.depth||a.contour?'<a:sp3d extrusionH="'+size(a.depth)+'" contourW="'+size(a.contour)+'">'+bevel+depthColor+contourColor+'</a:sp3d>':'';
  return (a.fill?fill(a.fill):'')+(a.line?`<a:ln w="${size(a.weight)}">${fill(a.line)}</a:ln>`:'')+
    (shadow||glow||soft||reflection?'<a:effectLst>'+glow+shadow+reflection+soft+'</a:effectLst>':'')+shape3d;
}

/**
 * @brief 将三维视角的欧拉角、缩放和平移转换为 Office 场景属性。
 * @param {object} attrs 三维模型状态和几何边界。
 * @returns {string} 原生摄像机和模型变换。
 */
function modelTransform(attrs) {
  /// 以包围盒中心为坐标原点，保持从应用及本机 Word 旋转的对象一致。
  const view=normalizeModelView(attrs.modelView),bounds=normalizeModelBounds(attrs.modelBounds);
  const [x,y,z]=bounds.center.map(value=>emu(-value/bounds.extent));
  const angle=axis=>Math.round(view[axis]*60000);
  const scale=Math.round(view.zoom*10000);
  const ratio=1/bounds.extent;
  const denominator=Math.max(1,Math.min(1000000000,Math.round(1000000/Math.min(1,ratio))));
  const numerator=Math.max(1,Math.min(2000000000,Math.round(ratio*denominator)));
  const cameraDistance=view.cameraZ??Math.max(1.47,1.65/Math.min((attrs.width||250)/(attrs.height||250),1));
  return `<am3d:camera><am3d:pos x="${emu(view.cameraX)}" y="${emu(view.cameraY)}" z="${emu(cameraDistance)}"/>
    <am3d:up dx="0" dy="${units}" dz="0"/><am3d:lookAt x="${emu(view.targetX)}" y="${emu(view.targetY)}" z="${emu(view.targetZ)}"/><am3d:perspective fov="${Math.round(view.fov*60000)}"/></am3d:camera>
    <am3d:trans><am3d:meterPerModelUnit n="${numerator}" d="${denominator}"/><am3d:preTrans dx="${x}" dy="${y}" dz="${z}"/>
    <am3d:scale><am3d:sx n="${scale}" d="1000000"/><am3d:sy n="${scale}" d="1000000"/><am3d:sz n="${scale}" d="1000000"/></am3d:scale>
    <am3d:rot ax="${angle('x')}" ay="${angle('y')}" az="${angle('z')}"/>
    <am3d:postTrans dx="${emu(view.panX/100)}" dy="${emu(-view.panY/100)}" dz="0"/></am3d:trans>`;
}

/**
 * @brief 保存可由桌面 Word 打开和旋转的三维模型绘图。
 * @param {object} attrs 模型、视图和布局。
 * @param {number} id 文档中唯一的绘图序号。
 * @param {object} writer 包写入器。
 * @returns {string} 模型图片及原生三维绘图的标记。
 */
export function writeWordModel3D(attrs,id,writer) {
  /// 先写入完整 GLB 关系，并从同一个视角生成标准兼容分支。
  if (typeof attrs.model!=='string'||!attrs.model||attrs.model.length>Math.ceil(wordModelLimit/3)*4) return '';
  let geometry;
  try { geometry=Uint8Array.fromBase64(attrs.model); } catch { return ''; }
  const modelPath='media/model3d'+id+'.glb';
  writer.parts['word/'+modelPath]=geometry;
  writer.types.push('<Override PartName="/word/'+modelPath+'" ContentType="'+glbType+'"/>');
  const modelId=writer.addRel(modelRelationship,modelPath);
  const size=objectSize(attrs);
  const shape=objectTransform(attrs,size)+'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'+writeModelAppearance(attrs);
  const image=/^data:image\/(png|jpeg|gif|bmp|webp);base64,([A-Za-z0-9+/=]+)$/.exec(attrs.preview||'');
  let imageId='',fallback='';
  if (image) {
    const name='media/model3d'+id+'-preview.'+image[1];
    writer.parts['word/'+name]=Uint8Array.fromBase64(image[2]);
    writer.types.push('<Override PartName="/word/'+name+'" ContentType="'+rasterTypes[image[1]]+'"/>');
    imageId=writer.addRel('image',name);
    const picture=`<a:graphic xmlns:a="${drawingNamespace}"><a:graphicData uri="${pictureNamespace}">
      <pic:pic xmlns:pic="${pictureNamespace}"><pic:nvPicPr><pic:cNvPr id="${id}" name="${esc(attrs.objectName||'3D 模型')}"/><pic:cNvPicPr/></pic:nvPicPr>
      <pic:blipFill><a:blip r:embed="${imageId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
      <pic:spPr>${shape}</pic:spPr></pic:pic></a:graphicData></a:graphic>`;
    fallback=wrapDrawing(attrs,id,size,picture);
  }
  const lights='<am3d:ambientLight><am3d:clr><a:scrgbClr r="55000" g="55000" b="55000"/></am3d:clr><am3d:illuminance n="550000" d="1000000"/></am3d:ambientLight>'+
    '<am3d:ptLight rad="0"><am3d:clr><a:scrgbClr r="100000" g="84000" b="68000"/></am3d:clr><am3d:intensity n="11000000" d="1000000"/><am3d:pos x="-24000000" y="68000000" z="49000000"/></am3d:ptLight>'+
    '<am3d:ptLight rad="0"><am3d:clr><a:scrgbClr r="68000" g="81000" b="100000"/></am3d:clr><am3d:intensity n="6200000" d="1000000"/><am3d:pos x="37000000" y="24000000" z="47000000"/></am3d:ptLight>';
  /// 为备用预览记录生成器名称和主、次版本，保留三维绘图属性的格式。
  const raster=imageId?`<am3d:raster rName="${esc(productName)}" rVer="${esc(version.split('.').slice(0,2).join('.'))}"><am3d:blip r:embed="${imageId}"/></am3d:raster>`:'';
  /// 单独保留自动调整开关，其他摄影机属性都位于标准 DrawingML 元素中。
  const viewSettings=attrs.modelView?.fit===false?`<am3d:extLst><a:ext uri="${modelSettingsExt}"><we:view xmlns:we="${modelSettingsNamespace}" fit="0"/></a:ext></am3d:extLst>`:'';
  const graphic=`<a:graphic xmlns:a="${drawingNamespace}"><a:graphicData uri="${modelNamespace}">
    <am3d:model3d r:embed="${modelId}"><am3d:spPr>${shape}</am3d:spPr>
    ${modelTransform(attrs)}${raster}<am3d:objViewport viewportSz="3199478"/>${lights}${viewSettings}</am3d:model3d></a:graphicData></a:graphic>`;
  return `<mc:AlternateContent xmlns:mc="${compatibilityNamespace}" xmlns:am3d="${modelNamespace}">
    <mc:Choice Requires="am3d">${wrapDrawing(attrs,id,size,graphic)}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
}
