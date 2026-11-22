import { strFromU8, strToU8 } from 'fflate';
import { colorIsValid } from './model.js';
import { metafileIcon } from './office-metafile.js';
import { worksheetPreview } from './ole-sheet-preview.js';
import { readSmartArtDesign, smartArtPresentationMap } from './smart-art-model.js';
import { R, all, attr, child, elements, esc, float } from './word-xml.js';
import { objectSize, objectTransform, vmlObjectFrame, vmlStyle, wrapDrawing } from './word-objects.js';
import { chartPreviewImage, readChartPreview } from './chart-preview.js';
import { authoredChartPackage, readAuthoredChart } from './chart-package.js';
import { chartExChoiceNamespace, chartExNamespace, chartExPartType, chartMapChoiceNamespace, readChartExPreview } from './chart-ex.js';

const diagram = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const office = 'urn:schemas-microsoft-com:office:office';
const wordVml = 'urn:schemas-microsoft-com:office:word';
/// 保留图表本体、样式、颜色和嵌入工作簿的关系，供文档再次保存时恢复。
const relTypes = new Set(['image','oleObject','package','diagramData','diagramLayout','diagramQuickStyle','diagramColors','diagramDrawing',
  'chart','chartEx','chartStyle','chartColorStyle','chartUserShapes','themeOverride']);
const rasterTypes = new Set(['image/png','image/jpeg','image/gif','image/bmp','image/webp']);
const themeType = 'application/vnd.openxmlformats-officedocument.theme+xml';
const safeType = /^[a-z\d.+-]+\/[a-z\d.+_-]+$/i;
/** @brief 校验图表附属部件所使用的关系类型 URI。 */
const validRelationshipType = value => typeof value === 'string' && value.length <= 2048 && /^https?:\/\/[^\s<>"']+$/i.test(value);
const relName = type => type?.split('/').at(-1);
const serialize = node => new XMLSerializer().serializeToString(node);
const imageSource = part => part && rasterTypes.has(part.type) ? `data:${part.type};base64,${part.data}` : '';
const pixels = value => (float(value) ?? 0)/9525;

function parseXml(value) {
  if (typeof value!=='string'||/<!DOCTYPE|<!ENTITY/i.test(value)) return null;
  const root=new DOMParser().parseFromString(value,'application/xml').documentElement;
  return root?.localName==='parsererror'?null:root;
}

function bytes(base64) {
  return Uint8Array.from(atob(base64),character=>character.charCodeAt(0));
}

export function packageContentTypes(root) {
  const defaults=new Map(), overrides=new Map();
  for (const item of elements(root)) {
    const type=attr(item,'ContentType');
    if (!safeType.test(type||'')) continue;
    if (item.localName==='Override') overrides.set(attr(item,'PartName')?.replace(/^\//,''),type);
    if (item.localName==='Default') defaults.set(attr(item,'Extension')?.toLowerCase(),type);
  }
  return path=>overrides.get(path)||defaults.get(path.split('.').at(-1)?.toLowerCase())||'application/octet-stream';
}

function relationshipAttributes(node) {
  return [node,...Array.from(node.getElementsByTagName('*'))].flatMap(element=>Array.from(element.attributes)
    .filter(item=>item.namespaceURI===R||(item.namespaceURI===office&&item.localName==='relid')));
}

function nativePackage(root,options,{ preserveRelationships = false } = {}) {
  const {parts,read,contentType,base64,normalizeTarget,readRelationships,relationshipPart,scope,warnings}=options;
  const assets=[], sourceParts=[];
  const assigned=new Map(), references=new Map();
  function reference(id,rel,owner) {
    /// 图表允许保留有效的附属关系，以免丢弃其他版本的图表资源。
    if (!rel?.target || !(relTypes.has(relName(rel.type)) || (preserveRelationships && validRelationshipType(rel.type)))) return null;
    if (rel.external) return {id,type:rel.type,target:rel.target,external:true};
    const source=normalizeTarget(rel.target,owner);
    if (!parts[source]) { warnings.add('部分嵌入部件无法读取'); return null; }
    let index=assigned.get(source);
    if (index==null) {
      index=assets.length;
      assigned.set(source,index);
      sourceParts.push(source);
      const ext=source.split('.').at(-1)?.toLowerCase();
      const item={type:contentType(source),extension:/^[a-z\d]{1,12}$/.test(ext)?ext:'bin',data:base64(parts[source]),relations:[]};
      assets.push(item);
      for (const [key,dependency] of readRelationships(read(relationshipPart(source)))) {
        const next=reference(key,dependency,source);
        if (next) item.relations.push(next);
      }
    }
    return {id,type:rel.type,asset:index};
  }
  function documentReference(id) {
    if (references.has(id)) return;
    const ref=reference(id,scope.rels.get(id),scope.part);
    if (ref) references.set(id,ref);
  }
  for (const item of relationshipAttributes(root)) documentReference(item.value);
  for (const ref of [...references.values()]) {
    if (relName(ref.type)!=='diagramData'||ref.asset==null) continue;
    // Word stores this cache relationship beside the diagram, or on the document part.
    const model=read(sourceParts[ref.asset]);
    const drawingId=attr(all(model,'dataModelExt')[0],'relId');
    if (drawingId && !assets[ref.asset].relations.some(item=>item.id===drawingId)) {
      documentReference(drawingId);
      if (references.has(drawingId)) assets[ref.asset].documentDrawingId=drawingId;
    }
  }
  return {record:{markup:serialize(root),assets,references:[...references.values()],...(preserveRelationships?{preserveRelationships:true}:{})}, sourceParts};
}

function drawingColor(node,theme) {
  const value=attr(child(node,'srgbClr'))||attr(child(node,'sysClr'),'lastClr');
  const themed=theme[attr(child(node,'schemeClr'))];
  return /^[a-f0-9]{6}$/i.test(value||'') ? `#${value}` : colorIsValid(themed) ? themed : null;
}

function diagramArtwork(root,theme,presentation=new Map()) {
  return elements(child(root,'spTree')).filter(node=>['sp','cxnSp'].includes(node.localName)).slice(0,400).map(shape=>{
    const properties=child(shape,'spPr');
    const transform=child(properties,'xfrm');
    const offset=child(transform,'off'), extent=child(transform,'ext');
    const text=child(shape,'txBody');
    const stroke=child(properties,'ln');
    const font=child(child(shape,'style'),'fontRef');
    return {
      left:pixels(attr(offset,'x')),top:pixels(attr(offset,'y')),
      width:pixels(attr(extent,'cx')),height:pixels(attr(extent,'cy')),
      rotation:(float(attr(transform,'rot'))||0)/60000,
      kind:attr(child(properties,'prstGeom'),'prst')||'rect',
      fill:drawingColor(child(properties,'solidFill'),theme),
      stroke:drawingColor(child(stroke,'solidFill'),theme),strokeWidth:pixels(attr(stroke,'w')),
      color:drawingColor(font,theme),
      fontSize:(float(attr(all(text,'rPr')[0],'sz'))||1600)*.01333333333,
      text:elements(text).filter(item=>item.localName==='p').map(line=>all(line,'t').map(t=>t.textContent).join('')).join('\n'),
      nodeId:presentation.get(attr(shape,'modelId'))||null,
    };
  }).filter(shape=>shape.width>0||shape.height>0);
}

export function readSmartArt(graphic,attrs,options) {
  const data=child(graphic,'graphicData');
  if (!child(data,'relIds')||attr(data,'uri')!==diagram) return null;
  const {record,sourceParts}=nativePackage(graphic,options);
  const cache=record.references.find(ref=>relName(ref.type)==='diagramDrawing')
    || record.assets.flatMap(asset=>asset.relations).find(ref=>relName(ref.type)==='diagramDrawing');
  if (!record.references.some(ref=>relName(ref.type)==='diagramData')) return null;
  const model=record.references.find(ref=>relName(ref.type)==='diagramData');
  const modelXml=options.read(sourceParts[model.asset]);
  const smartDesign=readSmartArtDesign(modelXml);
  const artwork=cache?.asset!=null ? diagramArtwork(options.read(sourceParts[cache.asset]),options.theme,smartArtPresentationMap(modelXml)) : [];
  const labels=smartDesign?.nodes.map(item=>item.text).filter(Boolean)||[];
  const theme=options.themePart&&options.parts[options.themePart];
  return {type:'wordSmartArt',attrs:{...attrs,smartDesign,artwork:{width:attrs.width,height:attrs.height,shapes:artwork,labels},
    nativeDrawing:{...record,...(theme?{theme:options.base64(theme)}:{})},
  }};
}

/**
 * @brief 读取 Word 图表并保留其原始图表、样式和工作簿部件。
 * @param {Element} graphic DrawingML 图形节点。
 * @param {object} attrs 图表在页面上的尺寸和位置。
 * @param {object} options 当前文档的包读取上下文。
 * @returns {object|null} 编辑器图表节点，无法找到图表关系时返回空值。
 */
export function readNativeChart(graphic, attrs, options) {
  /// 检查图形内容并递归收集其图表关系和依赖部件。
  const data = child(graphic,'graphicData');
  const chart = elements(data).find(item => item.localName === 'chart' || item.localName === 'chartEx');
  if (!chart) return null;
  const { record, sourceParts } = nativePackage(graphic,options,{preserveRelationships:true});
  const reference = record.references.find(item => ['chart','chartEx'].includes(relName(item.type)));
  if (!reference) return null;
  /// 对常见图表生成缓存预览，原始部件不受预览过程影响。
  const root=reference.asset==null?null:options.read(sourceParts[reference.asset]);
  const workbook=record.assets[reference.asset]?.relations.find(item=>relName(item.type)==='package');
  const authored=readAuthoredChart(root,options.parts[sourceParts[workbook?.asset]]);
  const preview=authored || readChartExPreview(root) || readChartPreview(root);
  /// 原生着色地图的地区及值已经解析，可编辑时继续保留原部件，直到用户确认修改。
  const chartModel=authored || (preview?.type==='map'?preview:null);
  if (!preview) options.warnings.add('部分图表的预览需在 Word 中查看');
  const theme = options.themePart && options.parts[options.themePart];
  return { type:'wordChart', attrs:{ ...attrs, chartModel, chartPreview:preview,
    nativeDrawing:{ ...record, ...(theme ? { theme:options.base64(theme) } : {}) },
  } };
}

export function readOleObject(node,options) {
  const ole=all(node,'OLEObject')[0];
  if (!ole) return null;
  const {record,sourceParts}=nativePackage(node,options);
  if (!record.references.some(ref=>['oleObject','package'].includes(relName(ref.type)))) return null;
  const shapes=all(node,'shape');
  const shape=shapes.find(item=>attr(item,'id')===attr(ole,'ShapeID'))||shapes[0];
  const preview=record.references.find(ref=>relName(ref.type)==='image');
  const asset=record.assets[preview?.asset];
  const icon=attr(ole,'DrawAspect')==='Icon'&&asset?.extension==='emf' ? metafileIcon(options.parts[sourceParts[preview.asset]]) : '';
  const attrs={...vmlObjectFrame(shape),nativeDrawing:record,preview:imageSource(asset)||icon,
    programId:attr(ole,'ProgID')||'',linked:attr(ole,'Type')==='Link'};
  if (!attrs.preview&&attr(ole,'DrawAspect')!=='Icon') attrs.preview=worksheetPreview(attrs);
  return {type:'wordOle',attrs};
}

/**
 * @brief 计算高级图表部件与样式资源之间的相对目标。
 * @param {string} owner 关系所在的部件路径。
 * @param {string} destination 关系目标部件路径。
 * @returns {string} 符合 OPC 规则的相对目标。
 */
function relativePart(owner,destination) {
  /// 去掉共同的目录部分，再用上级路径连接不同的目录。
  const from=owner.split('/').slice(0,-1),to=destination.split('/');
  let common=0;
  while (common<from.length&&from[common]===to[common]) common++;
  return '../'.repeat(from.length-common)+to.slice(common).join('/');
}

function restorePackage(record,id,writer) {
  if (!record?.markup||!Array.isArray(record.assets)||!Array.isArray(record.references)) return null;
  const markup=parseXml(record.markup);
  if (!markup||!['graphic','object','pict'].includes(markup.localName)) return null;
  /// ChartEx 使用 Word 原生的标准子目录和相对关系，其他绘图保留原有分配路径。
  const advanced=record.references.some(ref=>relName(ref.type)==='chartEx');
  const names=record.assets.map((asset,index)=>{
    if (asset.type===chartExPartType) return `word/charts/chartEx${id}.xml`;
    if (advanced&&asset.type==='application/vnd.ms-office.chartstyle+xml') return `word/charts/chartEx${id}-style${index+1}.xml`;
    if (advanced&&asset.type==='application/vnd.ms-office.chartcolorstyle+xml') return `word/charts/chartEx${id}-colors${index+1}.xml`;
    if (advanced&&asset.extension==='xlsx') return `word/embeddings/chartEx${id}-data${index+1}.xlsx`;
    return `word/nativeObjects/object${id}/part${index+1}.${/^[a-z\d]{1,12}$/.test(asset.extension)?asset.extension:'bin'}`;
  });
  const target=(ref,owner='word/document.xml')=>ref.external?ref.target:
    !names[ref.asset]?'':advanced?relativePart(owner,names[ref.asset]):`/${names[ref.asset]}`;
  /// 原生图表保留有效的扩展关系，其他对象继续使用既有的关系白名单。
  const permitted=ref=>relTypes.has(relName(ref.type)) || (record.preserveRelationships && validRelationshipType(ref.type));
  const documentIds=new Map();
  for (const ref of record.references) {
    const item=target(ref);
    if (item&&permitted(ref)) documentIds.set(ref.id,writer.addRel(ref.type,item,ref.external));
  }
  for (const item of relationshipAttributes(markup)) {
    if (documentIds.has(item.value)) item.value=documentIds.get(item.value);
    else item.ownerElement.removeAttributeNode(item);
  }
  for (const [index,part] of record.assets.entries()) {
    let data=bytes(part.data);
    if (part.documentDrawingId&&documentIds.has(part.documentDrawingId)) {
      const model=parseXml(strFromU8(data));
      for (const ext of all(model,'dataModelExt')) {
        if (attr(ext,'relId')===part.documentDrawingId) ext.setAttribute('relId',documentIds.get(part.documentDrawingId));
      }
      if (model) data=strToU8(serialize(model));
    }
    const name=names[index];
    writer.parts[name]=data;
    if (safeType.test(part.type||'')) writer.types.push(`<Override PartName="/${name}" ContentType="${esc(part.type)}"/>`);
    const entries=(part.relations||[]).filter(ref=>target(ref,name)&&permitted(ref)).map(ref=>
      `<Relationship Id="${esc(ref.id)}" Type="${esc(ref.type)}" Target="${esc(target(ref,name))}"${ref.external?' TargetMode="External"':''}/>`);
    if (entries.length) writer.xml(writer.relationshipPart(name),`<Relationships xmlns="${writer.packageNamespace}">${entries.join('')}</Relationships>`);
  }
  return markup;
}

function legacySnapshot(attrs) {
  return JSON.stringify(['width','height','rotation','flipHorizontal','flipVertical','hidden','alt','objectName',
    'floating','groupTransform','objects'].map(key=>attrs[key]??null));
}

export function preserveLegacyGroup(pict,attrs,options) {
  return {nativeDrawing:nativePackage(pict,options).record,snapshot:legacySnapshot(attrs)};
}

export function writeLegacyGroup(attrs,id,writer) {
  const saved=attrs.legacyGroup;
  if (!saved||saved.snapshot!==legacySnapshot(attrs)) return '';
  const original=restorePackage(saved.nativeDrawing,id,writer);
  return original?.localName==='pict'?serialize(original):'';
}

function vmlObjectGeometry(shape,attrs) {
  const style=vmlStyle(shape);
  const pt=value=>`${Math.round((Number(value)||0)*7500)/10000}pt`;
  style.width=pt(attrs.width);
  style.height=pt(attrs.height);
  style.rotation=String(Number(attrs.rotation)||0);
  style.visibility=attrs.hidden?'hidden':'visible';
  const flips=[attrs.flipHorizontal?'x':'',attrs.flipVertical?'y':''].filter(Boolean);
  if (flips.length) style.flip=flips.join(' ');
  else delete style.flip;
  const existingWrap=child(shape,'wrap');
  const floating=attrs.floating;
  if (floating) {
    const wrap=existingWrap||shape.ownerDocument.createElementNS(wordVml,'w10:wrap');
    const horizontal=floating.horizontal,vertical=floating.vertical;
    Object.assign(style,{
      position:'absolute','margin-left':pt(horizontal?.offset),'margin-top':pt(vertical?.offset),
      'z-index':String(floating.behindDoc?-Math.max(1,floating.relativeHeight):floating.relativeHeight),
      'mso-position-horizontal':horizontal?.align||'absolute','mso-position-vertical':vertical?.align||'absolute',
      'mso-position-horizontal-relative':horizontal?.relative||'column','mso-position-vertical-relative':vertical?.relative||'paragraph',
    });
    for (const side of ['top','right','bottom','left']) style[`mso-wrap-distance-${side}`]=pt(floating.distance?.[side]);
    wrap.setAttribute('anchorx',horizontal?.relative||'column');
    wrap.setAttribute('anchory',vertical?.relative||'paragraph');
    if (floating.wrap!=='none') wrap.setAttribute('type',floating.wrap);
    else wrap.removeAttribute('type');
    if (floating.wrapSide&&floating.wrapSide!=='bothSides') wrap.setAttribute('side',floating.wrapSide);
    else wrap.removeAttribute('side');
    if (!existingWrap) shape.append(wrap);
  } else {
    for (const key of Object.keys(style)) {
      if (key.startsWith('mso-position')||key.startsWith('mso-wrap')||['position','margin-left','margin-top','left','top','z-index'].includes(key)) delete style[key];
    }
    existingWrap?.remove();
  }
  shape.setAttribute('style',Object.entries(style).map(([key,value])=>`${key}:${value}`).join(';'));
}

export function writeOleObject(attrs,id,writer) {
  const root=restorePackage(attrs.nativeDrawing,id,writer);
  if (root?.localName!=='object') return '';
  const ole=all(root,'OLEObject')[0];
  const shape=all(root,'shape').find(item=>attr(item,'id')===attr(ole,'ShapeID'))||all(root,'shape')[0];
  if (shape&&ole) {
    const name=attrs.objectName||`嵌入对象 ${id}`;
    const shapeId=`_x0000_s${2048+id}`;
    shape.setAttribute('id',name);
    shape.setAttributeNS(office,'o:spid',shapeId);
    ole.setAttribute('ShapeID',name);
    ole.setAttribute('ObjectID',`_${1000000000+id}`);
    if (attrs.alt) shape.setAttribute('alt',attrs.alt);
    vmlObjectGeometry(shape,attrs);
  }
  return serialize(root);
}

export function writeSmartArt(attrs,id,writer,inGroup=false) {
  const graphic=restorePackage(attrs.nativeDrawing,id,writer);
  if (graphic?.localName!=='graphic') return '';
  const theme=attrs.nativeDrawing.theme;
  if (theme&&!writer.parts['word/theme/theme1.xml']) writer.writeTheme(bytes(theme),themeType);
  const content=serialize(graphic);
  const size=objectSize(attrs);
  if (!inGroup) return wrapDrawing(attrs,id,size,content);
  const name=esc(attrs.objectName||`SmartArt ${id}`);
  const nonVisual=`<wpg:cNvPr id="${id}" name="${name}"${attrs.alt?` descr="${esc(attrs.alt)}"`:''}${attrs.hidden?' hidden="1"':''}/>`;
  const transform=objectTransform(attrs,size,{inGroup:true}).replaceAll('a:xfrm','wpg:xfrm');
  return `<wpg:graphicFrame xmlns:a="${drawing}">${nonVisual}<wpg:cNvFrPr/>${transform}${content}</wpg:graphicFrame>`;
}

/**
 * @brief 将保留的原生图表及其依赖关系写回 Word 文档。
 * @param {object} attrs 图表属性与原始包数据。
 * @param {number} id 当前文档中的绘图编号。
 * @param {object} writer 文档包写入上下文。
 * @returns {string} 包含图表的 Word 绘图 XML。
 */
/**
 * @brief 为旧版 Office 保存可显示的高级图表备用绘图。
 * @param {object} attrs 当前图表属性。
 * @param {number} id 文档中唯一的绘图序号。
 * @param {object} writer 包写入器。
 * @returns {string} 可置于兼容分支中的 Word 绘图标记。
 */
function chartImageFallback(attrs,id,writer) {
  /// 从同一图表数据生成清晰预览，并创建标准图片关系。
  const image=chartPreviewImage(attrs.chartModel||attrs.chartPreview);
  if (!image?.startsWith('data:image/png;base64,')) return '';
  const name=`media/chartEx${id}-preview.png`;
  writer.parts[`word/${name}`]=bytes(image.slice('data:image/png;base64,'.length));
  const relation=writer.addRel('image',name);
  const size=objectSize(attrs),title=esc(attrs.objectName||'图表');
  const picture='http://schemas.openxmlformats.org/drawingml/2006/picture';
  /// 备用图片和原有图表使用相同的尺寸和文字环绕设置。
  const content=`<a:graphic xmlns:a="${drawing}"><a:graphicData uri="${picture}"><pic:pic xmlns:pic="${picture}">
    <pic:nvPicPr><pic:cNvPr id="${id}" name="${title}"/><pic:cNvPicPr/></pic:nvPicPr>
    <pic:blipFill><a:blip r:embed="${relation}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
    <pic:spPr>${objectTransform(attrs,size)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
    </pic:pic></a:graphicData></a:graphic>`;
  return wrapDrawing(attrs,id,size,content);
}

/**
 * @brief 保存原生绘图并为高级图表生成兼容分支。
 * @param {object} attrs 图表位置、格式与数据。
 * @param {number} id 图表的文档对象标识。
 * @param {object} writer 当前 Word 包写入器。
 * @returns {string} 图表绘图标记。
 */
export function writeNativeChart(attrs, id, writer) {
  /// 优先保留原始部件，为新建或已更新的数据生成完整的图表包。
  const record=attrs.nativeDrawing || authoredChartPackage(attrs.chartModel);
  const graphic = restorePackage(record,id,writer);
  if (graphic?.localName !== 'graphic') return '';
  /// 文档尚无主题时保留原图表引用的主题颜色。
  const theme = record.theme;
  if (theme && !writer.parts['word/theme/theme1.xml']) writer.writeTheme(bytes(theme),themeType);
  /// 按当前尺寸和环绕方式重新包装原始图形。
  const drawingMarkup=wrapDrawing(attrs,id,objectSize(attrs),serialize(graphic));
  /// 将新版图表置于兼容性分支，保留 Word 对 ChartEx 内容的识别方式。
  if (attr(child(graphic,'graphicData'),'uri')===chartExNamespace) {
    const fallback=chartImageFallback(attrs,id,writer);
    /// 地图分支使用本机 Word 保存时声明的 cx4 命名空间。
    const map=(attrs.chartModel||attrs.chartPreview)?.type==='map';
    const prefix=map?'cx4':'cx1';
    const namespace=map?chartMapChoiceNamespace:chartExChoiceNamespace;
    return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:${prefix}="${namespace}">
      <mc:Choice Requires="${prefix}">${drawingMarkup}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
  }
  return drawingMarkup;
}
