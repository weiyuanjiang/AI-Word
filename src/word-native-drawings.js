import { strFromU8, strToU8 } from 'fflate';
import { colorIsValid } from './model.js';
import { metafileIcon } from './office-metafile.js';
import { worksheetPreview } from './ole-sheet-preview.js';
import { readSmartArtDesign, smartArtPresentationMap } from './smart-art-model.js';
import { R, all, attr, child, elements, esc, float } from './word-xml.js';
import { objectSize, objectTransform, vmlObjectFrame, vmlStyle, wrapDrawing } from './word-objects.js';

const diagram = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const office = 'urn:schemas-microsoft-com:office:office';
const wordVml = 'urn:schemas-microsoft-com:office:word';
const relTypes = new Set(['image','oleObject','package','diagramData','diagramLayout','diagramQuickStyle','diagramColors','diagramDrawing']);
const rasterTypes = new Set(['image/png','image/jpeg','image/gif','image/bmp','image/webp']);
const themeType = 'application/vnd.openxmlformats-officedocument.theme+xml';
const safeType = /^[a-z\d.+-]+\/[a-z\d.+_-]+$/i;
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

function nativePackage(root,options) {
  const {parts,read,contentType,base64,normalizeTarget,readRelationships,relationshipPart,scope,warnings}=options;
  const assets=[], sourceParts=[];
  const assigned=new Map(), references=new Map();
  function reference(id,rel,owner) {
    if (!relTypes.has(relName(rel?.type))||!rel.target) return null;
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
  return {record:{markup:serialize(root),assets,references:[...references.values()]}, sourceParts};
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

function restorePackage(record,id,writer) {
  if (!record?.markup||!Array.isArray(record.assets)||!Array.isArray(record.references)) return null;
  const markup=parseXml(record.markup);
  if (!markup||!['graphic','object','pict'].includes(markup.localName)) return null;
  const names=record.assets.map((asset,index)=>`word/nativeObjects/object${id}/part${index+1}.${/^[a-z\d]{1,12}$/.test(asset.extension)?asset.extension:'bin'}`);
  const target=ref=>ref.external ? ref.target : names[ref.asset] ? `/${names[ref.asset]}` : '';
  const documentIds=new Map();
  for (const ref of record.references) {
    const item=target(ref);
    if (item&&relTypes.has(relName(ref.type))) documentIds.set(ref.id,writer.addRel(ref.type,item,ref.external));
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
    const entries=(part.relations||[]).filter(ref=>target(ref)&&relTypes.has(relName(ref.type))).map(ref=>
      `<Relationship Id="${esc(ref.id)}" Type="${esc(ref.type)}" Target="${esc(target(ref))}"${ref.external?' TargetMode="External"':''}/>`);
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
