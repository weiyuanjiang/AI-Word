import { attr, child, elements, esc, float } from './word-xml.js';
import { objectSize, objectTransform, wrapDrawing } from './word-objects.js';

const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const childTags = new Set(['pic','wsp','grpSp','wgp','graphicFrame','contentPart']);
const px = value => float(value) == null ? null : Number(value)/9525;
const emu = value => Math.round((float(value) || 0)*9525);
const flag = value => ['1','true','on','t'].includes(String(value));

function position(node) {
  return { x:px(attr(node,'x')) ?? 0, y:px(attr(node,'y')) ?? 0 };
}

function size(node) {
  return { width:px(attr(node,'cx')), height:px(attr(node,'cy')) };
}

function childAttrs(shape) {
  const grouped = ['grpSp','wgp'].includes(shape.localName);
  const properties = shape.localName==='graphicFrame' ? child(shape,'xfrm') : child(grouped ? child(shape,'grpSpPr') : child(shape,'spPr'),'xfrm');
  const nonVisual = child(shape.localName === 'pic' ? child(shape,'nvPicPr') : shape,'cNvPr');
  return {
    ...size(child(properties,'ext')), groupPosition:position(child(properties,'off')), floating:null,
    objectName:attr(nonVisual,'name') || '', alt:attr(nonVisual,'descr') || '', hidden:flag(attr(nonVisual,'hidden')),
    rotation:(float(attr(properties,'rot')) || 0)/60000, flipHorizontal:flag(attr(properties,'flipH')), flipVertical:flag(attr(properties,'flipV')),
  };
}

export function readWordGroup(shape, attrs, decodeChild, warnings) {
  const transform = child(child(shape,'grpSpPr'),'xfrm');
  const childOffset = position(child(transform,'chOff'));
  const childExtent = size(child(transform,'chExt'));
  const objects = [];
  for (const member of elements(shape)) {
    if (!childTags.has(member.localName)) continue;
    const parsed = decodeChild(member,childAttrs(member));
    if (parsed) objects.push(parsed);
    else warnings.add('组合中的部分对象暂未支持');
  }
  return objects.length ? { type:'wordGroup', attrs:{ ...attrs, groupPosition:position(child(transform,'off')), groupTransform:{childOffset,childExtent}, objects } } : null;
}

function childDimensions(attrs, fallback) {
  const extent = attrs.groupTransform?.childExtent;
  return { width:extent?.width > 0 ? emu(extent.width) : fallback.width, height:extent?.height > 0 ? emu(extent.height) : fallback.height };
}

export function writeWordGroupShape(attrs,id,encodeChild,inGroup=false) {
  const groupSize = objectSize(attrs);
  const childOffset = attrs.groupTransform?.childOffset;
  const childExtent = childDimensions(attrs,groupSize);
  const inside = `<a:chOff x="${emu(childOffset?.x)}" y="${emu(childOffset?.y)}"/><a:chExt cx="${childExtent.width}" cy="${childExtent.height}"/>`;
  const transform = objectTransform(attrs,groupSize,{inGroup:true,inside});
  const children = (Array.isArray(attrs.objects) ? attrs.objects : []).map(encodeChild).join('');
  const nonVisual = inGroup ? `<wpg:cNvPr id="${id}" name="${esc(attrs.objectName || `组合 ${id}`)}"${attrs.alt ? ` descr="${esc(attrs.alt)}"` : ''}${attrs.hidden ? ' hidden="1"' : ''}/>` : '';
  const tag = inGroup ? 'grpSp' : 'wgp';
  return `<wpg:${tag} xmlns:wpg="${WPG}">${nonVisual}<wpg:cNvGrpSpPr/><wpg:grpSpPr>${transform}</wpg:grpSpPr>${children}</wpg:${tag}>`;
}

export function writeWordGroup(attrs,id,encodeChild) {
  const data = writeWordGroupShape(attrs,id,encodeChild);
  const graphic = `<a:graphic xmlns:a="${A}"><a:graphicData uri="${WPG}">${data}</a:graphicData></a:graphic>`;
  return wrapDrawing(attrs,id,objectSize(attrs),graphic);
}
