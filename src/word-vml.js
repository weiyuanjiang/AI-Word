import { attr, elements, float } from './word-xml.js';
import { vmlLength, vmlObjectFrame, vmlStyle } from './word-objects.js';

function coordinates(raw) {
  return String(raw || '').trim().split(/[\s,]+/).map(float);
}

export function readVmlGroup(group, attrs, decode, warnings) {
  const [originX,originY] = coordinates(attr(group,'coordorigin'));
  const [coordWidth,coordHeight] = coordinates(attr(group,'coordsize'));
  const scaleX = coordWidth > 0 ? attrs.width/coordWidth : 1;
  const scaleY = coordHeight > 0 ? attrs.height/coordHeight : 1;
  const objects = [];
  for (const member of elements(group)) {
    if (['shapetype','wrap','lock','anchorlock'].includes(member.localName)) continue;
    const style = vmlStyle(member);
    const frame = {
      ...vmlObjectFrame(member,style), floating:null,
      width:vmlLength(style.width,180,scaleX), height:vmlLength(style.height,80,scaleY),
      groupPosition:{
        x:vmlLength(style.left ?? style['margin-left'],0,scaleX)-(originX ?? 0)*scaleX,
        y:vmlLength(style.top ?? style['margin-top'],0,scaleY)-(originY ?? 0)*scaleY,
      },
    };
    const object = decode(member,frame);
    if (object) objects.push(object);
    else warnings.add('旧式组合包含部分未支持的图形');
  }
  return objects.length ? { type:'wordGroup', attrs:{...attrs,objects,groupTransform:{
    childOffset:{x:0,y:0},childExtent:{width:attrs.width,height:attrs.height},
  }} } : null;
}
