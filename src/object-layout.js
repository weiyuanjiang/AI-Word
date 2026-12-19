import { Extension, Node } from '@tiptap/core';
import { closeHistory } from '@tiptap/pm/history';
import { NodeSelection, Plugin } from '@tiptap/pm/state';
import { groupChildRect, groupChildTypes, groupMeasurements } from './group-geometry.js';
import { clamp, colorIsValid } from './model.js';
import { textBoxContent } from './word-objects.js';
import { contourModes, contourPoints, pictureContour, projectContour, wrapOutline } from './wrap-contour.js';
import { copyWrapFlow, createWrapFlow, updateWrapFlow, wrapFlowPlugin } from './wrap-text-flow.js';
import './object-layout.css';

export const horizontalOrigins = ['character','column','insideMargin','leftMargin','margin','outsideMargin','page','rightMargin'];
export const verticalOrigins = ['bottomMargin','insideMargin','line','margin','outsideMargin','page','paragraph','topMargin'];
export const horizontalAligns = ['left','center','right','inside','outside'];
export const verticalAligns = ['top','center','bottom','inside','outside'];
export const objectSides = ['top','right','bottom','left'];
/// 图表与嵌入对象共享选择、大小和环绕布局操作。
export const objectTypes = new Set([...groupChildTypes,'wordOle','wordChart','wordModel3D','wordInk']);
const wrapTypes = ['square','tight','through','topAndBottom','none'];
const wrapSides = ['bothSides','left','right','largest'];
const pixelsPerMillimeter = 96 / 25.4;

function number(value, fallback) {
  const parsed = Number(value);
  return value != null && value !== '' && Number.isFinite(parsed) ? parsed : fallback;
}

export function objectBox(value, fallback = {}) {
  return Object.fromEntries(objectSides.map(side=>[side,clamp(number(value?.[side],fallback[side]||0),0,1600)]));
}

function axis(raw, defaultOrigin, origins, aligns) {
  const relative = origins.includes(raw?.relative)?raw.relative:defaultOrigin;
  if (aligns.includes(raw?.align)) return {relative,align:raw.align};
  if (Number.isFinite(raw?.percent)&&raw.offset==null) return {relative,percent:raw.percent};
  return {relative,offset:clamp(number(raw?.offset,0),-20000,20000)};
}

export function objectFloating(raw) {
  if (!raw || typeof raw!=='object' || Array.isArray(raw)) return null;
  return {
    ...raw,
    horizontal:axis(raw.horizontal,'column',horizontalOrigins,horizontalAligns),
    vertical:axis(raw.vertical,'paragraph',verticalOrigins,verticalAligns),
    wrap:wrapTypes.includes(raw.wrap)?raw.wrap:'square',
    wrapSide:wrapSides.includes(raw.wrapSide)?raw.wrapSide:'bothSides',
    distance:objectBox(raw.distance,{left:9.6,right:9.6}),
    behindDoc:Boolean(raw.behindDoc),
    relativeHeight:clamp(Math.round(number(raw.relativeHeight,0)),0,0xffffffff),
    allowOverlap:raw.allowOverlap!==false,
    layoutInCell:raw.layoutInCell!==false,
    locked:Boolean(raw.locked),
  };
}

export function wrappingMode(attrs) {
  const floating=objectFloating(attrs.floating);
  if (!floating) return 'inline';
  if (floating.wrap==='none') return floating.behindDoc?'behind':'inFront';
  return floating.wrap;
}

export function screenObjectSize(attrs, type = 'image') {
  const isLine = type === 'wordTextBox' && ['line', 'straightConnector1'].includes(attrs?.shapeType);
  const minSize = isLine ? 0 : (type === 'wordTextBox' ? 2 : 12);
  const width=clamp(number(attrs.width,type==='image'?240:(isLine?0:230)),minSize,3200);
  const height=clamp(number(attrs.height,type==='image'?180:(isLine?0:96)),minSize,3200);
  const angle=number(attrs.rotation,0)*Math.PI/180;
  const cosine=Math.abs(Math.cos(angle)), sine=Math.abs(Math.sin(angle));
  return {width,height,boxWidth:Math.round(width*cosine+height*sine),boxHeight:Math.round(width*sine+height*cosine)};
}

function parseJson(value) {
  if (!value) return null;
  try { return JSON.parse(value); } catch { return null; }
}

const objectElement=element=>element.closest('[data-word-object]') || element;
export function objectAttributes() {
  return {
    objectId:{default:null,rendered:false,parseHTML:element=>objectElement(element).getAttribute('data-object-id')},
    objectName:{default:'',rendered:false,parseHTML:element=>objectElement(element).getAttribute('data-object-name')||''},
    floating:{default:null,rendered:false,parseHTML:element=>objectFloating(parseJson(objectElement(element).getAttribute('data-object-floating')))},
    rotation:{default:0,rendered:false,parseHTML:element=>number(objectElement(element).getAttribute('data-object-rotation'),0)},
    flipHorizontal:{default:false,rendered:false,parseHTML:element=>objectElement(element).hasAttribute('data-object-flip-h')},
    flipVertical:{default:false,rendered:false,parseHTML:element=>objectElement(element).hasAttribute('data-object-flip-v')},
    hidden:{default:false,rendered:false,parseHTML:element=>objectElement(element).hasAttribute('data-object-hidden')},
  };
}

function cropShape(attrs, floating, size) {
  if (floating.polygon || attrs.rotation || attrs.flipHorizontal || attrs.flipVertical) {
    const rect={left:0,top:0,width:size.boxWidth,height:size.boxHeight};
    const polygon=projectContour(contourPoints(floating.polygon),attrs,size,rect,1);
    const pairs=polygon.map(point=>`${point.x.toFixed(2)}px ${point.y.toFixed(2)}px`);
    return `polygon(${pairs.join(',')}) border-box`;
  }
  if (/^data:image\/(png|gif|webp);base64,[a-zA-Z0-9+/=]+$/.test(attrs.src || '') && !attrs.wordCrop && !attrs.rotation && !attrs.flipHorizontal && !attrs.flipVertical) return `url("${attrs.src}")`;
  return 'border-box';
}

export function renderObject(type, attrs, element) {
  const f=objectFloating(attrs.floating);
  const rotation=number(attrs.rotation,0);
  const size=screenObjectSize(attrs,type);
  const {width,height,boxWidth,boxHeight}=size;
  const identity={
    'data-word-object':type,
    'data-object-id':attrs.objectId||'',
    'data-object-name':attrs.objectName||'',
    'data-word-wrap':f?.wrap||'inline',
    class:'word-object',
    ...(attrs.hidden?{'data-object-hidden':''}:{}),
    ...(rotation?{'data-object-rotation':rotation}:{}),
    ...(attrs.flipHorizontal?{'data-object-flip-h':''}:{}),
    ...(attrs.flipVertical?{'data-object-flip-v':''}:{}),
    ...(f?{'data-object-floating':JSON.stringify(f)}:{}),
    ...(f?.wrap==='none'&&f.behindDoc?{'data-object-behind':''}:{}),
  };
  const naturalInline=type==='image'&&!f&&!rotation&&!attrs.flipHorizontal&&!attrs.flipVertical&&(attrs.width==null||attrs.height==null);
  const frame = [
    `--object-width:${boxWidth}px`,`--object-height:${boxHeight}px`,
    `--object-rotation:${rotation}deg`,`--object-flip-h:${attrs.flipHorizontal?-1:1}`,`--object-flip-v:${attrs.flipVertical?-1:1}`,
    `--object-content-width:${width}px`,`--object-content-height:${height}px`,
  ];
  if (f) {
    for (const side of objectSides) frame.push(`--object-distance-${side}:${f.distance[side]}px`);
    frame.push(`--object-static-float:${f.wrapSide==='left'||f.horizontal.align==='right'?'right':'left'}`);
    frame.push(`--object-nominal-x:${f.horizontal.offset||0}px`,`--object-nominal-y:${f.vertical.offset||0}px`);
    frame.push(`--object-stack:${f.wrap==='none'&&f.behindDoc?-1:1}`);
    if (contourModes.has(f.wrap)) {
      frame.push(`shape-outside:${cropShape(attrs,f,size)}`);
      frame.push(`shape-margin:${Math.min(256,Math.max(f.distance.left,f.distance.right))}px`);
      frame.push(`shape-image-threshold:${f.wrap==='through'?0.12:0.32}`);
    }
  }
  return ['span',identity,['span',{'class':'word-object-anchor','aria-hidden':'true'}],
    ['span',{class:`word-object-frame${naturalInline?' word-object-natural':''}`,style:frame.join(';')},
      ['span',{class:'word-object-content'},element],['span',{class:'word-contour-target','aria-hidden':'true'}]]];
}

function plainBoxText(node) {
  if (node.type==='hardBreak') return '\n';
  return node.text || node.attrs?.value || (node.content||[]).map(plainBoxText).join('');
}

function safeBoxInline(node) {
  if (node.type==='hardBreak') return ['br'];
  if (node.type==='wordField') return node.attrs?.value||'';
  if (node.type==='mergeField') return `«${node.attrs?.name||''}»`;
  if (node.type!=='text') return plainBoxText(node);
  let text=node.text||'';
  for (const mark of node.marks||[]) {
    const tag={bold:'strong',italic:'em',underline:'u',strike:'s',superscript:'sup',subscript:'sub'}[mark.type];
    if (tag) text=[tag,{},text];
    if (mark.type==='textStyle') {
      const style=[];
      const attrs=mark.attrs||{};
      if (colorIsValid(attrs.color)) style.push(`color:${attrs.color}`);
      if (typeof attrs.fontFamily==='string' && /^[\p{L}\p{N} ,_-]+$/u.test(attrs.fontFamily)) style.push(`font-family:${attrs.fontFamily}`);
      if (typeof attrs.fontSize==='string' && /^\d+(\.\d+)?(px|pt)$/.test(attrs.fontSize)) style.push(`font-size:${attrs.fontSize}`);
      if (style.length) text=['span',{style:style.join(';')},text];
    }
  }
  return text;
}

function textBoxBody(attrs) {
  return textBoxContent(attrs).map(node=>{
    const align=['left','right','center','justify'].includes(node.attrs?.textAlign)?node.attrs.textAlign:'left';
    const content=(node.content||[]).map(safeBoxInline);
    return ['span',{class:'word-text-box-paragraph',style:`text-align:${align}`},...content];
  });
}

const SVG_NS = 'http://www.w3.org/2000/svg';

function makeSvgEl(tag, attrs = {}) {
  const el = document.createElementNS(SVG_NS, tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v != null && v !== '') el.setAttribute(k, String(v));
  }
  return el;
}

function buildConnectorSvg(w, h, stroke, strokeWidth, borderStyle, headEnd, tailEnd) {
  const sw = Math.max(1, strokeWidth || 1.25);
  const color = colorIsValid(stroke) ? stroke : '#475569';
  const svg = makeSvgEl('svg', {
    class: 'word-connector-svg',
    width: Math.max(1, w),
    height: Math.max(1, h),
  });
  const len = Math.hypot(w, h);
  if (len < 0.5) return svg;
  const ux = w / len;
  const uy = h / len;
  const px = -uy;
  const py = ux;
  const arrowLen = Math.min(8.5, Math.max(5.5, sw * 4.8), len * 0.48);
  const arrowHalf = arrowLen * 0.52;
  const trimStart = headEnd === 'triangle' ? arrowLen * 0.78 : 0;
  const trimEnd = tailEnd === 'triangle' ? arrowLen * 0.78 : 0;
  const dash = borderStyle === 'dashed' ? '5,3.5' : borderStyle === 'dotted' ? '2,2.5' : '';
  svg.append(makeSvgEl('line', {
    x1: (ux * trimStart).toFixed(2),
    y1: (uy * trimStart).toFixed(2),
    x2: (w - ux * trimEnd).toFixed(2),
    y2: (h - uy * trimEnd).toFixed(2),
    stroke: color,
    'stroke-width': sw,
    'stroke-linecap': 'round',
    ...(dash ? { 'stroke-dasharray': dash } : {}),
  }));
  if (tailEnd === 'triangle') {
    const bx = w - ux * arrowLen;
    const by = h - uy * arrowLen;
    const pts = `${w.toFixed(2)},${h.toFixed(2)} ${(bx + px * arrowHalf).toFixed(2)},${(by + py * arrowHalf).toFixed(2)} ${(bx - px * arrowHalf).toFixed(2)},${(by - py * arrowHalf).toFixed(2)}`;
    svg.append(makeSvgEl('polygon', { points: pts, fill: color }));
  } else if (tailEnd === 'oval') {
    svg.append(makeSvgEl('circle', { cx: w.toFixed(2), cy: h.toFixed(2), r: (sw * 2).toFixed(2), fill: color }));
  }
  if (headEnd === 'triangle') {
    const bx = ux * arrowLen;
    const by = uy * arrowLen;
    const pts = `0,0 ${(bx + px * arrowHalf).toFixed(2)},${(by + py * arrowHalf).toFixed(2)} ${(bx - px * arrowHalf).toFixed(2)},${(by - py * arrowHalf).toFixed(2)}`;
    svg.append(makeSvgEl('polygon', { points: pts, fill: color }));
  }
  return svg;
}

function buildPolygonShapeSvg(shapeType, w, h, fill, stroke, strokeWidth, borderStyle) {
  const sw = Math.max(0, strokeWidth ?? 1);
  const half = sw / 2;
  const fillVal = colorIsValid(fill) ? fill : 'none';
  const strokeVal = sw > 0 && colorIsValid(stroke) ? stroke : 'none';
  const dash = borderStyle === 'dashed' ? '5,3.5' : borderStyle === 'dotted' ? '2,2.5' : '';
  const svg = makeSvgEl('svg', {
    class: 'word-shape-svg-bg',
    viewBox: `0 0 ${Math.max(4, w)} ${Math.max(4, h)}`,
    preserveAspectRatio: 'none',
  });
  const common = {
    fill: fillVal,
    stroke: strokeVal,
    'stroke-width': sw,
    'stroke-linejoin': 'round',
    ...(dash ? { 'stroke-dasharray': dash } : {}),
  };
  if (shapeType === 'diamond' || shapeType === 'flowChartDecision') {
    const pts = `${(w / 2).toFixed(1)},${half.toFixed(1)} ${(w - half).toFixed(1)},${(h / 2).toFixed(1)} ${(w / 2).toFixed(1)},${(h - half).toFixed(1)} ${half.toFixed(1)},${(h / 2).toFixed(1)}`;
    svg.append(makeSvgEl('polygon', { ...common, points: pts }));
  } else if (shapeType === 'parallelogram' || shapeType === 'flowChartInputOutput') {
    const skew = Math.min(w * 0.16, 18);
    const pts = `${(half + skew).toFixed(1)},${half.toFixed(1)} ${(w - half).toFixed(1)},${half.toFixed(1)} ${(w - half - skew).toFixed(1)},${(h - half).toFixed(1)} ${half.toFixed(1)},${(h - half).toFixed(1)}`;
    svg.append(makeSvgEl('polygon', { ...common, points: pts }));
  } else if (shapeType === 'chevron' || shapeType === 'homePlate') {
    const tip = Math.min(w * 0.18, 18);
    const notch = shapeType === 'chevron' ? tip * 0.75 : 0;
    const pts = `${half.toFixed(1)},${half.toFixed(1)} ${(w - tip - half).toFixed(1)},${half.toFixed(1)} ${(w - half).toFixed(1)},${(h / 2).toFixed(1)} ${(w - tip - half).toFixed(1)},${(h - half).toFixed(1)} ${half.toFixed(1)},${(h - half).toFixed(1)} ${(half + notch).toFixed(1)},${(h / 2).toFixed(1)}`;
    svg.append(makeSvgEl('polygon', { ...common, points: pts }));
  } else if (shapeType === 'can' || shapeType === 'flowChartMagneticDisk') {
    const ry = Math.min(10, Math.max(5, h * 0.14));
    const d = `M ${half} ${ry + half} A ${(w - sw) / 2} ${ry} 0 0 1 ${w - half} ${ry + half} L ${w - half} ${h - ry - half} A ${(w - sw) / 2} ${ry} 0 0 1 ${half} ${h - ry - half} Z`;
    svg.append(makeSvgEl('path', { ...common, d }));
    svg.append(makeSvgEl('path', {
      fill: 'none',
      stroke: strokeVal,
      'stroke-width': sw,
      d: `M ${half} ${ry + half} A ${(w - sw) / 2} ${ry} 0 0 0 ${w - half} ${ry + half}`,
    }));
  } else if (shapeType === 'flowChartPredefinedProcess') {
    const inset = Math.min(12, Math.max(6, w * 0.08));
    svg.append(makeSvgEl('rect', { ...common, x: half, y: half, width: Math.max(1, w - sw), height: Math.max(1, h - sw), rx: 3 }));
    svg.append(makeSvgEl('line', { x1: inset, y1: half, x2: inset, y2: h - half, stroke: strokeVal, 'stroke-width': sw }));
    svg.append(makeSvgEl('line', { x1: w - inset, y1: half, x2: w - inset, y2: h - half, stroke: strokeVal, 'stroke-width': sw }));
  }
  return svg;
}

const SVG_POLYGON_SHAPES = new Set([
  'diamond', 'flowChartDecision', 'parallelogram', 'flowChartInputOutput',
  'chevron', 'homePlate', 'can', 'flowChartMagneticDisk', 'flowChartPredefinedProcess',
]);

export const WordTextBox = Node.create({
  name:'wordTextBox',group:'inline',inline:true,atom:true,selectable:true,draggable:true,
  addAttributes() {
    return {
      ...objectAttributes(),
      text:{default:'',rendered:false,parseHTML:element=>element.getAttribute('data-object-text')||''},
      width:{default:230,rendered:false,parseHTML:element=>number(element.getAttribute('data-object-width'),230)},
      height:{default:96,rendered:false,parseHTML:element=>number(element.getAttribute('data-object-height'),96)},
      shapeType:{default:'rect',rendered:false,parseHTML:element=>element.getAttribute('data-object-shape')||'rect'},
      borderStyle:{default:'solid',rendered:false,parseHTML:element=>element.getAttribute('data-object-border-style')||'solid'},
      headEnd:{default:'none',rendered:false,parseHTML:element=>element.getAttribute('data-object-head-end')||'none'},
      tailEnd:{default:'none',rendered:false,parseHTML:element=>element.getAttribute('data-object-tail-end')||'none'},
      noTextBox:{default:false,rendered:false,parseHTML:element=>element.getAttribute('data-object-no-txbx')==='true'},
      fill:{default:'#ffffff',rendered:false,parseHTML:element=>element.getAttribute('data-object-fill')},
      borderColor:{default:'#000000',rendered:false,parseHTML:element=>element.getAttribute('data-object-line')},
      borderWidth:{default:1,rendered:false,parseHTML:element=>number(element.getAttribute('data-object-line-width'),1)},
      verticalAlign:{default:'top',rendered:false,parseHTML:element=>element.getAttribute('data-object-v-align')||'top'},
      padding:{default:{top:5,right:9.6,bottom:5,left:9.6},rendered:false,parseHTML:element=>parseJson(element.getAttribute('data-object-padding'))},
      wordContent:{default:null,rendered:false,parseHTML:element=>parseJson(element.getAttribute('data-object-box-content'))},
      wordBaselineText:{default:null,rendered:false,parseHTML:element=>element.getAttribute('data-object-baseline')},
      alt:{default:'',rendered:false,parseHTML:element=>element.getAttribute('aria-label')||''},
    };
  },
  parseHTML:()=>[{tag:'span[data-word-object="wordTextBox"]'}],
  renderHTML({node}) {
    const a=node.attrs;
    const shapeType = a.shapeType || 'rect';
    const isLine = shapeType === 'line' || shapeType === 'straightConnector1';
    const sizes=screenObjectSize(a,'wordTextBox');
    const pad=objectBox(a.padding,{top:5,right:9.6,bottom:5,left:9.6});
    const border=clamp(number(a.borderWidth,1),0,32);
    const borderStyle = ['dashed', 'dotted'].includes(a.borderStyle) ? a.borderStyle : 'solid';
    let innerSpec;
    if (isLine) {
      const svg = buildConnectorSvg(sizes.width, sizes.height, a.borderColor, border, borderStyle, a.headEnd, a.tailEnd);
      innerSpec = ['span', { class: 'word-connector-box' }, svg];
    } else if (SVG_POLYGON_SHAPES.has(shapeType)) {
      const blockAlign={top:'flex-start',center:'center',bottom:'flex-end'}[a.verticalAlign]||'flex-start';
      const svg = buildPolygonShapeSvg(shapeType, sizes.width, sizes.height, a.fill, a.borderColor, border, borderStyle);
      const style=[`padding:${objectSides.map(side=>`${pad[side]}px`).join(' ')}`,'background:transparent','border:0',`justify-content:${blockAlign}`,'position:relative'];
      innerSpec = ['span', { class: 'word-text-box word-shape-custom', 'data-shape-type': shapeType, style: style.join(';') }, svg, ...(a.noTextBox && !a.text ? [] : textBoxBody(a))];
    } else {
      const blockAlign={top:'flex-start',center:'center',bottom:'flex-end'}[a.verticalAlign]||'flex-start';
      const radius = shapeType === 'flowChartTerminator'
        ? '999px'
        : shapeType === 'ellipse'
          ? '50%'
          : (shapeType === 'roundRect' || shapeType === 'flowChartAlternateProcess')
            ? '8px'
            : '0px';
      const style=[
        `padding:${objectSides.map(side=>`${pad[side]}px`).join(' ')}`,
        `background:${colorIsValid(a.fill)?a.fill:'transparent'}`,
        `border:${border}px ${borderStyle} ${border>0&&colorIsValid(a.borderColor)?a.borderColor:'transparent'}`,
        `border-radius:${radius}`,
        `justify-content:${blockAlign}`,
      ];
      innerSpec = ['span',{class:'word-text-box','data-shape-type':shapeType,style:style.join(';')},...(a.noTextBox && !a.text ? [] : textBoxBody(a))];
    }
    const spec=renderObject('wordTextBox',a,innerSpec);
    Object.assign(spec[1],{
      'aria-label':a.alt||a.objectName||'文本框','data-object-text':a.text||'','data-object-width':sizes.width,'data-object-height':sizes.height,
      'data-object-shape':shapeType,'data-object-border-style':borderStyle,
      ...(a.headEnd && a.headEnd !== 'none' ? {'data-object-head-end':a.headEnd} : {}),
      ...(a.tailEnd && a.tailEnd !== 'none' ? {'data-object-tail-end':a.tailEnd} : {}),
      ...(a.noTextBox ? {'data-object-no-txbx':'true'} : {}),
      'data-object-fill':a.fill||'','data-object-line':a.borderColor||'','data-object-line-width':border,'data-object-v-align':a.verticalAlign,
      'data-object-padding':JSON.stringify(pad),...(Array.isArray(a.wordContent)?{'data-object-box-content':JSON.stringify(a.wordContent)}:{}),
      ...(a.wordBaselineText!==null?{'data-object-baseline':a.wordBaselineText}:{}),
    });
    return spec;
  },
  renderText:({node})=>node.attrs.text||'',
});

function groupBody(node) {
  const a=node.attrs;
  const outer=screenObjectSize(a,'wordGroup');
  const extent=groupMeasurements({
    width:a.groupTransform?.childExtent?.width??outer.width,
    height:a.groupTransform?.childExtent?.height??outer.height,
  });
  const scaleX=outer.width/extent.width, scaleY=outer.height/extent.height;
  const canvas=['span',{class:'word-group-canvas',style:`width:${extent.width}px;height:${extent.height}px;transform:scale(${scaleX},${scaleY})`}];
  for (const [index,member] of (Array.isArray(a.objects)?a.objects:[]).entries()) {
    if (!groupChildTypes.has(member?.type)||!member.attrs||member.attrs.hidden) continue;
    const rect=groupChildRect({...a,...extent},member.attrs);
    const child=node.type.schema.nodes[member.type].create(member.attrs);
    const rendered=child.type.spec.toDOM(child);
    // The first child of the shared object content wrapper is its artwork.
    const art=rendered[3][2][2];
    const angle=number(child.attrs.rotation,0);
    const mirror=`scale(${child.attrs.flipHorizontal?-1:1},${child.attrs.flipVertical?-1:1})`;
    canvas.push(['span',{class:'word-group-member','data-group-member':index,
      style:`left:${rect.left}px;top:${rect.top}px;width:${rect.width}px;height:${rect.height}px;transform:rotate(${angle}deg) ${mirror}`},art]);
  }
  return ['span',{class:'word-group-art'},canvas];
}

export const WordGroup = Node.create({
  name:'wordGroup',group:'inline',inline:true,atom:true,selectable:true,draggable:true,
  addAttributes() {
    return {
      ...objectAttributes(),
      width:{default:240,rendered:false,parseHTML:element=>number(element.getAttribute('data-object-width'),240)},
      height:{default:180,rendered:false,parseHTML:element=>number(element.getAttribute('data-object-height'),180)},
      alt:{default:'',rendered:false,parseHTML:element=>element.getAttribute('aria-label')||''},
      objects:{default:[],rendered:false,parseHTML:element=>parseJson(element.getAttribute('data-group-objects'))||[]},
      groupPosition:{default:null,rendered:false,parseHTML:element=>parseJson(element.getAttribute('data-group-position'))},
      groupTransform:{default:null,rendered:false,parseHTML:element=>parseJson(element.getAttribute('data-group-transform'))},
      legacyGroup:{default:null,rendered:false,parseHTML:element=>parseJson(element.getAttribute('data-legacy-group'))},
    };
  },
  parseHTML:()=>[{tag:'span[data-word-object="wordGroup"]'}],
  renderHTML({node}) {
    const a=node.attrs;
    const spec=renderObject('wordGroup',a,groupBody(node));
    Object.assign(spec[1],{
      'aria-label':a.alt||a.objectName||'组合',
      'data-object-width':a.width,'data-object-height':a.height,
      'data-group-objects':JSON.stringify(a.objects),
      'data-group-position':JSON.stringify(a.groupPosition),
      'data-group-transform':JSON.stringify(a.groupTransform),
      ...(a.legacyGroup?{'data-legacy-group':JSON.stringify(a.legacyGroup)}:{}),
    });
    return spec;
  },
});

export function objectsWithIds(content) {
  if (!content || typeof content!=='object') return content;
  const seen=new Set();
  const visit=node=>{
    if (objectTypes.has(node.type)) {
      const prior=node.attrs?.objectId;
      const objectId=prior&&!seen.has(prior)?prior:crypto.randomUUID();
      seen.add(objectId);
      return {...node,attrs:{...node.attrs,objectId}};
    }
    return node.content ? {...node,content:node.content.map(visit)} : node;
  };
  return visit(content);
}

function boxRect(left,top,width,height) { return {left,top,width,height,right:left+width,bottom:top+height}; }

function cssLength(value,fallback) {
  const length=parseFloat(value);
  if (!Number.isFinite(length)) return fallback;
  return value.trim().endsWith('mm')?length*pixelsPerMillimeter:length;
}

function pageGeometry(editor, marker, wrapper) {
  const root=editor.dom;
  const page=root.closest('.page')||root;
  const full=page.getBoundingClientRect();
  const doc=root.getBoundingClientRect();
  const scale=root.offsetWidth?doc.width/root.offsetWidth:1;
  const css=getComputedStyle(page);
  const height=cssLength(css.getPropertyValue('--paper-height'),full.height/scale)*scale;
  const gap=page.closest('.page-segmented')?16*scale:0;
  const index=Math.max(0,Math.floor((marker.top-full.top)/Math.max(1,height+gap)));
  const top=full.top+index*(height+gap);
  const padTop=cssLength(css.paddingTop,0)*scale;
  const padBottom=cssLength(css.paddingBottom,0)*scale;
  const paper=boxRect(full.left,top,full.width,height);
  const mirrorOffset=gap&&index%2?cssLength(css.getPropertyValue('--even-margin-offset'),0)*scale:0;
  const margin=boxRect(doc.left+mirrorOffset,top+padTop,doc.width,Math.max(0,height-padTop-padBottom));
  const rootStyle=getComputedStyle(root);
  const columns=Math.max(1,Number(rootStyle.columnCount)||1);
  const columnGap=cssLength(rootStyle.columnGap,24)*scale;
  const columnWidth=Math.max(1,(doc.width-columnGap*(columns-1))/columns);
  const columnIndex=clamp(Math.floor((marker.left-margin.left+.1)/(columnWidth+columnGap)),0,columns-1);
  const placed=wrapper?.closest('.word-positioned-block');
  const column=placed
    ? boxRect(doc.left+cssLength(placed.style.getPropertyValue('--word-column-left'),0)*scale,margin.top,
      cssLength(placed.style.getPropertyValue('--word-column-width'),doc.width/scale)*scale,margin.height)
    : columns>1 ? boxRect(margin.left+columnIndex*(columnWidth+columnGap),margin.top,columnWidth,margin.height) : margin;
  return {paper,margin,column,scale,index,compatibility:Number(root.dataset.wordCompatibility)||15};
}

function layoutCell(entry,page) {
  return (entry.f.layoutInCell || (page.compatibility>=15&&entry.f.wrap!=='none'))
    ? entry.wrapper.closest('td,th') : null;
}

function paragraphFrame(entry) {
  const paragraph=entry.wrapper.closest('p,h1,h2,h3,h4,h5,h6,li');
  const fragments=Array.from(paragraph?.getClientRects()||[]);
  const {left,top,bottom}=entry.marker;
  return fragments.find(rect=>left>=rect.left-1&&left<=rect.right+1&&bottom>=rect.top-1&&top<=rect.bottom+1)
    ||fragments[0]||entry.marker;
}

function referenceBox(entry, relative, horizontal, page) {
  const { paper,margin,index }=page;
  const cell=layoutCell(entry,page)?.getBoundingClientRect();
  if (relative==='page') return paper;
  if (relative==='character'||relative==='line') return entry.marker;
  if (relative==='paragraph') return paragraphFrame(entry);
  if (relative==='column') return cell||page.column;
  if (horizontal) {
    if (relative==='leftMargin'||relative==='insideMargin'&&!(index%2)||relative==='outsideMargin'&&index%2) return boxRect(paper.left,paper.top,Math.max(0,margin.left-paper.left),paper.height);
    if (relative==='rightMargin'||relative==='insideMargin'||relative==='outsideMargin') return boxRect(margin.right,paper.top,Math.max(0,paper.right-margin.right),paper.height);
  } else {
    if (relative==='topMargin'||relative==='insideMargin') return boxRect(paper.left,paper.top,paper.width,Math.max(0,margin.top-paper.top));
    if (relative==='bottomMargin'||relative==='outsideMargin') return boxRect(paper.left,margin.bottom,paper.width,Math.max(0,paper.bottom-margin.bottom));
  }
  return margin;
}

function axisLocation(reference, control, horizontal, size, zoom, parity) {
  const origin=horizontal?reference.left:reference.top;
  const available=(horizontal?reference.width:reference.height)-size;
  if (control.align==='center') return origin+available/2;
  const far=horizontal?'right':'bottom';
  if (control.align===far||control.align==='inside'&&parity||control.align==='outside'&&!parity) return origin+available;
  if (control.align) return origin;
  if (Number.isFinite(control.percent)) return origin+(horizontal?reference.width:reference.height)*control.percent/100;
  return origin+(control.offset||0)*zoom;
}

const measuredStyles=['--object-x','--object-y','--object-float','--object-indent','--object-left-indent','--object-right-indent','--object-flow-top','--object-stack'];

function currentObjects(view) {
  const entries=[];
  view.state.doc.descendants((node,pos)=>{
    if (!objectTypes.has(node.type.name)) return;
    const wrapper=view.nodeDOM(pos);
    const frame=wrapper?.querySelector?.('.word-object-frame');
    const marker=wrapper?.querySelector?.('.word-object-anchor')?.getBoundingClientRect();
    const f=objectFloating(node.attrs.floating);
    if (frame&&marker&&f&&!node.attrs.hidden) entries.push({node,pos,wrapper,frame,marker,f});
    return false;
  });
  return entries;
}

function overlaps(a,b) { return a.left<b.right&&a.right>b.left&&a.top<b.bottom&&a.bottom>b.top; }

function resolvePosition(entry,page) {
  const {f,node}=entry;
  const {scale,index}=page;
  const size=screenObjectSize(node.attrs,node.type.name);
  const width=size.boxWidth*scale, height=size.boxHeight*scale;
  const simple=f.simplePosition?.enabled;
  let x=simple?page.paper.left+f.simplePosition.x*scale:axisLocation(referenceBox(entry,f.horizontal.relative,true,page),f.horizontal,true,width,scale,index%2);
  let y=simple?page.paper.top+f.simplePosition.y*scale:axisLocation(referenceBox(entry,f.vertical.relative,false,page),f.vertical,false,height,scale,index%2);
  const cell=f.wrap!=='none'&&layoutCell(entry,page)?.getBoundingClientRect();
  if (cell) {
    x=clamp(x,cell.left,Math.max(cell.left,cell.right-width));
    y=Math.max(y,cell.top);
  }
  return boxRect(x,y,width,height);
}

function positionContour(entry,rect,scale) {
  const squareContour = entry.f.wrap === 'square' && (
    !['paragraph','line','character'].includes(entry.f.vertical.relative) ||
    Boolean(entry.wrapper.closest('.word-positioned-block'))
  );
  if (!contourModes.has(entry.f.wrap) && !squareContour) return null;
  const {f,node,frame}=entry;
  const {attrs}=node;
  const polygon = f.wrap === 'square' ? null : (f.polygon||pictureContour(frame.querySelector('img'),attrs.wordCrop));
  const size=screenObjectSize(attrs,node.type.name);
  const points=projectContour(contourPoints(polygon),attrs,size,rect,scale);
  const distance=Object.fromEntries(objectSides.map(side=>[side,f.distance[side]*scale]));
  const hit=points.map(point=>`${((point.x-rect.left)/scale).toFixed(2)}px ${((point.y-rect.top)/scale).toFixed(2)}px`);
  return {...wrapOutline(points,f.wrap,f.wrapSide,distance),hit:`polygon(evenodd,${hit.join(',')})`};
}

function setStyle(style,key,value) {
  if (style.getPropertyValue(key)!==String(value)) style.setProperty(key,value);
}

function blockFloatOutlines(view) {
  const extras = [];
  view.state.doc.forEach((node, pos) => {
    if (!node.attrs.wordDropCap && !node.attrs.floatingTable) return;
    const dom = view.nodeDOM(pos);
    if (!(dom instanceof HTMLElement)) return;
    const target = node.attrs.floatingTable ? (dom.querySelector('table') || dom) : dom;
    let rect = target.getBoundingClientRect();
    if (node.attrs.wordDropCap) {
      const domBox = dom.getBoundingClientRect();
      const pageForScale = pageGeometry(view, domBox, dom);
      const sc = pageForScale.scale || 1;
      const range = dom.ownerDocument.createRange();
      range.selectNodeContents(dom);
      const glyphRect = range.getBoundingClientRect();
      if (glyphRect.width > 0 && glyphRect.height > 0) {
        const lines = Math.max(1, Number(node.attrs.wordDropCap.lines) || 3);
        let nextEl = dom.nextElementSibling;
        while (nextEl && nextEl.classList?.contains('ai-block-bar')) nextEl = nextEl.nextElementSibling;
        const nextLh = nextEl ? parseFloat(getComputedStyle(nextEl).lineHeight) : NaN;
        const linePx = (Number.isFinite(nextLh) && nextLh > 6 ? nextLh : 20.5) * sc;
        const targetH = Math.max(18 * sc, (lines - 0.15) * linePx);
        rect = boxRect(glyphRect.left, domBox.top, glyphRect.width, targetH);
      }
    }
    if (rect.width <= 1 || rect.height <= 1) return;
    const page = pageGeometry(view, rect, dom);
    const scale = page.scale || 1;
    let dist = { top: 0, right: 6 * scale, bottom: 0, left: 0 };
    if (node.attrs.wordDropCap) {
      const hsPt = Number(node.attrs.wordDropCap.hSpace) || 4.5;
      dist = { top: 0, right: (hsPt * 96 / 72) * scale, bottom: 0, left: 0 };
    } else if (node.attrs.floatingTable) {
      const fp = node.attrs.floatingTable;
      dist = {
        top: ((fp.topFromText ?? 0) / 15) * scale,
        right: ((fp.rightFromText ?? 180) / 15) * scale,
        bottom: ((fp.bottomFromText ?? 72) / 15) * scale,
        left: ((fp.leftFromText ?? 0) / 15) * scale,
      };
    }
    const points = [
      { x: rect.left, y: rect.top },
      { x: rect.left, y: rect.bottom },
      { x: rect.right, y: rect.bottom },
      { x: rect.right, y: rect.top },
    ];
    const side = node.attrs.floatingTable?.tblpXSpec === 'right' ? 'left' : 'bothSides';
    const outline = wrapOutline(points, 'square', side, dist);
    extras.push({
      entry: { pos, wrapper: dom, f: { wrap: 'square', wrapSide: side } },
      page,
      rect,
      cell: null,
      outline,
      syntheticBlockFloat: true,
    });
  });
  return extras;
}

function positionObjects(view) {
  if (!view.dom.offsetWidth || view.composing) return;
  const entries=currentObjects(view).sort((a,b)=>a.f.relativeHeight-b.f.relativeHeight||a.pos-b.pos);
  const known=[];
  const layouts=entries.map((entry,index)=>{
    const page=pageGeometry(view,entry.marker,entry.wrapper);
    let rect=resolvePosition(entry,page);
    const collisionCandidates=known.filter(placed=>placed.index===page.index && (!entry.f.allowOverlap||!placed.overlap))
      .sort((first,second)=>first.rect.top-second.rect.top);
    for (const placed of collisionCandidates) {
      if (!overlaps(rect,placed.rect)) continue;
      rect=boxRect(rect.left,placed.rect.bottom+Math.max(1,entry.f.distance.top)*page.scale,rect.width,rect.height);
    }
    known.push({rect,index:page.index,overlap:entry.f.allowOverlap});
    return {entry,index,page,rect,cell:layoutCell(entry,page),outline:positionContour(entry,rect,page.scale)};
  });
  const blockFloats = blockFloatOutlines(view);
  const {positions,flow}=createWrapFlow(view,[...layouts, ...blockFloats]);
  for (const {entry,index,page,rect,outline,cell} of layouts) {
    const {f,marker,frame}=entry;
    entry.wrapper.classList.toggle('word-contour-positioned',positions.has(entry.pos));
    entry.wrapper.toggleAttribute('data-word-outside-cell',!cell&&Boolean(entry.wrapper.closest('td,th'))&&positions.has(entry.pos));
    if (outline) setStyle(frame.style,'--object-contour-hit',outline.hit);
    const {scale,column}=page;
    const container=cell?.getBoundingClientRect()||column;
    const leftFree=rect.left-container.left;
    const rightFree=container.right-rect.right;
    const float=f.wrapSide==='left'||(f.wrapSide!=='right'&&leftFree>rightFree)?'right':'left';
    const containing=entry.wrapper.getBoundingClientRect();
    setStyle(frame.style,'--object-x',`${Math.round((rect.left-containing.left)/scale)}px`);
    setStyle(frame.style,'--object-y',`${Math.round((rect.top-containing.top)/scale)}px`);
    setStyle(frame.style,'--object-float',float);
    const indent=float==='left'||f.wrap==='topAndBottom' ? rect.left-container.left : container.right-rect.right;
    setStyle(frame.style,'--object-indent',`${Math.round(indent/scale)}px`);
    setStyle(frame.style,'--object-left-indent',`${float==='left'?Math.round(indent/scale-f.distance.left):0}px`);
    setStyle(frame.style,'--object-right-indent',`${float==='right'?Math.round(indent/scale-f.distance.right):0}px`);
    setStyle(frame.style,'--object-flow-top',`${Math.max(0,Math.round((rect.top-marker.top)/scale))}px`);
    setStyle(frame.style,'--object-stack',f.wrap==='none'&&f.behindDoc?index-entries.length:index+1);
  }
  updateWrapFlow(view,flow);
}

function resizeObject(drag, dx, dy, keepRatio) {
  const { handle, size, node }=drag;
  const x=handle.includes('w')?-1:Number(handle.includes('e'));
  const y=handle.includes('n')?-1:Number(handle.includes('s'));
  const rotation=number(node.attrs.rotation,0)*Math.PI/180;
  const cosine=Math.cos(rotation),sine=Math.sin(rotation);
  let width=size.width+x*(dx*cosine+dy*sine);
  let height=size.height+y*(dy*cosine-dx*sine);
  if (keepRatio || x&&y&&node.type.name==='image') {
    const growthX=width/size.width, growthY=height/size.height;
    const growth=Math.abs(growthX-1)>Math.abs(growthY-1)?growthX:growthY;
    const factor=clamp(growth,12/Math.min(size.width,size.height),3200/Math.max(size.width,size.height));
    width=size.width*factor;
    height=size.height*factor;
  }
  width=Math.round(clamp(width,12,3200)*100)/100;
  height=Math.round(clamp(height,12,3200)*100)/100;
  const resized=screenObjectSize({...node.attrs,width,height},node.type.name);
  const halfX=x*(width-size.width)/2, halfY=y*(height-size.height)/2;
  const left=halfX*cosine-halfY*sine+(size.boxWidth-resized.boxWidth)/2;
  const top=halfX*sine+halfY*cosine+(size.boxHeight-resized.boxHeight)/2;
  return {width,height,left,top,boxWidth:resized.boxWidth,boxHeight:resized.boxHeight};
}

function moveObjectAnchor(drag, left, top, attrs) {
  const { entry, page, position }=drag;
  const { f }=entry;
  const updated={...f};
  if (f.simplePosition?.enabled) {
    updated.simplePosition={...f.simplePosition,x:f.simplePosition.x+left,y:f.simplePosition.y+top};
  } else {
    const horizontal=referenceBox(entry,f.horizontal.relative,true,page);
    const vertical=referenceBox(entry,f.vertical.relative,false,page);
    if (Math.abs(left)>.01) updated.horizontal={relative:f.horizontal.relative,offset:(position.left-horizontal.left)/page.scale+left};
    if (Math.abs(top)>.01) updated.vertical={relative:f.vertical.relative,offset:(position.top-vertical.top)/page.scale+top};
  }
  if (f.relativeSize && attrs.width!=null) {
    updated.relativeSize={
      horizontal:attrs.width===drag.size.width ? f.relativeSize.horizontal : null,
      vertical:attrs.height===drag.size.height ? f.relativeSize.vertical : null,
    };
  }
  return objectFloating(updated);
}

/**
 * @brief 计算浮动对象拖动时在网格和参考线上的位置。
 * @param {object} drag 已捕获的纸张、选中对象和对齐参考位置。
 * @param {number} dx 横向移动的文档像素。
 * @param {number} dy 纵向移动的文档像素。
 * @returns {object} 编辑器中的位移和需要显示的对齐位置。
 */
function guidedObjectMove(drag,dx,dy) {
  /// 使用纸张物理坐标定位参考线，统一换算为编辑器的未缩放单位。
  const {grid,page,bounds,guideFrames}=drag;
  if (!grid) return {left:dx,top:dy};
  const locate=(delta,axis,length,pitch,origin)=>{
    const start=bounds[axis]+delta*page.scale;
    const step=pitch*page.scale;
    const rounded=grid.visible||grid.snapHidden?origin+Math.round((start-origin)/step)*step:start;
    let closest=null;
    let correction=5;
    /// 将对象的起边、中点和终边吸附到最近的一条启用的参考线。
    for (const frame of guideFrames) {
      for (const ratio of [0,.5,1]) {
        const target=frame[axis]+frame[length]*ratio;
        for (const edge of [0,.5,1]) {
          const difference=target-start-bounds[length]*edge;
          if (Math.abs(difference)<Math.abs(correction)) {closest=target;correction=difference;}
        }
      }
    }
    return [(closest==null?rounded-bounds[axis]:start+correction-bounds[axis])/page.scale,grid.guides?closest:null];
  };
  const x=grid.marginOrigin?page.margin.left:page.paper.left+grid.originX*10*pixelsPerMillimeter*page.scale;
  const y=grid.marginOrigin?page.margin.top:page.paper.top+grid.originY*10*pixelsPerMillimeter*page.scale;
  const [left,guideX]=locate(dx,'left','width',grid.gridWidth,x);
  const [top,guideY]=locate(dy,'top','height',grid.gridHeight,y);
  return {left,top,guideX,guideY};
}

function bindObjectManipulation(view) {
  const doc=view.dom.ownerDocument;
  const win=doc.defaultView;
  const listeners=new win.AbortController();
  const capture={capture:true,signal:listeners.signal};
  const handles=doc.createElement('span');
  handles.className='word-object-handles';
  handles.contentEditable='false';
  handles.setAttribute('aria-hidden','true');
  for (const handle of ['nw','n','ne','w','e','sw','s','se']) {
    const grip=doc.createElement('span');
    grip.dataset.wordResize=handle;
    handles.append(grip);
  }
  const preview=doc.createElement('div');
  preview.className='word-object-drag-preview';
  preview.setAttribute('aria-hidden','true');
  /// 两条参考线共用拖动会话，按实际落点分别显示。
  const guideX=doc.createElement('div');
  const guideY=doc.createElement('div');
  guideX.className='word-object-guide word-object-guide-x';
  guideY.className='word-object-guide word-object-guide-y';
  guideX.setAttribute('aria-hidden','true');
  guideY.setAttribute('aria-hidden','true');
  let drag;
  let suppressClick;

  function syncHandles() {
    const selection=view.state.selection;
    const node=selection instanceof NodeSelection ? selection.node : null;
    const frame=view.editable&&node&&!node.attrs.hidden&&objectTypes.has(node.type.name)
      ? view.nodeDOM(selection.from)?.querySelector('.word-object-frame') : null;
    if (frame && handles.parentNode!==frame) frame.append(handles);
    else if (!frame) handles.remove();
  }
  function cancel() {
    drag=null;
    preview.remove();
    guideX.remove();
    guideY.remove();
    view.dom.classList.remove('word-object-manipulating');
  }
  function start(event) {
    if (event.button!==0 || !event.isPrimary || !view.editable || event.ctrlKey || event.metaKey || event.altKey) return;
    const frame=event.target.closest('.word-object-frame');
    const wrapper=frame?.closest('[data-word-object]');
    if (!wrapper) return;
    const handle=event.target.closest('[data-word-resize]')?.dataset.wordResize;
    const pos=view.posAtDOM(wrapper,0);
    const node=view.state.doc.nodeAt(pos);
    if (!objectTypes.has(node?.type.name) || view.nodeDOM(pos)!==wrapper) return;
    const f=objectFloating(node.attrs.floating);
    if (!handle && !f) return;
    const marker=wrapper.querySelector('.word-object-anchor').getBoundingClientRect();
    const page=pageGeometry(view,marker,wrapper);
    const bounds=frame.getBoundingClientRect();
    const entry={wrapper,marker,node,f};
    const size=frame.classList.contains('word-object-natural')
      ? screenObjectSize({width:bounds.width/page.scale,height:bounds.height/page.scale},node.type.name)
      : screenObjectSize(node.attrs,node.type.name);
    /// 拖动开始时收集当前页的参考框，缩放和对象位置沿用既有坐标系。
    const configuration=view.dom.closest('[data-word-drawing-grid]')?.dataset.wordDrawingGrid;
    const grid=configuration?JSON.parse(configuration):null;
    const guideFrames=[];
    if (grid?.guides) {
      if (grid.pageGuides) guideFrames.push(page.paper);
      if (grid.marginGuides) guideFrames.push(page.margin);
      const paragraph=wrapper.closest('p,h1,h2,h3,h4,h5,h6');
      if (grid.paragraphGuides&&paragraph) guideFrames.push(paragraph.getBoundingClientRect());
    }
    if (grid?.objectSnap) {
      for (const peer of view.dom.querySelectorAll('[data-word-object]:not([data-word-wrap="inline"]) > .word-object-frame')) {
        if (peer===frame || peer.closest('[hidden]')) continue;
        const rect=peer.getBoundingClientRect();
        if (rect.width&&rect.height&&rect.top>=page.paper.top&&rect.top<page.paper.bottom) guideFrames.push(rect);
      }
    }
    drag={id:event.pointerId,x:event.clientX,y:event.clientY,pos,node,entry,handle,page,bounds,size,position:f&&resolvePosition(entry,page),grid,guideFrames};
    if (handle) event.preventDefault();
  }
  function move(event) {
    if (!drag || drag.id!==event.pointerId) return;
    const { page, bounds, handle }=drag;
    const dx=(event.clientX-drag.x)/page.scale,dy=(event.clientY-drag.y)/page.scale;
    if (!drag.result && Math.hypot(dx,dy)*page.scale<3) return;
    event.preventDefault();
    /// 拖动浮动对象时应用参考线，调整尺寸继续沿用原有的纵横比规则。
    const result=handle?resizeObject(drag,dx,dy,event.shiftKey):guidedObjectMove(drag,dx,dy);
    drag.result=result;
    preview.style.left=`${bounds.left+result.left*page.scale}px`;
    preview.style.top=`${bounds.top+result.top*page.scale}px`;
    preview.style.width=`${result.boxWidth!=null?result.boxWidth*page.scale:bounds.width}px`;
    preview.style.height=`${result.boxHeight!=null?result.boxHeight*page.scale:bounds.height}px`;
    if (!preview.isConnected) {
      doc.body.append(preview);
      view.dom.classList.add('word-object-manipulating');
    }
    /// 参考线覆盖当前纸张范围，并随落点即时更新。
    if (result.guideX==null) guideX.remove();
    else {
      Object.assign(guideX.style,{left:`${result.guideX}px`,top:`${page.paper.top}px`,height:`${page.paper.height}px`});
      if (!guideX.isConnected) doc.body.append(guideX);
    }
    if (result.guideY==null) guideY.remove();
    else {
      Object.assign(guideY.style,{left:`${page.paper.left}px`,top:`${result.guideY}px`,width:`${page.paper.width}px`});
      if (!guideY.isConnected) doc.body.append(guideY);
    }
  }
  function finish(event) {
    if (!drag || drag.id!==event.pointerId) return;
    if (drag.result) move(event);
    const current=drag;
    cancel();
    if (!current.result) return;
    const { node,pos,entry,result,handle }=current;
    if (!view.editable || view.state.doc.nodeAt(pos)!==node) return;
    event.preventDefault();
    suppressClick=node.attrs.objectId;
    win.setTimeout(()=>{suppressClick=null;},0);
    const moved=Math.abs(result.left)>.01 || Math.abs(result.top)>.01;
    const resized=handle && (result.width!==current.size.width || result.height!==current.size.height);
    if (!moved && !resized) return;
    const attrs=handle?{width:result.width,height:result.height}:{};
    if (entry.f) attrs.floating=moveObjectAnchor(current,result.left,result.top,attrs);
    const tx=closeHistory(view.state.tr).setMeta('skipRevision',true);
    for (const [name,value] of Object.entries(attrs)) {
      if (value!==node.attrs[name]) tx.setNodeAttribute(pos,name,value);
    }
    view.dispatch(tx.setSelection(NodeSelection.create(tx.doc,pos)));
    view.focus();
  }
  view.dom.addEventListener('pointerdown',start,capture);
  view.dom.addEventListener('dragstart',event=>{if (drag) event.preventDefault();},capture);
  view.dom.addEventListener('click',event=>{
    if (suppressClick && event.target.closest('[data-object-id]')?.dataset.objectId===suppressClick) {
      event.preventDefault();
      event.stopPropagation();
    }
  },capture);
  doc.addEventListener('pointermove',move,capture);
  doc.addEventListener('pointerup',finish,capture);
  doc.addEventListener('pointercancel',event=>{if (drag?.id===event.pointerId) cancel();},capture);
  doc.addEventListener('keydown',event=>{
    if (drag && event.key==='Escape') {
      event.preventDefault();
      event.stopPropagation();
      cancel();
    }
  },capture);
  win.addEventListener('blur',cancel,capture);
  syncHandles();
  return {syncHandles,destroy(){listeners.abort();cancel();handles.remove();}};
}

export function objectGeometry(editor,pos) {
  const wrapper=editor.view.nodeDOM(pos);
  const marker=wrapper?.querySelector?.('.word-object-anchor')?.getBoundingClientRect();
  const rect=wrapper?.querySelector?.('.word-object-frame')?.getBoundingClientRect();
  if (!marker||!rect) return null;
  const page=pageGeometry(editor.view,marker,wrapper);
  const {paper,scale,index}=page;
  return {left:(rect.left-paper.left)/scale,top:(rect.top-paper.top)/scale,width:rect.width/scale,height:rect.height/scale,index,scale};
}

export function copyObjectLayout(source,destination) {
  const copiedFlow=copyWrapFlow(source,destination);
  const live=Array.from(source.querySelectorAll('[data-word-object]')).filter(element=>!element.closest('.word-table-repeat-row'));
  for (const [index,element] of Array.from(destination.querySelectorAll('[data-word-object]')).entries()) {
    const frame=element.querySelector('.word-object-frame');
    const old=live[index]?.querySelector('.word-object-frame');
    if (!frame||!old||live[index].dataset.wordObject!==element.dataset.wordObject) continue;
    if (copiedFlow && live[index].classList.contains('word-contour-positioned')) element.classList.add('word-contour-positioned');
    for (const key of measuredStyles) {
      const value=old.style.getPropertyValue(key);
      if (value) frame.style.setProperty(key,value);
    }
  }
}

export const WordObjectLayout = Extension.create({
  name:'wordObjectLayout',
  addProseMirrorPlugins() {
    return [new Plugin({
      ...wrapFlowPlugin,
      appendTransaction(transactions,_old,state) {
        if (!transactions.some(transaction=>transaction.docChanged)) return null;
        const ids=new Set();
        const change=state.tr.setMeta('addToHistory',false).setMeta('skipRevision',true);
        state.doc.descendants((node,pos)=>{
          if (!objectTypes.has(node.type.name)) return;
          const prior=node.attrs.objectId;
          if (!prior||ids.has(prior)) {
            const objectId=crypto.randomUUID();
            change.setNodeMarkup(pos,undefined,{...node.attrs,objectId});
            ids.add(objectId);
          } else ids.add(prior);
          return false;
        });
        return change.docChanged?change:null;
      },
      view(view) {
        const win=view.dom.ownerDocument.defaultView;
        const manipulation=bindObjectManipulation(view);
        let pending;
        const schedule=()=>{
          if (pending) return;
          pending=win.requestAnimationFrame(()=>{pending=null;positionObjects(view);});
        };
        const observer=new ResizeObserver(schedule);
        observer.observe(view.dom);
        view.dom.addEventListener('load',schedule,true);
        view.dom.addEventListener('compositionend',schedule);
        win.addEventListener('resize',schedule);
        schedule();
        return {update(){manipulation.syncHandles();schedule();},destroy(){
          manipulation.destroy();
          observer.disconnect();
          view.dom.removeEventListener('load',schedule,true);
          view.dom.removeEventListener('compositionend',schedule);
          win.removeEventListener('resize',schedule);
          if (pending) win.cancelAnimationFrame(pending);
        }};
      },
    })];
  },
});
