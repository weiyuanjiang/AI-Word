import { colorIsValid, paragraph, textNode } from './model.js';
import { all, attr, child, children, elements, esc, float } from './word-xml.js';

const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const WP14 = 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const pixel = 9525;
const sides = { top: 'T', right: 'R', bottom: 'B', left: 'L' };
const horizontalRef = new Set(['character', 'column', 'insideMargin', 'leftMargin', 'margin', 'outsideMargin', 'page', 'rightMargin']);
const verticalRef = new Set(['bottomMargin', 'insideMargin', 'line', 'margin', 'outsideMargin', 'page', 'paragraph', 'topMargin']);
const sizeRef = new Set(['fromMargin', 'insideMargin', 'outsideMargin', 'bottomMargin', 'leftMargin', 'rightMargin', 'topMargin', 'margin', 'page']);
const horizontalAlignment = new Set(['center', 'inside', 'left', 'outside', 'right']);
const verticalAlignment = new Set(['bottom', 'center', 'inside', 'outside', 'top']);
const wrapKinds = { none:'wrapNone', square:'wrapSquare', tight:'wrapTight', through:'wrapThrough', topAndBottom:'wrapTopAndBottom' };
const wrapSides = new Set(['bothSides', 'left', 'right', 'largest']);
const flag = (value, fallback = false) => value == null ? fallback : ['1', 'true', 'on', 't'].includes(String(value));
const bits = value => value ? 1 : 0;
const numeric = (value, fallback = 0, min = -2147483648, max = 2147483647) => Math.max(min, Math.min(max, Math.round(float(value) ?? fallback)));
const emu = (value, min = -2147483648, max = 2147483647) => numeric((float(value) ?? 0) * pixel, 0, min, max);
const pixels = value => float(value) == null ? null : Number(value) / pixel;

function readSides(node, key) {
  return Object.fromEntries(Object.entries(sides).map(([side, suffix]) => [side, pixels(attr(node, key(suffix)))])
    .filter(([, value]) => value != null));
}

function position(node, axis) {
  const relative = attr(node, 'relativeFrom');
  const chosen = child(node, 'align')?.textContent.trim();
  const offset = pixels(child(node, 'posOffset')?.textContent);
  const percentage = float(elements(node).find(item => item.localName.startsWith('pctPos'))?.textContent);
  const validReference = axis === 'H' ? horizontalRef : verticalRef;
  return {
    relative: validReference.has(relative) ? relative : axis === 'H' ? 'column' : 'paragraph',
    ...(chosen ? { align:chosen } : percentage != null ? { percent:percentage / 1000 } : { offset:offset ?? 0 }),
  };
}

function wrapPolygon(node) {
  const polygon = child(node, 'wrapPolygon');
  if (!polygon) return undefined;
  const point = item => ({ x:numeric(attr(item, 'x')), y:numeric(attr(item, 'y')) });
  return { edited:flag(attr(polygon, 'edited')), start:point(child(polygon, 'start')), points:children(polygon, 'lineTo').slice(0,4096).map(point) };
}

function relativeSize(anchor, suffix) {
  const item = child(anchor, `sizeRel${suffix}`);
  const relative = attr(item, 'relativeFrom');
  const percent = float(child(item, suffix === 'H' ? 'pctWidth' : 'pctHeight')?.textContent);
  return relative && percent != null ? { relative, percent:percent/1000 } : null;
}

function readAnchor(anchor) {
  const wrap = Object.entries(wrapKinds).find(([,tag]) => child(anchor, tag));
  const wrapNode = wrap && child(anchor, wrap[1]);
  const anchorDistance = readSides(anchor, suffix => `dist${suffix}`);
  const wrapDistance = readSides(wrapNode, suffix => `dist${suffix}`);
  const simple = child(anchor, 'simplePos');
  const horizontalSize = relativeSize(anchor, 'H');
  const verticalSize = relativeSize(anchor, 'V');
  return {
    horizontal: position(child(anchor, 'positionH'), 'H'), vertical: position(child(anchor, 'positionV'), 'V'),
    wrap: wrap?.[0] || 'none', wrapSide: attr(wrapNode, 'wrapText') || 'bothSides',
    distance: { top:0, right:0, bottom:0, left:0, ...anchorDistance, ...wrapDistance },
    behindDoc: flag(attr(anchor,'behindDoc')), relativeHeight:numeric(attr(anchor,'relativeHeight'),0,0,4294967295),
    allowOverlap:flag(attr(anchor,'allowOverlap'),true), layoutInCell:flag(attr(anchor,'layoutInCell'),true), locked:flag(attr(anchor,'locked')),
    effectExtent: readSides(child(anchor,'effectExtent'), suffix => suffix.toLowerCase()),
    simplePosition: { enabled:flag(attr(anchor,'simplePos')), x:pixels(attr(simple,'x')) ?? 0, y:pixels(attr(simple,'y')) ?? 0 },
    ...(Object.keys(wrapDistance).length ? { anchorDistance, wrapDistance } : {}),
    ...(wrapNode && child(wrapNode,'wrapPolygon') ? { polygon:wrapPolygon(wrapNode) } : {}),
    ...(horizontalSize || verticalSize ? { relativeSize:{ horizontal:horizontalSize, vertical:verticalSize } } : {}),
  };
}

export function readDrawingFrame(drawing) {
  const anchor = child(drawing, 'anchor');
  const container = anchor || child(drawing,'inline');
  const graphic = child(container,'graphic');
  const data = child(graphic,'graphicData');
  /// 同时识别原生图表，确保图表关系进入文档导入流程。
    /// Word 2010 及更新版本的笔迹也使用同一绘图画框。
    const shape = elements(data).find(node => ['pic','wsp','wgp','relIds','chart','chartEx','model3d','contentPart'].includes(node.localName));
  if (!shape) return null;
  const extent = child(container,'extent');
  const props = child(container,'docPr');
  const transform = child(child(shape,shape.localName === 'wgp' ? 'grpSpPr' : 'spPr'),'xfrm');
  return { shape, graphic, attrs:{
    width:pixels(attr(extent,'cx')), height:pixels(attr(extent,'cy')), alt:attr(props,'descr') || '', objectName:attr(props,'name') || '',
    hidden:flag(attr(props,'hidden')), rotation:(float(attr(transform,'rot')) || 0) / 60000,
    flipHorizontal:flag(attr(transform,'flipH')), flipVertical:flag(attr(transform,'flipV')), floating:anchor ? readAnchor(anchor) : null,
  } };
}

function shapeColor(node, theme) {
  const direct = attr(child(node,'srgbClr'));
  const system = attr(child(node,'sysClr'),'lastClr');
  const themed = theme[attr(child(node,'schemeClr'))];
  return /^[a-f0-9]{6}$/i.test(direct || system || '') ? `#${direct || system}` : colorIsValid(themed) ? themed : null;
}

const SUPPORTED_SHAPE_TYPES = new Set([
  'rect', 'roundRect', 'ellipse', 'diamond', 'parallelogram', 'chevron', 'homePlate', 'can',
  'flowChartProcess', 'flowChartAlternateProcess', 'flowChartDecision', 'flowChartInputOutput',
  'flowChartPredefinedProcess', 'flowChartTerminator', 'flowChartMagneticDisk',
  'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'line', 'straightConnector1',
]);

export function drawingTextBox(shape, theme) {
  const shapeProps = child(shape,'spPr');
  if (!shapeProps) return null;
  const body = child(shape,'bodyPr');
  const outline = child(shapeProps,'ln');
  const box = child(child(shape,'txbx'),'txbxContent');
  const prst = attr(child(shapeProps, 'prstGeom'), 'prst') || 'rect';
  const shapeType = SUPPORTED_SHAPE_TYPES.has(prst) ? prst : 'rect';
  const dashVal = attr(child(outline, 'prstDash'), 'val') || '';
  const borderStyle = /dot/i.test(dashVal) ? 'dotted' : /dash/i.test(dashVal) ? 'dashed' : 'solid';
  const headType = attr(child(outline, 'headEnd'), 'type') || 'none';
  const tailType = attr(child(outline, 'tailEnd'), 'type') || 'none';
  const headEnd = ['triangle', 'arrow', 'stealth'].includes(headType) ? 'triangle' : headType === 'oval' ? 'oval' : 'none';
  const tailEnd = ['triangle', 'arrow', 'stealth'].includes(tailType) ? 'triangle' : tailType === 'oval' ? 'oval' : 'none';
  const noFill = Boolean(child(shapeProps, 'noFill'));
  const noStroke = Boolean(child(outline, 'noFill'));
  const padding = { top:4.8, right:9.6, bottom:4.8, left:9.6 };
  if (body) {
    for (const [side,suffix] of Object.entries(sides)) padding[side] = pixels(attr(body,`${suffix.toLowerCase()}Ins`)) ?? padding[side];
  }
  const verticalAlign = ({ctr:'center',b:'bottom'})[attr(body,'anchor')] || 'top';
  return { box, attrs:{
    shapeType,
    borderStyle,
    headEnd,
    tailEnd,
    noTextBox: !box,
    fill: noFill ? 'transparent' : shapeColor(child(shapeProps,'solidFill'),theme),
    borderColor: noStroke ? 'transparent' : shapeColor(child(outline,'solidFill'),theme),
    borderWidth: noStroke ? 0 : (pixels(attr(outline,'w')) ?? 1),
    padding, verticalAlign,
  } };
}

export function vmlLength(value, fallback = 0, scaleWithoutUnit = 1) {
  const matched = String(value ?? '').trim().match(/^(-?(?:\d+(?:\.\d*)?|\.\d+))(px|pt|in|cm|mm)?$/i);
  if (!matched) return fallback;
  const scale = {px:1,pt:96/72,in:96,cm:96/2.54,mm:96/25.4}[matched[2]?.toLowerCase()] ?? scaleWithoutUnit;
  return Number(matched[1]) * scale;
}

function vmlColor(value) {
  const raw = String(value || '').toLowerCase();
  if (colorIsValid(raw)) return raw.toUpperCase();
  if (/^#[0-9a-f]{3}$/i.test(raw)) return `#${[...raw.slice(1)].map(character=>character.repeat(2)).join('').toUpperCase()}`;
  return { white:'#FFFFFF', window:'#FFFFFF', black:'#000000', windowtext:'#000000' }[raw] || null;
}

export function vmlStyle(shape) {
  return Object.fromEntries(String(attr(shape,'style') || '').split(';').map(part=>part.split(':',2).map(part=>part.trim())).filter(part=>part.length===2));
}

export function vmlObjectFrame(shape,style=vmlStyle(shape)) {
  const wrap = child(shape,'wrap');
  const horizontal = style['mso-position-horizontal-relative'] || attr(wrap,'anchorx');
  const vertical = style['mso-position-vertical-relative'] || attr(wrap,'anchory');
  const hAlign = style['mso-position-horizontal'];
  const vAlign = style['mso-position-vertical'];
  const layout = style.position === 'absolute' || style.position === 'relative';
  const geometry = attr(wrap,'type') || style['mso-wrap-style'];
  const wrapType = ({topAndBottom:'topAndBottom',topandbottom:'topAndBottom',square:'square',tight:'tight',through:'through',none:'none'})[geometry] || 'none';
  const wrapSide = ({both:'bothSides',left:'left',right:'right',largest:'largest'})[attr(wrap,'side')] || 'bothSides';
  const distance = Object.fromEntries(Object.keys(sides).map(side => [side,vmlLength(style[`mso-wrap-distance-${side}`])]));
  const zIndex = numeric(style['z-index']);
  const floating = layout ? {
    horizontal:{ relative:horizontalRef.has(horizontal) ? horizontal : horizontal === 'text' ? 'character' : 'column',
      ...(horizontalAlignment.has(hAlign) ? {align:hAlign} : {offset:vmlLength(style['margin-left'] ?? style.left)}) },
    vertical:{ relative:verticalRef.has(vertical) ? vertical : 'paragraph',
      ...(verticalAlignment.has(vAlign) ? {align:vAlign} : {offset:vmlLength(style['margin-top'] ?? style.top)}) },
    wrap:wrapType, wrapSide, distance, behindDoc:zIndex < 0, relativeHeight:Math.max(0,zIndex), allowOverlap:true, layoutInCell:true, locked:false,
  } : null;
  const flips=String(style.flip||'').split(/\s+/);
  return {
    width:vmlLength(style.width,180), height:vmlLength(style.height,80), rotation:float(style.rotation) || 0,
    flipHorizontal:flips.includes('x'), flipVertical:flips.includes('y'),
    alt:attr(shape,'alt') || '', objectName:attr(shape,'id') || '', hidden:style.visibility === 'hidden',
    floating,
  };
}

export function vmlTextBox(pict) {
  const shape = child(pict,'textbox') ? pict : elements(pict).find(node => ['shape','rect','roundrect','oval'].includes(node.localName) && child(node,'textbox'));
  const textbox = child(shape,'textbox');
  const box = child(textbox,'txbxContent');
  if (!box) return null;
  const style = vmlStyle(shape);
  const inset = String(attr(textbox,'inset') || '').split(',');
  return { box, attrs:{
    ...vmlObjectFrame(shape,style),
    fill:flag(attr(shape,'filled'),true) ? vmlColor(attr(shape,'fillcolor')) || '#FFFFFF' : null,
    borderColor:flag(attr(shape,'stroked'),true) ? vmlColor(attr(shape,'strokecolor')) || '#000000' : null,
    borderWidth:vmlLength(attr(shape,'strokeweight'),1), verticalAlign:({middle:'center',bottom:'bottom'})[style['v-text-anchor']] || 'top',
    padding:{ left:vmlLength(inset[0],9.6), top:vmlLength(inset[1],4.8), right:vmlLength(inset[2],9.6), bottom:vmlLength(inset[3],4.8) },
  } };
}

export function objectSize(attrs) {
  const isLine = ['line', 'straightConnector1'].includes(attrs?.shapeType);
  return {
    width: emu(float(attrs.width) ?? (isLine ? 0 : 240), isLine ? 0 : 1),
    height: emu(float(attrs.height) ?? (isLine ? 0 : 180), isLine ? 0 : 1),
  };
}

export function objectTransform(attrs, { width,height }, { inGroup = false, inside = '' } = {}) {
  const rotation = numeric((Number(attrs.rotation) || 0) * 60000);
  const settings = `${rotation ? ` rot="${rotation}"` : ''}${attrs.flipHorizontal ? ' flipH="1"' : ''}${attrs.flipVertical ? ' flipV="1"' : ''}`;
  const position = inGroup ? attrs.groupPosition : null;
  return `<a:xfrm${settings}><a:off x="${emu(position?.x)}" y="${emu(position?.y)}"/><a:ext cx="${width}" cy="${height}"/>${inside}</a:xfrm>`;
}

function writePosition(value, axis) {
  const relatives = axis === 'H' ? horizontalRef : verticalRef;
  const alignments = axis === 'H' ? horizontalAlignment : verticalAlignment;
  const relative = relatives.has(value?.relative) ? value.relative : axis === 'H' ? 'column' : 'paragraph';
  const percentage = axis === 'H' ? 'pctPosHOffset' : 'pctPosVOffset';
  const choice = alignments.has(value?.align) ? `<wp:align>${value.align}</wp:align>` : float(value?.percent) != null && float(value?.offset) == null ?
    `<wp14:${percentage}>${numeric(value.percent*1000)}</wp14:${percentage}>` : `<wp:posOffset>${emu(value?.offset)}</wp:posOffset>`;
  return `<wp:position${axis} relativeFrom="${relative}">${choice}</wp:position${axis}>`;
}

function writeRelativeSize(value, axis) {
  if (!sizeRef.has(value?.relative) || float(value.percent) == null) return '';
  const tag = axis === 'H' ? 'pctWidth' : 'pctHeight';
  return `<wp14:sizeRel${axis} relativeFrom="${value.relative}"><wp14:${tag}>${numeric(value.percent*1000)}</wp14:${tag}></wp14:sizeRel${axis}>`;
}

function writePolygon(polygon) {
  const initial = {x:0,y:0};
  const outline = [{x:0,y:21600},{x:21600,y:21600},{x:21600,y:0},initial];
  const point = (name, item) => `<wp:${name} x="${numeric(item?.x)}" y="${numeric(item?.y)}"/>`;
  const points = Array.isArray(polygon?.points) && polygon.points.length ? polygon.points.slice(0,4096) : outline;
  return `<wp:wrapPolygon edited="${bits(polygon?.edited)}">${point('start',polygon?.start || initial)}${points.map(item=>point('lineTo',item)).join('')}</wp:wrapPolygon>`;
}

function writeWrap(floating) {
  const wrap = Object.hasOwn(wrapKinds,floating.wrap) ? floating.wrap : 'square';
  if (wrap === 'none') return '<wp:wrapNone/>';
  const side = wrapSides.has(floating.wrapSide) ? floating.wrapSide : 'bothSides';
  const supportedSides = wrap === 'topAndBottom' ? ['top','bottom'] : wrap === 'square' ? Object.keys(sides) : ['left','right'];
  const distance = supportedSides.filter(key=>float(floating.wrapDistance?.[key])!=null)
    .map(key=>` dist${sides[key]}="${emu(floating.distance?.[key] ?? floating.wrapDistance[key],0,4294967295)}"`).join('');
  const settings = distance + (wrap === 'topAndBottom' ? '' : ` wrapText="${side}"`);
  if (wrap === 'square' || wrap === 'topAndBottom') return `<wp:${wrapKinds[wrap]}${settings}/>`;
  return `<wp:${wrapKinds[wrap]}${settings}>${writePolygon(floating.polygon)}</wp:${wrapKinds[wrap]}>`;
}

function writeEffect(effect) {
  return `<wp:effectExtent${Object.entries(sides).map(([side,suffix])=>` ${suffix.toLowerCase()}="${emu(effect?.[side])}"`).join('')}/>`;
}

export function wrapDrawing(attrs, id, size, graphic) {
  const name = esc(attrs.objectName || `${attrs.alt || '对象'} ${id}`);
  const extent = `<wp:extent cx="${size.width}" cy="${size.height}"/>`;
  const properties = `<wp:docPr id="${id}" name="${name}"${attrs.alt ? ` descr="${esc(attrs.alt)}"` : ''}${attrs.hidden ? ' hidden="1"' : ''}/>`;
  const inner = `${properties}<wp:cNvGraphicFramePr/>${graphic}`;
  const f = attrs.floating;
  if (!f) return `<w:drawing><wp:inline xmlns:wp="${WP}">${extent}${inner}</wp:inline></w:drawing>`;
  const gap = Object.entries(sides).map(([key,suffix]) => {
    const fromWrap = float(f.wrapDistance?.[key]);
    const unchanged = fromWrap != null && fromWrap === float(f.distance?.[key]);
    return ` dist${suffix}="${emu(unchanged ? f.anchorDistance?.[key] : f.distance?.[key],0,4294967295)}"`;
  }).join('');
  const simple = f.simplePosition;
  const attributes = `simplePos="${bits(simple?.enabled)}" relativeHeight="${numeric(f.relativeHeight,251658240,0,4294967295)}" behindDoc="${bits(f.behindDoc)}" locked="${bits(f.locked)}" layoutInCell="${bits(f.layoutInCell ?? true)}" allowOverlap="${bits(f.allowOverlap ?? true)}"`;
  const coordinates = `<wp:simplePos x="${emu(simple?.x)}" y="${emu(simple?.y)}"/>${writePosition(f.horizontal,'H')}${writePosition(f.vertical,'V')}`;
  const relative = writeRelativeSize(f.relativeSize?.horizontal,'H') + writeRelativeSize(f.relativeSize?.vertical,'V');
  return `<w:drawing><wp:anchor xmlns:wp="${WP}" xmlns:wp14="${WP14}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="wp14"${gap} ${attributes}>${coordinates}${extent}${writeEffect(f.effectExtent)}${writeWrap(f)}${inner}${relative}</wp:anchor></w:drawing>`;
}

export function writeDrawingTextBoxShape(attrs, id, content, { inGroup = false } = {}) {
  const size = objectSize(attrs);
  const rawShape = SUPPORTED_SHAPE_TYPES.has(attrs.shapeType) ? attrs.shapeType : 'rect';
  const isLine = rawShape === 'line' || rawShape === 'straightConnector1';
  const solid = value => colorIsValid(value) ? `<a:solidFill><a:srgbClr val="${value.slice(1).toUpperCase()}"/></a:solidFill>` : '<a:noFill/>';
  const fill = isLine ? '' : solid(attrs.fill);
  const strokeWidth = float(attrs.borderWidth) ?? 1;
  const hasStroke = colorIsValid(attrs.borderColor) && strokeWidth > 0;
  const dashXml = hasStroke && attrs.borderStyle === 'dashed'
    ? '<a:prstDash val="dash"/>'
    : hasStroke && attrs.borderStyle === 'dotted'
      ? '<a:prstDash val="sysDot"/>'
      : '';
  const endTag = (tag, kind) => (hasStroke && ['triangle', 'oval'].includes(kind))
    ? `<a:${tag} type="${kind}" w="med" len="med"/>`
    : '';
  const border = `<a:ln${hasStroke ? ` w="${emu(strokeWidth, 0)}"` : ''}>${hasStroke ? solid(attrs.borderColor) : '<a:noFill/>'}${dashXml}${endTag('headEnd', attrs.headEnd)}${endTag('tailEnd', attrs.tailEnd)}</a:ln>`;
  const vertical = ({center:'ctr',bottom:'b'})[attrs.verticalAlign] || 't';
  const inset = Object.entries(sides).map(([key,suffix])=>` ${suffix.toLowerCase()}Ins="${emu(float(attrs.padding?.[key]) ?? (['left','right'].includes(key) ? 9.6 : 4.8),0)}"`).join('');
  const nonVisual = inGroup ? `<wps:cNvPr id="${id}" name="${esc(attrs.objectName || (isLine ? `连接线 ${id}` : `形状 ${id}`))}"${attrs.alt ? ` descr="${esc(attrs.alt)}"` : ''}${attrs.hidden ? ' hidden="1"' : ''}/>` : '';
  const avLst = rawShape === 'roundRect' ? '<a:avLst><a:gd name="adj" fmla="val 14000"/></a:avLst>' : '<a:avLst/>';
  const omitTxbx = isLine || (attrs.noTextBox && !String(attrs.text || '').trim());
  const cNvSpPr = omitTxbx || rawShape !== 'rect' ? '<wps:cNvSpPr/>' : '<wps:cNvSpPr txBox="1"/>';
  const txbxXml = omitTxbx ? '' : `<wps:txbx><w:txbxContent>${content || '<w:p/>'}</w:txbxContent></wps:txbx>`;
  const bodyPrXml = omitTxbx
    ? '<wps:bodyPr/>'
    : `<wps:bodyPr rot="0" vert="horz" wrap="square"${inset} anchor="${vertical}"><a:noAutofit/></wps:bodyPr>`;
  return `<wps:wsp xmlns:wps="${WPS}">${nonVisual}${cNvSpPr}<wps:spPr>${objectTransform(attrs,size,{inGroup})}<a:prstGeom prst="${rawShape}">${avLst}</a:prstGeom>${fill}${border}</wps:spPr>${txbxXml}${bodyPrXml}</wps:wsp>`;
}

export function writeDrawingTextBox(attrs, id, content) {
  const size = objectSize(attrs);
  const shape = writeDrawingTextBoxShape(attrs,id,content);
  const graphic = `<a:graphic xmlns:a="${A}"><a:graphicData uri="${WPS}">${shape}</a:graphicData></a:graphic>`;
  return wrapDrawing(attrs,id,size,graphic);
}

export function textBoxContent(attrs) {
  const text = String(attrs.text || '');
  const lines = text.split(/\r\n|\r|\n/);
  const original = Array.isArray(attrs.wordContent) ? attrs.wordContent : [];
  if (attrs.wordBaselineText === text && original.length) return original;
  const baseline = String(attrs.wordBaselineText || '').split('\n');
  if (baseline.length !== original.length || !original.every(node=>node.type === 'paragraph' || node.type === 'heading')) {
    return lines.map(line=>paragraph(line));
  }
  let prefix = 0;
  let suffix = 0;
  while (prefix < lines.length && lines[prefix] === baseline[prefix]) prefix++;
  while (suffix < lines.length - prefix && suffix < baseline.length - prefix && lines.at(-1-suffix) === baseline.at(-1-suffix)) suffix++;
  return lines.map((line,index)=>{
    const corresponding = index >= lines.length - suffix ? baseline.length - (lines.length-index) : index;
    if (index < prefix || index >= lines.length - suffix) return original[corresponding];
    const template = original[corresponding];
    if (!template || corresponding >= baseline.length - suffix) return paragraph(line);
    const spans = template.content || [];
    const style = spans.length === 1 && spans[0].type === 'text' ? spans[0].marks?.filter(mark=>!['revision','commentAnchor','link'].includes(mark.type)) : [];
    return { ...template, content:line ? [textNode(line,style)] : [] };
  });
}
