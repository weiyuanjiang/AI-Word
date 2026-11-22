/**
 * @file chart-icons.js
 * @brief 以独立矢量绘制图表类型和子类型的图库图标。
 */

/** @brief 使用图表图库的白、蓝、灰和深色坐标轴。 */
const pale='#d8eafa',blue='#80b9e4',dark='#393939',gray='#d2d2d0',white='#fff';
const path=(points,fill='none',line=dark)=>`<path d="${points}" fill="${fill}" stroke="${line}" stroke-width="1.18" stroke-linejoin="round"/>`;
const rect=(x,y,w,h,fill,line=dark)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${fill}" stroke="${line}" stroke-width="1.02"/>`;
const dot=(x,y,r=2.2,fill=blue)=>`<circle cx="${x}" cy="${y}" r="${r}" fill="${fill}" stroke="${dark}" stroke-width=".8"/>`;
const axes=path('M5.5 3v40.5h40');

/**
 * @brief 分别绘制簇状、堆积、百分比及立体柱形的图库图例。
 * @param {object} spec 图表类型和分组方式。
 * @returns {string} 柱形或条形图的矢量轮廓。
 */
function columnIcon(spec) {
  /// 二维子类型分别显示四列或两组堆积柱，立体模板添加斜向侧面。
  const axis=spec.depth?path('M5.5 3v32L1.5 43.5m4-8.5h39m-39 0L1.5 43.5h39'):axes;
  const clustered=spec.grouping==='clustered'&&!spec.depth
    ? [[9,15,7,blue],[17,24,5,white],[25,20,5,'#b1b1af'],[33,7,8,gray]]
    : [[10,17,10,blue],[27,spec.grouping==='percentStacked'?8:9,10,gray]];
  const stacked=['stacked','percentStacked'].includes(spec.grouping);
  const floor=spec.depth?42:43.5;
  const blocks=spec.depthAxis?[[8,13,6,white],[20,7,6,blue],[32,10,6,blue]]:
    spec.depth&&spec.grouping==='clustered'?[[9,15,7,blue],[21,11,7,white],[33,19,7,gray]]:clustered;
  const columns=blocks.map(([x,y,w,fill],index)=>{
    /// 对前后系列绘制连续边线，百分比堆积的顶端始终处在同一水平线。
    const top=spec.grouping==='percentStacked'?8:y;
    const face=spec.depth?path(`M${x} ${top}l4-4h${w}l-4 4z`,pale)+
      path(`M${x+w} ${top}l4-4v${floor-top}l-4 4z`,index===0?'#568ebb':'#a8afb4'):'';
    const cutoff=stacked?(index===0?29:26):floor;
    return face+rect(x,top,w,cutoff-top,fill)+(stacked?rect(x,cutoff,w,floor-cutoff,white):'');
  }).join('');
  /// 条形图保留各组分布，并把直角坐标轴转到水平方向。
  return spec.type==='bar'?`<g transform="translate(0 49) rotate(-90)">${axis+columns}</g>`:axis+columns;
}

/**
 * @brief 绘制折线、面积及标记变体。
 * @param {object} spec 折线或面积图的分组与标记设置。
 * @returns {string} 图表数据线及区域。
 */
function lineIcon(spec) {
  /// 以不同顶点表现累积、百分比以及普通系列。
  const profiles={
    standard:[[8,31],[17,15],[28,25],[42,10]],
    stacked:[[8,32],[17,21],[28,17],[42,8]],
    percentStacked:[[8,19],[17,15],[28,17],[42,11]],
  };
  const plot=profiles[spec.grouping]||profiles.standard;
  const secondary=plot.map(([x,y],i)=>[x,Math.min(39,y+6+i*2)]);
  const d=points=>points.map(([x,y],i)=>`${i?'L':'M'}${x} ${y}`).join('');
  const area=spec.type==='area';
  /// 面积图先绘制远侧系列，折线图显示独立数据标记。
  return (spec.depth?path('M5.5 3v35l-3 5h39l4-5H5.5'):axes)+
    path(d(secondary)+(area?'V43H8Z':''),area?gray:'none','#7c7d7d')+
    path(d(plot)+(area?'V43H8Z':''),area?pale:'none','#2a739d')+
    (spec.markers?plot.map(([x,y])=>dot(x,y,1.6)).join(''):'')+
    (spec.depth?path('M10 35l10-18 11 5 12-14','none','#739cb8'):'');
}

/**
 * @brief 绘制散点、曲线和气泡的相互独立的图例。
 * @param {object} spec 散点图的连接方式或气泡深度。
 * @returns {string} 适配图表类型的矢量图形。
 */
function scatterIcon(spec) {
  /// 数据点的位置在有线与无线变体之间保持稳定。
  const nodes=[[10,34],[18,24],[27,28],[38,13],[42,8]];
  if (spec.type==='bubble') {
    const bubble=dot(12,33,4)+dot(23,24,6,pale)+dot(38,14,8);
    return axes+bubble+(spec.bubble3D?path('M34 13c.5-2.7 2-3.9 4.7-4.1m-18 15c.6-2 1.8-2.8 3.1-3','none',white):'');
  }
  const curves=spec.smooth?'M10 34Q14 25 18 24T27 28Q32 31 38 13l4-5':'M10 34l8-10 9 4 11-15 4-5';
  return axes+(spec.scatterStyle==='marker'?'':path(curves,'none','#25638c'))+
    (spec.markers?nodes.map(([x,y],i)=>dot(x,y,i%2?1.7:2.1,i%2?gray:blue)).join(''):'');
}

/**
 * @brief 在 48 单位坐标中绘制不同种类的数据图形。
 * @param {object} spec 已定义的图表类型。
 * @returns {string} 图标内部的 SVG 图形。
 */
function chartShape(spec) {
  /// 常用类型的图库图例保持与其子类型语义一致。
  if (spec.type==='column'||spec.type==='bar') return columnIcon(spec);
  if (spec.type==='line'||spec.type==='area') return lineIcon(spec);
  if (spec.type==='scatter'||spec.type==='bubble') return scatterIcon(spec);
  if (spec.type==='waterfall') return axes+rect(8,25,9,16,gray)+rect(18,15,9,10,pale)+rect(28,15,8,13,gray)+rect(36,6,8,35,blue)+path('M17 25h1m9-10h1m8 13h1');
  /// 着色地图使用原生图库中的灰色地图面和白色行政区分界。
  if (spec.type==='map') return rect(4,7,40,34,'#a8a9a8')+
    path('M4 37l5-5 7 2 2-6 8-1 1-4-4-3 5-5-1-4 5-4h12v18l-5 2-1 7-6-1-3-5-4 4-3-1-3 6-6-1-3 5H4z','#f0f0ef','#5b5c5a');
  if (spec.type==='funnel') return rect(6,8,36,8,blue)+rect(11,17,26,8,pale)+rect(16,26,16,7,blue)+rect(20,34,8,6,gray);
  if (spec.type==='treemap') return rect(4,6,40,35,pale)+rect(4,6,17,35,blue)+rect(21,6,23,15,gray)+rect(21,21,12,20,white)+rect(33,21,11,20,blue);
  if (spec.type==='pie'||spec.type==='doughnut'||spec.type==='sunburst') {
    /// 三维饼、复合饼与复合条饼分别表现其附加绘制区域。
    const pie='<circle cx="24" cy="24" r="18" fill="#d6dfe5" stroke="#393939"/>'+path('M24 24V6a18 18 0 0 1 18 18z',blue)+path('M24 24h18a18 18 0 0 1-31 12z',pale);
    if (spec.depth) return path('M6 25v6c0 15 36 15 36 0v-6Z','#7fa0b5')+
      '<g transform="translate(0 9) scale(1 .66)">'+pie+'</g>';
    if (spec.split) return '<g transform="translate(-1.5 7) scale(.74)">'+pie+'</g>'+path('M29 18h8m-8 14h8')+
      (spec.split==='pie'?dot(39,25,7,pale)+path('M39 18v7h7'):rect(35,15,8,20,pale)+path('M35 21h8m-8 7h8'));
    if (spec.type==='pie') return pie;
    return pie+'<circle cx="24" cy="24" r="8" fill="white" stroke="#233845"/>'+(spec.type==='sunburst'?'<circle cx="24" cy="24" r="13" fill="none" stroke="#233845"/>':'');
  }
  if (spec.type==='histogram'||spec.type==='pareto') return axes+[12,29,35,23,15].map((height,i)=>rect(7+i*7,41-height,6,height,blue)).join('')+
    (spec.type==='pareto'?path('M10 35l9-15 8-6 12-7', 'none','#18608a'):'');
  if (spec.type==='stock'||spec.type==='boxWhisker') {
    /// 股价四种子类型依据成交量与开盘价显示附加的数据笔画。
    const stock=spec.stock||'';
    const values=path('M13 9v28m11-32v28m11-20v24');
    const bodies=stock.includes('o')||spec.type==='boxWhisker'
      ?rect(9,19,8,9,pale)+rect(20,14,8,13,blue)+rect(31,20,8,10,gray):path('M13 23h5m6-8h5m6 10h5');
    const extras=spec.type==='boxWhisker'?path('M10 13h6m5-4h6m5 8h6m-28 6h6m5-3h6m5 5h6','none','#25638c'):
      stock.startsWith('v')?rect(8,34,7,9,pale)+rect(20,36,7,7,blue)+rect(32,32,7,11,pale):'';
    return axes+extras+values+bodies;
  }
  if (spec.type==='surface') {
    /// 曲面框架和俯视投影使用不同的边界。
    const fill=spec.wireframe?'none':pale;
    if (spec.contour) return rect(5,6,38,36,fill)+path('M9 17c8-11 27-5 29 4s-15 19-24 13-6-13 2-15 18 0 15 6-12 8-14 3',fill,'#2979a5');
    return path('M5 35l13-20 8 7 9-13 8 15-11 13-10-5-12 10z',fill)+path('M10 41l12-18 10 6 10-8M15 30l12-9 9 7m-14 4 4-10');
  }
  if (spec.type==='radar') {
    const guides=path('M24 5l18 14-7 21H13L6 19z')+path('M24 5v19l18-5m-7 21L24 24 13 40M6 19l18 5');
    return guides+path('M23 12l14 8-5 12-16 3-3-13z',spec.radarStyle==='filled'?blue:'none','#2979a5')+
      (spec.markers?dot(23,12,1.5)+dot(37,20,1.5)+dot(32,32,1.5)+dot(16,35,1.5)+dot(13,22,1.5):'');
  }
  if (spec.type==='combo') {
    /// 组合图将样式和轴位置作为独立信息绘制。
    const bars=rect(10,24,8,17,pale)+rect(22,19,8,22,gray)+rect(34,29,7,12,blue);
    const series=spec.area?path('M8 41V34l12-18 12 7 10-15v33Z',pale)+bars:
      bars+path('M9 32l13-17 10 8 11-16','none','#156082');
    return axes+series+(spec.secondary?path('M45 3v40m-3-30h3m-3 10h3'):spec.id==='combo-custom'?path('M32 11h12m-6-6v12','none','#2f70a6'):'');
  }
  return axes;
}

/**
 * @brief 生成不会随缩放出现位图插值的类型预览图标。
 * @param {object} spec 图表类型。
 * @returns {string} 图标标记。
 */
export function chartTypeIcon(spec) {
  /// 提示和无障碍名称由按钮提供，图形本身只负责显示。
  return `<svg class="word-chart-type-icon" viewBox="0 0 48 48" fill="none" aria-hidden="true" focusable="false">${chartShape(spec)}</svg>`;
}

/**
 * @brief 在分类列表中提供 16 像素的图表标识。
 * @param {object} spec 分类的第一个图表类型。
 * @returns {string} 分类列表的矢量图标。
 */
export function chartCategoryIcon(spec) {
  /// 地图分类显示地球仪，子类型仍显示着色辖区预览。
  if (spec.type!=='map') return chartTypeIcon(spec);
  return '<svg class="word-chart-type-icon" viewBox="0 0 16 16" fill="none" aria-hidden="true" focusable="false">'+
    '<circle cx="7.2" cy="6.1" r="4.9" fill="#e7f2f4" stroke="#393939" stroke-width=".85"/>'+
    '<path d="m3 4.6 3.3-.6.5-2.3 2.2.7.5 2.1 2 1-1 2-2.5-.6L6 8.8l-2.3-.5Z" fill="#69a35e"/>'+
    '<path d="M10.4 2.1a6 6 0 0 1-5.8 10.5m3 .3v1.6H4.8m2.8 0h3.8" stroke="#393939" stroke-width="1" stroke-linecap="round"/></svg>';
}

/**
 * @brief 绘制图表元素与位置选项的原生风格示意图。
 * @param {string} element 图表标题、数据标签或图例。
 * @param {string} [placement] 图表元素相对于绘图区的位置。
 * @returns {string} 适合菜单缩放的矢量图标。
 */
export function chartElementIcon(element,placement='') {
  /// 分离图柱、元素位置和无元素标记，保留 32 像素下的线条清晰度。
  const column='<path d="M3.5 11.5v17h23M6.5 28V17.5h4V28m2.5 0V12.5h4V28m2.5 0v-6.5h4V28" stroke="#333" stroke-width="1.05"/>';
  const title=placement==='overlay'?'<path d="M8 10h16v3H8z"/>':'<path d="M7 3h19v3H7z"/>';
  const labels='<path d="M6 13h4v2H6zm7-5h4v2h-4zm7 9h4v2h-4z"/>';
  const legend={r:'M25 12h6v9h-6zm1.5 2h3m-3 2h3m-3 2h3',l:'M.5 10h7v10h-7zm2 3h3m-3 2h3m-3 2h3',
    t:'M7 3h19v4H7zm3 2h13',b:'M6 29h20v3H6zm3 1.5h14'};
  const part=element==='title'?title:element==='labels'?labels:`<path d="${legend[placement]||legend.r}"/>`;
  const none=placement==='none'?'<path d="m24 3 6 7m0-7-6 7" stroke="#bf292e" stroke-width="1.2"/>':'';
  return `<svg class="word-chart-element-icon" viewBox="0 0 32 32" fill="none" aria-hidden="true">${column}<g stroke="#458bb0" stroke-width="1">${part}</g>${none}</svg>`;
}
