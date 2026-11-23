import { all, attr, child, children, elements } from './word-xml.js';
import { chartColor, chartSubtypes, numericChartCategories } from './chart-model.js';
import { drawAdvancedChart } from './chart-advanced-preview.js';
import { drawWordMap } from './chart-map-preview.js';
import { mapCellValue, mapChartRows } from './chart-map-model.js';

/** @brief 常见图表类型与预览绘制方式的对应关系。 */
const chartTypes = { barChart:'column',lineChart:'line',areaChart:'area',pieChart:'pie',ofPieChart:'pie',doughnutChart:'doughnut',
  scatterChart:'scatter',radarChart:'radar',bubbleChart:'bubble',stockChart:'stock',surfaceChart:'surface' };
const supportedTypes=new Set([...chartSubtypes.values()].map(entry=>entry.type));
const previews=new WeakMap();

/**
 * @brief 读取图表缓存中的有序数据点。
 * @param {Element|null} source 系列名称、类别或数值节点。
 * @returns {string[]} 按图表数据点索引排列的文本。
 */
function cachedValues(source) {
  /// 查找引用缓存或直接存储的数据，缺失时返回空数组。
  const cache = ['strCache','numCache','strLit','numLit'].map(name => all(source,name)[0]).find(Boolean);
  if (!cache) return [];
  /// 根据显式索引还原数据顺序，并限制预览数据规模。
  const values = [];
  for (const point of children(cache,'pt')) {
    const index = Number(attr(point,'idx'));
    if (Number.isInteger(index) && index >= 0 && index < 100) values[index] = child(point,'v')?.textContent || '';
  }
  return values;
}

/**
 * @brief 从原生 Word 图表的缓存中提取可预览的数据。
 * @param {Element|null} root 图表 XML 根节点。
 * @returns {object|null} 预览模型；不支持的图表类型返回空值。
 */
export function readChartPreview(root) {
  /// 查找绘图区和首个支持的图表类型，原始 XML 由调用方单独保留。
  const chart = child(root,'chart');
  const plot = child(chart,'plotArea');
  const typeOf=entry=>chartTypes[entry?.localName.replace('3DChart','Chart')];
  const plots=elements(plot).filter(typeOf);
  if (!plots.length) return null;
  const stockPlot=plots.find(entry=>typeOf(entry)==='stock');
  const plotType=stockPlot||plots[0];
  /// 读取分组和标记选项，预览据此计算堆积值和曲线。
  const grouping = attr(child(plotType,'grouping'));
  const type=stockPlot?'stock':plots.length>1?'combo':
    typeOf(plotType)==='column' && attr(child(plotType,'barDir'))==='bar'?'bar':typeOf(plotType);
  if (type==='combo'&&plots.some(entry=>!['line','column','area'].includes(typeOf(entry)))) return null;
  const scatterStyle=attr(child(plotType,'scatterStyle'));
  const radarStyle=attr(child(plotType,'radarStyle'));
  const markers=['marker','lineMarker','smoothMarker'].includes(scatterStyle || radarStyle) || attr(child(plotType,'marker'))==='1';
  /// 逐个读取系列名称、类别和数值，避免直接执行文档中的公式。
  const numeric=numericChartCategories(type);
  const primaryAxis=attr(child(plots[0],'axId'));
  const values=entry=>cachedValues(entry).map(value=>value!==''&&Number.isFinite(Number(value))?Number(value):null);
  const series=plots.flatMap(plotEntry=>children(plotEntry,'ser').flatMap((entry,index)=>{
    const record={
      name:cachedValues(child(entry,'tx'))[0] || all(child(entry,'tx'),'v')[0]?.textContent || `系列 ${index+1}`,
      categories:cachedValues(child(entry,numeric?'xVal':'cat')),
      values:values(child(entry,numeric?'yVal':'val')),
      ...(type==='combo'?{chartType:typeOf(plotEntry),secondAxis:attr(child(plotEntry,'axId'))!==primaryAxis}:{}),
    };
    return type==='bubble'?[record,{name:'气泡大小',categories:record.categories,values:values(child(entry,'bubbleSize'))}]:[record];
  })).slice(0,8);
  if (!series.length || !series.some(entry => entry.values.length)) return null;
  /// 优先使用缓存类别，缺少标签时使用序号。
  const count = Math.min(30,Math.max(...series.map(entry => entry.values.length)));
  const categories = Array.from({ length: count }, (_,index) => series.find(entry => entry.categories[index])?.categories[index] || `类别 ${index+1}`);
  const title = child(chart,'title') ? all(child(chart,'title'),'t').map(item => item.textContent).join('') || '图表标题' : '';
  return {
    type,grouping,scatterStyle,radarStyle,markers,smooth:['smooth','smoothMarker'].includes(scatterStyle),title,showLegend:Boolean(child(chart,'legend')),categories,
    depth:plotType.localName.includes('3D'),split:attr(child(plotType,'ofPieType')),bubble3D:attr(child(plotType,'bubble3D'))==='1',
    wireframe:attr(child(plotType,'wireframe'))==='1',contour:type==='surface'&&plotType.localName==='surfaceChart',
    stock:type==='stock'?(plots.length>1?'v':'')+(children(stockPlot,'ser').length>3?'ohlc':'hlc'):null,
    series:series.map(({categories,...entry})=>({...entry,values:entry.values.slice(0,count),...(numeric?{x:categories.slice(0,count)}:{})})),
  };
}

/**
 * @brief 绘制图表标题和图例。
 * @param {CanvasRenderingContext2D} pen 画布上下文。
 * @param {object} data 图表预览数据。
 * @returns {void} 直接更新画布。
 */
function drawLabels(pen, data) {
  /// 绘制居中的标题和底部系列图例。
  pen.fillStyle = data.labelColor;
  pen.textAlign = 'center';
  pen.font = '18px "Microsoft YaHei", sans-serif';
  if (data.title) pen.fillText(String(data.title),280,27,500);
  pen.font = '11px "Microsoft YaHei", sans-serif';
  if (!data.showLegend) return;
  const legend = data.type==='waterfall'?['增加','减少','汇总']:data.type === 'pie' || data.type === 'doughnut' ? data.categories : data.series.map(item => item.name);
  const widths = legend.map(value => Math.min(95,pen.measureText(String(value)).width + 22));
  let left = 280-widths.reduce((sum,width) => sum+width,0)/2;
  legend.forEach((label,index) => {
    pen.fillStyle = chartColor(data,index);
    const top=data.type==='waterfall'?37:298;
    pen.fillRect(left,top,8,8);
    pen.fillStyle = data.labelColor;
    pen.textAlign = 'left';
    pen.fillText(String(label),left+12,top+8,Math.max(8,widths[index]-14));
    left += widths[index];
  });
}

/**
 * @brief 绘制饼图或圆环图的缓存数据。
 * @param {CanvasRenderingContext2D} pen 画布上下文。
 * @param {object} data 图表预览数据。
 * @returns {void} 直接更新画布。
 */
function drawPie(pen, data) {
  /// 饼图只使用首个系列中的正数，并从顶部开始绘制扇区。
  const values = data.categories.map((_,index) => Math.max(0,Number(data.series[0].values[index]) || 0));
  const split=data.split && values.length>2;
  const center=split?190:280;
  const radius=split?92:110;
  const recent=split?values.slice(-2):[];
  const remaining=recent.reduce((sum,value)=>sum+value,0);
  const points=split?[...values.slice(0,-2),remaining]:values;
  const total = values.reduce((sum,value) => sum+value,0) || 1;
  const ellipse=(x,y,values,sum,radius,offset=0,depth=false)=>{
    let angle=-Math.PI/2;
    values.forEach((value,index)=>{
      const next=angle+Math.PI*2*value/sum;
      pen.beginPath(); pen.moveTo(x,y); pen.ellipse(x,y,radius,radius*(data.depth ? .68 : 1),0,angle,next); pen.closePath();
      pen.fillStyle=chartColor(data,offset+index);
      pen.fill();
      if (depth) { pen.fillStyle='#0004'; pen.fill(); }
      angle=next;
    });
  };
  if (data.depth) for (let offset=11;offset>0;offset--) ellipse(center,162+offset,points,total,radius,0,true);
  ellipse(center,162,points,total,radius);
  if (split) {
    /// 复合图共享主饼的最后一项，并呈现对应的二级明细。
    pen.strokeStyle='#a6a6a6';
    pen.beginPath(); pen.moveTo(center+radius,129); pen.lineTo(418,113); pen.moveTo(center+radius,195); pen.lineTo(418,211); pen.stroke();
    if (data.split==='pie') ellipse(439,162,recent,remaining||1,65,points.length-1);
    else {
      let y=107;
      recent.forEach((value,index)=>{
        const h=110*value/(remaining||1);
        pen.fillStyle=chartColor(data,points.length-1+index); pen.fillRect(419,y,51,h); y+=h;
      });
    }
  }
  /// 圆环图通过白色内圆显示中心空白。
  if (data.type === 'doughnut') {
    pen.beginPath();
    pen.arc(280,162,55,0,Math.PI*2);
    pen.fillStyle = '#fff';
    pen.fill();
  }
}

/**
 * @brief 计算每个系列的绘制区间和坐标轴的值域。
 * @param {object} data 当前图表数据和堆积选项。
 * @returns {object} 逐类别的系列区间、最小值和最大值。
 */
function plotRanges(data) {
  /// 正数和负数分别堆积，百分比按各自方向的合计归一化。
  const stack=['stacked','percentStacked'].includes(data.grouping);
  const percent=data.grouping==='percentStacked';
  let low=0, high=0;
  const ranges=data.categories.map((_,row)=>{
    const values=data.series.map(entry=>entry.values[row]);
    const total=[values.reduce((sum,value)=>sum+Math.abs(Math.min(0,value??0)),0),values.reduce((sum,value)=>sum+Math.max(0,value??0),0)];
    const baseline=[0,0];
    return values.map(value=>{
      const sign=value<0?0:1;
      const start=stack?baseline[sign]:0;
      const end=start+(percent?(value??0)/(total[sign]||1):(value??0));
      if (stack) baseline[sign]=end;
      low=Math.min(low,end);
      high=Math.max(high,end);
      return {start,end,missing:value==null};
    });
  });
  return {ranges,low,high:high===low?low+1:high,percent,stack};
}

/**
 * @brief 为图表数值轴选择便于阅读的单位及边界。
 * @param {number} low 数据下限。
 * @param {number} high 数据上限。
 * @param {boolean} [percent=false] 是否为百分比堆积坐标轴。
 * @returns {object} 包含坐标范围和可读取刻度值的对象。
 */
function chartAxis(low,high,percent=false) {
  /// 常规坐标轴在极值附近留出间距，百分比采用固定的 20% 单位。
  const span=high-low;
  const raw=span/5;
  const magnitude=10**Math.floor(Math.log10(raw));
  const interval=percent ? 0.2 : magnitude*[1,2,2.5,5,10].find(unit=>raw<=magnitude*unit);
  if (!Number.isFinite(interval)||interval===0) return {low,high,ticks:[low,high]};
  const margin=percent?0:span*.05;
  /// 将数值范围扩展到完整刻度，保留零值原点和数据方向。
  const first=Math.floor((low<0?low-margin:0)/interval+1e-9);
  const last=Math.ceil((high>0?high+margin:0)/interval-1e-9);
  const minimum=first*interval,maximum=last*interval;
  if (!Number.isFinite(minimum)||!Number.isFinite(maximum)||last<=first) return {low,high,ticks:[low,high]};
  const ticks=Array.from({length:last-first+1},(_,index)=>(first+index)*interval);
  return {low:minimum,high:maximum,ticks};
}

/**
 * @brief 按数值轴区间计算相对位置。
 * @param {object} axis 数值轴的上下限。
 * @param {number} value 待映射的数值。
 * @returns {number} 相对于绘图区的归一化位置。
 */
function axisPosition(axis,value) {
  /// 极大范围通过等比例缩小，普通及微小数值直接用差值保持精度。
  const span=axis.high-axis.low;
  return Number.isFinite(span)?(value-axis.low)/span:(value/2-axis.low/2)/(axis.high/2-axis.low/2);
}

/**
 * @brief 绘制柱形、条形、折线或面积图的缓存数据。
 * @param {CanvasRenderingContext2D} pen 画布上下文。
 * @param {object} data 图表预览数据。
 * @returns {void} 直接更新画布。
 */
function drawCartesian(pen, data) {
  /// 依据图表类型设置类别轴和数值轴。
  const {ranges,low,high,stack,percent}=plotRanges(data);
  const axis=chartAxis(low,high,percent);
  const horizontal = data.type === 'bar';
  const scatter=data.type==='scatter';
  const scatterValues=scatter ? data.series.flatMap(entry=>entry.x || data.categories)
    .map(Number).filter(Number.isFinite) : [];
  const xAxis=chartAxis(Math.min(0,...scatterValues),Math.max(1,...scatterValues));
  const x0 = horizontal?86:55, y0 = 49, width = horizontal?448:480, height = 218;
  const scale=value=>axisPosition(axis,value);
  /// 绘制网格线和数值标签。
  pen.font = '10px "Microsoft YaHei", sans-serif';
  pen.strokeStyle = data.gridColor;
  pen.fillStyle = data.labelColor;
  for (const value of axis.ticks) {
    const fraction=scale(value);
    const label=percent?`${Math.round(value*100)}%`:String(Number(value.toPrecision(8)));
    pen.beginPath();
    if (horizontal) {
      const x = x0+width*fraction;
      pen.moveTo(x,y0); pen.lineTo(x,y0+height); pen.textAlign='center'; pen.fillText(label,x,y0+height+14);
    } else {
      const y = y0+height-height*fraction;
      pen.moveTo(x0,y); pen.lineTo(x0+width,y); pen.textAlign='right'; pen.fillText(label,x0-7,y+3);
    }
    if (data.showGridlines) pen.stroke();
  }
  /// 散点图的横轴使用自身的数据单位，与纵轴各自缩放。
  if (scatter) {
    pen.textAlign='center';
    for (const value of xAxis.ticks) {
      const fraction=axisPosition(xAxis,value);
      pen.fillText(String(Number(value.toPrecision(8))),x0+width*fraction,y0+height+14);
    }
  }
  /// 按类别及系列绘制不同类型的数据图形。
  const step = (horizontal ? height : width)/data.categories.length;
  data.categories.forEach((label,index) => {
    pen.fillStyle = data.labelColor;
    if (horizontal) { pen.textAlign='right'; pen.fillText(String(label),x0-7,y0+step*(index+.5)+3,74); }
    else if (!scatter) { pen.textAlign='center'; pen.fillText(String(label),x0+step*(index+.5),y0+height+14,step-3); }
    if (!['column','bar'].includes(data.type)) return;
    const thickness = Math.max(2,step*.68/(stack?1:data.series.length));
    ranges[index].forEach(({start,end,missing},seriesIndex) => {
      if (missing) return;
      const zero = scale(start), point = scale(end);
      const offset=step*(index+.16)+(stack?0:seriesIndex*thickness);
      pen.fillStyle = chartColor(data,seriesIndex);
      const rectangle=horizontal?[x0+width*Math.min(zero,point),y0+offset,width*Math.abs(point-zero),thickness-1]:
        [x0+offset,y0+height-height*Math.max(zero,point),thickness-1,height*Math.abs(point-zero)];
      pen.fillRect(...rectangle);
      if (data.showDataLabels) {
        /// 值标签靠近柱端，方向随横条或竖柱改变。
        const [x,y,w,h]=rectangle;
        pen.fillStyle=data.labelColor;
        pen.textAlign=horizontal?'left':'center';
        pen.fillText(String(Number((end-start).toPrecision(3))),horizontal?x+w+3:x+w/2,horizontal?y+h/2+3:y-3,55);
      }
      if (data.depth) {
        /// 三维柱形的顶面和侧面使用独立色调，使缩略图可辨别不同类型。
        const [x,y,w,h]=rectangle;
        const projection=5;
        pen.beginPath(); pen.moveTo(x,y); pen.lineTo(x+projection,y-projection); pen.lineTo(x+w+projection,y-projection); pen.lineTo(x+w,y);
        pen.lineTo(x+w,y+h); pen.lineTo(x+w+projection,y+h-projection); pen.lineTo(x+w+projection,y-projection); pen.fill();
        pen.fillStyle='#0003'; pen.fill();
      }
    });
  });
  /// 按实际坐标绘制线条、面积或散点，空白单元格在折线中产生断点。
  if (['line','area','scatter'].includes(data.type)) data.series.forEach((entry,index) => {
    const segments=[[]];
    ranges.forEach((row,position)=>{
      const {start,end,missing}=row[index];
      if (missing) {
        if (segments.at(-1).length) segments.push([]);
        return;
      }
      const valueX=Number(entry.x?.[position] || data.categories[position]);
      const x=scatter?x0+width*axisPosition(xAxis,Number.isFinite(valueX)?valueX:position+1):x0+step*(position+.5);
      segments.at(-1).push([x,y0+height-height*scale(end),y0+height-height*scale(start)]);
    });
    const color=chartColor(data,index);
    for (const points of segments.filter(segment=>segment.length)) drawSeries(pen,data,points,color);
  });
}

/**
 * @brief 在画布上绘制一段连续数据及其标记。
 * @param {CanvasRenderingContext2D} pen 画布上下文。
 * @param {object} data 图表显示选项。
 * @param {number[][]} points 横坐标、数值纵坐标和堆积底边纵坐标。
 * @param {string} color 当前序列颜色。
 */
function drawSeries(pen,data,points,color) {
  /// 折线可以直连或平滑过渡，面积封闭到每个点的堆积底边。
  pen.strokeStyle=color;
  pen.fillStyle=color;
  if (data.scatterStyle!=='marker') {
    pen.beginPath();
    pen.moveTo(points[0][0],points[0][1]);
    points.slice(1).forEach(([x,y],index)=>{
      const [originX,originY]=points[index];
      const middle=(originX+x)/2;
      if (data.smooth) pen.bezierCurveTo(middle,originY,middle,y,x,y);
      else pen.lineTo(x,y);
    });
    pen.lineWidth=2;
    pen.stroke();
    if (data.type==='area') {
      points.toReversed().forEach(([x,,baseline])=>pen.lineTo(x,baseline));
      pen.closePath();
      pen.globalAlpha=.45;
      pen.fill();
      pen.globalAlpha=1;
    }
  }
  if (data.markers) points.forEach(([x,y])=>{
    pen.beginPath();
    pen.arc(x,y,3,0,Math.PI*2);
    pen.fill();
  });
}

/**
 * @brief 绘制雷达图的分类轴、网格和各个系列。
 * @param {CanvasRenderingContext2D} pen 画布上下文。
 * @param {object} data 图表预览数据。
 */
function drawRadar(pen,data) {
  /// 将各类别等分在围绕中心的坐标轴上。
  const {low,high}=plotRanges(data);
  const angles=data.categories.map((_,index)=>Math.PI*2*index/data.categories.length-Math.PI/2);
  const point=(angle,radius)=>[280+Math.cos(angle)*radius,158+Math.sin(angle)*radius];
  const trace=(radiusFor)=>{
    pen.beginPath();
    angles.forEach((angle,index)=>{
      const [x,y]=point(angle,radiusFor(index));
      if (index) pen.lineTo(x,y);
      else pen.moveTo(x,y);
    });
    pen.closePath();
  };
  pen.strokeStyle='#d9d9d9';
  [26,52,78,104].forEach(radius=>{ trace(()=>radius); pen.stroke(); });
  pen.font='11px DengXian, sans-serif';
  pen.fillStyle='#595959';
  pen.textAlign='center';
  angles.forEach((angle,index)=>{
    const [x,y]=point(angle,119);
    pen.fillText(data.categories[index],x,y,100);
  });
  /// 使用与工作簿系列相同的颜色绘制轮廓或填充。
  data.series.forEach((entry,index)=>{
    const radius=position=>((entry.values[position]??0)-low)/(high-low)*104;
    trace(radius);
    pen.fillStyle=pen.strokeStyle=chartColor(data,index);
    pen.lineWidth=2;
    pen.stroke();
    if (data.radarStyle==='filled') {
      pen.globalAlpha=.38;
      pen.fill();
      pen.globalAlpha=1;
    }
    if (data.markers) angles.forEach((angle,position)=>{
      const [x,y]=point(angle,radius(position));
      pen.beginPath(); pen.arc(x,y,3,0,Math.PI*2); pen.fill();
    });
  });
}

/**
 * @brief 根据缓存数据生成图表预览图片。
 * @param {object|null} data 从图表缓存读取的预览模型。
 * @param {object} [size] 目标显示面积，以逻辑像素计。
 * @returns {string} PNG 数据地址；无可绘制数据时返回空字符串。
 */
export function chartPreviewImage(data,size) {
  /// 对缺失或异常数据使用占位视图，原生图表部件仍由文档保存。
  if (!data || !Array.isArray(data.categories) || !data.categories.length || !Array.isArray(data.series) || !data.series.length) return '';
  /// 根据图表实际占用的空间和屏幕密度决定像素尺寸。
  /// 固定尺寸的图库按物理像素作两倍采样，预览缩小时保持整数采样比例。
  const screenDensity=window.devicePixelRatio||1;
  const density=size?.screenDensity?screenDensity*2:Math.max(2,screenDensity);
  const pixelWidth=Math.max(64,Math.min(3072,Math.round((Number(size?.width)||560)*density)));
  const pixelHeight=Math.max(48,Math.min(2048,Math.round((Number(size?.height)||320)*density)));
  const key=`${pixelWidth}x${pixelHeight}`;
  const images=previews.get(data)||new Map();
  if (images.has(key)) return images.get(key);
  /// 限制预览规模并校验复制内容，确保无效数据不会影响编辑器。
  const dark=data.background==='#303030';
  /// 地图作为单系列保留分类文本和完整地区数据，而普通图表继续使用数值序列。
  const map=data.type==='map';
  const rowLimit=map?mapChartRows:30;
  const safe = {
    type: supportedTypes.has(data.type) ? data.type : 'column',
    title: String(data.title ?? '图表标题').slice(0,200),
    showLegend: data.showLegend !== false,
    palette:data.palette,showGridlines:data.showGridlines!==false,showDataLabels:data.showDataLabels??['waterfall','funnel'].includes(data.type),
    labelColor:dark?'#f0f0f0':'#595959',gridColor:dark?'#656565':'#d9d9d9',
    grouping:data.grouping, scatterStyle:data.scatterStyle, radarStyle:data.radarStyle, markers:Boolean(data.markers), smooth:Boolean(data.smooth),
    totals:Array.isArray(data.totals)?data.totals.slice(0,30):[],stock:data.stock,depth:Boolean(data.depth),split:data.split,
    contour:Boolean(data.contour),wireframe:Boolean(data.wireframe),bubble3D:Boolean(data.bubble3D),
    categories: data.categories.slice(0,rowLimit).map(value => String(value ?? '').slice(0,200)),
    ...(map?{mapFormat:data.mapFormat,background:data.background}:{}),
    series: data.series.slice(0,8).filter(entry => entry && Array.isArray(entry.values)).map(entry => ({
      name: String(entry.name || '').slice(0,100), values: entry.values.slice(0,rowLimit).map(value => map?mapCellValue(value):value!=null&&Number.isFinite(Number(value)) ? Number(value) : null),
      x:Array.isArray(entry.x)?entry.x.slice(0,30):null,
      chartType:entry.chartType,secondAxis:Boolean(entry.secondAxis),
    })),
  };
  if (!safe.series.length) return '';
  /// 在目标像素面积中按统一布局坐标绘制，保留轴线及标签细节。
  const canvas = document.createElement('canvas');
  canvas.width = pixelWidth;
  canvas.height = pixelHeight;
  const pen = canvas.getContext('2d');
  pen.scale(pixelWidth/560,pixelHeight/320);
  pen.fillStyle = /^#[a-f\d]{6}$/i.test(data.background||'')?data.background:'#fff';
  pen.fillRect(0,0,560,320);
  if (map) drawWordMap(pen,safe);
  else {
    /// 常见图表及其它高级图表沿用已有的标题和绘制管线。
    drawLabels(pen,safe);
    if (safe.type === 'pie' || safe.type === 'doughnut') drawPie(pen,safe);
    else if (safe.type === 'radar') drawRadar(pen,safe);
    else if (!drawAdvancedChart(pen,safe)) drawCartesian(pen,safe);
  }
  const image=canvas.toDataURL('image/png');
  /// 限制单个图表保留的预览尺寸数量。
  if (images.size>=5) images.delete(images.keys().next().value);
  images.set(key,image);
  previews.set(data,images);
  return image;
}
