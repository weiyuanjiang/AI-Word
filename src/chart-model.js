/**
 * @file chart-model.js
 * @brief 定义图表类型、例图数据及工作表的边界。
 */
import { defaultMapData, mapCellValue, mapChartRows, normalizeMapFormat } from './chart-map-model.js';

/** @brief 图表画布和 Word 图表系列共用的主题颜色。 */
export const chartSeriesColors=['#156082','#e97132','#196b24','#a02b93','#0f9ed5','#4ea72e','#0d3a4e','#99400c'];
/** @brief 图表颜色库中的彩色与单色系列配色。 */
export const chartPalettes={
  office:['彩色 1',chartSeriesColors],
  warm:['彩色 2',['#e97132','#a02b93','#ffc000','#d35140','#b57c32','#99400c']],
  cool:['彩色 3',['#156082','#0f9ed5','#4ea72e','#0e2841','#59a699','#6f82bc']],
  gray:['单色 1',['#343a45','#596273','#8994a6','#aeb6c7','#c8ccd4','#e0e0e0']],
  blue:['单色 2',['#104862','#156082','#217da6','#0f9ed5','#68bddd','#9dd6eb']],
  green:['单色 3',['#0c4316','#196b24','#288127','#4ea72e','#92cb71','#bce0a5']],
};

/** @brief 图库缩略图和图表本体共用的格式预设。 */
export const chartStyles={
  1:{background:'#ffffff',showDataLabels:false,showGridlines:true},
  2:{background:'#ffffff',showDataLabels:true,showGridlines:false},
  3:{background:'#f2f2f2',showDataLabels:false,showGridlines:true},
  4:{background:'#ffffff',showDataLabels:true,showGridlines:true},
  5:{background:'#eaf4f9',showDataLabels:false,showGridlines:false},
  6:{background:'#ffffff',showDataLabels:false,showGridlines:false},
  7:{background:'#303030',showDataLabels:false,showGridlines:true},
};

/**
 * @brief 读取系列在当前调色板上的颜色。
 * @param {object} model 当前图表。
 * @param {number} index 系列或数据点序号。
 * @returns {string} 十六进制系列颜色。
 */
export function chartColor(model,index) {
  /// 当系列多于颜色时继续按色板顺序循环。
  const palette=(Object.hasOwn(chartPalettes,model.palette)?chartPalettes[model.palette]:chartPalettes.office)[1];
  return palette[Math.floor(index)%palette.length];
}
/** @brief 便携版表格编辑器和图表包使用相同的行列容量。 */
export const chartLimits={rows:30,series:8,label:200};

/**
 * @brief 为基本及堆积图表生成相同顺序的子类型。
 * @param {string} type 图表家族。
 * @param {string[]} labels 对应的类型名称。
 * @param {string} [first] 基本图表的分组方式。
 * @param {object} [extra] 类型家族的通用绘制选项。
 * @returns {object[]} 子类型记录。
 */
function grouped(type,labels,first='standard',extra={}) {
  /// 每个分组保留稳定的标识，图表保存后仍能定位到对应的图库项。
  return [first,'stacked','percentStacked'].map((grouping,index)=>({
    id:`${type}-${grouping}${extra.markers?'-markers':''}${extra.depth?'-3d':''}`,type,grouping,label:labels[index],...extra,
  }));
}

/** @brief “所有图表”中的分类顺序及已实现的子类型。 */
export const chartCategories=[
  ['column','柱形图','ChartColumn',[
    ...grouped('column',['簇状柱形图','堆积柱形图','百分比堆积柱形图'],'clustered'),
    ...grouped('column',['三维簇状柱形图','三维堆积柱形图','三维百分比堆积柱形图'],'clustered',{depth:true}),
    {id:'column-3d',type:'column',depth:true,depthAxis:true,grouping:'standard',label:'三维柱形图'},
  ]],
  ['line','折线图','ChartLine',[
    ...grouped('line',['折线图','堆积折线图','百分比堆积折线图']),
    ...grouped('line',['带数据标记的折线图','带数据标记的堆积折线图','带数据标记的百分比堆积折线图'],'standard',{markers:true}),
    {id:'line-3d',type:'line',depth:true,depthAxis:true,grouping:'standard',label:'三维折线图'},
  ]],
  ['pie','饼图','ChartPie',[
    {id:'pie',type:'pie',label:'饼图'},{id:'pie-3d',type:'pie',depth:true,label:'三维饼图'},
    {id:'pie-splitPie',type:'pie',split:'pie',label:'复合饼图'},{id:'pie-splitBar',type:'pie',split:'bar',label:'复合条饼图'},
    {id:'doughnut',type:'doughnut',label:'圆环图'},
  ]],
  ['bar','条形图','ChartBar',[
    ...grouped('bar',['簇状条形图','堆积条形图','百分比堆积条形图'],'clustered'),
    ...grouped('bar',['三维簇状条形图','三维堆积条形图','三维百分比堆积条形图'],'clustered',{depth:true}),
  ]],
  ['area','面积图','ChartArea',[
    ...grouped('area',['面积图','堆积面积图','百分比堆积面积图']),
    ...grouped('area',['三维面积图','三维堆积面积图','三维百分比堆积面积图'],'standard',{depth:true,depthAxis:true}),
  ]],
  ['scatter','X Y 散点图','ChartScatter',[
    {id:'scatter-marker',type:'scatter',label:'散点图',scatterStyle:'marker',markers:true},
    {id:'scatter-smoothMarker',type:'scatter',label:'带平滑线和数据标记的散点图',scatterStyle:'smoothMarker',markers:true,smooth:true},
    {id:'scatter-smooth',type:'scatter',label:'带平滑线的散点图',scatterStyle:'smooth',smooth:true},
    {id:'scatter-lineMarker',type:'scatter',label:'带直线和数据标记的散点图',scatterStyle:'lineMarker',markers:true},
    {id:'scatter-line',type:'scatter',label:'带直线的散点图',scatterStyle:'line'},
    {id:'bubble',type:'bubble',label:'气泡图'},
    {id:'bubble-3d',type:'bubble',label:'带三维效果的气泡图',bubble3D:true},
  ]],
  ['map','地图','Globe',[{id:'regionMap',type:'map',layoutEx:'regionMap',label:'着色地图'}]],
  ['stock','股价图','ChartCandlestick',[
    {id:'stock-hlc',type:'stock',stock:'hlc',label:'最高价-最低价-收盘价'},
    {id:'stock-ohlc',type:'stock',stock:'ohlc',label:'开盘价-最高价-最低价-收盘价'},
    {id:'stock-vhlc',type:'stock',stock:'vhlc',label:'成交量-最高价-最低价-收盘价'},
    {id:'stock-vohlc',type:'stock',stock:'vohlc',label:'成交量-开盘价-最高价-最低价-收盘价'},
  ]],
  ['surface','曲面图','Grid3X3',[
    {id:'surface-3d',type:'surface',depth:true,depthAxis:true,label:'三维曲面图'},
    {id:'surface-wireframe',type:'surface',depth:true,depthAxis:true,wireframe:true,label:'三维曲面图（曲面图框架）'},
    {id:'surface-contour',type:'surface',depth:true,depthAxis:true,contour:true,label:'曲面图（俯视图）'},
    {id:'surface-contour-wireframe',type:'surface',depth:true,depthAxis:true,wireframe:true,contour:true,label:'曲面图框架（俯视图）'},
  ]],
  ['radar','雷达图','Radar',[
    {id:'radar-standard',type:'radar',label:'雷达图',radarStyle:'standard'},
    {id:'radar-marker',type:'radar',label:'带数据标记的雷达图',radarStyle:'marker',markers:true},
    {id:'radar-filled',type:'radar',label:'填充雷达图',radarStyle:'filled'},
  ]],
  ['treemap','树状图','PanelsTopLeft',[{id:'treemap',type:'treemap',layoutEx:'treemap',label:'树状图'}]],
  ['sunburst','旭日图','CircleDot',[{id:'sunburst',type:'sunburst',layoutEx:'sunburst',label:'旭日图'}]],
  ['histogram','直方图','ChartNoAxesColumnIncreasing',[
    {id:'histogram',type:'histogram',layoutEx:'clusteredColumn',label:'直方图'},
    {id:'pareto',type:'pareto',layoutEx:'paretoLine',label:'排列图'},
  ]],
  ['boxWhisker','箱形图','ChartCandlestick',[{id:'boxWhisker',type:'boxWhisker',layoutEx:'boxWhisker',label:'箱形图'}]],
  ['waterfall','瀑布图','ChartColumnDecreasing',[{id:'waterfall',type:'waterfall',layoutEx:'waterfall',label:'瀑布图'}]],
  ['funnel','漏斗图','Funnel',[{id:'funnel',type:'funnel',layoutEx:'funnel',label:'漏斗图'}]],
  ['combo','组合图','ChartSpline',[
    {id:'combo-line',type:'combo',label:'簇状柱形图 - 折线图'},
    {id:'combo-secondary',type:'combo',label:'簇状柱形图 - 次坐标轴上的折线图',secondary:true},
    {id:'combo-area',type:'combo',label:'堆积面积图 - 簇状柱形图',area:true},
    {id:'combo-custom',type:'combo',label:'自定义组合'},
  ]],
];

/** @brief 建立图库类型标识到预览和导出参数的索引。 */
export const chartSubtypes=new Map(chartCategories.flatMap(([,,,variants])=>variants.map(type=>[type.id,type])));
export const defaultChartSubtype=chartCategories[0][3][0].id;

/** @brief 组合图可以为每个数据系列分配独立的图形和坐标轴。 */
export const comboPlotTypes=[['column','簇状柱形图'],['line','折线图'],['area','堆积面积图']];
/** @brief 散点图与气泡图把首列作为数值坐标，而非文本类别。 */
export const numericChartCategories=type=>['scatter','bubble'].includes(type);

/**
 * @brief 生成具有专用字段的图表样本。
 * @param {object} type 图表图库中的子类型记录。
 * @returns {object|null} 高级图表的示例数据。
 */
function advancedSample(type) {
  /// 量价、瀑布和数值分布采用各自的输入形式。
  const fixture=(labels,columns)=>({
    categories:labels,series:columns.map(([name,values])=>({name,values})),
  });
  if (type.type==='map') return defaultMapData();
  if (type.type==='waterfall') return {...fixture(Array.from({length:8},(_,i)=>`类别 ${i+1}`),[
    ['值',[100,20,50,-40,130,-60,70,140]],
  ]),totals:[0,4,7]};
  if (type.type==='funnel') return fixture(['线索','合格线索','方案','谈判','成交'],[['值',[100,86,63,42,25]]]);
  if (type.type==='treemap'||type.type==='sunburst') return fixture(['华东/上海','华东/杭州','华北/北京','华北/天津','华南/广州','华南/深圳'],[['销售额',[27,15,23,11,19,18]]]);
  if (type.type==='histogram'||type.type==='pareto') {
    const values=[12,13,16,16,17,18,18,19,19,20,21,21,22,23,23,25,26,27,27,30,33,35];
    return fixture(values.map((_,i)=>String(i+1)),[['数据',values]]);
  }
  if (type.type==='boxWhisker') return fixture(Array.from({length:9},(_,i)=>String(i+1)),[
    ['系列 1',[8,9,12,14,15,17,18,22,26]],['系列 2',[6,7,9,11,11,13,16,20,22]],['系列 3',[13,15,16,17,19,21,25,28,29]],
  ]);
  if (type.type==='bubble') return fixture(['1','2','3','4'],[['Y 值',[5,3,6,4]],['气泡大小',[12,30,16,22]]]);
  if (type.type==='stock') {
    const columns=[['最高价',[50,54,53,57,60]],['最低价',[42,44,45,48,50]],['收盘价',[47,52,48,54,56]]];
    if (type.stock.includes('o')) columns.unshift(['开盘价',[43,49,51,48,54]]);
    if (type.stock.startsWith('v')) columns.unshift(['成交量',[120,180,160,200,230]]);
    return fixture(['1月2日','1月3日','1月4日','1月5日','1月6日'],columns);
  }
  return null;
}

/**
 * @brief 创建 Word 内置示例的图表数据。
 * @param {string} id 图表子类型标识。
 * @returns {object} 图表与嵌入工作表的初始数据。
 */
export function sampleChartModel(id) {
  /// 以本机 Word 的示例类别和数值初始化数据表。
  const type=chartSubtypes.get(id) || chartSubtypes.get(defaultChartSubtype);
  const sample=[[4.3,2.5,3.5,4.5],[2.4,4.4,1.8,2.8],[2,2,3,5]];
  return normalizeChartModel({
    ...type,title:'图表标题',showLegend:true,
    categories:Array.from({length:4},(_,index)=>numericChartCategories(type.type)?String(index+1):`类别 ${index+1}`),
    series:sample.slice(0,type.type==='pie'||type.type==='doughnut'?1:3).map((values,index)=>({name:`系列 ${index+1}`,values})),
    ...advancedSample(type),
  });
}

/**
 * @brief 检查图表编辑器和文件读取器传入的结构及数值。
 * @param {object} input 图表标题、类别、类型和系列。
 * @returns {object|null} 可编辑、可绘制和可保存的数据模型。
 */
export function normalizeChartModel(input) {
  /// 只从已登记的类型复制绘图参数，阻止无效字段进入文档部件。
  const type=chartSubtypes.get(input?.id);
  if (!type || !Array.isArray(input.categories) || !input.categories.length || !Array.isArray(input.series) || !input.series.length) return null;
  /// 着色地图有独立的行数和单系列容量，可容纳完整国家或行政区清单。
  const isMap=type.type==='map';
  const categories=input.categories.slice(0,isMap?mapChartRows:chartLimits.rows).map((value,index)=>{
    const label=String(value??'').slice(0,chartLimits.label);
    return numericChartCategories(type.type) && (!label.trim() || !Number.isFinite(Number(label))) ? String(index+1) : label;
  });
  const series=input.series.slice(0,isMap?1:chartLimits.series).filter(entry=>Array.isArray(entry?.values)).map((entry,index,valid)=>{
    /// 自定义组合图为每个有效系列保留图形及次坐标轴选择。
    const defaultPlot=index===valid.length-1 ? type.area?'column':'line' : type.area?'area':'column';
    return {
    name:String(entry.name||`系列 ${index+1}`).slice(0,chartLimits.label),
    values:categories.map((_,row)=>{
      const value=entry.values[row];
      if (isMap) return mapCellValue(value);
      return value!=null && String(value).trim() && Number.isFinite(Number(value)) ? Number(value) : null;
    }),
    ...(type.type==='combo'?{
      chartType:comboPlotTypes.some(([key])=>key===entry.chartType)?entry.chartType:defaultPlot,
      secondAxis:Boolean(entry.secondAxis??(type.secondary&&index===valid.length-1)),
    }:{}),
    };
  });
  /// 把瀑布图中的合计项约束到实际数据行。
  const totals=Array.isArray(input.totals)?[...new Set(input.totals.filter(index=>Number.isInteger(index)&&index>=0&&index<categories.length))]:[];
  /// 保留颜色和布局设置，旧图表按 Word 对应类型的缺省值显示。
  const style=Object.hasOwn(chartStyles,input.style)?Number(input.style):1;
  return series.length ? {...type,title:String(input.title??'').slice(0,chartLimits.label),showLegend:input.showLegend!==false,categories,series,style,
    palette:Object.hasOwn(chartPalettes,input.palette)?input.palette:'office',
    background:/^#[a-f\d]{6}$/i.test(input.background||'')?input.background:chartStyles[style].background,
    showGridlines:input.showGridlines!==false,
    showDataLabels:Boolean(input.showDataLabels??['waterfall','funnel'].includes(type.type)),
    ...(type.type==='waterfall'?{totals}:{}),
    ...(isMap?{mapFormat:normalizeMapFormat(input.mapFormat)}:{}),
  } : null;
}
