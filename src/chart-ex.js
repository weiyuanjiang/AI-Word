/**
 * @file chart-ex.js
 * @brief 读写 Word 的 ChartEx 高级图表数据、层级和绘图区。
 */
import { R, all, attr, child, children, esc } from './word-xml.js';
import { chartLimits, chartSubtypes, normalizeChartModel } from './chart-model.js';
import { mapChartRows, mapHasCategories } from './chart-map-model.js';

/** @brief 新版 Office 高级图表使用独立的命名空间及文档关系。 */
export const chartExNamespace='http://schemas.microsoft.com/office/drawing/2014/chartex';
export const chartExRelationship='http://schemas.microsoft.com/office/2014/relationships/chartEx';
/** @brief 启用新版 ChartEx 绘图的 Word 兼容性命名空间。 */
export const chartExChoiceNamespace='http://schemas.microsoft.com/office/drawing/2015/9/8/chartex';
/** @brief Word 对着色地图使用独立于早期 ChartEx 的兼容分支。 */
export const chartMapChoiceNamespace='http://schemas.microsoft.com/office/drawing/2016/5/10/chartex';
export const chartExPartType='application/vnd.ms-office.chartex+xml';
const drawing='http://schemas.openxmlformats.org/drawingml/2006/main';
const hierarchyKinds=new Set(['treemap','sunburst']);
const distributionKinds=new Set(['histogram','pareto','boxWhisker']);
const workbookColumn=index=>String.fromCharCode(65+index);
/** @brief 在画布与 ChartEx 地图标签布局之间保留原生枚举值。 */
const mapRegionLabels={auto:'bestFitOnly',none:'none',all:'showAll'};

/**
 * @brief 为层次图表把类别路径展开成独立的工作表列。
 * @param {object} model 已规范化的图表数据。
 * @returns {string[][]} 按行存储的类别数据。
 */
export function chartCategoryRows(model) {
  /// 最多保留四级父子路径，短路径复制末级文字用来填齐列宽。
  if (!hierarchyKinds.has(model.type)) return model.categories.map(category=>[category]);
  const paths=model.categories.map(category=>category.split('/').map(part=>part.trim()).filter(Boolean).slice(0,4));
  const width=Math.max(1,...paths.map(path=>path.length));
  return paths.map(path=>Array.from({length:width},(_,index)=>path[index]??path.at(-1)??''));
}

/**
 * @brief 创建 ChartEx 可直接读取的类别等级与数值缓存。
 * @param {string[][]} labels 工作表类别列。
 * @param {object} entry 当前系列。
 * @param {number} index 系列和数据块序号。
 * @param {object} model 图表类型和维度名称。
 * @returns {string} 引用嵌入工作表的数据块。
 */
function cachedDimensions(labels,entry,index,model) {
  /// 层级缓存按末级到顶级存放，每个数据点仍对应工作表中的原始行。
  const width=labels[0].length;
  const last=labels.length+1;
  const column=workbookColumn(width+index);
  const levels=Array.from({length:width},(_,level)=>`<cx:lvl ptCount="${labels.length}">${labels.map((row,position)=>
    `<cx:pt idx="${position}">${esc(row[width-level-1])}</cx:pt>`).join('')}</cx:lvl>`).join('');
  const categories=distributionKinds.has(model.type)?'':`<cx:strDim type="cat"><cx:f>Sheet1!$A$2:$${workbookColumn(width-1)}$${last}</cx:f>${levels}</cx:strDim>`;
  const values=entry.values.map((value,row)=>value==null?'':`<cx:pt idx="${row}">${value}</cx:pt>`).join('');
  const formula=`<cx:f>Sheet1!$${column}$2:$${column}$${last}</cx:f>`;
  /// Word 地图的分类和连续值各有独立的色值维度。
  const dimension=model.type==='map'&&mapHasCategories(entry.values)?
    `<cx:strDim type="colorStr">${formula}<cx:lvl ptCount="${labels.length}">${entry.values.map((value,row)=>value==null?'':`<cx:pt idx="${row}">${esc(value)}</cx:pt>`).join('')}</cx:lvl></cx:strDim>`:
    `<cx:numDim type="${model.type==='map'?'colorVal':'val'}">${formula}<cx:lvl ptCount="${labels.length}" formatCode="General">${values}</cx:lvl></cx:numDim>`;
  return `<cx:data id="${index}">${categories}${dimension}</cx:data>`;
}

/**
 * @brief 生成高级图库的完整 ChartEx XML。
 * @param {object} model 当前图表。
 * @param {string[][]} labels 工作表类别列。
 * @returns {string} 图表部件。
 */
export function writeChartEx(model,labels) {
  /// 实验数据缓存和嵌入的工作簿同时提供，Word 可直接打开图表或编辑数据。
  const map=model.type==='map';
  const canShowSeries=['boxWhisker'].includes(model.type);
  const entries=canShowSeries?model.series:model.series.slice(0,1);
  const datasets=entries.map((entry,index)=>cachedDimensions(labels,entry,index,model)).join('');
  const scalar=['histogram','pareto'].includes(model.type);
  const format=model.mapFormat;
  const layout=model.type==='waterfall' ? `<cx:subtotals>${model.totals.map(index=>`<cx:idx val="${index}"/>`).join('')}</cx:subtotals>` :
    scalar?'<cx:binning intervalClosed="r"/>' :
    canShowSeries?'<cx:visibility meanMarker="1" outliers="1"/><cx:statistics quartileMethod="exclusive"/>':map?
      `<cx:regionLabelLayout val="${mapRegionLabels[format.labels]}"/><cx:geography cultureLanguage="zh-CN" cultureRegion="CN" attribution="Natural Earth"${format.projection==='auto'?'':` projectionType="${format.projection}"`}${format.area==='auto'?'':` viewedRegionType="${format.area}"`}/>`:'';
  /// 地图标签设置只改变工作表字段的显示，保持区域位置不变。
  const labelsVisible=model.showDataLabels?`<cx:dataLabels pos="${map?'ctr':'outEnd'}"><cx:visibility seriesName="${Number(format?.labelContent==='series')}" categoryName="${Number(format?.labelContent==='category')}" value="${Number(!map||format.labelContent==='value')}"/></cx:dataLabels>`:'';
  /** @brief 使用图表格式中的实色绘制系列或图形背景。 */
  const fill=color=>`<cx:spPr><a:solidFill><a:srgbClr val="${color.slice(1).toUpperCase()}"/></a:solidFill></cx:spPr>`;
  const series=entries.map((entry,index)=>{
    /// 公式和文本缓存共享首行的系列名称。
    const col=workbookColumn(labels[0].length+index);
    return `<cx:series layoutId="${scalar?'clusteredColumn':model.layoutEx}" uniqueId="{${crypto.randomUUID().toUpperCase()}}">
      <cx:tx><cx:txData><cx:f>Sheet1!$${col}$1</cx:f><cx:v>${esc(entry.name)}</cx:v></cx:txData></cx:tx>
      ${labelsVisible}<cx:dataId val="${index}"/>${layout?`<cx:layoutPr>${layout}</cx:layoutPr>`:''}</cx:series>`;
  }).join('');
  const pareto=model.type==='pareto'?'<cx:series layoutId="paretoLine" ownerIdx="0"><cx:dataId val="0"/></cx:series>':'';
  const title=model.title?`<cx:title pos="t" align="ctr" overlay="${Number(Boolean(format?.titleOverlay))}"><cx:tx><cx:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${esc(model.title)}</a:t></a:r></a:p></cx:rich></cx:tx></cx:title>`:'';
  const legend=model.showLegend?`<cx:legend pos="${format?.legendPosition||(model.type==='waterfall'?'t':'b')}" align="${map?'min':'ctr'}" overlay="${Number(Boolean(format?.legendOverlay))}"/>`:'';
  const axes=hierarchyKinds.has(model.type)||model.type==='funnel'||map?'':
    `<cx:axis id="0"><cx:catScaling gapWidth="0.5"/><cx:tickLabels/></cx:axis><cx:axis id="1"><cx:valScaling/>${model.showGridlines?'<cx:majorGridlines/>':''}<cx:tickLabels/></cx:axis>`;
  return `<cx:chartSpace xmlns:cx="${chartExNamespace}" xmlns:a="${drawing}" xmlns:r="${R}">
    <cx:chartData><cx:externalData r:id="rId1" cx:autoUpdate="0"/>${datasets}</cx:chartData>
    <cx:chart>${title}<cx:plotArea><cx:plotAreaRegion>${series}${pareto}</cx:plotAreaRegion>${axes}</cx:plotArea>${legend}</cx:chart>
    ${model.background==='#ffffff'?'':fill(model.background)}
    </cx:chartSpace>`;
}

/**
 * @brief 从高级图表本体恢复可供画布预览的原始缓存。
 * @param {Element} root ChartEx 文档根。
 * @returns {object|null} 高级图库可理解的数据。
 */
export function readChartExPreview(root) {
  /// 仅识别已知系列，并保持未知扩展图表的字节级往返。
  if (root?.namespaceURI!==chartExNamespace) return null;
  const chart=child(root,'chart');
  const region=child(child(chart,'plotArea'),'plotAreaRegion');
  const plots=children(region,'series');
  const defined=attr(plots[0],'layoutId');
  const subtype=plots.some(plot=>attr(plot,'layoutId')==='paretoLine')?'pareto':
    defined==='clusteredColumn'?'histogram':[...chartSubtypes.values()].find(entry=>entry.layoutEx===defined)?.id;
  if (!subtype) return null;
  const data=new Map(children(child(root,'chartData'),'data').map(entry=>[attr(entry,'id'),entry]));
  const pointValues=level=>{
    /// 缓存可能省略空值，严格按索引定位并避免稀疏数组无限增长。
    const count=Math.min(subtype==='regionMap'?mapChartRows:chartLimits.rows,Math.max(0,Number(attr(level,'ptCount'))||0));
    const values=Array(count).fill(null);
    for (const point of children(level,'pt')) {
      const index=Number(attr(point,'idx'));
      if (Number.isInteger(index)&&index>=0&&index<count) values[index]=point.textContent;
    }
    return values;
  };
  let categories=[];
  const series=[];
  for (const plot of plots.slice(0,chartLimits.series)) {
    if (attr(plot,'layoutId')==='paretoLine') continue;
    const dataset=data.get(attr(child(plot,'dataId')));
    const strings=children(dataset,'strDim');
    const values=pointValues(child(child(dataset,'numDim')||strings.find(dimension=>attr(dimension,'type')==='colorStr'),'lvl'));
    if (!values.length) continue;
    if (!categories.length) {
      const category=strings.find(dimension=>attr(dimension,'type')==='cat')||strings[0];
      const levels=children(category,'lvl').map(pointValues).reverse();
      categories=values.map((_,index)=>levels.map(level=>level[index]).filter(Boolean).join('/')||String(index+1));
    }
    series.push({name:child(child(child(plot,'tx'),'txData'),'v')?.textContent,values});
  }
  const title=child(chart,'title');
  const layout=child(plots[0],'layoutPr');
  /// 地图导入时使用原始的投影及可见区域，分类值保留为可编辑文本。
  const geography=child(layout,'geography');
  const legend=child(chart,'legend'),dataLabels=child(plots[0],'dataLabels'),labelFields=child(dataLabels,'visibility');
  const enabled=value=>value==='1'||value==='true';
  return normalizeChartModel({id:subtype,categories,series,title:title?all(title,'t').map(item=>item.textContent).join('')||'图表标题':'',
    showLegend:Boolean(legend),showDataLabels:subtype==='regionMap'?Boolean(dataLabels):undefined,
    totals:children(child(layout,'subtotals'),'idx').map(node=>Number(attr(node))),
    ...(subtype==='regionMap'?{mapFormat:{projection:attr(geography,'projectionType'),area:attr(geography,'viewedRegionType'),
      titleOverlay:enabled(attr(title,'overlay')),legendPosition:attr(legend,'pos'),legendOverlay:enabled(attr(legend,'overlay')),
      labelContent:enabled(attr(labelFields,'categoryName'))?'category':enabled(attr(labelFields,'seriesName'))?'series':'value',
      labels:Object.keys(mapRegionLabels).find(key=>mapRegionLabels[key]===attr(child(layout,'regionLabelLayout'))),
    }}:{}),
  });
}
