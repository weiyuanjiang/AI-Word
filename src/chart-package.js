/**
 * @file chart-package.js
 * @brief 生成可由 Word 和 Excel 打开的图表及嵌入工作簿部件。
 */
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { chartColor, chartLimits, chartSubtypes, normalizeChartModel, numericChartCategories, sampleChartModel } from './chart-model.js';
import { chartCategoryRows, chartExNamespace, chartExPartType, chartExRelationship, readChartExPreview, writeChartEx } from './chart-ex.js';
import { readChartPreview } from './chart-preview.js';
import { R, all, attr, child, children, esc } from './word-xml.js';
import chartExStyle from './word-chart-ex-style.xml?raw';
import { mapChartRows } from './chart-map-model.js';

const drawing='http://schemas.openxmlformats.org/drawingml/2006/main';
const chart=drawing.replace('/main','/chart');
const spreadsheet='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const packageLinks='http://schemas.openxmlformats.org/package/2006/relationships';
const packageTypes='http://schemas.openxmlformats.org/package/2006/content-types';
const editorNamespace='urn:word-electron:chart-editor:1';
const editorExtension='{3D36B046-A693-4709-9A40-154BAD114271}';
/** @brief 工作簿的自定义属性存储高级图表的编辑状态。 */
const workbookProperties='http://schemas.openxmlformats.org/officeDocument/2006/custom-properties';
const workbookPropertyType='application/vnd.openxmlformats-officedocument.custom-properties+xml';
const workbookPropertyName='WordElectronChart';
const chartStyleRelationship='http://schemas.microsoft.com/office/2011/relationships';
const chartStyleNamespace='http://schemas.microsoft.com/office/drawing/2012/chartStyle';
const xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const plotNames={column:'barChart',bar:'barChart',line:'lineChart',area:'areaChart',pie:'pieChart',doughnut:'doughnutChart',scatter:'scatterChart',radar:'radarChart',bubble:'bubbleChart',surface:'surfaceChart',stock:'stockChart'};
const axisIds=[91491001,91491002,91491003];
const secondaryAxisIds=[91491004,91491005];
const valueTag=(name,value)=>`<c:${name} val="${value}"/>`;

/**
 * @brief 将工作表列序号转换成工作表地址。
 * @param {number} index 从零开始的列序号。
 * @returns {string} 工作表列名。
 */
function columnLetter(index) {
  /// 图表数据区共有一个类别列及最多八个系列列。
  return String.fromCharCode(65+index);
}

/**
 * @brief 将工作表数据写成 Excel 的标准压缩包。
 * @param {object} model 已规范化的图表数据。
 * @param {string[][]} categories 类别在工作表中的列值。
 * @param {object|null} metadata 可选的图表编辑属性。
 * @returns {Uint8Array} 嵌入工作簿的 ZIP 字节。
 */
function worksheetPackage(model,categories,metadata) {
  /// 类别名与系列名使用内联字符串，数值使用原生数值单元格。
  const rows=[[...categories[0].map((_,i)=>categories[0].length===1?'':`类别 ${i+1}`),...model.series.map(entry=>entry.name)],...categories.map((category,index)=>[
    ...category.map(value=>numericChartCategories(model.type)?Number(value):value),...model.series.map(entry=>entry.values[index]),
  ])];
  const sheet=rows.map((row,index)=>`<row r="${index+1}">${row.map((value,column)=>{
    if (value==null) return '';
    const cell=`${columnLetter(column)}${index+1}`;
    return typeof value==='number' ? `<c r="${cell}"><v>${value}</v></c>` : `<c r="${cell}" t="inlineStr"><is><t xml:space="preserve">${esc(value)}</t></is></c>`;
  }).join('')}</row>`).join('');
  /// 保留工作簿、工作表和它们各自的关系，使 Excel 能打开和另存数据。
  const types=['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>',
    metadata?`<Override PartName="/docProps/custom.xml" ContentType="${workbookPropertyType}"/>`:''].join('');
  const entries={
    '[Content_Types].xml':`<Types xmlns="${packageTypes}">${types}</Types>`,
    '_rels/.rels':`<Relationships xmlns="${packageLinks}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/>
      ${metadata?`<Relationship Id="rId2" Type="${R}/custom-properties" Target="docProps/custom.xml"/>`:''}</Relationships>`,
    'xl/workbook.xml':`<workbook xmlns="${spreadsheet}" xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels':`<Relationships xmlns="${packageLinks}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml':`<worksheet xmlns="${spreadsheet}"><dimension ref="A1:${columnLetter(rows[0].length-1)}${rows.length}"/><sheetData>${sheet}</sheetData></worksheet>`,
  };
  /// ChartEx 本体保持原生结构，应用数据采用 Excel 支持的自定义属性部件。
  if (metadata) entries['docProps/custom.xml']=`<Properties xmlns="${workbookProperties}" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
    <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="${workbookPropertyName}"><vt:lpwstr>${esc(JSON.stringify(metadata))}</vt:lpwstr></property></Properties>`;
  return zipSync(Object.fromEntries(Object.entries(entries).map(([name,entry])=>[name,strToU8(xml+entry)])));
}

/**
 * @brief 构造高级图表所需的原生图表样式和颜色部件。
 * @param {object} model 图表模型。
 * @returns {object[]} 具有明确内容类型的两个原生部件。
 */
function chartExAppearance(model) {
  /// 默认图表样式引用有序配色，系列数量超过配色数时由 Office 循环。
  const colors=Array.from({length:6},(_,index)=>`<a:srgbClr val="${chartColor(model,index).slice(1).toUpperCase()}"/>`).join('');
  const palette=`<cs:colorStyle xmlns:cs="${chartStyleNamespace}" xmlns:a="${drawing}" meth="cycle" id="10">${colors}<cs:variation/></cs:colorStyle>`;
  return [['application/vnd.ms-office.chartstyle+xml',chartExStyle],['application/vnd.ms-office.chartcolorstyle+xml',palette]]
    .map(([type,value])=>({type,extension:'xml',data:strToU8(value).toBase64(),relations:[]}));
}

/**
 * @brief 生成图表公式和与公式对应的序列缓存。
 * @param {string} name ChartML 属性名。
 * @param {string} cells 工作簿地址。
 * @param {Array<string|number|null>} points 缓存数据。
 * @param {boolean} numeric 是否为数值。
 * @returns {string} 公式与缓存 XML。
 */
function chartReference(name,cells,points,numeric) {
  /// 保留缓存索引及空白单元格位置，Word 可先显示缓存再打开工作簿。
  const kind=numeric?'num':'str';
  const values=points.map((point,index)=>point==null?'':`<c:pt idx="${index}"><c:v>${esc(point)}</c:v></c:pt>`).join('');
  return `<c:${name}><c:${kind}Ref><c:f>Sheet1!${cells}</c:f><c:${kind}Cache>${numeric?'<c:formatCode>General</c:formatCode>':''}${valueTag('ptCount',points.length)}${values}</c:${kind}Cache></c:${kind}Ref></c:${name}>`;
}

/**
 * @brief 为图表系列确定填充、线条和散点的显示格式。
 * @param {object} model 图表的数据模型。
 * @param {number} index 系列序号。
 * @returns {string} 单个系列所用的形状属性。
 */
function seriesShape(model,index) {
  /// 折线、散点和雷达可以用线条呈现，柱形和面积使用实心填充。
  const fill=`<a:solidFill><a:srgbClr val="${chartColor(model,index).slice(1).toUpperCase()}"/></a:solidFill>`;
  const line=['line','scatter','radar'].includes(model.type)&&model.radarStyle!=='filled';
  const edge=model.scatterStyle==='marker' ? '<a:noFill/>' : fill;
  return `<c:spPr>${line?`<a:ln w="28575">${edge}</a:ln>`:fill}</c:spPr>`;
}

/**
 * @brief 写入一个可在 Excel 中编辑的图表系列。
 * @param {object} model 当前图表的格式和类别。
 * @param {object} entry 当前数据系列。
 * @param {number} index 系列顺序。
 * @returns {string} ChartML 系列。
 */
function chartSeries(model,entry,index) {
  /// 所有系列引用同一个工作表，散点图使用独立的 X 和 Y 数值范围。
  const col=columnLetter(index+1);
  const last=model.categories.length+1;
  const numeric=numericChartCategories(model.type);
  const values=chartReference(numeric?'yVal':'val',`$${col}$2:$${col}$${last}`,entry.values,true);
  const categories=chartReference(numeric?'xVal':'cat',`$A$2:$A$${last}`,numeric?model.categories.map(Number):model.categories,numeric);
  const pie=['pie','doughnut'].includes(model.type);
  const style=pie ? model.categories.map((_,position)=>`<c:dPt>${valueTag('idx',position)}${seriesShape(model,position)}</c:dPt>`).join('') :
    model.type==='stock'?'<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>':seriesShape(model,index);
  const markers=['scatter','line','stock'].includes(model.type) ?
    `<c:marker>${valueTag('symbol',model.markers?'circle':'none')}${model.markers?valueTag('size',5)+seriesShape({...model,type:'column'},index):''}</c:marker>` : '';
  const smooth=['scatter','line'].includes(model.type)&&!model.depth?valueTag('smooth',model.smooth?1:0):'';
  /// 气泡面积引用紧邻 Y 值的工作表列。
  const sizes=chartReference('bubbleSize',`$${columnLetter(index+2)}$2:$${columnLetter(index+2)}$${last}`,model.series[index+1]?.values || entry.values.map(()=>10),true);
  const bubble=model.type==='bubble'?sizes+valueTag('bubble3D',model.bubble3D?1:0):'';
  return `<c:ser>${valueTag('idx',index)}${valueTag('order',index)}${chartReference('tx',`$${col}$1`,[entry.name],false)}
    ${style}${markers}${categories}${values}${bubble}${smooth}</c:ser>`;
}

/**
 * @brief 生成类别轴或数值轴及交叉轴的关系。
 * @param {boolean} numeric 是否为数值轴。
 * @param {string} position 轴的位置。
 * @param {number} id 轴标识。
 * @param {number} cross 相交轴标识。
 * @param {object} options 网格线和格式选项。
 * @returns {string} 与绘图区关联的坐标轴。
 */
function chartAxis(numeric,position,id,cross,{grid=false,percent=false,hidden=false,depth=false}={}) {
  /// 图表和轴使用相同的两个标识，数值轴可显示百分比和主网格线。
  const tag=depth?'serAx':numeric?'valAx':'catAx';
  return `<c:${tag}>${valueTag('axId',id)}<c:scaling>${valueTag('orientation','minMax')}</c:scaling>${valueTag('delete',hidden?1:0)}${valueTag('axPos',position)}
    ${grid?'<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>':''}<c:numFmt formatCode="${percent?'0%':'General'}" sourceLinked="0"/>
    ${valueTag('majorTickMark','none')}${valueTag('minorTickMark','none')}${valueTag('tickLblPos','nextTo')}
    ${valueTag('crossAx',cross)}${valueTag('crosses',position==='r'?'max':'autoZero')}${depth?'':numeric?valueTag('crossBetween','between'):valueTag('auto',1)+valueTag('lblAlgn','ctr')+valueTag('lblOffset',100)}</c:${tag}>`;
}

/**
 * @brief 为同一坐标轴上的一组系列写入 ChartML 图表类型。
 * @param {object} model 当前的图表或组合图子类型。
 * @param {number[]} indexes 已分配的工作表系列索引。
 * @param {number[]} axes 对应的坐标轴序号。
 * @returns {string} 带引用的原生图形。
 */
function plotSeries(model,indexes,axes) {
  /// 根据正交、三维或复式图形的定义决定部件名称和系列。
  const plain=plotNames[model.type];
  const name=model.split?'ofPieChart':model.depth&&!model.contour?plain.replace(/Chart$/,'3DChart'):plain;
  const pie=['pie','doughnut'].includes(model.type);
  const surface=model.type==='surface';
  const stock=model.type==='stock';
  const bar=plain==='barChart';
  const options=(bar?valueTag('barDir',model.type==='bar'?'bar':'col'):'')+(model.grouping?valueTag('grouping',model.grouping):'')+
    (model.scatterStyle?valueTag('scatterStyle',model.scatterStyle):'')+(model.radarStyle?valueTag('radarStyle',model.radarStyle):'')+
    (model.split?valueTag('ofPieType',model.split):'')+(surface?valueTag('wireframe',model.wireframe?1:0):'');
  const selected=pie?indexes.slice(0,1):model.type==='bubble'?indexes.filter(index=>index%2===0):indexes;
  const series=selected.map(index=>chartSeries(stock?{...model,markers:index===indexes.at(-1)}:model,model.series[index],index)).join('');
  const stockLayout=stock?'<c:hiLowLines/>'+(model.stock.includes('o')?'<c:upDownBars><c:gapWidth val="100"/><c:upBars/><c:downBars/></c:upDownBars>':''):'';
  const pieLayout=model.split?valueTag('gapWidth',100)+valueTag('splitType','pos')+valueTag('splitPos',2)+valueTag('secondPieSize',75):
    model.type==='doughnut'?valueTag('holeSize',55):'';
  const barLayout=bar?valueTag('gapWidth',150)+(model.depth?valueTag('gapDepth',150):valueTag('overlap',model.grouping==='clustered'?0:100)):'';
  const lineLayout=model.type==='line'?model.depth?valueTag('gapDepth',150):valueTag('marker',model.markers?1:0)+valueTag('smooth',0):'';
  const bubbleLayout=model.type==='bubble'?valueTag('bubble3D',model.bubble3D?1:0)+valueTag('bubbleScale',100):'';
  /// 数据标签紧随系列定义，曲面图沿用该类型自己的色阶布局。
  const labels=model.showDataLabels&&!surface?`<c:dLbls>${valueTag('showLegendKey',0)}${valueTag('showVal',1)}${valueTag('showCatName',0)}${valueTag('showSerName',0)}</c:dLbls>`:'';
  return `<c:${name}>${options}${surface||stock?'':valueTag('varyColors',pie?1:0)}${series}${labels}${barLayout}${lineLayout}
    ${pieLayout}${bubbleLayout}${stockLayout}${pie?'':axes.map(id=>valueTag('axId',id)).join('')}</c:${name}>`;
}

/**
 * @brief 写入绘图区，组合图、成交量和三维图具有独立坐标轴。
 * @param {object} model 已规范化的图表。
 * @returns {string} 含数据系列与坐标轴的 ChartML。
 */
function chartPlot(model) {
  const indexes=model.series.map((_,index)=>index);
  const axes=model.depthAxis?axisIds:axisIds.slice(0,2);
  const group=(type,positions,ids)=>positions.length?plotSeries({...model,type,grouping:type==='column'?'clustered':type==='area'?'stacked':'standard'},positions,ids):'';
  let plots;
  let secondary=false;
  if (model.type==='combo') {
    /// 根据已有的系列分配为主轴和次轴分别建立系列组合。
    secondary=model.series.some(entry=>entry.secondAxis);
    plots=[false,true].flatMap(second=>['area','column','line'].map(type=>group(type,
      indexes.filter(index=>model.series[index].chartType===type&&model.series[index].secondAxis===second),second?secondaryAxisIds:axes))).join('');
  } else if (model.type==='stock'&&model.stock.startsWith('v')) {
    /// 成交量使用柱形图，并在价格轴上绘制最高最低收盘价。
    secondary=true;
    plots=group('column',[0],axes)+plotSeries(model,indexes.slice(1),secondaryAxisIds);
  } else plots=plotSeries(model,indexes,axes);
  const horizontal=model.type==='bar';
  const numeric=numericChartCategories(model.type);
  const axisMarkup=['pie','doughnut'].includes(model.type)?'':
    chartAxis(numeric,horizontal?'l':'b',axes[0],axes[1])+chartAxis(true,horizontal?'b':'l',axes[1],axes[0],{grid:model.showGridlines,percent:model.grouping==='percentStacked'})+
    (model.depthAxis?chartAxis(false,'b',axes[2],axes[1],{depth:true}):'')+
    (secondary?chartAxis(false,'b',secondaryAxisIds[0],secondaryAxisIds[1],{hidden:true})+chartAxis(true,'r',secondaryAxisIds[1],secondaryAxisIds[0]):'');
  return `<c:plotArea><c:layout/>${plots}${axisMarkup}</c:plotArea>`;
}

/**
 * @brief 把编辑器中的图表转换成原生绘图的资源清单。
 * @param {object} input 图表数据。
 * @returns {object|null} 带图表、外部工作簿和关系的原生绘图记录。
 */
export function authoredChartPackage(input) {
  /// 通过共享验证保护文档中的格式和值。
  const model=normalizeChartModel(input);
  if (!model) return null;
  /// 传统和高级图表共享数据工作簿，并通过同一标记恢复便携版编辑项。
  const categories=chartCategoryRows(model);
  const settings=model.type==='combo'?model.series.map(entry=>[entry.chartType,entry.secondAxis]):null;
  /// 兼容旧图表标记，独立记录外观选项。
  const {style,palette,background,showDataLabels,showGridlines}=model;
  /// 扩展工作表属性存放地图投影和标签等独立选项。
  const appearance={style,palette,background,showDataLabels,showGridlines,...(model.mapFormat?{mapFormat:model.mapFormat}:{})};
  const metadata={id:model.id,columns:categories[0].length,options:settings,appearance};
  const marker=`<we:editor xmlns:we="${editorNamespace}" subtype="${model.id}" columns="${categories[0].length}" options="${esc(JSON.stringify(settings))}" appearance="${esc(JSON.stringify(appearance))}"/>`;
  const view3D=model.depth?`<c:view3D>${valueTag('rotX',model.contour?90:15)}${valueTag('rotY',model.contour?0:20)}${valueTag('rAngAx',1)}</c:view3D>`:'';
  const title=model.title?`<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t xml:space="preserve">${esc(model.title)}</a:t></a:r></a:p></c:rich></c:tx><c:layout/><c:overlay val="0"/></c:title>`:'';
  const legend=model.showLegend?`<c:legend>${valueTag('legendPos','b')}<c:layout/>${valueTag('overlay',0)}</c:legend>`:'';
  const frame=background==='#ffffff'?'':`<c:spPr><a:solidFill><a:srgbClr val="${background.slice(1).toUpperCase()}"/></a:solidFill></c:spPr>`;
  const text=background==='#303030'?'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr><a:solidFill><a:srgbClr val="F0F0F0"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr/></a:p></c:txPr>':'';
  const content=model.layoutEx?writeChartEx(model,categories):
    `<c:chartSpace xmlns:c="${chart}" xmlns:a="${drawing}" xmlns:r="${R}">${valueTag('lang','zh-CN')}${valueTag('roundedCorners',0)}
    <c:chart>${title}${valueTag('autoTitleDeleted',model.title?0:1)}${view3D}${chartPlot(model)}${legend}${valueTag('plotVisOnly',1)}${valueTag('dispBlanksAs','gap')}</c:chart>${frame}${text}
    <c:externalData r:id="rId1">${valueTag('autoUpdate',0)}</c:externalData>
    <c:extLst><c:ext uri="${editorExtension}">${marker}</c:ext></c:extLst></c:chartSpace>`;
  const prefix=model.layoutEx?'cx':'c';
  const namespace=model.layoutEx?chartExNamespace:chart;
  const extended=model.layoutEx?chartExAppearance(model):[];
  const relationships=[{id:'rId1',type:R+'/package',asset:1},...extended.map((_,index)=>({
    id:`rId${index+2}`,type:`${chartStyleRelationship}/${index?'chartColorStyle':'chartStyle'}`,asset:index+2,
  }))];
  /// 使用 Word 图形部件的通用打包结构，保留从图表到 XLSX 的引用。
  return {
    markup:`<a:graphic xmlns:a="${drawing}"><a:graphicData uri="${namespace}"><${prefix}:chart xmlns:${prefix}="${namespace}" xmlns:r="${R}" r:id="rId1"/></a:graphicData></a:graphic>`,
    references:[{id:'rId1',type:model.layoutEx?chartExRelationship:R+'/chart',asset:0}],
    assets:[
      {type:model.layoutEx?chartExPartType:'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
        extension:'xml',data:strToU8(xml+content).toBase64(),relations:relationships},
      {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',extension:'xlsx',data:worksheetPackage(model,categories,model.layoutEx?metadata:null).toBase64(),relations:[]},
      ...extended,
    ],
  };
}

/**
 * @brief 从内置图表的嵌入工作簿中读取共享字符串和单元格。
 * @param {Uint8Array} bytes 工作簿内容。
 * @returns {object} 工作表单元格及应用的图表属性。
 */
function worksheetData(bytes) {
  /// 仅读取图表编辑所需的表格和共享字符串，避免解包无关部件。
  const parts=unzipSync(bytes,{filter:entry=>entry.originalSize<=4*1024*1024&&
    ['xl/worksheets/sheet1.xml','xl/sharedStrings.xml','docProps/custom.xml'].includes(entry.name)});
  const parser=new DOMParser();
  const read=name=>parts[name]?parser.parseFromString(strFromU8(parts[name]),'application/xml').documentElement:null;
  const shared=children(read('xl/sharedStrings.xml'),'si').map(item=>all(item,'t').map(text=>text.textContent).join(''));
  const rows=[];
  for (const cell of all(read('xl/worksheets/sheet1.xml'),'c')) {
    const address=/^([A-L])([1-9][0-9]{0,2})$/.exec(attr(cell,'r')||'');
    if (!address || Number(address[2])>mapChartRows+1) continue;
    const row=(rows[Number(address[2])-1]??=[]);
    const column=address[1].charCodeAt(0)-65;
    const type=attr(cell,'t');
    const value=child(cell,'v')?.textContent;
    row[column]=type==='inlineStr'?all(cell,'t').map(text=>text.textContent).join(''):type==='s'?(shared[Number(value)]||''):value;
  }
  /// 限定到应用写入的工作簿属性，普通原生工作簿保持只读式保留路径。
  const property=children(read('docProps/custom.xml'),'property').find(item=>attr(item,'name')===workbookPropertyName);
  return {rows,metadata:property?JSON.parse(child(property,'lpwstr')?.textContent||'null'):null};
}

/**
 * @brief 从用户选择的本地 XLSX 更新可编辑图表的数据。
 * @param {Uint8Array} bytes 本地 Excel 工作簿。
 * @param {object} previous 要更新的图表。
 * @returns {object|null} 保留格式和坐标轴的可编辑数据模型。
 */
export function readWordChartWorkbook(bytes,previous) {
  /// 读取第一张数据表的第一列作为类别，首行其余列用作系列标题。
  const {rows,metadata}=worksheetData(bytes);
  const [headers,...rest]=rows;
  const entries=rest.filter(row=>row?.some(value=>value!=null&&String(value).trim()));
  const columns=metadata?Math.max(1,Math.min(4,Number(metadata.columns)||1)):1;
  if(!headers||headers.length<=columns||!entries.length) return null;
  return normalizeChartModel({...previous,categories:entries.map(row=>Array.from({length:columns},(_,index)=>row[index]??'').join('/')),
    series:Array.from({length:headers.length-columns},(_,index)=>({
      ...previous.series[index],name:headers[index+columns],values:entries.map(row=>row[index+columns]??null),
    }))});
}

/**
 * @brief 读取本地 Office CRTX 中的图表类型和基础格式。
 * @param {Uint8Array} bytes 用户选择的图表模板。
 * @returns {object|null} 可应用到图表或新建图表的模板模型。
 */
export function readWordChartTemplate(bytes) {
  /// 模板只读取已知 OPC 图表部件，不加载关系中的链接与脚本。
  const parts=unzipSync(bytes,{filter:entry=>entry.originalSize<=2*1024*1024&&
    /^(?:word\/)?charts?\/chart(?:Ex)?\d*\.xml$/i.test(entry.name)});
  const part=Object.values(parts)[0];
  if(!part) return null;
  const root=new DOMParser().parseFromString(strFromU8(part),'application/xml').documentElement;
  if(![chart,chartExNamespace].includes(root.namespaceURI)) return null;
  const preview=readChartExPreview(root)||readChartPreview(root);
  const plot=child(child(root,'chart'),'plotArea');
  /// Word 模板可能仅含格式；根据绘图类型定位内置子类型。
  const kind=['bar','line','area','pie','doughnut','scatter','radar','bubble','stock','surface'].find(type=>
    children(plot,type+'Chart').length||children(plot,type+'3DChart').length);
  const inferred=kind==='bar'?(attr(child(child(plot,'barChart')||child(plot,'bar3DChart'),'barDir'))==='bar'?'bar':'column'):kind;
  const options=[...chartSubtypes.values()].filter(type=>type.type===(preview?.type||inferred));
  const type=options.find(item=>Boolean(item.depth)===Boolean(preview?.depth)&&(!preview?.grouping||item.grouping===preview.grouping))||options[0];
  if(!type) return null;
  const sample=sampleChartModel(type.id);
  const background=attr(child(child(child(root,'spPr'),'solidFill'),'srgbClr'));
  return normalizeChartModel({...sample,...preview,id:type.id,background:background?'#'+background:sample.background});
}

/**
 * @brief 从便携版生成的图表中恢复可编辑模型。
 * @param {Element} root 原生图表 XML。
 * @param {Uint8Array} workbook 图表关联工作簿。
 * @returns {object|null} 可编辑模型，其他原生图表继续走保留路径。
 */
export function readAuthoredChart(root,workbook) {
  /// 只编辑由当前引擎生成的图表，保留外部图表上的完整样式和内容。
  const extension=children(child(root,'extLst'),'ext').find(item=>attr(item,'uri')===editorExtension);
  const marker=child(extension,'editor');
  const legacy=marker?.namespaceURI===editorNamespace;
  if (!workbook||!legacy&&root?.namespaceURI!==chartExNamespace) return null;
  try {
    const sheet=worksheetData(workbook);
    const [headers,...rows]=sheet.rows;
    if (!headers || !rows.length) return null;
    const chart=child(root,'chart');
    const metadata=sheet.metadata||(legacy?{
      id:attr(marker,'subtype'),columns:attr(marker,'columns'),options:JSON.parse(attr(marker,'options')||'null'),
      appearance:JSON.parse(attr(marker,'appearance')||'null'),
    }:null);
    if (!metadata) return null;
    /// 从工作表恢复层次路径，旧版本的工作表仍按单类别列读取。
    const columns=Math.max(1,Math.min(4,Number(metadata.columns)||1));
    const {options,appearance}=metadata;
    return normalizeChartModel({
      ...appearance,
      id:metadata.id,title:all(child(chart,'title'),'t').map(item=>item.textContent).join(''),
      showLegend:Boolean(child(chart,'legend')),categories:Array.from(rows,row=>Array.from({length:columns},(_,i)=>row?.[i]??'').join('/')),
      totals:all(chart,'subtotals').flatMap(node=>children(node,'idx')).map(node=>Number(attr(node))),
      series:Array.from({length:Math.max(0,headers.length-columns)},(_,index)=>({
        name:headers[index+columns],values:Array.from(rows,row=>row?.[index+columns]??null),
        chartType:options?.[index]?.[0],secondAxis:options?.[index]?.[1],
      })),
    });
  } catch {
    /// 嵌入数据异常时使用原始图表和缓存预览。
    return null;
  }
}
