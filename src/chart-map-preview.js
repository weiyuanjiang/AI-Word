/** @file chart-map-preview.js
 *  @brief 绘制离线着色地图、图例和标签，保留 Word 地图格式设置。
 */
import { geoConicEqualArea, geoMercator, geoPath } from 'd3-geo';
import { geoMiller, geoRobinson } from 'd3-geo-projection';
import { chartColor } from './chart-model.js';
import { mapHasCategories, normalizeMapFormat } from './chart-map-model.js';
import { wordMapBoundaries, wordMapGeometry, wordMapMatches } from './chart-map-boundaries.js';

/** @brief 地图画布的无数据颜色与浅色数值端点。 */
const baseColor='#dddddd';
const lightColor='#c9e6ee';

/**
 * @brief 计算地图连续色阶上的一种 RGB 颜色。
 * @param {string} first 起始色。
 * @param {string} last 结束色。
 * @param {number} amount 区间内的取值。
 * @returns {string} 六位十六进制颜色。
 */
function blendMapColor(first,last,amount) {
  /// 每个颜色通道按实际数值在两端颜色之间插值。
  return '#'+[1,3,5].map(offset=>{
    const start=parseInt(first.slice(offset,offset+2),16),end=parseInt(last.slice(offset,offset+2),16);
    return Math.round(start+(end-start)*amount).toString(16).padStart(2,'0');
  }).join('');
}

/**
 * @brief 根据地图范围选择适当的地理边界。
 * @param {object} resource 已加载的国界与行政区。
 * @param {object[]} matches 已解析的带数值地区。
 * @param {string} area Word 地图范围。
 * @returns {object[]} 需要参与绘制和缩放的地理边界。
 */
function mapAreaPlaces(resource,matches,area) {
  /// 省州数据可显示同一国家的区域分界，全球数据采用国家边界。
  const selected=[...new Set(matches.map(entry=>entry.place))];
  if (!selected.length||area==='world') return resource.countries;
  if (area==='dataOnly') return selected;
  const parentIds=new Set(selected.map(place=>place.parent));
  const parents=[...parentIds].map(id=>resource.countriesById.get(id)).filter(Boolean);
  const hasRegions=selected.some(place=>place.id!==place.parent);
  if (area==='countryRegion'||area==='countryRegionList'||area==='auto'&&hasRegions&&parentIds.size===1) {
    const regions=hasRegions?resource.regions.filter(place=>parentIds.has(place.parent)):[];
    return [...new Set([...parents,...regions,...selected])];
  }
  /// 仅覆盖同一洲的普通地图紧贴该洲，多洲数据采用世界视图。
  if (area==='auto'&&parents.length>1&&new Set(parents.map(place=>place.continent)).size===1) {
    return resource.countries.filter(place=>place.continent===parents[0].continent);
  }
  if (area==='auto'&&selected.length===1) return selected;
  return resource.countries;
}

/**
 * @brief 使用预置的数据区间生成适合画布的地图投影。
 * @param {string} kind 图表格式选择的投影。
 * @param {object[]} places 当前地图的绘制范围。
 * @param {number[][]} bounds 绘图区的左上角和右下角。
 * @returns {Function} 带坐标变换和裁剪的地理投影。
 */
function fitMapProjection(kind,places,bounds) {
  /// 全局视图和局部视图分别采用相应的中心和标准纬线。
  const shapes=places.map(wordMapGeometry);
  const center=places.length<=80?places.reduce(([x,y],place)=>[x+place.center[0]/places.length,y+place.center[1]/places.length],[0,0]):[0,0];
  const polar=center[1]<0?-1:1;
  const projection=kind==='mercator'?geoMercator():kind==='miller'?geoMiller():kind==='albers'?
    geoConicEqualArea().parallels([polar*20,polar*50]).rotate([-center[0],0]):geoRobinson();
  return projection.precision(.45).fitExtent(bounds,{type:'FeatureCollection',features:shapes});
}

/**
 * @brief 为地区的数据区间和分类建立统一的填充及图例。
 * @param {object} model 地图图表数据。
 * @param {object[]} matches 可绘制的地区及其值。
 * @returns {object} 地图着色和图例绘制数据。
 */
function mapScale(model,matches) {
  /// 使用完整工作表计算图例范围，匹配失败的行仍保留其数值意义。
  const values=model.series[0].values.filter(value=>value!=null);
  const categories=mapHasCategories(values)?[...new Set(values.map(String))]:null;
  const low=categories||!values.length?0:Math.min(...values);
  const high=categories||!values.length?0:Math.max(...values);
  const mainColor=chartColor(model,0),secondary=chartColor(model,1);
  const diverging=model.mapFormat.scale==='diverging';
  /**
   * @brief 在相异或连续色阶上求某个比例的位置。
   * @param {number} amount 色阶比例。
   * @returns {string} 比例对应颜色。
   */
  const ramp=amount=>{
    /// 相异色阶保留中点浅色，两端各使用一个系列色板颜色。
    if (!diverging) return blendMapColor(lightColor,mainColor,amount);
    return amount<.5?blendMapColor(secondary,'#f5f5f5',amount*2):blendMapColor('#f5f5f5',mainColor,(amount-.5)*2);
  };
  const points=new Map(matches.map(({place,value})=>[place.id,categories?
    chartColor(model,categories.indexOf(String(value))):ramp(high===low ? .72 : (value-low)/(high-low))]));
  return {points,low,high,categories,ramp};
}

/**
 * @brief 按 Word 地图的图例位置绘制分类图例或连续色条。
 * @param {CanvasRenderingContext2D} pen 图表画布。
 * @param {object} model 地图参数与系列名称。
 * @param {object} scale 已准备的地图配色。
 */
function drawMapLegend(pen,model,scale) {
  /// 横向和纵向图例共用配色，端点按当前绘制方向排列。
  const position=model.mapFormat.legendPosition;
  const horizontal=position==='t'||position==='b';
  const top=position==='b'?275:position==='t'?(model.title?36:13):51;
  const left=horizontal?225:position==='l'?17:scale.categories?456:502;
  pen.textAlign='left';
  pen.font='10px "Microsoft YaHei UI",sans-serif';
  pen.fillStyle=model.labelColor;
  pen.fillText(model.series[0].name,left,top+8,Math.min(95,548-left));
  if (scale.categories) {
    const columns=horizontal?6:1;
    const origin=horizontal?31:left;
    scale.categories.slice(0,horizontal?12:13).forEach((label,index)=>{
      const x=origin+index%columns*82,y=top+16+Math.floor(index/columns)*13;
      pen.fillStyle=chartColor(model,index);
      pen.fillRect(x,y,9,9);
      pen.fillStyle=model.labelColor;
      pen.fillText(label,x+13,y+8,Math.min(69,548-x-13));
    });
    return;
  }
  const gradient=horizontal?pen.createLinearGradient(left,0,left+102,0):pen.createLinearGradient(0,top+101,0,top+17);
  for (const index of [0,.25,.5,.75,1]) gradient.addColorStop(index,scale.ramp(index));
  pen.fillStyle=gradient;
  pen.fillRect(left,top+17,horizontal?102:9,horizontal?9:84);
  pen.fillStyle=model.labelColor;
  if (horizontal) {
    pen.fillText(String(scale.low),left-29,top+25,26);
    pen.fillText(String(scale.high),left+107,top+25,31);
  } else {
    pen.fillText(String(scale.high),left+14,top+24,31);
    pen.fillText(String(scale.low),left+14,top+101,31);
  }
}

/**
 * @brief 绘制着色地图及数据图例。
 * @param {CanvasRenderingContext2D} pen 固定逻辑尺寸的图表画布。
 * @param {object} input 已检查的图表数据和格式。
 * @returns {boolean} 已绘制地图类型。
 */
export function drawWordMap(pen,input) {
  /// 同一张地图为插入图库、正文、打印和 DOCX 备用图共用。
  const model={...input,mapFormat:normalizeMapFormat(input.mapFormat)};
  pen.fillStyle=model.labelColor;
  pen.textAlign='center';
  pen.font='18px "Microsoft YaHei UI",sans-serif';
  const {matches}=wordMapMatches(model);
  const scale=mapScale(model,matches);
  const resource=wordMapBoundaries();
  if (resource) {
    const places=mapAreaPlaces(resource,matches,model.mapFormat.area);
    /// 为相应的图例边缘留出空间，允许覆盖布局保持完整绘图区。
    const {titleOverlay,legendPosition,legendOverlay}=model.mapFormat;
    const bounds=[[21,model.title&&!titleOverlay?41:18],[537,295]];
    if (model.showLegend&&!legendOverlay) {
      if (legendPosition==='r') bounds[1][0]=scale.categories?445:490;
      if (legendPosition==='l') bounds[0][0]=scale.categories?111:73;
      if (legendPosition==='b') bounds[1][1]=269;
      if (legendPosition==='t') bounds[0][1]=model.title?74:51;
    }
    const projection=fitMapProjection(model.mapFormat.projection,places,bounds);
    const trace=geoPath(projection,pen);
    const drawPlace=(place,fill)=>{
      /// 保留水域和空洞，边界以一条细线绘制。
      pen.beginPath();
      trace(wordMapGeometry(place));
      pen.fillStyle=fill;
      pen.fill('evenodd');
      pen.strokeStyle=model.background==='#303030'?'#4a4a4a':'#ffffff';
      pen.lineWidth=.52;
      pen.stroke();
    };
    places.forEach(place=>drawPlace(place,baseColor));
    /// 先绘制国家数据再绘制更细的行政区，避免国家填充遮盖省州。
    const layers=[...new Set(matches.map(entry=>entry.place))].sort((a,b)=>Number(b.id===b.parent)-Number(a.id===a.parent));
    const active=new Set(places.map(place=>place.id));
    layers.filter(place=>active.has(place.id)||active.has(place.parent)).forEach(place=>drawPlace(place,scale.points.get(place.id)));
    if (model.mapFormat.labels!=='none'||model.showDataLabels) {
      /// 自动显示适合区域尺寸的标签，所有标签选项保留更小的地区。
      const measured=geoPath(projection);
      const shown=[];
      pen.font='9px "Microsoft YaHei UI",sans-serif';
      pen.textAlign='center';
      for (const {place,value} of matches) {
        const feature=wordMapGeometry(place);
        /// 按数据标签格式读取工作表中的原始值、地区或系列名。
        const label=!model.showDataLabels||model.mapFormat.labelContent==='category'?place.label:
          model.mapFormat.labelContent==='series'?model.series[0].name:String(value);
        const [x,y]=projection(place.center);
        if (!Number.isFinite(x)||!Number.isFinite(y)||x<15||x>540||y<40||y>296) continue;
        if (model.mapFormat.labels!=='all'&&(measured.area(feature)<150||shown.some(([a,b])=>Math.abs(a-x)<45&&Math.abs(b-y)<13))) continue;
        pen.strokeStyle='#fff';
        pen.lineWidth=2.5;
        pen.strokeText(label,x,y,68);
        pen.fillStyle='#303030';
        pen.fillText(label,x,y,68);
        shown.push([x,y]);
      }
    }
    /// 保留离线地理数据来源，与 Office 的在线图例署名对应。
    pen.font='8px "Segoe UI",sans-serif';
    pen.textAlign='right';
    pen.fillStyle=model.labelColor;
    pen.fillText('Natural Earth',539,310);
    if (!matches.length) {
      pen.textAlign='center';
      pen.font='12px "Microsoft YaHei UI",sans-serif';
      pen.fillText('请在图表数据中输入可识别的地区。',262,300);
    }
  }
  /// 覆盖式标题在地图上方绘制，普通标题位于预留出的空白。
  if (model.title) {
    pen.fillStyle=model.labelColor;
    pen.textAlign='center';
    pen.font='18px "Microsoft YaHei UI",sans-serif';
    pen.fillText(model.title,280,27,520);
  }
  if (model.showLegend) drawMapLegend(pen,model,scale);
  return true;
}
