/** @file chart-map-boundaries.js
 *  @brief 使用 Natural Earth 5.1.2 公共领域数据匹配国家和行政区。
 */
import { gunzipSync, strFromU8 } from 'fflate';

/** @brief 共享已加载的地图索引，并按需解码最近访问的地理轮廓。 */
let mapResource;
let mapResourceLoading;
const geometryCache=new WeakMap();

/**
 * @brief 规范地区名，为同一地区的中英文别名和 ISO 编号建立索引。
 * @param {string} label 地区名称或编号。
 * @returns {string} 规范的比较键。
 */
function placeKey(label) {
  /// 去除重音、分隔符与大小写差异，保留各语言的文字。
  return String(label||'').normalize('NFKD').toLowerCase().replace(/\p{M}/gu,'').replace(/[^\p{L}\p{N}]/gu,'');
}

/**
 * @brief 读取随应用分发的地区资源。
 * @returns {Promise<object>} 已建立地区索引的离线资源。
 */
export function loadWordMapBoundaries() {
  /// 合并并行请求，遇到暂时的读取问题时允许下次重试。
  mapResourceLoading ??= fetch(import.meta.env.BASE_URL+'word-map-boundaries.bin').then(async response=>{
    if (!response.ok) throw new Error('无法加载着色地图边界。');
    const payload=JSON.parse(strFromU8(gunzipSync(new Uint8Array(await response.arrayBuffer()))));
    const toPlace=([id,parent,continent,name,label,aliases,center,outline])=>({id,parent,continent,name,label,aliases,center,outline});
    const countries=payload.countries.map(toPlace),regions=payload.provinces.map(toPlace);
    const countriesById=new Map(countries.map(item=>[item.id,item]));
    const aliases=new Map();
    for (const place of [...countries,...regions]) {
      /// 地区既可以用完整名称查找，也可以省略常见的中文行政区后缀。
      const entries=[...place.aliases,place.id,place.label.replace(/(特别行政区|维吾尔自治区|壮族自治区|回族自治区|自治区|省|州|市)$/u,'')];
      for (const name of new Set(entries.map(placeKey).filter(Boolean))) {
        const list=aliases.get(name)||[];
        list.push(place);
        aliases.set(name,list);
      }
    }
    /// 常用缩写是本地别名，避免每次查找都依赖网络地理服务。
    for (const [key,id] of Object.entries({'英国':'GBR','阿联酋':'ARE','us':'USA','uk':'GBR','uae':'ARE','中国':'CHN','中國':'CHN','中国大陆':'CHN'})) {
      const place=countriesById.get(id);
      if (place) aliases.set(placeKey(key),[place]);
    }
    return mapResource={precision:payload.precision,source:payload.source,countries,regions,countriesById,aliases};
  }).catch(error=>{
    mapResourceLoading=null;
    throw error;
  });
  return mapResourceLoading;
}

/**
 * @brief 取得已经装入内存的地图索引。
 * @returns {object|undefined} 地图资源和别名表。
 */
export function wordMapBoundaries() {
  /// 预览和文档写入共享启动阶段已经加载的资源。
  return mapResource;
}

/**
 * @brief 从增量坐标还原 D3 使用的 GeoJSON 多多边形。
 * @param {object} place 文件包中的地区。
 * @returns {object} 对应地理边界。
 */
export function wordMapGeometry(place) {
  /// 生成闭合且方向明确的边界环，保留飞地、岛屿和内环。
  if (geometryCache.has(place)) return geometryCache.get(place);
  const precision=mapResource.precision;
  const coordinates=place.outline.map(polygon=>polygon.map(ring=>{
    let x=0,y=0;
    const points=[];
    for (let index=0;index<ring.length;index+=2) {
      x+=ring[index];
      y+=ring[index+1];
      points.push([x/precision,y/precision]);
    }
    points.push(points[0]);
    return points;
  }));
  const feature={type:'Feature',id:place.id,geometry:{type:'MultiPolygon',coordinates}};
  geometryCache.set(place,feature);
  return feature;
}

/**
 * @brief 匹配一行地理数据，支持国家、行政区与两级地理限定。
 * @param {string} label 工作表中的地区列。
 * @returns {{place:object|null,ambiguous:boolean}} 唯一匹配或重名状态。
 */
export function matchWordMapPlace(label) {
  /// 两级地名以斜线、竖线或逗号分隔，通过父级消除重名。
  const data=wordMapBoundaries();
  if (!data) return {place:null,ambiguous:false};
  const pieces=String(label||'').split(/[/|、，,]/u).map(item=>item.trim()).filter(Boolean);
  if (pieces.length>1) {
    const values=[pieces[0],pieces.at(-1)].map(item=>data.aliases.get(placeKey(item))||[]);
    for (let index=0;index<2;index++) {
      const parent=values[index].find(place=>place.id===place.parent);
      const children=parent?values[1-index].filter(place=>place.id!==place.parent&&place.parent===parent.id):[];
      if (children.length===1) return {place:children[0],ambiguous:false};
      if (children.length>1) return {place:null,ambiguous:true};
    }
  }
  /// 独立的国家名优先对应国家，重名行政区要求显式限定。
  const candidates=data.aliases.get(placeKey(label))||[];
  const countries=candidates.filter(place=>place.id===place.parent);
  return {place:countries.length===1?countries[0]:candidates.length===1?candidates[0]:null,ambiguous:countries.length>1||countries.length===0&&candidates.length>1};
}

/**
 * @brief 汇总地区匹配及未匹配项，供预览、工作表和文件保存复用。
 * @param {object} model 着色地图的数据模型。
 * @returns {{matches:object[],unknown:string[],ambiguous:string[]}} 按工作表行顺序返回结果。
 */
export function wordMapMatches(model) {
  /// 保留有数据的行及其源标签，未能解析的地区保留在工作表中。
  const matches=[],unknown=[],ambiguous=[];
  model.categories.forEach((label,index)=>{
    const value=model.series[0].values[index];
    if (value==null||!label.trim()) return;
    const result=matchWordMapPlace(label);
    if (result.place) matches.push({place:result.place,label,index,value});
    else (result.ambiguous?ambiguous:unknown).push(label);
  });
  return {matches,unknown,ambiguous};
}
