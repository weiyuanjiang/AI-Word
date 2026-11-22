/** @file chart-map-model.js
 *  @brief 定义着色地图的地区范围、投影、标签与工作表值。
 */

/** @brief 地图数据列容量对应一列地区和一列数值或分类。 */
export const mapChartRows=250;
export const mapProjections=[
  ['auto','自动'],['mercator','墨卡托'],['miller','米勒'],['robinson','罗宾逊'],['albers','阿尔伯斯'],
];
export const mapAreas=[
  ['auto','自动'],['dataOnly','仅包含数据的区域'],['countryRegion','国家/地区'],
  ['countryRegionList','多个国家/地区'],['world','世界'],
];
export const mapLabelModes=[['auto','仅显示适合的标签'],['none','无'],['all','显示所有标签']];
/** @brief 图例位置采用 ChartEx 的边缘标识。 */
export const mapLegendPositions=[['r','右侧'],['t','顶部'],['l','左侧'],['b','底部']];
/** @brief 数据标签格式可选择工作表的地区、数值或系列标题。 */
export const mapLabelContents=[['value','值'],['category','类别名称'],['series','系列名称']];

/**
 * @brief 将已保存或新输入的地图格式整理为受支持的设置。
 * @param {object} settings 地图系列的格式字段。
 * @returns {object} 可用于预览及 ChartEx 写入的地图格式。
 */
export function normalizeMapFormat(settings) {
  /// 回退到 Word 地图默认的自动投影、范围和标签显示。
  return {
    projection:mapProjections.some(([key])=>key===settings?.projection)?settings.projection:'auto',
    area:mapAreas.some(([key])=>key===settings?.area)?settings.area:'auto',
    labels:mapLabelModes.some(([key])=>key===settings?.labels)?settings.labels:'auto',
    scale:settings?.scale==='diverging'?'diverging':'sequential',
    titleOverlay:settings?.titleOverlay===true,
    legendPosition:mapLegendPositions.some(([key])=>key===settings?.legendPosition)?settings.legendPosition:'r',
    legendOverlay:settings?.legendOverlay===true,
    labelContent:mapLabelContents.some(([key])=>key===settings?.labelContent)?settings.labelContent:'value',
  };
}

/**
 * @brief 保留地图的数值或分类标签，并把空单元格归为缺失值。
 * @param {unknown} value 地图工作表中的单元格。
 * @returns {string|number|null} 标准化的地图填色值。
 */
export function mapCellValue(value) {
  /// 只转换有限数值，文本作为地区的分类数据。
  const text=String(value??'').trim().slice(0,200);
  if (!text) return null;
  const number=Number(text);
  return Number.isFinite(number)?number:text;
}

/**
 * @brief 判断地图系列使用连续值还是分组取色。
 * @param {Array<string|number|null>} values 地区系列的实际值。
 * @returns {boolean} 有文本分类时使用分类配色。
 */
export function mapHasCategories(values) {
  /// 混合单元格统一视为分类，以免丢失用户录入的标签。
  return values.some(value=>value!=null&&typeof value==='string');
}

/**
 * @brief 提供本机 Word 着色地图的地区和起始系列值。
 * @returns {object} 供图表图库创建地图的示例数据。
 */
export function defaultMapData() {
  /// 根据原生插入菜单的工作表设置 12 个可直接编辑的地区。
  return {
    categories:['美国','墨西哥','巴西','阿根廷','澳大利亚','中国','俄罗斯','印度','瑞典','法国','阿拉伯联合酋长国','纳米比亚'],
    series:[{name:'系列 1',values:[8,10,7,9,12,11,8,9,6,7,9,11]}],
  };
}
