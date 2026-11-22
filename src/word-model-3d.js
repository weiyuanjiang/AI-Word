/** @file word-model-3d.js
 *  @brief 定义可嵌入 Word 的三维模型视图和原生预设。
 */
import {clamp,colorIsValid} from './model.js';

/** @brief 本机 Word 设备选择器支持的模型文件类型。 */
export const modelFileExtensions=['obj','3mf','ply','stl','glb'];

/** @brief 控制单个模型大小，确保打开和保存仍符合文档文件容量。 */
export const wordModelLimit=24*1024*1024;

/** @brief 由本机 Word 视图库顺序确定的俯仰角和方位角。 */
export const wordModelViews=[
  ['default','默认视图',0,0],['left','左视图',0,90],['top','顶视图',90,0],
  ['back','后视图',0,180],['right','右视图',0,-90],['bottom','底视图',-90,0],
  ['upFront','上前视图',45,0],['downFront','下前视图',-45,0],
  ['upBack','上后视图',-45,180],['downBack','下后视图',45,180],
  ['upFrontRight','上前右视图',32,-45],['upFrontLeft','上前左视图',32,45],
  ['upBackRight','上后右视图',-32,-135],['upBackLeft','上后左视图',-32,135],
  ['upLeft','上左视图',45,90],['upRight','上右视图',45,-90],
  ['downLeft','下左视图',-45,90],['downRight','下右视图',-45,-90],
];

/**
 * @brief 校验模型的三个旋转轴、缩放和画框内偏移。
 * @param {object} view 来源于文档或界面的视图值。
 * @returns {object} 可以直接渲染和写入文件的视图。
 */
export function normalizeModelView(view) {
  /// 将欧拉角保留在规范区间，百分比和偏移在各个输入入口保持相同约束。
  const angle=value=>((Number(value)||0)%360+540)%360-180;
  const coordinate=value=>Math.round(clamp(Number(value)||0,-50,50)*1e6)/1e6;
  return {
    x:angle(view?.x)||0,y:angle(view?.y)||0,z:angle(view?.z)||0,
    zoom:clamp(Number(view?.zoom)||100,20,400),
    panX:clamp(Number(view?.panX)||0,-150,150),panY:clamp(Number(view?.panY)||0,-150,150),
    /// 摄影机位置和观察点使用相同的模型空间单位。
    fit:view?.fit!==false,cameraX:coordinate(view?.cameraX),cameraY:coordinate(view?.cameraY),
    cameraZ:view?.cameraZ==null?null:Math.max(.05,coordinate(view.cameraZ)),
    targetX:coordinate(view?.targetX),targetY:coordinate(view?.targetY),targetZ:coordinate(view?.targetZ),
    fov:clamp(Number(view?.fov)||45,5,120),
  };
}

/**
 * @brief 计算已保存模型的中心与最大边长。
 * @param {object} input 模型的包围盒属性。
 * @returns {object} 用于创建模型到世界空间变换的保守值。
 */
export function normalizeModelBounds(input) {
  /// 限制异常坐标，同时保留模型的原始单位和中心。
  const number=value=>Number.isFinite(value)?clamp(value,-1e9,1e9):0;
  return {center:Array.from({length:3},(_,index)=>number(input?.center?.[index])),
    extent:clamp(Number(input?.extent)||1,1e-6,1e9)};
}

/**
 * @brief 读取视图库所选的绝对视角。
 * @param {string} key 视图库项。
 * @param {object} current 模型当前视图。
 * @returns {object|null} 保持平移和缩放的新视图。
 */
export function modelViewPreset(key,current) {
  /// 选择前、后、左、右等角度时只切换旋转属性。
  const option=wordModelViews.find(item=>item[0]===key);
  return option?normalizeModelView({...current,x:option[2],y:option[3],z:0}):null;
}

/**
 * @brief 确认视图与模型的某个标准角度一致。
 * @param {object} view 当前视图。
 * @param {string} key 视图库项。
 * @returns {boolean} 三个旋转值相同标记。
 */
export function isModelViewPreset(view,key) {
  /// 使用相同的角度规范判断，避免正负 180 度造成状态差别。
  const current=normalizeModelView(view),preset=modelViewPreset(key,current);
  return Boolean(preset&&['x','y','z'].every(axis=>Math.abs(current[axis]-preset[axis])<.01));
}

/**
 * @brief 规范化原生模型画框的实色填充、线条与图形效果。
 * @param {object} value 文件或格式窗格中的设置。
 * @returns {object} 可直接应用于 Word XML 和编辑区的设置。
 */
export function normalizeModelAppearance(value) {
  /// 颜色使用固定十六进制表示，距离和角度使用一致的单位。
  const color=key=>colorIsValid(value?.[key])?value[key]:null;
  const number=(key,min,max,fallback)=>Number.isFinite(Number(value?.[key]))&&value?.[key]!=null?clamp(Number(value[key]),min,max):fallback;
  return {fill:color('fill'),line:color('line'),weight:number('weight',.5,20,1),shadow:color('shadow'),
    transparency:number('transparency',0,100,50),blur:number('blur',0,35,4),angle:number('angle',0,360,45),distance:number('distance',0,48,5),
    glow:color('glow'),glowRadius:number('glowRadius',0,24,6),soft:number('soft',0,12,0),
    reflection:Boolean(Number(value?.reflection)),reflectionAlpha:number('reflectionAlpha',0,100,50),
    reflectionSize:number('reflectionSize',1,100,50),reflectionBlur:number('reflectionBlur',0,12,1),
    reflectionDistance:number('reflectionDistance',0,32,3),
    bevel:number('bevel',0,32,0),depth:number('depth',0,48,0),contour:number('contour',0,16,0),
    depthColor:color('depthColor'),contourColor:color('contourColor')};
}
