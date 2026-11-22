/**
 * @file word-text-effects.js
 * @brief 保存和绘制 Word 的字符填充、轮廓、阴影、映像和发光。
 */
import { Mark } from '@tiptap/core';
import { clamp, colorIsValid } from './model.js';
import { attr, child, children } from './word-xml.js';

/** @brief Office 2010 以后用于文字效果的命名空间。 */
export const W14='http://schemas.microsoft.com/office/word/2010/wordml';
const emu=9525;

/**
 * @brief 对文字效果中的颜色和尺寸执行规范化。
 * @param {object} source 文本标记所记录的效果。
 * @returns {object|null} 经检查的作用参数。
 */
export function wordTextEffect(source) {
  /// 字符样式仅接受有限的像素和颜色值，避免未经验证的呈现属性进入文档。
  if (!source || typeof source!=='object') return null;
  const size=(value,max)=>clamp(Number(value)||0,0,max);
  const result={};
  if (colorIsValid(source.fill)) result.fill=source.fill;
  if (colorIsValid(source.outline?.color)) result.outline={color:source.outline.color,width:size(source.outline.width,8)||1};
  if (colorIsValid(source.shadow?.color)) {
    const angle=Number(source.shadow.angle);
    result.shadow={color:source.shadow.color,blur:size(source.shadow.blur,24),distance:size(source.shadow.distance,24),
      angle:Number.isFinite(angle)?(angle%360+360)%360:0};
  }
  if (colorIsValid(source.glow?.color)) result.glow={color:source.glow.color,radius:size(source.glow.radius,28)||3};
  if (source.reflection && typeof source.reflection==='object') result.reflection={distance:size(source.reflection.distance,18),opacity:size(source.reflection.opacity,1)||.35};
  return Object.keys(result).length?result:null;
}

/**
 * @brief 把文字效果转换为编辑和图库共用的网页样式。
 * @param {object} data 文字效果属性。
 * @returns {string} 仅包含显示属性的 CSS。
 */
export function textEffectCss(data) {
  /// 轮廓和填充各自独立，阴影及发光使用同一组图层。
  const effect=wordTextEffect(data);
  if (!effect) return '';
  const styles=[];
  const shadows=[];
  if (effect.fill) styles.push(`color:${effect.fill}`);
  if (effect.outline) styles.push(`-webkit-text-stroke:${effect.outline.width}px ${effect.outline.color}`);
  if (effect.shadow) {
    const {angle,distance,blur,color}=effect.shadow;
    const direction=angle*Math.PI/180;
    shadows.push(`${(Math.cos(direction)*distance).toFixed(2)}px ${(Math.sin(direction)*distance).toFixed(2)}px ${blur}px ${color}99`);
  }
  if (effect.glow) shadows.push(`0 0 ${effect.glow.radius}px ${effect.glow.color}`);
  if (shadows.length) styles.push('text-shadow:'+shadows.join(','));
  if (effect.reflection) styles.push('display:inline-block',`-webkit-box-reflect:below ${effect.reflection.distance}px linear-gradient(transparent 48%,rgba(0,0,0,${effect.reflection.opacity}))`);
  return styles.join(';');
}

/** @brief 将多种文字效果组合为单个可复制、可撤销的字符标记。 */
export const WordTextEffects=Mark.create({
  name:'wordTextEffect',
  /** @brief 读取编辑器写入 HTML 的结构化属性。 */
  addAttributes() {
    /// 粘贴时验证颜色和尺寸。
    return {effect:{default:null,rendered:false,parseHTML:element=>{
      try { return wordTextEffect(JSON.parse(element.dataset.wordTextEffect)); }
      catch { return null; }
    }}};
  },
  /** @brief 通过专用属性识别文字效果标记。 */
  parseHTML() { return [{tag:'span[data-word-text-effect]'}]; },
  /** @brief 为编辑器和打印输出生成效果。 */
  renderHTML({mark}) {
    /// 明文保留格式模型，使复制和粘贴能够重建效果。
    const effect=wordTextEffect(mark.attrs.effect);
    return ['span',effect?{'data-word-text-effect':JSON.stringify(effect),style:textEffectCss(effect)}:{},0];
  },
});

/**
 * @brief 从 Word 字符属性读取常见的实色文字效果。
 * @param {Element} properties Word RunProperties 节点。
 * @param {object} theme 当前文档的主题颜色。
 * @returns {object|null} 可编辑的文字效果组合。
 */
export function readTextEffects(properties,theme) {
  /// 字符的扩展效果与已有的正文字体颜色独立。
  const effect=name=>children(properties,name).find(node=>node.namespaceURI===W14);
  const color=node=>{
    const fill=child(node,'solidFill') || node;
    const rgb=attr(child(fill,'srgbClr'));
    return rgb?'#'+rgb:theme[attr(child(fill,'schemeClr'))];
  };
  const pixels=(node,name)=>Number(attr(node,name))/emu;
  const glow=effect('glow'),shadow=effect('shadow'),reflection=effect('reflection'),outline=effect('textOutline');
  return wordTextEffect({
    fill:color(effect('textFill')),outline:outline?{color:color(outline),width:pixels(outline,'w')}:null,
    glow:glow?{color:color(glow),radius:pixels(glow,'rad')}:null,
    shadow:shadow?{color:color(shadow),distance:pixels(shadow,'dist'),blur:pixels(shadow,'blurRad'),angle:Number(attr(shadow,'dir'))/60000}:null,
    reflection:reflection?{distance:pixels(reflection,'dist'),opacity:Number(attr(reflection,'stA'))/100000}:null,
  });
}

/**
 * @brief 按 Word 字符效果的节点顺序生成延伸格式。
 * @param {object} data 已应用的效果。
 * @returns {string} w14 字符格式 XML。
 */
export function writeTextEffects(data) {
  /// 使用 OOXML 的 EMU、角度和百分比单位保存相同的文字效果。
  const effect=wordTextEffect(data);
  if (!effect) return '';
  const length=value=>Math.round(value*emu);
  const color=(value,opacity='')=>`<w14:srgbClr w14:val="${value.slice(1).toUpperCase()}">${opacity}</w14:srgbClr>`;
  const solid=value=>`<w14:solidFill>${color(value)}</w14:solidFill>`;
  const {glow,shadow,reflection,outline,fill}=effect;
  return (glow?`<w14:glow w14:rad="${length(glow.radius)}">${color(glow.color,'<w14:alpha w14:val="65000"/>')}</w14:glow>`:'')+
    (shadow?`<w14:shadow w14:blurRad="${length(shadow.blur)}" w14:dist="${length(shadow.distance)}" w14:dir="${Math.round(shadow.angle*60000)}" w14:algn="ctr">${color(shadow.color,'<w14:alpha w14:val="60000"/>')}</w14:shadow>`:'')+
    (reflection?`<w14:reflection w14:blurRad="6350" w14:stA="${Math.round(reflection.opacity*100000)}" w14:stPos="0" w14:endA="0" w14:endPos="53000" w14:dist="${length(reflection.distance)}" w14:dir="5400000" w14:fadeDir="5400000" w14:sx="100000" w14:sy="-100000" w14:algn="bl"/>`:'')+
    (outline?`<w14:textOutline w14:w="${length(outline.width)}">${solid(outline.color)}</w14:textOutline>`:'')+
    (fill?`<w14:textFill>${solid(fill)}</w14:textFill>`:'');
}
