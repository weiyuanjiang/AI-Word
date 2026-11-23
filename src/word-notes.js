/** @file word-notes.js
 *  @brief 保存脚注和尾注的编号、起始值与放置设置。
 */
import { attr,child,el,w } from './word-xml.js';

/** @brief Word 图库支持的脚注编号样式和位置。 */
export const noteFormats=[['decimal','1, 2, 3, …'],['lowerLetter','a, b, c, …'],['upperLetter','A, B, C, …'],['lowerRoman','i, ii, iii, …'],['upperRoman','I, II, III, …']];
export const notePositions={
  footnote:[['pageBottom','页面底端'],['beneathText','文字下方']],
  endnote:[['docEnd','文档结尾'],['sectEnd','节的结尾']],
};
/** @brief 脚注和尾注使用的连续编号及重排方式。 */
export const noteRestartModes=[['continuous','连续'],['eachSect','每节重新编号'],['eachPage','每页重新编号']];

/**
 * @brief 确认注释编号设置可用于当前类型的注释。
 * @param {string} kind 脚注或尾注。
 * @param {object} [value] 页内位置、编号格式及开始编号。
 * @returns {{position:string,format:string,start:number,restart:string,columns:number}} 受支持的设置值。
 */
export function normalizeNoteSettings(kind,value) {
  /// 内置格式限制到 Word 下拉列表中的编号和位置。
  const positions=notePositions[kind];
  return {position:positions.some(([name])=>name===value?.position)?value.position:positions[0][0],
    format:noteFormats.some(([name])=>name===value?.format)?value.format:kind==='endnote'?'lowerRoman':'decimal',
    start:Math.min(9999,Math.max(1,Math.round(Number(value?.start)||1))),
    restart:noteRestartModes.some(([key])=>key===value?.restart)&&(kind==='footnote'||value.restart!=='eachPage')?value.restart:'continuous',
    columns:kind==='footnote'?Math.min(4,Math.max(0,Math.round(Number(value?.columns)||0))):0};
}

/**
 * @brief 生成按脚注或尾注规则显示的编号。
 * @param {object} settings 注释编号设置。
 * @param {number} index 同类型注释的零基序号。
 * @returns {string} 文档中显示的注释编号。
 */
export function wordNoteLabel(settings,index) {
  /// 字母、罗马数字和十进制格式共享同一起始值。
  let number=settings.start+index;
  let output='';
  if (settings.format.endsWith('Letter')) {
    while (number>0) {
      number--;
      output=String.fromCharCode(65+(number%26))+output;
      number=Math.floor(number/26);
    }
  } else if (settings.format.endsWith('Roman')&&number<=3999) {
    for (const [value,glyph] of [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']]) {
      output+=glyph.repeat(Math.floor(number/value));
      number%=value;
    }
  } else return String(number);
  return settings.format.startsWith('lower')?output.toLowerCase():output;
}

/**
 * @brief 从文档设置部件读取原生注释配置。
 * @param {Element} root 文档设置。
 * @returns {object} 注释配置，键为注释类型。
 */
export function readNoteSettings(root) {
  /// 读取分别存储的脚注与尾注属性。
  const notes={};
  for (const kind of Object.keys(notePositions)) {
    const props=child(root,`${kind}Pr`);
    if (props) notes[kind]=normalizeNoteSettings(kind,{position:attr(child(props,'pos')),format:attr(child(props,'numFmt')),
      start:attr(child(props,'numStart')),restart:attr(child(props,'numRestart'))});
  }
  return notes;
}

/**
 * @brief 生成文档设置中的脚注和尾注节点。
 * @param {object} settings 注释配置，键为注释类型。
 * @returns {string} 按设置部件顺序排列的注释配置。
 */
export function writeNoteSettings(settings) {
  /// 写入已经设置的注释类型，自带位置及起始编号。
  return Object.keys(notePositions).filter(kind=>settings?.[kind]).map(kind=>{
    const {position,format,start,restart}=normalizeNoteSettings(kind,settings[kind]);
    return el(`${kind}Pr`,w('pos',position)+w('numFmt',format)+w('numStart',start)+w('numRestart',restart));
  }).join('');
}
