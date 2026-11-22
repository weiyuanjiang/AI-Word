/** @file table-design.js
 *  @brief 渲染表设计选项、样式胶片条和原生风格的展开图库。
 */
import {escapeHtml as h} from './model.js';
import {icon,menuItems} from './ui.js';
import {tableLookFlags,tableLookOptions,tableStyleGroups,tableStylePaint,wordTableStyle} from './word-table-styles.js';
import './table-design.css';

/**
 * @brief 获取选区所处表格的样式属性。
 * @param {import('@tiptap/core').Editor} editor 当前编辑器。
 * @returns {object|null} 表格节点属性或空值。
 */
export function tableDesignSelection(editor) {
  /// 单击行列中的单元格和直接选中表格均可打开表设计。
  const selection=editor?.state.selection;
  if (selection?.node?.type.name==='table') return selection.node.attrs;
  const start=selection?.$from;
  for (let depth=start?.depth||0;depth>0;depth--) if (start.node(depth).type.name==='table') return start.node(depth).attrs;
  return null;
}

/**
 * @brief 根据实际主题及条件生成清晰的样式预览图。
 * @param {object} style 样式说明和边框。
 * @param {object} flags 标题、首列及镶边选项。
 * @param {string[]} palette 文档主题色。
 * @returns {string} 适合图标缩放的表格缩略图。
 */
function tableStylePreview(style,flags,palette) {
  /// 图库缩略图使用四列四行，横向与纵向着色随当前选项变化。
  const paint=tableStylePaint(style,palette);
  const width=15,height=10,cells=[];
  for (let row=0;row<4;row++) for (let column=0;column<4;column++) {
    const x=1+column*width,y=1+row*height;
    const header=flags.firstRow&&row===0&&paint.header;
    const first=flags.firstColumn&&column===0&&paint.first;
    const banded=flags.bandH&&(row-(flags.firstRow?1:0))%2===0||flags.bandV&&(column-(flags.firstColumn?1:0))%2===0;
    const fill=header||first||(banded&&paint.band)||'#fff';
    const dark=header&&style.headerDark;
    cells.push(`<rect x="${x}" y="${y}" width="${width}" height="${height}" fill="${fill}"/><path d="M${x+4} ${y+5.5}h7" stroke="${dark?'#fff':'#3b3b3b'}" stroke-width="1"/>`);
  }
  const edges=style.edges;
  const lines=[['top','M1.5 1.5h59'],['bottom','M1.5 40.5h59'],['left','M1.5 1.5v39'],['right','M60.5 1.5v39'],
    ['insideH','M1 11.5h60m-60 10h60m-60 10h60'],['insideV','M16.5 1v40m15-40v40m15-40v40']];
  const linework=lines.filter(([edge])=>edges.includes(edge)).map(([,path])=>path).join('');
  const bottom=flags.lastRow?'<path d="M1 31.5h60m-60 2h60" stroke="'+paint.accent+'" stroke-width=".8"/>':'';
  return `<svg viewBox="0 0 62 42" class="word-table-style-preview" aria-hidden="true" focusable="false" shape-rendering="geometricPrecision">
    <rect x="0" y="0" width="62" height="42" fill="#fff"/>${cells.join('')}<path d="${linework}" stroke="${paint.border}" fill="none" stroke-width="1"/>${bottom}</svg>`;
}

/**
 * @brief 获取当前表格的样式缩略图按钮。
 * @param {object} style 图库中的样式。
 * @param {object} flags 当前表格的样式条件。
 * @param {string[]} palette 文档主题色。
 * @param {string} selected 当前样式。
 * @param {boolean} [disabled=false] 编辑是否禁用。
 * @returns {string} 可应用该样式的按钮。
 */
function styleTile(style,flags,palette,selected,disabled=false) {
  /// 缩略图颜色与文档一致，样式标识通过现有命令分发。
  return `<button type="button" class="word-table-style-tile" data-action="tableStyle" data-arg="${style.id}"
    aria-pressed="${style.id===selected}" title="${h(style.label)}" aria-label="${h(style.label)}" ${disabled?'disabled':''}>
    ${tableStylePreview(style,flags,palette)}</button>`;
}

/**
 * @brief 提供本机 Word 表设计的两列条件复选框。
 * @param {object} attrs 表格属性。
 * @param {boolean} disabled 是否只读。
 * @returns {string} 表格样式选项组。
 */
export function tableLookControls(attrs,disabled) {
  /// 标题样式与表布局中的重复标题行分别设定。
  const flags=tableLookFlags(attrs?.wordTableLook);
  return `<div class="word-table-look">${tableLookOptions.map(([key,label])=>
    `<label><input type="checkbox" data-action="tableLook" data-arg="${key}" ${flags[key]?'checked':''} ${disabled?'disabled':''}>${label}</label>`).join('')}</div>`;
}

/**
 * @brief 展示当前样式同组的七种预览及展开入口。
 * @param {object} attrs 表格的样式状态。
 * @param {string[]} palette 文档主题色。
 * @param {boolean} disabled 是否只读。
 * @returns {string} 功能区横向表格样式条。
 */
export function tableStyleStrip(attrs,palette,disabled) {
  /// 选定其他族后展示该族的七个相邻样式，避免当前选择滑出展示区。
  const selected=wordTableStyle(attrs)?.id||'TableGrid';
  const family=tableStyleGroups.find(([,group])=>group.some(style=>style.id===selected))[1];
  const offset=Math.floor(family.findIndex(style=>style.id===selected)/7)*7;
  const flags=tableLookFlags(attrs?.wordTableLook);
  return `<div class="word-table-style-strip"><div>${family.slice(offset,offset+7).map(style=>styleTile(style,flags,palette,selected,disabled)).join('')}</div>
    <button type="button" data-menu="tableStyles" aria-label="表格样式" title="表格样式" ${disabled?'disabled':''}>${icon('ChevronDown')}</button></div>`;
}

/**
 * @brief 显示普通、网格和列表三类表格样式。
 * @param {object} attrs 当前表格的样式属性。
 * @param {string[]} palette 文档主题色。
 * @returns {string} 展开图库及底部命令。
 */
export function tableStyleMenu(attrs,palette) {
  /// 将条目组织为七列图库，底部清除操作保留单元格手工格式。
  const selected=wordTableStyle(attrs)?.id||'TableGrid',flags=tableLookFlags(attrs?.wordTableLook);
  return `<div class="word-table-style-groups">${tableStyleGroups.map(([title,styles])=>
    `<section><div class="popup-title">${h(title)}</div><div class="word-table-style-tiles">
      ${styles.map(style=>styleTile(style,flags,palette,selected)).join('')}</div></section>`).join('')}</div>`+
    menuItems([{label:'清除(C)',action:'tableStyle',arg:'TableNormal',glyph:'Eraser'}]);
}
