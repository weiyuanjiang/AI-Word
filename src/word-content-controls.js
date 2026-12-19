/**
 * @file word-content-controls.js
 * @brief 保存与恢复 Word 的本地文本、复选框、下拉列表和日期内容控件。
 */
import {all,attr,child,children,esc,val} from './word-xml.js';

/** @brief 控件类型使用 WordprocessingML 中的原生命名。 */
export const contentControlLabels={text:'纯文本内容控件',checkbox:'复选框内容控件',
  dropDownList:'下拉列表内容控件',comboBox:'组合框内容控件',date:'日期选取器内容控件'};

/**
 * @brief 验证可编辑内容控件的属性，限制文档内的条目数量。
 * @param {object} value 控件参数。
 * @returns {object|null} 标准模型。
 */
export function normalizeContentControl(value) {
  if(!Object.hasOwn(contentControlLabels,value?.kind)) return null;
  const text=String(value.text||'').slice(0,2048);
  /// 原生下拉项目同时保存显示名称和实际值，应用原有同名项不重复添加。
  const seen=new Set();
  const items=(Array.isArray(value.items)?value.items:[]).slice(0,80).flatMap(item=>{
    const isPrimitive=typeof item==='string'||typeof item==='number';
    const label=String(isPrimitive?item:(item?.label??item?.value??'')).trim().slice(0,100);
    const key=String(isPrimitive?label:(item?.value??label)).trim().slice(0,100);
    if(!label||seen.has(key)) return [];
    seen.add(key);
    return [{label,value:key}];
  });
  return {kind:value.kind,id:/^[a-f0-9-]{36}$/i.test(value.id||'')?value.id:crypto.randomUUID(),
    name:String(value.name||'').slice(0,100),tag:String(value.tag||'').slice(0,100),text,
    items,checked:Boolean(value.checked),locked:Boolean(value.locked)};
}

/**
 * @brief 读取正文中的原生 Office 内容控件及其当前值。
 * @param {Element} element 文档的 w:sdt 元素。
 * @returns {object|null} 可编辑控件节点。
 */
export function readContentControl(element) {
  const properties=child(element,'sdtPr');
  const kind=Object.keys(contentControlLabels).find(name=>child(properties,name));
  if(!kind) return null;
  const declaration=child(properties,kind);
  /// 占位提示不作为填入的文字；复选框的值直接读取布尔状态。
  const raw=all(child(element,'sdtContent'),'t').map(item=>item.textContent).join('');
  const text=kind==='date'?(attr(declaration,'fullDate')||raw).slice(0,10):
    child(properties,'showingPlcHdr')?'':raw;
  const items=children(declaration,'listItem').map(item=>({label:attr(item,'displayText'),value:attr(item,'value')}));
  const lock=val(properties,'lock');
  const checked=attr(child(declaration,'checked'));
  const control=normalizeContentControl({kind,text,name:val(properties,'alias'),tag:val(properties,'tag'),items,
    checked:checked==='1'||checked==='true',locked:lock==='contentLocked'||lock==='sdtContentLocked'});
  return control ? {type:'wordContentControl',attrs:{control}} : null;
}

/**
 * @brief 写出具有相同原生数据类型的可编辑 Word 内容控件。
 * @param {object} value 编辑器控件数据。
 * @returns {string} 可插入段落的原生 w:sdt。
 */
export function writeContentControl(value) {
  const control=normalizeContentControl(value);
  if(!control) return '';
  const {kind,name,tag,items,checked,text,locked}=control;
  /// 控件类型、选项和当前值采用原生命名空间，Word 能继续交互。
  const common=(name?'<w:alias w:val="'+esc(name)+'"/>':'')+(tag?'<w:tag w:val="'+esc(tag)+'"/>':'')+
    (locked?'<w:lock w:val="contentLocked"/>':'');
  const list=items.map(item=>'<w:listItem w:displayText="'+esc(item.label)+'" w:value="'+esc(item.value)+'"/>').join('');
  const types={
    text:'<w:text/>',
    checkbox:'<w14:checkbox><w14:checked w14:val="'+(checked?1:0)+'"/>'+
      '<w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>',
    dropDownList:'<w:dropDownList>'+list+'</w:dropDownList>',
    comboBox:'<w:comboBox>'+list+'</w:comboBox>',
    date:'<w:date'+(/^\d{4}-\d{2}-\d{2}$/.test(text)?' w:fullDate="'+text+'T00:00:00Z"':'')+
      '><w:dateFormat w:val="yyyy-MM-dd"/><w:lid w:val="zh-CN"/><w:calendar w:val="gregorian"/></w:date>',
  };
  const display=kind==='checkbox'?(checked?'☒':'☐'):text||'单击此处输入。';
  return '<w:sdt><w:sdtPr>'+common+types[kind]+'</w:sdtPr><w:sdtContent><w:r><w:t xml:space="preserve">'+
    esc(display)+'</w:t></w:r></w:sdtContent></w:sdt>';
}
