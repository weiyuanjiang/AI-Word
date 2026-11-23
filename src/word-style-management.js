/**
 * @file word-style-management.js
 * @brief 管理 Word 段落与字符样式的推荐顺序、可见性、格式及文档限制。
 */
import { clamp, wordFontSettings } from './model.js';
import { wordQuickStyles } from './word-quick-styles.js';
import { readWordFontProperties, wordFontCssRules, wordNormalFont, writeWordFontProperties } from './word-font-properties.js';
import { W, attr, child, children, on, val } from './word-xml.js';

/** @brief 登记新文档中可编辑的标准样式及其推荐顺序。 */
const normalCharacter={id:'DefaultParagraphFont',key:'DefaultParagraphFont',label:'默认段落字体',type:'character',visibility:'used',priority:2};
const headings=Array.from({length:9},(_,index)=>({id:`Heading${index+1}`,key:index<6?`h${index+1}`:`Heading${index+1}`,
  label:`标题 ${index+1}`,outline:index,type:'paragraph',priority:10,visibility:index?'used':'show',font:{size:Math.max(11,20-index*2),bold:true}}));
const builtIns=[
  {...wordQuickStyles[0],type:'paragraph',priority:1},normalCharacter,{...wordQuickStyles[1],type:'paragraph',priority:2},...headings,
  ...wordQuickStyles.slice(4).map((style,index)=>({...style,type:style.run?'character':'paragraph',priority:11+index})),
];
const galleryIds=new Set(wordQuickStyles.map(style=>style.id));
/** @brief 在同一份版式内复用刚解析的文档样式目录，减少光标移动时的 XML 开销。 */
let galleryCatalog;

/**
 * @brief 校验样式管理对话框或已保存文件提交的样式设置。
 * @param {object} value 当前文档的样式设置。
 * @returns {object} 可安全应用的样式调整与文档限制。
 */
export function wordStyleManagement(value) {
  /// 用标准样式标识关联修改，保留仍由模板控制的属性。
  const entries=Object.fromEntries(Object.entries(value?.entries||{}).slice(0,4096).filter(([id,entry])=>
    /^[^\x00-\x1f\x7f]{1,100}$/.test(id)&&entry&&typeof entry==='object').map(([id,entry])=>{
      const data={};
      if (entry.created===true) data.created=true;
      if (entry.removed===true&&!builtIns.some(style=>style.id===id)) data.removed=true;
      if (typeof entry.label==='string'&&entry.label.trim()) data.label=entry.label.trim().slice(0,100);
      if (['paragraph','character'].includes(entry.type)) data.type=entry.type;
      if (['show','used','hide'].includes(entry.visibility)) data.visibility=entry.visibility;
      if (typeof entry.locked==='boolean') data.locked=id==='Normal'?false:entry.locked;
      if (Number.isFinite(entry.priority)) data.priority=clamp(Math.round(entry.priority),1,99);
      if (entry.font&&typeof entry.font==='object') data.font=wordFontSettings(entry.font);
      if (['left','center','right','justify'].includes(entry.align)) data.align=entry.align;
      return [id,data];
    }));
  /// 文件中的保护选项和工作区中的实际命令共用同一个状态。
  const protection=Object.fromEntries(['stylesOnly','allowAutoFormat','lockTheme','lockStyleSet'].map(key=>[key,value?.protection?.[key]===true]));
  return {entries,protection};
}

/**
 * @brief 获取当前文档中可管理的样式、预览和显示设置。
 * @param {string|null} source 文档加载时的样式部件。
 * @param {object} [management] 当前事务中的样式调整。
 * @param {object} [defaults] 本轮已设置的正文默认字体。
 * @returns {object[]} 内置样式、导入样式和新增样式的有序目录。
 */
export function wordStyleCatalog(source,management={},defaults={}) {
  /// 以实际样式部件补齐 Word 标识，保持中新建文档的简体名称。
  const root=source?new DOMParser().parseFromString(source,'application/xml').documentElement:null;
  const records=new Map(children(root,'style').filter(node=>['paragraph','character'].includes(attr(node,'type')))
    .map(node=>[attr(node,'styleId'),node]).filter(([id])=>id));
  const types=new Map(builtIns.map(style=>[style.id,style]));
  for (const [id,node] of records) {
    if (types.has(id)) continue;
    types.set(id,{id,key:id,type:attr(node,'type'),label:val(node,'name')||id,priority:99,
      custom:['1','true','on'].includes(attr(node,'customStyle'))});
  }
  const {entries,protection}=wordStyleManagement(management);
  for (const [id,change] of Object.entries(entries)) {
    if (change.created&&!types.has(id)) types.set(id,{id,key:id,type:'paragraph',label:id,priority:99,custom:true});
  }
  const baseFont={...wordNormalFont(source),...defaults};
  /// 沿样式的父级链取得预览字体，检测循环并保留导入样式的原属性。
  const resolve=(id,visited=new Set())=>{
    if (!id||visited.has(id)) return {};
    visited.add(id);
    const node=records.get(id);
    const baseline=types.get(id);
    const builtInFormat=baseline?.run||baseline?.font&&typeof baseline.font==='string'
      ? readWordFontProperties(new DOMParser().parseFromString(`<w:rPr xmlns:w="${W}">${baseline.run||baseline.font}</w:rPr>`,'application/xml').documentElement)
      : baseline?.font||{};
    /// 默认字体在保存前也覆盖正文样式源，显式字体设置仍随其管理条目生效。
    return {...resolve(val(node,'basedOn'),visited),...builtInFormat,...readWordFontProperties(child(node,'rPr')),
      ...(id==='Normal'?defaults:{}),...entries[id]?.font};
  };
  return [...types.values()].filter(style=>!entries[style.id]?.removed).map((style,index)=>{
    const node=records.get(style.id), change=entries[style.id]||{};
    const hidden=on(child(node,'semiHidden'));
    const visible=hidden==null?style.visibility||'show':hidden?(on(child(node,'unhideWhenUsed'))?'used':'hide'):'show';
    const locked=change.locked??on(child(node,'locked'))??false;
    const priority=Number(val(node,'uiPriority'))||style.priority;
    const alignment=val(child(node,'pPr'),'jc');
    return {...style,index,node,label:change.label||style.label,type:change.type||style.type,
      visibility:change.visibility||visible,priority:change.priority??priority,locked,
      align:change.align||(alignment==='both'?'justify':alignment)||'left',
      blocked:locked&&protection.stylesOnly,format:wordFontSettings({...baseFont,...resolve(style.id)}),
      inGallery:change.visibility==='show'||galleryIds.has(style.id)||on(child(node,'qFormat'))===true||change.created===true,
    };
  });
}

/**
 * @brief 查找正文已使用的段落和字符样式。
 * @param {object|null} doc 编辑器的文档节点。
 * @returns {Set<string>} 出现在正文结构或文字标记中的样式标识。
 */
export function wordUsedStyles(doc) {
  /// 默认段落样式及正文树中的标识用于判断样式是否已经应用。
  const used=new Set(['Normal']);
  doc?.descendants(node=>{
    if (node.attrs.wordStyleId) used.add(node.attrs.wordStyleId);
    if (node.type.name==='heading') used.add(`Heading${node.attrs.level}`);
    for (const mark of node.marks) {
      if (mark.attrs.wordRunStyleId) used.add(mark.attrs.wordRunStyleId);
    }
  });
  return used;
}

/**
 * @brief 获取指定入口显示的样式，并将推荐设置应用于顺序和隐藏状态。
 * @param {string|null} source 文档样式部件。
 * @param {object} management 文档的样式管理设置。
 * @param {object|null} doc 编辑器文档节点。
 * @param {boolean} [all=false] 同时包含通过名称应用的样式。
 * @returns {object[]} 与当前入口对应的样式。
 */
export function wordStyleChoices(source,management,doc,all=false) {
  /// 仅在存在显式的使用前隐藏条目时扫描正文。
  const changes=management?.entries||{};
  const used=Object.values(changes).some(entry=>entry?.visibility==='used')?wordUsedStyles(doc):new Set();
  if (!galleryCatalog||galleryCatalog.source!==source||galleryCatalog.management!==management) {
    galleryCatalog={source,management,styles:wordStyleCatalog(source,management)};
  }
  const list=galleryCatalog.styles.filter(style=>{
    if (all) return true;
    const visible=changes[style.id]?.visibility;
    return style.inGallery&&(visible!=='hide')&&(visible!=='used'||used.has(style.id));
  });
  /// 保留既有图库的内置顺序，自定义推荐顺序按优先级排序。
  const reordered=Object.values(changes).some(entry=>Number.isFinite(entry?.priority));
  return reordered?list.sort((a,b)=>a.priority-b.priority||a.index-b.index):list;
}

/**
 * @brief 将已编辑的样式属性与其推荐状态写入 Word 样式部件。
 * @param {Element} root 当前文件的 Word 样式根节点。
 * @param {object} value 已存储的样式调整。
 * @returns {void}
 */
export function applyWordStyleManagement(root,value) {
  /// 在同一个样式树上更新已有样式，并生成独立的自定义样式定义。
  const {entries}=wordStyleManagement(value);
  const existing=new Map(children(root,'style').map(node=>[attr(node,'styleId'),node]));
  const setFlag=(parent,name,value)=>{
    const type=child(parent,name)||parent.appendChild(root.ownerDocument.createElementNS(W,`w:${name}`));
    type.setAttributeNS(W,'w:val',String(value));
  };
  for (const [id,entry] of Object.entries(entries)) {
    let node=existing.get(id);
    const builtIn=builtIns.find(style=>style.id===id);
    if (entry.removed) {
      if (!builtIn) node?.remove();
      continue;
    }
    if (!node&&(entry.created||builtIn)) {
      node=root.appendChild(root.ownerDocument.createElementNS(W,'w:style'));
      const type=entry.type||builtIn?.type||'paragraph';
      node.setAttributeNS(W,'w:type',type);
      node.setAttributeNS(W,'w:styleId',id);
      if (entry.created) node.setAttributeNS(W,'w:customStyle','1');
      setFlag(node,'name',entry.label||builtIn?.label||id);
      if (id!=='DefaultParagraphFont') setFlag(node,'basedOn',type==='character'?'DefaultParagraphFont':'Normal');
      if (builtIn?.outline>=0) {
        const paragraph=node.appendChild(root.ownerDocument.createElementNS(W,'w:pPr'));
        setFlag(paragraph,'outlineLvl',builtIn.outline);
      }
    }
    if (!node) continue;
    /// 高级属性保持独立，切换推荐可见性也保留原样式的字符定义。
    if (entry.label) setFlag(node,'name',entry.label);
    if (entry.priority) setFlag(node,'uiPriority',entry.priority);
    if (entry.visibility) {
      setFlag(node,'semiHidden',Number(entry.visibility!=='show'));
      setFlag(node,'unhideWhenUsed',Number(entry.visibility==='used'));
      setFlag(node,'qFormat',Number(entry.visibility!=='hide'));
    } else if (entry.created) setFlag(node,'qFormat',1);
    if (entry.locked!=null) setFlag(node,'locked',Number(entry.locked));
    if (entry.align&&attr(node,'type')==='paragraph') {
      const paragraph=child(node,'pPr')||node.appendChild(root.ownerDocument.createElementNS(W,'w:pPr'));
      setFlag(paragraph,'jc',entry.align==='justify'?'both':entry.align);
    }
    if (entry.font) {
      const run=child(node,'rPr')||node.appendChild(root.ownerDocument.createElementNS(W,'w:rPr'));
      writeWordFontProperties(run,entry.font);
    }
  }
}

/**
 * @brief 生成编辑器及打印区域使用的样式覆盖规则。
 * @param {string} root 编辑区域的 CSS 作用域。
 * @param {object} value 文档样式管理设置。
 * @returns {string} 与样式标识对应的渲染规则。
 */
export function wordManagedStyleRules(root,value) {
  /// 明确输入的样式属性跟随原生标识，段落与字符保持独立。
  if (!value?.entries) return '';
  const {entries}=wordStyleManagement(value);
  return Object.entries(entries).filter(([,entry])=>(entry.font||entry.align)&&!entry.removed).map(([id,entry])=>{
    const quoted=JSON.stringify(id);
    const heading=/^Heading([1-6])$/.exec(id);
    const selectors=[`[data-word-style=${quoted}]`,`[data-word-run-style=${quoted}]`];
    if (heading) selectors.push(`h${heading[1]}:not([data-word-style])`);
    if (id==='Normal') selectors.push('p:not([data-paragraph-style]):is(:not([data-word-style]),[data-word-style="Normal"])');
    const declarations=[entry.font&&wordFontCssRules(entry.font),entry.align&&`text-align:${entry.align}`].filter(Boolean);
    return selectors.map(selector=>`${root} ${selector}`).join(',')+`{${declarations.join(';')}}`;
  }).join('');
}
