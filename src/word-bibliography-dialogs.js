/**
 * @file word-bibliography-dialogs.js
 * @brief 管理可供当前文档和其它文档使用的本地书目来源。
 */
import { checkbox, dialog, field, pageOptionsDialog } from './dialogs.js';
import { escapeHtml as h } from './model.js';
import { bibliographyFields, bibliographyTypes, formattedBibliography, normalizeBibliographySource, readBibliography } from './word-bibliography.js';

/** @brief 不同来源的常用域及作者编辑方式。 */
const commonFields={
  Book:['title','year','city','publisher'],BookSection:['title','book','year','pages','city','publisher'],
  JournalArticle:['title','journal','year','volume','issue','pages'],ArticleInAPeriodical:['title','periodical','year','month','day','pages'],
  ConferenceProceedings:['title','conference','year','pages','city','publisher'],Report:['title','year','institution','city'],
  InternetSite:['website','year','month','day','url'],DocumentFromInternetSite:['title','website','year','month','day','url'],
};
const localLanguages=[['','默认'],['2052','中文(简体，中国大陆)'],['1028','中文(繁体，中国台湾)'],
  ['1033','英语(美国)'],['2057','英语(英国)'],['1041','日语(日本)'],['1031','德语(德国)'],['1036','法语(法国)']];

/**
 * @brief 按源类型和语言编辑标准 Word 书目域。
 * @param {string} style 当前引文样式。
 * @param {object} existing 源的现有内容。
 * @param {Set<string>} used 已使用的书目标签。
 * @returns {Promise<object|null>} 已确认的来源数据。
 */
export async function showWordBibliographySource(style,existing,used) {
  /// 生成未使用的占位标识，并为已有文献保持域中使用的标签。
  let index=1;
  while (used.has(`占位符${index}`)) index++;
  const initial=normalizeBibliographySource(existing,`占位符${index}`);
  const body=`<div class="word-source-top">${field('源类型(S)','type',initial.type,{options:bibliographyTypes})}
    ${field('语言(国家/地区)(L)','language',initial.language,{options:localLanguages})}</div>
    <fieldset class="office-fieldset word-source-fields"><legend>${h(style)} 的书目域</legend>
    <div class="word-source-person">${field('作者','author',initial.corporate?'':initial.author)}<button type="button" data-author-edit>编辑</button></div>
    <div class="word-source-company">${checkbox('公司作者','corporate',initial.corporate)}
    <input aria-label="公司作者名称" name="company" value="${h(initial.corporate?initial.author:'')}"></div>
    ${Object.entries(bibliographyFields).map(([key,[,label]])=>field(label,key,initial[key])).join('')}</fieldset>
    ${checkbox('显示所有书目域(A)','showAll')}`;
  /// 标签与确认按钮处于同一个底部区域，提交时继续作为当前源的一部分读取。
  const tagField=field('标记名称(T)','tag',initial.tag,{required:true,readonly:Boolean(existing)});
  const result=await pageOptionsDialog(existing?'编辑源':'创建源',body,root=>{
    /**
     * @brief 切换源类型时显示对应字段并保留用户的录入内容。
     */
    function refresh() {
      const {type,showAll,corporate,author,company}=root.elements;
      const common=commonFields[type.value]||['title','year','city','publisher'];
      for (const key of Object.keys(bibliographyFields)) root.elements[key].closest('label').hidden=!showAll.checked&&!common.includes(key);
      author.disabled=corporate.checked;
      company.disabled=!corporate.checked;
      root.querySelector('[data-author-edit]').disabled=corporate.checked;
    }
    root.oninput=event=>{
      if (event.target.name==='tag') event.target.setCustomValidity('');
      refresh();
    };
    root.onsubmit=event=>{
      /// 显示浏览器表单验证消息，来源之间保持唯一标识。
      const tag=root.elements.tag;
      const normalized=normalizeBibliographySource({tag:tag.value},'').tag;
      if (!normalized||(used.has(normalized)&&initial.tag!==normalized)) {
        event.preventDefault();
        tag.setCustomValidity('请填写尚未使用的标记名称。');
        tag.reportValidity();
      }
    };
    root.querySelector('[data-author-edit]').onclick=async()=>{
      const [last='',first='']=root.elements.author.value.split(',');
      const response=await pageOptionsDialog('编辑姓名',field('姓氏(L):','last',last.trim())+
        field('名字(F):','first',first.trim())+field('中间名(M):','middle',''));
      if (response) root.elements.author.value=[response.last.trim(),[response.first,response.middle].filter(Boolean).join(' ').trim()].filter(Boolean).join(', ');
    };
    refresh();
  },'word-bibliography-source-dialog',tagField);
  if (!result) return null;
  /// 公司名称和个体姓名以相应的原生书目元素保存。
  return normalizeBibliographySource({...result,author:result.corporate?result.company:result.author,
    title:result.title||result.website||initial.title,placeholder:false},initial.tag);
}

/**
 * @brief 使用本机布局管理主列表和当前文档的来源。
 * @param {object[]} master 已保存的本地来源。
 * @param {object[]} current 当前文档引用的来源。
 * @param {string} style 预览中使用的格式。
 * @param {Set<string>} cited 正文中已经引用的来源标签。
 * @returns {Promise<object|null>} 两组已编辑的来源。
 */
export async function showWordBibliographyManager(master,current,style,cited) {
  /// 搜索和排序在临时列表上执行，关闭后由当前文档统一提交。
  const data={master:[...master],current:[...current]};
  let side='master';
  let selection='';
  const body=`<div class="word-source-search">${field('搜索(S):','query')}${field('排序','sort','author',{options:[
      ['author','按作者排序'],['tag','按标记排序'],['title','按标题排序'],['year','按年份排序'],
    ]})}</div><div class="word-source-location"><span>来源位置(R): <output data-source-location></output></span>
    <button type="button" data-source-command="browse">浏览(B)…</button><input type="file" data-source-file accept=".xml,text/xml,application/xml" hidden></div>
    <div class="word-source-lists"><label>主列表<select size="8" data-source-list="master"></select></label>
    <div class="word-source-buttons"><button type="button" data-source-command="copy">复制(C) -&gt;</button>
    <button type="button" data-source-command="delete">删除(D)</button><button type="button" data-source-command="edit">编辑(E)…</button>
    <button type="button" data-source-command="new">新建(N)…</button></div>
    <label>当前列表(U)<select size="8" data-source-list="current"></select><small>✓　引用源<br>？　占位符源</small></label></div>
    <section class="word-source-preview"><span>预览(${h(style)}):</span><output data-source-preview></output></section>`;
  const accepted=await dialog('源管理器',body,{className:'office-native-dialog word-bibliography-manager',accept:'关闭',cancel:'',setup(root) {
    const search=root.elements.query;
    const sorter=root.elements.sort;
    const lists=Array.from(root.querySelectorAll('[data-source-list]'));
    const command=key=>root.querySelector(`[data-source-command="${key}"]`);
    const fileInput=root.querySelector('[data-source-file]');
    const location=root.querySelector('[data-source-location]');
    const preview=root.querySelector('[data-source-preview]');
    const selected=()=>data[side].find(source=>source.tag===selection);
    /** @brief 刷新两个可滚动列表和底部书目预览。 */
    function paint() {
      /// 搜索命中任一常用书目信息，排序仍保持项目标签与实际条目稳定对应。
      const query=search.value.trim().toLocaleLowerCase();
      const key=sorter.value;
      for (const list of lists) {
        const kind=list.dataset.sourceList;
        const entries=data[kind].filter(source=>[source.tag,source.author,source.title,source.year].join(' ').toLocaleLowerCase().includes(query))
          .toSorted((a,b)=>a[key].localeCompare(b[key],'zh-CN',{numeric:true}));
        list.innerHTML=entries.map(source=>`<option value="${h(source.tag)}">${kind==='current'?(source.placeholder?'？ ':cited.has(source.tag)?'✓ ':'　'):''}${h([source.author,source.title||source.tag,source.year].filter(Boolean).join('，'))}</option>`).join('');
        list.value=kind===side?selection:'';
      }
      const source=selected();
      command('copy').textContent=side==='master'?'复制(C) ->':'<- 复制(C)';
      command('copy').disabled=!source||data[side==='master'?'current':'master'].some(item=>item.tag===selection);
      command('delete').disabled=!source||(side==='current'&&cited.has(selection));
      command('edit').disabled=!source;
      preview.textContent=source?formattedBibliography(source,style,Math.max(0,data.current.indexOf(source))):'';
    }
    /** @brief 更新相同标签的条目，或向列表添加刚录入的来源。 */
    function upsert(kind,source) {
      const index=data[kind].findIndex(item=>item.tag===source.tag);
      if (index===-1) data[kind].push(source);
      else data[kind][index]=source;
    }
    search.oninput=paint;
    sorter.onchange=paint;
    for (const list of lists) list.onchange=()=>{side=list.dataset.sourceList;selection=list.value;paint();};
    command('copy').onclick=()=>{const source=selected();if(source)upsert(side==='master'?'current':'master',source);paint();};
    command('delete').onclick=()=>{data[side]=data[side].filter(item=>item.tag!==selection);selection='';paint();};
    command('browse').onclick=()=>fileInput.click();
    fileInput.onchange=async()=>{
      /// 外部源列表只读取本地 XML，自定义文件内容不会被作为网页或代码执行。
      const file=fileInput.files?.[0];
      if (!file) return;
      try {
        if (file.size>5*1024*1024) throw new Error('源列表超出大小限制');
        const xml=await file.text();
        if (/<!DOCTYPE|<!ENTITY/i.test(xml)) throw new Error('请选择 Word 源列表 XML');
        const loaded=readBibliography(new DOMParser().parseFromString(xml,'application/xml').documentElement);
        if (!loaded) throw new Error('请选择 Word 源列表 XML');
        data.master=loaded.sources;
        location.textContent=file.name;
        side='master';
        selection='';
        paint();
      } catch (error) {
        location.textContent=error.message;
      } finally {
        fileInput.value='';
      }
    };
    for (const kind of ['new','edit']) command(kind).onclick=async()=>{
      const previous=kind==='edit'?selected():null;
      const used=new Set([...data.master,...data.current].map(item=>item.tag));
      const source=await showWordBibliographySource(style,previous,used);
      if (!source) return;
      /// 在两个列表中同步同一条来源，对已经插入的引文保留原标记。
      for (const name of ['master','current']) if (kind==='new'||data[name].some(item=>item.tag===selection)) upsert(name,source);
      selection=source.tag;
      paint();
    };
    paint();
  }});
  return accepted?data:null;
}
