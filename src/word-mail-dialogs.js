/**
 * @file word-mail-dialogs.js
 * @brief 新建地址列表、选择收件人、插入合并域和设置邮件规则的本机窗口。
 */
import { checkbox, dialog, field, pageOptionsDialog } from './dialogs.js';
import { escapeHtml as h } from './model.js';

/** @brief 新建地址列表默认使用本机 Word 的列顺序。 */
const addressHeaders=['称呼','名字','姓氏','公司名称','地址行 1','地址行 2','市/县','州/国家','邮政编码','国家或地区',
  '住宅电话','单位电话','电子邮件地址'];

/** @brief 用本机地址数据和常见 Excel 表头识别可匹配的 Word 域。 */
const addressFields=[
  ['title','称呼',/^(称呼|头衔|title|salutation)$/i],
  ['name','姓名',/^(姓名|姓名全称|full[ _]?name|name)$/i],
  ['first','名字',/^(名字|名|given[ _]?name|first[ _]?name)$/i],
  ['last','姓氏',/^(姓氏|姓|surname|last[ _]?name|family[ _]?name)$/i],
  ['company','公司名称',/^(公司名称|公司|机构|company|organization)$/i],
  ['address','地址行 1',/^(地址|地址行 ?1|address(?:[ _]?1)?|street)$/i],
  ['address2','地址行 2',/^(地址行 ?2|address[ _]?2)$/i],
  ['city','市/县',/^(市\/县|城市|市|city|locality)$/i],
  ['state','省/州',/^(省|省份|州\/国家|州|state|province)$/i],
  ['postal','邮政编码',/^(邮编|邮政编码|zip(?:[ _]?code)?|postal(?:[ _]?code)?)$/i],
  ['country','国家或地区',/^(国家或地区|国家|country|region)$/i],
];

/**
 * @brief 读取用户字段匹配或为未设置的字段采用本机列名规则。
 * @param {string[]} headers 数据源的实际列标题。
 * @param {object} selected 已确定的列映射。
 * @returns {object} Word 地址字段与数据源列的对应关系。
 */
export function wordAddressMapping(headers,selected={}) {
  /// 空映射为用户明确关闭的字段，重新打开时保留该选择。
  return Object.fromEntries(addressFields.map(([key,,pattern])=>[key,Object.hasOwn(selected,key)?selected[key]:headers.find(header=>pattern.test(header.trim()))||'']));
}

/** @brief 打开可配置且展示当前收件人数据的字段匹配窗口。 */
export async function showWordAddressMapping(headers,record,selected) {
  /// 同一条样本用于所有列，切换下拉后更新示例。
  const fields=wordAddressMapping(headers,selected);
  const choices=[['','(无匹配项)'],...headers];
  return dialog('匹配域',`<p>指定与收件人信息相对应的数据源字段。</p><div class="word-address-map">
    <strong>Word 域</strong><strong>数据源中的域</strong><strong>预览</strong>
    ${addressFields.map(([key,label])=>`<div>${field(label,key,fields[key],{options:choices})}<output data-address-example="${key}"></output></div>`).join('')}</div>`,
  {className:'office-native-dialog word-mail-mapping-dialog',setup(root) {
    /// 示例只显示当前选择的实际值，空列保持空白。
    const preview=()=>{
      for (const target of root.querySelectorAll('[data-address-example]')) target.textContent=record?.[root.elements[target.dataset.addressExample].value]??'';
    };
    root.oninput=preview;
    preview();
  }});
}

/**
 * @brief 预览并确认要插入文档的地址块或问候语格式。
 * @param {boolean} greeting 当前操作是否是问候语。
 * @param {object} mapping 可用的地址映射。
 * @param {object} record 当前实际的收件人。
 * @returns {Promise<object|null>} 插入时使用的格式。
 */
export async function showWordAddressInsert(greeting,mapping,record) {
  /// 预览按照实际的名字构成和可选的地址部分生成。
  const names=[['name','姓名'],['last','称呼 + 姓氏'],['western','名字 + 姓氏'],['chinese','姓氏 + 名字']];
  const body=field(greeting?'问候语格式(G):':'插入收件人姓名(N):','name',mapping.name?'name':'chinese',{options:names})+
    (greeting?field('问候文字','opening','您好，')+field('标点符号','closing','！'):
      checkbox('插入公司名称(O)','company',true)+checkbox('插入邮寄地址(A)','postalAddress',true)+
      checkbox('包含国家或地区(C)','country',true))+
    '<fieldset class="office-fieldset word-address-preview"><legend>预览</legend><output data-address-insert-preview></output></fieldset>';
  return dialog(greeting?'插入问候语':'插入地址块',body,{className:'office-native-dialog word-mail-insert-address',setup(root) {
    /** @brief 随字段的格式选择更新当前收件人的显示结果。 */
    function paint() {
      const form=Object.fromEntries(new FormData(root));
      const value=(key)=>record?.[mapping[key]];
      const name=wordAddressName(form.name,mapping).map(column=>record?.[column]).filter(Boolean).join(form.name==='chinese'?'':' ');
      root.querySelector('[data-address-insert-preview]').textContent=greeting?`${form.opening}${name}${form.closing}`:
        [name,form.company&&value('company'),...(form.postalAddress?['address','address2','city','state','postal'].map(value):[]),
          form.country&&value('country')].filter(Boolean).join('\n');
    }
    root.oninput=paint;
    paint();
  }});
}

/** @brief 按姓名格式返回可插入合并模板的实际列。 */
export function wordAddressName(order,mapping) {
  /// 将完整姓名和姓、名两列兼容到同一个模板。
  const byOrder={name:['name'],last:['title','last'],western:['first','last'],chinese:['last','first']};
  const names=(byOrder[order]||byOrder.name).map(key=>mapping[key]).filter(Boolean);
  return names.length?names:[mapping.name,mapping.first,mapping.last].filter(Boolean);
}

/**
 * @brief 按本机 Word 字段窗口追加、删除、重命名并重排地址列。
 * @param {string[]} headers 当前数据源的列名。
 * @returns {Promise<object[]|null>} 具有原始列位置的有效字段定义。
 */
async function customizeAddressColumns(headers) {
  /// 原始位置独立于字段名称，移动和重命名仍保留录入的地址内容。
  const columns=headers.map((name,index)=>({name,source:index}));
  let selected=0;
  const content=`<div class="word-address-columns">
    ${field('字段名(F):','fieldIndex',0,{options:headers.map((key,index)=>[index,key]),rows:16})}
    <div class="word-address-column-buttons">
      <button type="button" data-column-edit="add">添加(A)…</button><button type="button" data-column-edit="remove">删除(D)</button>
      <button type="button" data-column-edit="rename">重命名(R)…</button><span></span>
      <button type="button" data-column-edit="up">上移(U)</button><button type="button" data-column-edit="down">下移(N)</button>
    </div></div>`;
  const result=await pageOptionsDialog('自定义地址列表',content,root=>{
    /// 活动列表有明确选择，越界与空列表命令使用真实禁用状态。
    const list=root.elements.fieldIndex;
    const refresh=()=>{
      list.replaceChildren(...columns.map((column,index)=>new Option(column.name,String(index),false,index===selected)));
      root.querySelector('[data-column-edit="add"]').disabled=columns.length>=64;
      root.querySelector('[data-column-edit="remove"]').disabled=columns.length<=1;
      root.querySelector('[data-column-edit="up"]').disabled=selected===0;
      root.querySelector('[data-column-edit="down"]').disabled=selected===columns.length-1;
    };
    list.onchange=()=>{
      selected=Number(list.value);
      refresh();
    };
    root.querySelector('.word-address-column-buttons').onclick=async event=>{
      const action=event.target.closest('[data-column-edit]')?.dataset.columnEdit;
      if (!action) return;
      if (action==='add'||action==='rename') {
        /// 新列只分配自己的位置，重命名不改变原记录的值。
        const current=action==='rename'?columns[selected]:null;
        const answer=await pageOptionsDialog(action==='rename'?'重命名字段':'添加字段',
          field('字段名(F):','columnName',current?.name||'',{required:true}),form=>{
            form.oninput=()=>{
              const name=form.elements.columnName.value.trim();
              form.elements.columnName.setCustomValidity(name&&name.length<=80&&
                !columns.some(column=>column!==current&&column.name.toLocaleLowerCase()===name.toLocaleLowerCase())?'':'请输入有效的唯一字段名。');
            };
          });
        const name=answer?.columnName.trim();
        if (!name) return;
        if (current) current.name=name;
        else {
          columns.splice(++selected,0,{name,source:-1});
        }
      } else if (action==='remove'&&columns.length>1) {
        columns.splice(selected,1);
        selected=Math.min(selected,columns.length-1);
      } else if (action==='up'||action==='down') {
        const next=selected+(action==='up'?-1:1);
        [columns[selected],columns[next]]=[columns[next],columns[selected]];
        selected=next;
      }
      refresh();
      list.focus();
    };
    refresh();
  },'word-address-columns-dialog');
  return result?columns:null;
}

/**
 * @brief 编辑还未应用到当前邮件合并的数据源。
 * @returns {Promise<object|null>} 已确认的字段和收件人。
 */
export async function showWordAddressList() {
  /// 在独立草稿里追踪字段名和条目，关闭窗口后再启用功能区。
  let headers=[...addressHeaders];
  let rows=[Array(headers.length).fill('')];
  let active=0;
  let sort={column:-1,order:1};
  const body='<p>请在表格中键入收件人信息。若要添加更多条目，请单击“新建条目”(T)。</p><div class="word-address-grid" data-word-address-grid></div>';
  const leftActions=`<div class="word-address-actions">
    <button type="button" data-address-action="add">新建条目(N)</button><button type="button" data-address-action="find">查找(F)…</button>
    <button type="button" data-address-action="remove">删除条目(D)</button><button type="button" data-address-action="columns">自定义列(Z)…</button></div>`;
  const submitted=await dialog('新建地址列表',body,{className:'office-native-dialog word-address-dialog',leftActions,setup(root){
    const target=root.querySelector('[data-word-address-grid]');
    /**
     * @brief 重画工作表并保留横向位置和活动行。
     * @param {boolean} [focus] 是否将键盘焦点放到活动行。
     */
    function paint(focus=false) {
      /// 列标题各自保留排序命中区，所有输入均由数据和位置标识驱动。
      const scroll=target.scrollLeft;
      target.innerHTML=`<table><thead><tr><th scope="col"></th>${headers.map((name,index)=>
        `<th scope="col"><button type="button" data-address-sort="${index}" title="按${h(name)}排序">${h(name)}<span>▾</span></button></th>`).join('')}</tr></thead>
        <tbody>${rows.map((row,index)=>`<tr data-address-index="${index}" class="${active===index?'selected':''}">
          <td class="word-address-row-handle">${active===index?'›':''}</td>${row.map((value,column)=>`<td><input type="text" value="${h(value)}"
            data-address-row="${index}" data-address-column="${column}" aria-label="第 ${index+1} 条 ${h(headers[column])}"></td>`).join('')}</tr>`).join('')}</tbody></table>`;
      target.scrollLeft=scroll;
      root.querySelector('[type=submit]').disabled=!rows.some(row=>row.some(value=>value.trim()));
      if (focus) target.querySelector(`[data-address-row="${active}"]`)?.focus();
    }
    target.onfocusin=event=>{
      /// 用单元格焦点更新行标志，不替换用户正在输入的控件。
      const input=event.target.closest('[data-address-row]');
      if (!input) return;
      active=Number(input.dataset.addressRow);
      for (const row of target.querySelectorAll('[data-address-index]')) {
        const selected=Number(row.dataset.addressIndex)===active;
        row.classList.toggle('selected',selected);
        row.firstElementChild.textContent=selected?'›':'';
      }
    };
    target.oninput=event=>{
      /// 写入草稿，确认按钮只在存在实际地址条目时启用。
      const {addressRow,addressColumn}=event.target.dataset;
      if (addressRow==null) return;
      rows[Number(addressRow)][Number(addressColumn)]=event.target.value;
      root.querySelector('[type=submit]').disabled=!rows.some(row=>row.some(value=>value.trim()));
    };
    target.onpaste=event=>{
      /// 可直接从本机表格粘贴制表符分列的记录。
      const input=event.target.closest('[data-address-row]');
      const text=event.clipboardData?.getData('text/plain');
      if (!input||!text?.includes('\t')) return;
      event.preventDefault();
      const initialRow=Number(input.dataset.addressRow),initialColumn=Number(input.dataset.addressColumn);
      text.trimEnd().split(/\r?\n/).slice(0,5000-initialRow).forEach((line,index)=>{
        const values=rows[initialRow+index]??=Array(headers.length).fill('');
        line.split('\t').slice(0,headers.length-initialColumn).forEach((value,column)=>{values[initialColumn+column]=value;});
      });
      paint(true);
    };
    target.onclick=event=>{
      const selected=event.target.closest('[data-address-sort]');
      if (!selected) return;
      /// 仅在所选列改变时重置排序方向，保留活动记录。
      const column=Number(selected.dataset.addressSort);
      const row=rows[active];
      sort={column,order:sort.column===column?-sort.order:1};
      rows.sort((a,b)=>sort.order*a[column].localeCompare(b[column],'zh-CN',{numeric:true}));
      active=rows.indexOf(row);
      paint(true);
    };
    root.querySelector('.word-address-actions').onclick=async event=>{
      const action=event.target.closest('[data-address-action]')?.dataset.addressAction;
      if (!action) return;
      if (action==='add') {
        /// 新建条目紧随当前条目，保留现有记录的顺序。
        if (rows.length>=5000) return;
        rows.splice(++active,0,Array(headers.length).fill(''));
      } else if (action==='remove') {
        rows.splice(active,1);
        if (!rows.length) rows.push(Array(headers.length).fill(''));
        active=Math.min(active,rows.length-1);
      } else if (action==='find') {
        const answer=await pageOptionsDialog('查找条目',field('查找内容(F):','findAddress','',{required:true}));
        if (!answer) return;
        const term=answer.findAddress.trim().toLocaleLowerCase();
        const index=rows.findIndex(row=>row.some(value=>value.toLocaleLowerCase().includes(term)));
        if (index>=0) active=index;
      } else if (action==='columns') {
        const columns=await customizeAddressColumns(headers);
        if (!columns) return;
        /// 重排实际的行数据，再刷新表头及排序命中区。
        rows=rows.map(row=>columns.map(column=>row[column.source]||''));
        headers=columns.map(column=>column.name);
        sort={column:-1,order:1};
      }
      paint(true);
    };
    paint(true);
  }});
  if (!submitted) return null;
  /// 转换为邮件合并共用的记录对象，空白行继续留在编辑草稿。
  return {headers,records:rows.filter(row=>row.some(value=>value.trim())).map(row=>Object.fromEntries(headers.map((key,index)=>[key,row[index]])))};
}

/**
 * @brief 在原生收件人窗口勾选、筛选和排序本机数据。
 * @param {object} source 原始字段、记录和已选记录序号。
 * @returns {Promise<number[]|null>} 按当前排序实际参加合并的记录序号。
 */
export async function showWordMailRecipients(source) {
  /// 从已保存的选中状态出发，所有选择先在当前窗口暂存。
  const {headers,records}=source;
  const indices=records.map((_,index)=>index);
  const chosen=new Set(source.selected??indices);
  let ordered=[...chosen,...indices.filter(index=>!chosen.has(index))];
  let filter=null;
  let sort={name:'',order:1};
  let result=[];
  const body='<p>选择要包含在合并中的收件人。</p><div class="word-address-grid word-recipient-grid" data-recipient-grid></div>'+
    '<fieldset class="office-fieldset word-recipient-tools"><legend>优化收件人列表</legend><button type="button" data-recipient-control="sort">排序(S)…</button>'+
    '<button type="button" data-recipient-control="filter">筛选(F)…</button><button type="button" data-recipient-control="find">查找收件人(I)…</button></fieldset>';
  const confirmed=await dialog('邮件合并收件人',body,{className:'office-native-dialog word-mail-recipients-dialog',setup(root){
    const table=root.querySelector('[data-recipient-grid]');
    /**
     * @brief 更新可见行及表头的全选状态。
     */
    function paint() {
      /// 筛选隐藏的数据不参与这次显示和表头批量选择。
      const shown=ordered.filter(index=>!filter||filter(index));
      table.innerHTML=`<table><thead><tr><th><input type="checkbox" data-recipient-all aria-label="选择所有显示的收件人"></th>
        ${headers.map((key,index)=>`<th scope="col"><button type="button" data-recipient-sort="${index}">${h(key)}<span>▾</span></button></th>`).join('')}</tr></thead>
        <tbody>${shown.map(index=>`<tr data-recipient-record="${index}"><td><input type="checkbox" data-recipient-check="${index}"
          aria-label="选择第 ${index+1} 条记录" ${chosen.has(index)?'checked':''}></td>${headers.map(key=>`<td>${h(records[index][key])}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
      const all=table.querySelector('[data-recipient-all]');
      all.checked=shown.length>0&&shown.every(index=>chosen.has(index));
      all.indeterminate=shown.some(index=>chosen.has(index))&&!all.checked;
    }
    /**
     * @brief 按指定字段执行稳定排序。
     * @param {string} key 数据源中的字段名。
     * @param {number} order 升序为一，降序为负一。
     */
    function applySort(key,order) {
      /// 姓名和带数字的字段使用本机中文排序。
      sort={name:key,order};
      ordered=ordered.toSorted((a,b)=>order*String(records[a][key]??'').localeCompare(String(records[b][key]??''),'zh-CN',{numeric:true}));
    }
    table.onchange=event=>{
      /// 在可见数据范围应用选中更改，并同步表头状态。
      const input=event.target;
      const indices=input.hasAttribute('data-recipient-all')?ordered.filter(index=>!filter||filter(index)):[Number(input.dataset.recipientCheck)];
      for (const index of indices) {
        if (input.checked) chosen.add(index);
        else chosen.delete(index);
      }
      paint();
    };
    root.onclick=async event=>{
      const sorting=event.target.closest('[data-recipient-sort]');
      if (sorting) {
        const key=headers[Number(sorting.dataset.recipientSort)];
        applySort(key,sort.name===key?-sort.order:1);
        paint();
        return;
      }
      const command=event.target.closest('[data-recipient-control]')?.dataset.recipientControl;
      if (!command) return;
      if (command==='sort') {
        const values=await pageOptionsDialog('排序记录',field('排序依据(S):','column',sort.name||headers[0],{options:headers})+
          field('顺序(O):','order',sort.order,{options:[['1','升序'],['-1','降序']]}));
        if (!values) return;
        applySort(values.column,Number(values.order));
      } else {
        /// 筛选和查找共用字段选择，清空筛选内容会恢复全部记录。
        const values=await pageOptionsDialog(command==='filter'?'筛选记录':'查找收件人',
          field('字段(F):','column','',{options:[['','所有字段'],...headers]})+field('查找内容(V):','query',''));
        if (!values) return;
        const keys=values.column?[values.column]:headers, term=values.query.trim().toLocaleLowerCase();
        const matches=index=>keys.some(key=>String(records[index][key]??'').toLocaleLowerCase().includes(term));
        if (command==='filter') filter=term?matches:null;
        else {
          const found=ordered.find(index=>(!filter||filter(index))&&matches(index));
          table.querySelector(`[data-recipient-check="${found}"]`)?.focus();
          return;
        }
      }
      paint();
    };
    root.addEventListener('submit',()=>{
      /// 只有提交时才把排序与筛选后的真实数据序号传给合并。
      result=ordered.filter(index=>chosen.has(index)&&(!filter||filter(index)));
    });
    paint();
  }});
  return confirmed?result:null;
}

/**
 * @brief 从当前地址字段或数据库字段中选择要插入的合并域。
 * @param {string[]} headers 数据源列名。
 * @param {object} addressFields 地址角色对应的列名。
 * @returns {Promise<string|null>} 实际可在预览中替换的字段。
 */
export async function showWordMergeField(headers,addressFields) {
  /// 字段列表始终映射到实际数据源，地址字段可按匹配结果筛选。
  const address=Object.values(addressFields||{}).filter(name=>headers.includes(name));
  const result=await dialog('插入合并域',`<fieldset class="office-fieldset"><legend>插入</legend>
    <label><input type="radio" name="fieldMode" value="address" ${address.length?'':'disabled'}>地址域(A)</label>
    <label><input type="radio" name="fieldMode" value="database" checked>数据库域(D)</label></fieldset>
    ${field('域(F):','column',headers[0],{options:headers,rows:9,required:true})}`,{
    className:'office-native-dialog word-merge-field-dialog',accept:'插入(I)',cancel:'关闭',
    setup(root){
      root.oninput=event=>{
        if (event.target.name!=='fieldMode') return;
        /// 预设域使用当前已有匹配选择，数据库域完整显示表头。
        const keys=root.elements.fieldMode.value==='address'?[...new Set(address)]:headers;
        root.elements.column.replaceChildren(...keys.map(key=>new Option(key,key)));
      };
    },
  });
  return result?.column||null;
}

/**
 * @brief 编辑基于收件人字段的条件分支。
 * @param {string[]} headers 当前表格的列名。
 * @param {string} [kind=IF] 要插入的规则类型。
 * @returns {Promise<object|null>} 两个可能分支及比较条件。
 */
export function showWordMergeCondition(headers,kind='IF') {
  /// 每个分支作为普通文档文字写入，条件使用当前数据源中的实际字段。
  const branches=kind==='IF'?field('则插入此文字(T):','yes','',{type:'textarea'})+field('否则插入此文字(E):','no','',{type:'textarea'}):'';
  return dialog('插入 Word 域: '+kind,field('域名(F):','column',headers[0],{options:headers})+
    field('比较(C):','operator','=',{options:[['=','等于'],['<>','不等于'],['>','大于'],['<','小于'],['>=','大于或等于'],['<=','小于或等于']]} )+
    field('比较对象(O):','value','')+branches,{className:'office-native-dialog word-merge-condition-dialog'});
}
