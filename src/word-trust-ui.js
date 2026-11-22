/** @file word-trust-ui.js
 *  @brief Word 信任中心的分类、设置窗口和确认子窗口。
 */
import './word-trust-ui.css';
import {escapeHtml as h} from './model.js';

/** @brief 保留桌面 Word 中与内置文档功能有关的信任中心分类。 */
const pages=[
  ['publishers','受信任的发布者'],['locations','受信任位置'],['documents','受信任的文档'],
  ['activeX','ActiveX 设置'],['macros','宏设置'],['protected','受保护的视图'],
  ['message','消息栏'],['fileBlock','文件阻止设置'],['privacy','隐私选项'],
  ['forms','基于表单的登录'],['protocol','协议设置'],
];

/** @brief 原生文件阻止列表中的文档格式按识别顺序排列。 */
const fileTypes=[
  ['modern','Word 2007 和更高版本的文档与模板'],['odt','OpenDocument 文本'],
  ['binary','Word 2007 和更高版本的二进制文档与模板'],['word2003','Word 2003 二进制文档与模板'],
  ['xml2003','Word 2003 XML 文档'],['xp','Word XP 二进制文档与模板'],['word2000','Word 2000 二进制文档与模板'],
  ['word97','Word 97 二进制文档与模板'],['word95','Word 95 二进制文档与模板'],
  ['word6','Word 6.0 二进制文档与模板'],['word2','Word 2 和更早版本的二进制文档与模板'],
  ['web','网页'],['markdown','Markdown 文件'],['rtf','RTF 文件'],['text','纯文本文件'],
];

/** @brief 信任中心入口和标题使用的矢量盾牌。 */
export const trustShield='<svg aria-hidden="true" class="word-trust-shield" viewBox="0 0 32 32" fill="none"><path d="M16 2.5c3.2 2.3 7 3.4 11.1 3.7v8.2c0 6.8-5.2 12-11.1 15.1C10.1 26.4 4.9 21.2 4.9 14.4V6.2c4.1-.3 7.9-1.4 11.1-3.7Z" fill="#fff8f0" stroke="#d56519" stroke-width="1.8"/><path d="M16 7c2.1 1.2 4.5 2 7 2.3v5.1c0 4.7-3.4 8.4-7 10.6-3.6-2.2-7-5.9-7-10.6V9.3c2.5-.3 4.9-1.1 7-2.3Z" fill="#ed8b30"/><path d="M12.7 15.8l2.2 2.1 4.6-4.7" stroke="#fff" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>';

/**
 * @brief 生成信任中心页中的复选框。
 * @param {string} label 控件标签。
 * @param {string} key 策略字段路径。
 * @param {boolean} checked 勾选状态。
 * @param {boolean} [disabled=false] 禁用状态。
 * @returns {string} 原生风格的复选框行。
 */
function check(label,key,checked,disabled=false) {
  /// 使用数据字段映射页面的改动，标题切换时无需收集整个表单。
  return `<label class="trust-check"><input type="checkbox" data-trust-key="${h(key)}"${checked?' checked':''}${disabled?' disabled':''}><span>${h(label)}</span></label>`;
}

/**
 * @brief 生成同组选项的单选框。
 * @param {string} key 策略字段。
 * @param {string} value 当前项的值。
 * @param {string} label 选项文字。
 * @param {boolean} checked 选中状态。
 * @param {boolean} [disabled=false] 禁用状态。
 * @returns {string} 单选项。
 */
function radio(key,value,label,checked,disabled=false) {
  /// 原生单选组提供箭头键切换，字段值在 change 事件执行。
  return `<label class="trust-check"><input type="radio" name="${h(key)}" data-trust-key="${h(key)}" value="${h(value)}"${checked?' checked':''}${disabled?' disabled':''}><span>${h(label)}</span></label>`;
}

/**
 * @brief 生成连续的信任中心单选项。
 * @param {string} key 策略字段。
 * @param {string} value 当前选中的值。
 * @param {Array} choices 值、文字及禁用标记。
 * @returns {string} 单选组内容。
 */
function radios(key,value,choices) {
  /// 保留参考窗口中的顺序及不可用项的灰色状态。
  return choices.map(([item,label,disabled])=>radio(key,item,label,item===value,disabled)).join('');
}

/**
 * @brief 生成原生设置窗口中的分组和细横线。
 * @param {string} title 组标题。
 * @param {string} content 构建完成的表单控件。
 * @returns {string} 分组。
 */
function section(title,content) {
  /// 标题与分组对齐，让表单及列表可按窗口高度滚动。
  return `<section class="trust-section"><h3>${h(title)}</h3><div>${content}</div></section>`;
}

/**
 * @brief 生成附带动作名的信任中心按钮。
 * @param {string} action 动作标识。
 * @param {string} label 按钮标题。
 * @param {boolean} [disabled=false] 禁用状态。
 * @returns {string} 窗口按钮。
 */
function actionButton(action,label,disabled=false) {
  /// 将动作限制在当前信任中心窗口，避免触发工作区命令。
  return `<button type="button" data-trust-action="${action}"${disabled?' disabled':''}>${h(label)}</button>`;
}

/**
 * @brief 创建可嵌套的桌面风格对话框并绑定提交、关闭和帮助按钮。
 * @param {string} title 窗口标题。
 * @param {string} body 窗口内容。
 * @param {object} options 布局、按钮和提交处理选项。
 * @returns {{root:HTMLDialogElement,closed:Promise<string>}} 窗口和关闭结果。
 */
function trustDialog(title,body,{accept='确定',cancel='取消',large=false,submit,help}={}) {
  /// 使用独立的顶层对话框，让设置和确认窗口分别响应 Escape 及焦点恢复。
  const root=document.createElement('dialog');
  root.className=`word-dialog office-native-dialog trust-dialog${large?' trust-dialog-large':''}`;
  root.setAttribute('aria-label',title);
  root.innerHTML=`<form method="dialog"><header class="trust-title"><span>${h(title)}</span><div>
      ${help?'<button type="button" class="trust-title-button" data-trust-help aria-label="帮助">?</button>':''}
      <button type="button" class="trust-title-button trust-close" data-trust-close aria-label="关闭"><svg viewBox="0 0 16 16" aria-hidden="true"><path d="m3.5 3.5 9 9m0-9-9 9" fill="none" stroke="currentColor"/></svg></button>
    </div></header><div class="trust-dialog-body">${body}</div>
    <footer class="trust-footer"><div class="trust-error" role="alert"></div><button type="submit" class="trust-primary">${h(accept)}</button>
      ${cancel?actionButton('cancel',cancel):''}</footer></form>`;
  const form=root.querySelector('form'),confirm=form.querySelector('.trust-primary');
  let saving=false;
  root.querySelector('[data-trust-close]').onclick=()=>{ if (!saving) root.close('cancel'); };
  root.querySelector('[data-trust-action="cancel"]')?.addEventListener('click',()=>{ if (!saving) root.close('cancel'); });
  root.querySelector('[data-trust-help]')?.addEventListener('click',()=>help());
  root.addEventListener('cancel',event=>{ if (saving) event.preventDefault(); });
  form.addEventListener('submit',async event=>{
    /// 保存期间保留窗口和草稿，错误显示在该窗口的页脚。
    event.preventDefault();
    if (saving) return;
    saving=true;
    confirm.disabled=true;
    form.querySelector('.trust-error').textContent='';
    try {
      if (await submit?.(form)!==false) root.close('ok');
    } catch (error) {
      form.querySelector('.trust-error').textContent=String(error.message||error).replace(/^Error invoking remote method '[^']+': (?:Error: )?/,'');
    } finally {
      saving=false;
      confirm.disabled=false;
    }
  });
  const closed=new Promise(resolve=>root.addEventListener('close',()=>{
    /// 返回按钮的结果并释放动态建立的窗口。
    root.remove();
    resolve(root.returnValue);
  },{once:true}));
  document.body.appendChild(root);
  root.showModal();
  return {root,closed};
}

/**
 * @brief 组装原生风格的表格标题。
 * @param {string[]} labels 列标题。
 * @returns {string} 表格标题行。
 */
function headings(labels) {
  /// 表格列标题用于辅助阅读和键盘焦点。
  return `<thead><tr>${labels.map(label=>`<th scope="col">${h(label)}</th>`).join('')}</tr></thead>`;
}

/**
 * @brief 编辑一个受信任位置，支持浏览及子文件夹选项。
 * @param {object} desktop 便携版桥接对象。
 * @param {object} [entry] 正在编辑的位置。
 * @returns {Promise<object|null>} 确认后的位置，取消时为空。
 */
async function trustedLocation(desktop,entry) {
  /// 新增或修改目录时单独提交，便于撤销子窗口中的更改。
  let next;
  const {root,closed}=trustDialog('Microsoft Office 受信任位置',`<div class="trust-inner">
    <p>此位置中的文件将被视为受信任的文件。</p>
    <div class="trust-location-input"><label for="trust-location-path">路径(P):</label>
      <input id="trust-location-path" name="path" required maxlength="2048" value="${h(entry?.path||'')}" autofocus>
      ${actionButton('browse','浏览(B)…')}</div>
    <label class="trust-check"><input type="checkbox" name="subfolders"${entry?.subfolders?' checked':''}>同时信任此位置的子文件夹(S)</label>
    <label class="trust-description">描述(D):<textarea name="description" maxlength="255" rows="3">${h(entry?.description||'')}</textarea></label>
    <p>修改日期: ${h(entry?.updated?new Date(entry.updated).toLocaleString('zh-CN'):'')}</p></div>`,{
    submit(form) {
      /// 提交绝对路径，最终路径由主进程访问文件系统后验证。
      const values=new FormData(form),path=String(values.get('path')).trim();
      if (!/^(?:[A-Za-z]:[\\/]|[\\/]{2}[^\\/]+[\\/][^\\/]+)/.test(path)) throw new Error('请输入完整的文件夹路径。');
      next={path,description:String(values.get('description')).trim(),subfolders:values.has('subfolders'),updated:new Date().toISOString()};
    },
  });
  root.querySelector('[data-trust-action="browse"]').onclick=async()=>{
    /// 使用 Windows 文件夹选择器，保留手动输入的内容供取消时继续编辑。
    const input=root.querySelector('input[name="path"]');
    try {
      const folder=await desktop.chooseFolder(input.value);
      if (folder&&input.isConnected) input.value=folder;
    } catch (error) {
      root.querySelector('.trust-error').textContent=error.message;
    }
  };
  return await closed==='ok'?next:null;
}

/**
 * @brief 显示信任中心内的确认或信息子窗口。
 * @param {string} title 对话框标题。
 * @param {string} detail 已经完成转义的内容。
 * @param {boolean} [confirm=false] 是否需要用户确认。
 * @returns {Promise<boolean>} 确认状态。
 */
async function trustMessage(title,detail,confirm=false) {
  /// 由嵌套对话框处理按钮和键盘行为，保持设置页的草稿和选择。
  const {closed}=trustDialog(title,`<div class="trust-inner">${detail}</div>`,{cancel:confirm?'取消':''});
  return await closed==='ok';
}

/**
 * @brief 打开信任中心，按分类协调受保护视图、文件设置和记录。
 * @param {object} desktop 便携版桥接对象。
 * @param {object} state 当前工作窗口状态。
 * @param {string} [initial='macros'] 命令指定的起始分类。
 * @returns {Promise<object|null>} 确认后的设置快照。
 */
export async function showTrustCenter(desktop,state,initial='macros') {
  /// 使用独立草稿管理策略及清除操作，取消时让已有配置继续生效。
  const snapshot=await desktop.trustSettings();
  const policy=structuredClone(snapshot.policy);
  let current=pages.some(([key])=>key===initial)?initial:'macros';
  let selected=-1,clearDocuments=false,saved=null;
  const {root,closed}=trustDialog('信任中心',`<div class="trust-split">
    <nav class="trust-navigation" aria-label="信任中心类别">${pages.map(([key,label])=>`<button type="button" data-trust-page="${key}">${label}</button>`).join('')}</nav>
    <div class="trust-page"></div></div>`,{
    large:true,
    async submit() {
      /// 按设置窗口打开时的版本提交，跨窗口冲突由主进程处理。
      saved=await desktop.updateTrustSettings({policy,clearDocuments,revision:snapshot.revision});
    },
    help:()=>trustMessage('信任中心帮助','<p>选择左侧类别可以配置文档来源、受保护的视图和文件阻止规则。</p><p>宏代码及 ActiveX 控件在便携版中保持禁用。受信任位置和文档规则适用于便携版的编辑器。</p>'),
  });
  const pane=root.querySelector('.trust-page');
  const topics={
    publishers:()=>section('受信任的发布者',`<div class="trust-table-wrap trust-tall-table"><table>${headings(['颁发给','颁发者','到期日期'])}<tbody></tbody></table></div>
      <div class="trust-row-actions">${actionButton('certificate','查看(V)…',true)}${actionButton('certificate-remove','删除(R)',true)}</div>`),
    locations:()=>{
      /// 选中目录后同步展示主要字段和相应操作。
      const item=policy.locations[selected];
      return section('受信任位置',`<p>下面的位置是受信任的位置。来自这些位置的文件可以在编辑视图中打开。</p>
        <div class="trust-table-wrap trust-location-table"><table aria-label="受信任位置">${headings(['路径','描述','修改日期'])}<tbody>
        <tr class="trust-table-group"><td colspan="3">用户位置</td></tr>
        ${policy.locations.map((entry,index)=>`<tr data-location-index="${index}" tabindex="0" aria-selected="${index===selected}"><td>${h(entry.path)}</td><td>${h(entry.description)}</td><td>${h(entry.updated?new Date(entry.updated).toLocaleDateString('zh-CN'):'')}</td></tr>`).join('')}
        <tr class="trust-table-group"><td colspan="3">策略位置</td></tr></tbody></table></div>
        <dl class="trust-location-details"><dt>路径:</dt><dd>${h(item?.path||'')}</dd><dt>描述:</dt><dd>${h(item?.description||'')}</dd>
          <dt>修改日期:</dt><dd>${h(item?.updated?new Date(item.updated).toLocaleString('zh-CN'):'')}</dd><dt>子文件夹:</dt><dd>${item?(item.subfolders?'是':'否'):''}</dd></dl>
        <div class="trust-row-actions">${actionButton('location-add','添加新位置(A)…')}${actionButton('location-remove','删除(R)',!item)}${actionButton('location-edit','修改(M)…',!item)}</div>
        <div class="trust-bottom-checks">${check('允许网络上的受信任位置(不推荐)(P)','networkLocations',policy.networkLocations)}
          ${check('禁用所有受信任位置(D)','disableLocations',policy.disableLocations)}</div>`);
    },
    documents:()=>section('受信任的文档',
      check('允许信任网络上的文档(A)','networkDocuments',policy.networkDocuments)+
      check('禁用受信任的文档(D)','disableDocuments',policy.disableDocuments)+
      `<div class="trust-inline-action"><span>清除所有受信任的文档，使其成为不受信任的文档。</span>${actionButton('clear-documents','清除(C)')}</div>`),
    activeX:()=>section('用于所有 Office 应用程序的 ActiveX 设置',
      radios('activex','disabled',[
        ['disabled','禁用所有控件，并且不通知(D)',true],
        ['limited','在启用不安全的初始化(UFI)控件前提示我，并带有其他限制(P)',true],
        ['prompt','在启用所有控件之前提示我，并带有最小限制(M)',true],
        ['all','无限制地启用所有控件并且不提示(不推荐；可能会运行不安全的控件)(E)',true],
      ])+check('安全模式(S)','activexSafe',true,true)),
    macros:()=>section('宏设置',radios('macroNotice',policy.macroNotice,[
      ['silent','禁用所有宏，并且不通知(L)'],['notify','禁用所有宏，并发出通知(D)'],
      ['signed','禁用无数字签署的所有宏(G)',true],
      ['enable','启用所有宏(不推荐；可能会运行有潜在危险的代码)(E)',true],
    ]))+section('开发人员宏设置',check('信任对 VBA 工程对象模型的访问(T)','vbaAccess',false,true)),
    protected:()=>section('受保护的视图',
      check('为来自 Internet 的文件启用受保护的视图(I)','protectInternet',policy.protectInternet)+
      check('为位于可能不安全位置的文件启用受保护的视图(L)','protectUnsafeLocations',policy.protectUnsafeLocations)+
      check('为 Outlook 附件启用受保护的视图(O)','protectOutlook',policy.protectOutlook)),
    message:()=>section('适用于所有 Office 应用程序的消息栏设置',radios('messageBar',policy.messageBar,[
      ['show','当活动内容(如 ActiveX 控件和宏)被阻止时在所有应用程序中显示消息栏(S)'],
      ['never','从不显示关于被阻止的内容的信息(N)'],
    ]))+section('策略提示',check('在消息栏中显示策略提示(P)','policyTips',policy.policyTips))+
      section('信任中心日志记录',check('启用信任中心日志记录(E)','logging',policy.logging)+
      `<div class="trust-row-actions">${actionButton('trust-log','查看记录…',!snapshot.events.length)}</div>`),
    fileBlock:()=>section('文件阻止设置',`<p>选择要阻止打开或保存的文件类型。</p>
      <div class="trust-table-wrap trust-file-table"><table>${headings(['文件类型','打开','保存'])}<tbody>
      ${fileTypes.map(([key,label])=>`<tr><td>${h(label)}</td>${['open','save'].map(mode=>`<td><input type="checkbox" data-trust-key="fileBlocks.${key}.${mode}" aria-label="${h(label)} ${mode==='open'?'打开':'保存'}"${policy.fileBlocks[key]?.[mode]?' checked':''}${policy.fileBlocks[key]?'':' disabled'}></td>`).join('')}</tr>`).join('')}
      </tbody></table></div>`)+section('选定文件类型的打开行为',radios('fileMode',policy.fileMode,[
      ['block','不要打开选定的文件类型(N)'],['readonly','在“受保护的视图”中打开选定的文件类型(O)'],
      ['editable','在“受保护的视图”中打开选定的文件类型并允许编辑(E)'],
    ])+`<div class="trust-row-actions">${actionButton('defaults','还原默认设置(R)')}</div>`),
    privacy:()=>section('隐私选项',`<div class="trust-row-actions trust-align-start">
      ${actionButton('privacy-settings','隐私设置(P)…')}${actionButton('privacy-statement','阅读我们的隐私声明')}${actionButton('trust-log','查看诊断数据(D)…')}</div>`)+
      section('文档特定设置',check('打印、保存或发送包含修订或批注的文件之前发出警告(W)','warnMarkup',policy.warnMarkup)+
        check('打印或保存时显示隐藏标记(H)','printHiddenMarkup',policy.printHiddenMarkup)+
        check('保存时从文件属性中删除个人信息(R)','removePersonalInfo',policy.removePersonalInfo)+
        `<div class="trust-row-actions trust-align-start">${actionButton('inspect','文档检查器(I)…',!state.open)}${actionButton('lookup','信息检索选项(L)…')}</div>`),
    forms:()=>section('登录提示行为',radios('forms','block',[
      ['block','阻止所有登录提示',true],['host','询问我要对每个主机执行的操作',true],
    ]))+section('可显示登录提示的主机',`<div class="trust-table-wrap trust-location-table"><table>${headings(['主机名'])}<tbody></tbody></table></div>
      <div class="trust-row-actions">${actionButton('host-remove','删除',true)}</div>`),
    protocol:()=>section('FrontPage 远程过程调用(RPC)设置','<p>打开文件时</p>'+radios('rpc','block',[
      ['block','阻止应用使用 FrontPage RPC 协议',true],['allow','允许应用使用 FrontPage RPC 协议(不推荐)',true],
    ]))+section('文件传输协议(FTP)和超文本传输协议(HTTP)设置','<p>打开文件时</p>'+
      radios('linkProtocol.http:',policy.linkProtocol['http:']?'allow':'block',[
        ['block','阻止应用使用 FTP 和 HTTP'],
        ['allow','允许应用使用 FTP 和 HTTP (不推荐，你的数据将不会加密或受到保护)'],
      ])),
  };

  /** @brief 刷新分类和内容，标记当前可见的设置页。 */
  function renderPage() {
    /// 同一分类中的选中项随草稿保留，切换页后重新读取其状态。
    for (const button of root.querySelectorAll('[data-trust-page]')) {
      const active=button.dataset.trustPage===current;
      button.classList.toggle('active',active);
      button.setAttribute('aria-current',active?'page':'false');
    }
    pane.innerHTML=topics[current]();
    pane.scrollTop=0;
  }

  root.addEventListener('change',event=>{
    /// 将复选框、单选框和嵌套策略的值立即写入窗口草稿。
    const input=event.target,key=input.dataset.trustKey;
    if (!key||input.disabled) return;
    const parts=key.split('.'),leaf=parts.pop();
    const target=parts.reduce((object,part)=>object[part],policy);
    target[leaf]=input.type==='checkbox'?input.checked:key==='linkProtocol.http:'?input.value==='allow':input.value;
  });
  root.addEventListener('click',async event=>{
    /// 使用具体控件的动作处理选择、子窗口和默认值。
    const page=event.target.closest('[data-trust-page]');
    if (page) {
      current=page.dataset.trustPage;
      renderPage();
      return;
    }
    const row=event.target.closest('[data-location-index]');
    if (row) {
      selected=Number(row.dataset.locationIndex);
      renderPage();
      pane.querySelector(`[data-location-index="${selected}"]`)?.focus();
      return;
    }
    const action=event.target.closest('[data-trust-action]')?.dataset.trustAction;
    try {
      if (action==='location-add'||action==='location-edit') {
        const editing=action==='location-edit',entry=await trustedLocation(desktop,editing?policy.locations[selected]:null);
        if (!entry) return;
        const normalized=entry.path.replaceAll('/','\\').replace(/\\+$/,'').toLowerCase();
        if (policy.locations.some((item,index)=>index!==(editing?selected:-1)&&item.path.replace(/\\+$/,'').toLowerCase()===normalized)) {
          await trustMessage('Microsoft Office 受信任位置','<p>此位置已在列表中。</p>');
          return;
        }
        if (!editing) selected=policy.locations.length;
        policy.locations[selected]=entry;
        renderPage();
      } else if (action==='location-remove') {
        policy.locations.splice(selected,1);
        selected=-1;
        renderPage();
      } else if (action==='clear-documents') {
        clearDocuments=await trustMessage('Microsoft Word','<p>将清除所有受信任的文档。下次打开这些文档时将重新检查其来源。</p>',true)||clearDocuments;
      } else if (action==='defaults') {
        for (const entry of Object.values(policy.fileBlocks)) Object.assign(entry,{open:false,save:false});
        policy.fileMode='readonly';
        renderPage();
      } else if (action==='trust-log') {
        const events=(await desktop.trustSettings()).events;
        await trustMessage('诊断数据',events.length?`<ol class="trust-log-list">${events.map(entry=>`<li>${h(new Date(entry.at).toLocaleString('zh-CN'))}　${h(entry.action)}　${h(entry.name)}</li>`).join('')}</ol>`:'<p>当前没有信任中心记录。</p>');
      } else if (action==='privacy-settings') {
        await trustMessage('隐私设置','<p>诊断记录保存在便携版的应用数据目录。地图使用应用内的地理边界。</p>');
      } else if (action==='privacy-statement') {
        await desktop.openLink('https://privacy.microsoft.com/zh-cn/privacystatement');
      } else if (action==='lookup') {
        await trustMessage('信息检索选项','<p>使用本地文档的内容进行查找和导航。</p>');
      } else if (action==='inspect') {
        const notes=(state.document.notes||[]).filter(note=>note.kind==='comment');
        const content=JSON.stringify(state.document.content||{});
        const revisions=/"type":"revision"/.test(content);
        const links=/"type":"link"/.test(content);
        await trustMessage('文档检查器',`<dl class="trust-inspection"><dt>批注</dt><dd>${notes.length}</dd>
          <dt>修订</dt><dd>${revisions?'发现修订':'无'}</dd><dt>VBA 项目</dt><dd>${state.document.vbaProject?'包含':'无'}</dd>
          <dt>超链接</dt><dd>${links?'包含':'无'}</dd></dl>`);
      }
    } catch (error) {
      root.querySelector('.trust-error').textContent=error.message;
    }
  });
  root.addEventListener('keydown',event=>{
    /// 允许用户在位置列表中使用方向键移动并查看路径细节。
    const row=event.target.closest('[data-location-index]');
    if (!row||!['ArrowUp','ArrowDown'].includes(event.key)) return;
    event.preventDefault();
    selected=Math.max(0,Math.min(policy.locations.length-1,selected+(event.key==='ArrowUp'?-1:1)));
    renderPage();
    pane.querySelector(`[data-location-index="${selected}"]`)?.focus();
  });
  renderPage();
  root.querySelector('.trust-navigation .active').focus();
  return await closed==='ok'?saved:null;
}
