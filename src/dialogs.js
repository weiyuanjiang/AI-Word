import { colorIsValid, defaultTextFormatSettings, dimensions, drawingGridSettings, effectiveMargins, escapeHtml as h, facingPages, fontName, fonts, isBookFold, languageLabels,
  lineNumberSettings, lineRestartModes, marginPresets, multiplePageModes, pageBorderSettings, pageBorderStyles, pageSides,
  paperNames, paperSizes, sheetDimensions, splitSheets, wordFontLigatures, wordFontSettings } from './model.js';
import { $, close, icon, option, paintIcons } from './ui.js';
import { borderCss, characterGrid, lineGrid } from './page-appearance.js';
import { chineseFontSizes, ribbonFontSizes } from './font-picker.js';
import { cssUnderlineStyle, underlineChoices, wordUnderlineColor, wordUnderlineStyle } from './word-underline.js';
import { SUPPORTED_UI_LANGUAGES } from './i18n-locales.js';
import { getUiLanguagePreference } from './i18n.js';
import './office-dialogs.css';
/** @brief 本机设置和配置导入消息使用发布包名称。 */
import { productName } from '../package.json';
import {trustShield} from './word-trust-ui.js';
import { wordDesignFonts, wordDesignPalette, wordDesignSpacing } from './word-design.js';
import { wordFontCssRules } from './word-font-properties.js';
import { wordStyleCatalog, wordStyleManagement } from './word-style-management.js';
import {wordQuickAccessCommands,wordQuickAccessOrder,wordQuickAccessVisible,wordShortcutBindings,wordShortcutCommands,wordShortcutKey,wordUiPreferences} from './word-ui-preferences.js';

const modal = $('#dialog');
const form = $('#dialog-form');

export function field(label, name, value = '', config = {}) {
  const { type = 'text', options, min, max, step, required = false, disabled = false, readonly = false, rows, list } = config;
  const props = `name="${h(name)}" ${required ? 'required' : ''} ${disabled ? 'disabled' : ''} ${readonly ? 'readonly' : ''} ${min == null ? '' : `min="${min}"`} ${max == null ? '' : `max="${max}"`} ${step == null ? '' : `step="${step}"`}`;
  const control = options ? `<select ${props}${rows ? ` size="${rows}"` : ''}>${options.map(entry => Array.isArray(entry) ? option(entry[1], entry[0], String(entry[0]) === String(value)) : option(entry, entry, String(entry) === String(value))).join('')}</select>` :
    type === 'textarea' ? `<textarea ${props}>${h(value)}</textarea>` : `<input ${props} type="${type}" value="${h(value)}"${list ? ` list="${h(list)}"` : ''}>`;
  return `<label class="dialog-field"><span>${h(label)}</span>${control}</label>`;
}

export const checkbox = (label, name, checked = false, disabled = false) => `<label class="dialog-field check-field"><span>${h(label)}</span><input type="checkbox" name="${h(name)}" ${checked ? 'checked' : ''} ${disabled ? 'disabled' : ''}></label>`;

export function dialog(title, body, { accept = '确定', cancel = '取消', className = '', setup, leftActions = '', modeless = false, acceptAfterCancel = false } = {}) {
  if (modal.open) return Promise.resolve(null);
  form.onsubmit = null;
  form.onkeydown = null;
  form.oninput = null;
  modal.className = `word-dialog ${className}`;
  /// 具有“应用”按钮的原生窗口能够将确认键放在取消按钮之后。
  const acceptButton=accept?`<button type="submit" value="accept" class="primary-button">${h(accept)}</button>`:'';
  const cancelButton=cancel?`<button type="button" data-action="dismissDialog">${h(cancel)}</button>`:'';
  const actions=(leftActions?`<div class="dialog-left-actions">${leftActions}</div>`:'')+
    (acceptAfterCancel?cancelButton+acceptButton:acceptButton+cancelButton);
  form.innerHTML = `<div class="dialog-title"><span id="dialog-title-text">${h(title)}</span>${close('dismissDialog')}</div><div class="dialog-body">${body}</div>${actions ? `<div class="dialog-actions">${actions}</div>` : ''}`;
  modal.setAttribute('aria-labelledby', 'dialog-title-text');
  paintIcons(form);
  modal.returnValue = '';
  return new Promise(resolve => {
    /// 每次打开绑定本轮的提交与关闭处理，结束后释放表单监听。
    const finish=values=>{
      form.removeEventListener('submit',submit);
      modal.removeEventListener('close',closed);
      resolve(values);
    };
    const closed=()=>{
      /// 连续打开的窗口保持自己的监听，下一次确认读取当时的表单。
      if (modal.open) return;
      finish(modal.returnValue==='accept'?Object.fromEntries(new FormData(form)):null);
    };
    const submit=event=>{
      /// 同步采集已经校验的字段，让确认命令先于下一次键盘或鼠标输入。
      const button=event.submitter||form.querySelector('button[type="submit"][value="accept"]');
      if (event.defaultPrevented||button?.value!=='accept') return;
      const values=Object.fromEntries(new FormData(form));
      event.preventDefault();
      modal.close('accept');
      finish(values);
    };
    modal.addEventListener('close',closed);
    if (modeless) modal.show();
    else modal.showModal();
    setup?.(form);
    /// 具体窗口先校验并可拦截提交，统一处理程序负责接受有效数据。
    form.addEventListener('submit',submit);
  });
}

export function dismissDialog() {
  if (modal.open) modal.close('cancel');
}

export async function prompt(title, label, initial, config = {}) {
  const result = await dialog(title, field(label,'value',initial,config));
  return result?.value ?? null;
}

export async function choice(title, explanation, choices, selected) {
  return prompt(title, explanation, selected, { options: choices });
}

const numberField = (label, name, value, min, max, step = 'any') => field(label, name, value, { type: 'number', min, max, step });
const valueOf = (root, name) => root.elements.namedItem(name)?.value ?? '';
const checked = (root, name) => Boolean(root.elements.namedItem(name)?.checked);
const group = (title, content, css = '') => `<fieldset class="office-fieldset ${css}"><legend>${h(title)}</legend>${content}</fieldset>`;

function tabPanels(tabs, first = tabs[0][0]) {
  const tabButtons = tabs.map(([id, label]) => `<button type="button" role="tab" id="office-tab-${id}" data-office-tab="${id}" aria-selected="${id === first}" aria-controls="office-panel-${id}">${h(label)}</button>`);
  const panels = tabs.map(([id, , body]) => `<section id="office-panel-${id}" role="tabpanel" aria-labelledby="office-tab-${id}" data-office-panel="${id}" ${id === first ? '' : 'hidden'}>${body}</section>`);
  return `<div class="office-tabs" role="tablist">${tabButtons.join('')}</div><div class="office-tab-group">${panels.join('')}</div>`;
}

function bindTabs(root, onChange = () => {}) {
  const tabs = [...root.querySelectorAll('[data-office-tab]')];
  const panels = [...root.querySelectorAll('[data-office-panel]')];
  const activate = (id, focus = false) => {
    for (const tab of tabs) {
      const selected = tab.dataset.officeTab === id;
      tab.setAttribute('aria-selected', String(selected));
      tab.tabIndex = selected ? 0 : -1;
      if (selected && focus) tab.focus();
    }
    for (const panel of panels) panel.hidden = panel.dataset.officePanel !== id;
    onChange(id);
  };
  for (const tab of tabs) {
    tab.tabIndex = tab.getAttribute('aria-selected') === 'true' ? 0 : -1;
    tab.onclick = () => activate(tab.dataset.officeTab);
  }
  root.onkeydown = event => {
    const onTab = event.target.matches('[data-office-tab]');
    const forward = event.key === 'ArrowRight' || (event.ctrlKey && event.key === 'Tab' && !event.shiftKey);
    const backward = event.key === 'ArrowLeft' || (event.ctrlKey && event.key === 'Tab' && event.shiftKey);
    if (!(event.ctrlKey && event.key === 'Tab') && !onTab) return;
    if (!forward && !backward) return;
    event.preventDefault();
    const current = tabs.findIndex(tab => tab.getAttribute('aria-selected') === 'true');
    const next = (current + tabs.length + (forward ? 1 : -1)) % tabs.length;
    activate(tabs[next].dataset.officeTab, true);
  };
}

/** @brief 共享功能区的中文和数字字号选项。 */
const fontSizes = [...chineseFontSizes,...ribbonFontSizes.map(size=>[size,String(size)])];
const fontStyles = [['regular', '常规'], ['italic', '倾斜'], ['bold', '加粗'], ['bolditalic', '加粗 倾斜']];
const fontSample = '等线  AaBbCc';

/**
 * @brief 生成原生管理样式窗口的编辑、推荐和限制页。
 * @param {string|null} source 文档原有的样式部件。
 * @param {object} layout 当前文档布局。
 * @param {Set<string>} usedStyles 文档正文使用的样式。
 * @param {string[]} families 本机可用的字体。
 * @returns {object} 各页的界面以及一次确认所需的样式草稿。
 */
function wordStyleManager(source,layout,usedStyles,families) {
  /// 每一页共用样式选中项，按钮的操作先写入当前窗口的草稿。
  const draft=wordStyleManagement(layout.styleManagement);
  let changed=false;
  let selected=new Set(['Normal']);
  let sort='recommend';
  let recommendedOnly=false;
  const action=(key,label)=>`<button type="button" data-style-manager-action="${key}">${h(label)}</button>`;
  const controls=`<div class="word-style-sort"><label>排序顺序(O):
    <select data-style-manager-sort><option value="recommend">按推荐</option><option value="name">按字母顺序</option>
    <option value="type">按类型</option></select></label>
    <label><input type="checkbox" data-style-manager-filter>只显示推荐的样式(Y)</label></div>`;
  const page=(name,label,details,body)=>[name,label,`<div class="word-style-manager" data-style-manager-page="${name}">
    ${controls}<p class="word-style-manager-description">${details}</p><select data-style-manager-list
    aria-label="样式列表" size="10" ${name==='styleEdit'?'':'multiple'}></select>${body}</div>`];
  const tabs=[
    page('styleEdit','编辑(E)','选择要编辑的样式',`<p data-style-manager-preview-title></p>
      <div class="word-style-preview-row"><div class="word-style-sample"><span data-style-manager-preview>示例文字</span><small data-style-manager-point></small></div>
      ${action('modify','修改(M)…')}${action('remove','删除(D)')}</div>
      <div class="word-style-properties" data-style-manager-properties></div>${action('create','新建样式(N)…')}`),
    page('styleRecommend','推荐(R)','选择一个或多个样式，设置默认情况下这些样式是否显示在推荐列表中以及它们的显示顺序',`
      <div class="word-style-manager-actions">${action('all','全选(A)')}${action('builtIn','选择内置样式(B)')}</div>
      <p>设置按推荐顺序排序时采用的优先级</p>
      <div class="word-style-priority-actions">${action('up','上移(M)')}${action('down','下移(D)')}${action('last','置于最后(L)')}${action('priority','指定值(V)…')}</div>
      <p>设置查看推荐的样式时是否显示该样式</p>
      <div class="word-style-button-row">${action('show','显示(W)')}${action('used','使用前隐藏(U)')}${action('hide','隐藏(H)')}</div>`),
    page('styleRestrict','限制(S)','选择一个或多个样式，设置文档受保护时是否可对这些样式进行格式更改',`
      <div class="word-style-manager-actions">${action('visible','选择可见样式(V)')}${action('builtIn','选择内置样式(B)')}${action('all','全选(A)')}</div>
      <p>设置所选样式的可用性</p><div class="word-style-button-row">${action('allow','允许(P)')}${action('restrict','限制(C)')}</div>
      ${checkbox('仅限对允许的样式进行格式化(L)','stylesOnly',draft.protection.stylesOnly)}
      ${checkbox('允许“自动格式化”覆盖格式化(U)','allowAutoFormat',draft.protection.allowAutoFormat)}
      ${checkbox('阻止主题或方案切换(W)','lockTheme',draft.protection.lockTheme)}
      ${checkbox('阻止切换到其他样式集(K)','lockStyleSet',draft.protection.lockStyleSet)}`),
  ];

  /**
   * @brief 返回当前建议顺序下显示的样式。
   * @returns {object[]} 筛选并排序后的样式。
   */
  function rows() {
    /// 推荐筛选与样式窗格共用可见性及已使用的判断。
    const styles=wordStyleCatalog(source,draft,layout.defaultTextFormat)
      .filter(style=>!recommendedOnly||style.visibility==='show'||style.visibility==='used'&&usedStyles.has(style.id));
    if (sort==='name') return styles.sort((a,b)=>a.label.localeCompare(b.label,'zh-CN'));
    if (sort==='type') return styles.sort((a,b)=>b.type.localeCompare(a.type)||a.label.localeCompare(b.label,'zh-CN'));
    return styles.sort((a,b)=>a.priority-b.priority||a.index-b.index);
  }

  /**
   * @brief 更新页签内容、样式预览和可操作状态。
   * @param {HTMLFormElement} root 管理样式的表单。
   * @returns {void}
   */
  function paint(root) {
    /// 所有页签都可通过键盘切换，重绘列表时保留所选样式及滚动位置。
    const styles=rows();
    if (![...selected].some(id=>styles.some(style=>style.id===id))) selected=new Set(styles.slice(0,1).map(style=>style.id));
    const chosen=styles.filter(style=>selected.has(style.id));
    for (const panel of root.querySelectorAll('[data-style-manager-page]')) {
      const edit=panel.dataset.styleManagerPage==='styleEdit';
      const recommend=panel.dataset.styleManagerPage==='styleRecommend';
      $('[data-style-manager-sort]',panel).value=sort;
      $('[data-style-manager-filter]',panel).checked=recommendedOnly;
      const list=$('[data-style-manager-list]',panel);
      const scroll=list.scrollTop;
      list.innerHTML=styles.map(style=>{
        const status=style.locked?'（受限）':style.visibility==='hide'?'（隐藏）':style.visibility==='used'?'（使用前隐藏）':'';
        const icon=recommend?`${style.priority}　　`:edit?(style.type==='paragraph'?(style.outline==null?'↵ ':'¶ᵃ '):'ᵃ '):'　';
        const picked=list.multiple?selected.has(style.id):chosen[0]?.id===style.id;
        return option(icon+style.label+status,style.id,picked).replace('<option ',`<option data-visibility="${style.visibility}" `);
      }).join('');
      list.scrollTop=scroll;
      for (const button of panel.querySelectorAll('[data-style-manager-action]')) {
        const name=button.dataset.styleManagerAction;
        button.disabled=name==='remove'?!chosen[0]?.custom:name==='restrict'?!chosen.some(style=>style.id!=='Normal'&&!style.locked):
          ['modify','up','down','last','priority','show','used','hide','allow'].includes(name)&&!chosen.length;
      }
      if (edit) {
        const style=styles.find(style=>style.id===list.value);
        const format=style?.format||wordFontSettings(layout.defaultTextFormat);
        $('[data-style-manager-preview-title]',panel).textContent=`${style?.label||''} 的预览:`;
        const sample=$('[data-style-manager-preview]',panel);
        sample.style.cssText=wordFontCssRules({...format,size:Math.min(format.size,21)},wordDesignFonts(layout)[1]);
        sample.textContent=format.chinese||'+中文正文';
        $('[data-style-manager-point]',panel).textContent=`${format.size}磅`;
        const [label]=wordDesignSpacing(layout)||['默认'];
        const align=({left:'左对齐',center:'居中',right:'右对齐',justify:'两端对齐'})[style?.align];
        $('[data-style-manager-properties]',panel).textContent=`字体: （中文）${format.chinese||'+中文正文'}，（默认）${format.latin||'+西文正文'}，${format.size} 磅\n格式: ${align||'字符'}，段落间距: ${label}\n样式: ${style?.inGallery?'在样式库中显示':'沿用推荐设置'}`;
      }
    }
    /// 自动格式化覆盖由格式限制开关控制。
    root.elements.allowAutoFormat.disabled=!draft.protection.stylesOnly;
  }

  /**
   * @brief 为管理页绑定一轮可撤销的编辑草稿。
   * @param {HTMLFormElement} root 当前样式管理表单。
   * @returns {void}
   */
  function bind(root) {
    /// 将列表选择与明确提交的动作区分，切换页签时不会修改正文。
    const update=(id,patch)=>{
      draft.entries[id]={...draft.entries[id],...patch};
      changed=true;
    };
    for (const panel of root.querySelectorAll('[data-style-manager-page]')) {
      panel.onchange=event=>{
        const element=event.target;
        if (element.hasAttribute('data-style-manager-sort')) sort=element.value;
        if (element.hasAttribute('data-style-manager-filter')) recommendedOnly=element.checked;
        if (element.hasAttribute('data-style-manager-list')) selected=new Set([...element.selectedOptions].map(item=>item.value));
        if (Object.hasOwn(draft.protection,element.name)) {
          draft.protection[element.name]=element.checked;
          changed=true;
        }
        paint(root);
      };
      panel.onclick=async event=>{
        const command=event.target.closest('[data-style-manager-action]')?.dataset.styleManagerAction;
        if (!command) return;
        /// 选取、修改以及批量调整均以当前页列表的标识为准。
        const available=rows();
        const list=$('[data-style-manager-list]',panel);
        const styles=available.filter(style=>[...list.selectedOptions].some(option=>option.value===style.id));
        if (['all','builtIn','visible'].includes(command)) {
          selected=new Set(available.filter(style=>command==='all'||command==='builtIn'&&!style.custom||
            command==='visible'&&(style.visibility==='show'||style.visibility==='used'&&usedStyles.has(style.id))).map(style=>style.id));
        } else if (command==='create'||command==='modify') {
          const existing=command==='modify'?styles[0]:null;
          const value=await editWordManagedStyle(existing,wordStyleCatalog(source,draft,layout.defaultTextFormat),families,layout);
          if (!value) return;
          const id=existing?.id||`WordStyle${crypto.randomUUID().replaceAll('-','')}`;
          update(id,{...value,...(existing?{}:{created:true,priority:99})});
          selected=new Set([id]);
        } else if (command==='remove'&&styles[0]?.custom) {
          const result=await pageOptionsDialog('管理样式',`<p>确认删除样式“${h(styles[0].label)}”。</p>`);
          if (result) update(styles[0].id,{removed:true});
        } else if (command==='priority'&&styles.length) {
          const value=await pageOptionsDialog('设置优先级',numberField('优先级(P):','priority',styles[0].priority,1,99,1));
          if (value) for (const style of styles) update(style.id,{priority:Number(value.priority)});
        } else {
          /// 批量操作适用于所有已选择的样式，正文作为文档的基础样式保持可用。
          for (const style of styles) {
            if (['up','down','last'].includes(command)) update(style.id,{priority:command==='last'?99:Math.max(1,Math.min(99,style.priority+(command==='up'?-1:1)))});
            if (['show','used','hide'].includes(command)) update(style.id,{visibility:command});
            if (command==='allow'||command==='restrict'&&style.id!=='Normal') update(style.id,{locked:command==='restrict'});
          }
        }
        paint(root);
      };
    }
    paint(root);
  }
  return {tabs,bind,paint,result:()=>changed?wordStyleManagement(draft):null};
}

/**
 * @brief 在样式管理器内新建或修改一个段落或字符样式。
 * @param {object|null} style 正在编辑的目录项。
 * @param {object[]} styles 用于校验重名的其它样式。
 * @param {string[]} families 可用字体家族。
 * @param {object} layout 当前文档的主题布局。
 * @returns {Promise<object|null>} 已确认的样式属性。
 */
async function editWordManagedStyle(style,styles,families,layout) {
  /// 以原样式属性预填字段，让字体设置与实际正文使用同一格式模型。
  const format=style?.format||wordFontSettings(layout.defaultTextFormat);
  const labels=new Set(styles.filter(item=>item.id!==style?.id).map(item=>item.label.toLocaleLowerCase()));
  const list='word-managed-style-fonts';
  const propertyFields=field('名称(N):','styleLabel',style?.label||'样式 1',{required:true})+
    field('样式类型(T):','styleType',style?.type||'paragraph',{options:[['paragraph','段落'],['character','字符']],disabled:Boolean(style)});
  const visual=field('中文字体(T):','chinese',format.chinese||'+中文正文',{list})+
    field('西文字体(F):','latin',format.latin||'+西文正文',{list})+
    numberField('字号(S):','size',format.size,1,1638,.5)+
    field('字体颜色(C):','color',format.color||'#000000',{type:'color'})+checkbox('自动','automatic',!format.color)+
    `<div class="word-managed-style-emphasis">${checkbox('加粗','bold',format.bold)}${checkbox('倾斜','italic',format.italic)}
      ${checkbox('下划线','underlined',format.underline&&format.underline!=='none')}</div>`+
    field('对齐方式(G):','align',style?.align||'left',{options:[['left','左对齐'],['center','居中'],['right','右对齐'],['justify','两端对齐']]})+
    `<datalist id="${list}">${[...new Set([...fonts,...families])].map(name=>option(name)).join('')}</datalist>`;
  const content=group('属性',propertyFields)+group('格式',visual)+group('预览','<div class="word-managed-style-edit-preview" data-managed-style-edit-preview>示例文字 AaBbCcDd</div>')+
    checkbox('添加到样式库(S)','addToGallery',style?.inGallery??true);
  const read=values=>wordFontSettings({...format,...values,bold:Boolean(values.bold),italic:Boolean(values.italic),themeBody:true,
    color:values.automatic?null:values.color,underline:values.underlined?(format.underline&&format.underline!=='none'?format.underline:'single'):'none'});
  const values=await pageOptionsDialog(style?'修改样式':'根据格式设置创建新样式',content,root=>{
    /// 预览和重名校验随真实字段变化，字符样式的段落控制随类型切换。
    const refresh=()=>{
      const name=valueOf(root,'styleLabel').trim().toLocaleLowerCase();
      root.elements.styleLabel.setCustomValidity(name&&!labels.has(name)?'':'请输入一个不同的样式名称。');
      root.elements.color.disabled=checked(root,'automatic');
      root.elements.align.disabled=(style?.type||valueOf(root,'styleType'))==='character';
      const preview=$('[data-managed-style-edit-preview]',root);
      preview.style.cssText=wordFontCssRules(read(Object.fromEntries(new FormData(root))),wordDesignFonts(layout)[1]);
      preview.style.textAlign=valueOf(root,'align');
    };
    root.oninput=refresh;
    refresh();
    root.elements.styleLabel.select();
  },'word-managed-style-edit-dialog');
  return values?{label:values.styleLabel.trim(),type:style?.type||values.styleType,font:read(values),align:values.align,
    visibility:values.addToGallery?'show':'hide'}:null;
}

/**
 * @brief 在样式默认值页编辑文档级文字和段落格式。
 * @param {object} layout 文档当前的默认格式。
 * @param {number[]} spacing 段前、段后和行距倍数。
 * @param {string[]} families 本机字体列表。
 * @returns {Promise<object|null>} 确认后的正文属性、间距与应用目标。
 */
export async function showWordStyleDefaults(layout,spacing,families,{source,usedStyles=new Set(),initial='styleDefaults',exportStyles}={}) {
  /// 使用 Word 的厘米缩进显示，文档模型继续以磅保存。
  const pointsPerCentimeter=72/2.54;
  const cm=points=>Number((points/pointsPerCentimeter).toFixed(2));
  const current=defaultTextFormatSettings(layout.defaultTextFormat);
  const list='word-default-fonts';
  const fontOptions=[...new Set([...fonts,...families,current.chinese,current.latin])].filter(Boolean);
  const fontList=`<datalist id="${list}">${fontOptions.map(name=>option(name)).join('')}</datalist>`;
  const makeFont=(label,name,placeholder)=>field(label,name,current[name]||placeholder,{list});
  const fontFields=`<div class="word-default-fonts"><div>
    ${makeFont('中文字体(T):','chinese','+中文正文')}${makeFont('西文字体(O):','latin','+西文正文')}
    <div class="word-default-color">${field('字体颜色(C):','color',current.color||'#000000',{type:'color'})}
      ${checkbox('自动','automatic',!current.color)}</div></div>
    <div>${numberField('字号(Z):','size',current.size,1,1638,.5)}
      ${field('常用字号','sizeChoice',current.size,{options:fontSizes.filter(([key],index)=>fontSizes.findIndex(([other])=>other===key)===index),rows:3})}</div></div>`;
  const positioning=group('段落位置',`<div class="word-default-position"><div>
    ${numberField('左对齐(L):','left',cm(current.left),-55,55)}${numberField('右对齐(R):','right',cm(current.right),-55,55)}
    ${field('对齐方式(G):','align',current.align,{options:[['left','左对齐'],['center','居中'],['right','右对齐'],['justify','两端对齐']]})}</div>
    ${field('特殊格式(P):','indentType',current.firstLine<0?'hanging':current.firstLine>0?'first':'none',{options:[['none','(无)'],['first','首行缩进'],['hanging','悬挂缩进']]})}
    ${numberField('磅值(Y):','firstLine',cm(Math.abs(current.firstLine)),0,55)}</div>`);
  const [before,after,line]=spacing;
  const spaces=group('段落间距',`<div class="word-default-spacing"><div>
    ${numberField('段前(B):','before',before,0,1584)}${numberField('段后(A):','after',after,0,1584)}</div>
    ${field('行距(N):','lineMode',line===1?'1':line===1.5?'1.5':line===2?'2':'multiple',{options:[['1','单倍行距'],['1.5','1.5 倍行距'],['2','双倍行距'],['multiple','多倍行距']]})}
    ${numberField('设置值(A):','line',line,.5,12,.01)}</div>`);
  const scope=`<div class="word-default-scope"><label><input type="radio" name="scope" value="document" checked>仅限此文档</label>
    <label><input type="radio" name="scope" value="template">基于该模板的新文档</label></div>`;
  const manager=wordStyleManager(source,layout,usedStyles,families);
  let defaultsChanged=false;
  const values=await dialog('管理样式',tabPanels([...manager.tabs,['styleDefaults','设置默认值(F)',fontList+fontFields+positioning+spaces]],initial)+scope,{
    className:'office-native-dialog word-style-defaults-dialog',
    leftActions:exportStyles?'<button type="button" data-managed-style-export>导出样式集(X)…</button>':'',
    setup(root) {
      /// 预设字号和行距回写数值输入，输入框状态随选项同步。
      manager.bind(root);
      bindTabs(root,()=>manager.paint(root));
      const refresh=name=>{
        if (name==='sizeChoice') root.elements.size.value=valueOf(root,'sizeChoice');
        if (name==='lineMode'&&valueOf(root,'lineMode')!=='multiple') root.elements.line.value=valueOf(root,'lineMode');
        root.elements.firstLine.disabled=valueOf(root,'indentType')==='none';
        root.elements.color.disabled=checked(root,'automatic');
        root.elements.line.disabled=valueOf(root,'lineMode')!=='multiple';
      };
      root.oninput=event=>{
        if (!event.target.closest('[data-office-panel="styleDefaults"]')) return;
        defaultsChanged=true;
        refresh(event.target.name);
      };
      refresh();
      /// 导出对话框使用当前草稿中的样式，留下同一窗口继续操作。
      const exportButton=$('[data-managed-style-export]',root);
      if (exportButton) exportButton.onclick=()=>exportStyles(manager.result()||layout.styleManagement);
    },
  });
  if (!values) return null;
  /// 转换字号、悬挂缩进与段落间距，主题字体由渲染器按照文档主题决定。
  const {left,right,firstLine,indentType,automatic,...format}=values;
  return {scope:values.scope,styleManagement:manager.result(),defaultsChanged,spacing:{before:Number(values.before),after:Number(values.after),line:Number(values.line??values.lineMode)},
    text:defaultTextFormatSettings({...current,...format,color:automatic?null:format.color,left:Number(left)*pointsPerCentimeter,right:Number(right)*pointsPerCentimeter,
      firstLine:indentType==='none'?0:Number(firstLine)*pointsPerCentimeter*(indentType==='hanging'?-1:1)})};
}

function pickerColor(value) {
  if (colorIsValid(value)) return value;
  if (!value || !CSS.supports('color', value)) return null;
  const context = document.createElement('canvas').getContext('2d');
  context.fillStyle = value;
  return colorIsValid(context.fillStyle) ? context.fillStyle : null;
}

/**
 * @brief 打开包含字体、下划线和字距预览的字体对话框。
 * @param {object} attrs 当前选区的字符属性。
 * @param {string[]} families 可用字体家族。
 * @returns {Promise<object|null>} 确认后的格式值。
 */
export async function showFontDialog(attrs, families = fonts) {
  const family = attrs.font || attrs.fontFamily || families[0];
  /// 空白文档的字体对话框采用与正文一致的默认字号。
  const size = Number.parseFloat(attrs.size ?? attrs.fontSize) || 11;
  const style = attrs.bold ? (attrs.italic ? 'bolditalic' : 'bold') : (attrs.italic ? 'italic' : 'regular');
  const color = pickerColor(attrs.color);
  const underlineColor=wordUnderlineColor(attrs.underlineColor);
  const familyChoices = [...new Set([...families, family])].filter(Boolean);
  const font = field('中文字体(T)', 'font', family, { list: 'office-font-names', required: true }) +
    `<datalist id="office-font-names">${familyChoices.map(name => option(name)).join('')}</datalist>`;
  const sizeChoices = fontSizes.filter(([points], index) => fontSizes.findIndex(([other]) => other === points) === index);
  const effects = checkbox('删除线(K)', 'strike', attrs.strike) + checkbox('上标(P)', 'superscript', attrs.superscript) + checkbox('下标(B)', 'subscript', attrs.subscript);
  const basic = `<div class="word-font-fields">${font}${field('字形(Y)', 'fontStyle', style, { options: fontStyles, rows: 4 })}${field('字号(S)', 'sizeChoice', size, { options: sizeChoices, rows: 4 })}${numberField('自定义字号', 'size', size, 1, 1638)}</div>` +
    group('所有文字', `<div class="office-field-row">${field('字体颜色(C)', 'color', color || '#000000', { type: 'color' })}${checkbox('自动', 'automatic', !color)}
      ${field('下划线线型(U)', 'underline', attrs.underline ? wordUnderlineStyle(attrs.underlineStyle) : 'none', { options: underlineChoices })}</div>
      <div class="office-field-row">${field('下划线颜色(I)','underlineColor',underlineColor||'#000000',{type:'color'})}${checkbox('自动','underlineAutomatic',!underlineColor)}</div>`) +
    group('效果', `<div class="office-effects">${effects}</div>`);
  const advanced = attrs.letterSpacing == null ? group('字符间距', field('间距(S)', 'spacingMode', 'normal', { options: [['normal', '标准']], disabled: true })) :
    group('字符间距', `<div class="office-field-row">${field('间距(S)', 'spacingMode', Number(attrs.letterSpacing) > 0 ? 'expand' : Number(attrs.letterSpacing) < 0 ? 'condense' : 'normal', { options: [['normal', '标准'], ['expand', '加宽'], ['condense', '紧缩']] })}${numberField('磅值(B)', 'spacingPoints', Math.abs(Number(attrs.letterSpacing) || 0), 0, 100, 0.1)}</div>`);
  const content = tabPanels([['font', '字体(N)', basic], ['fontAdvanced', '高级(V)', advanced]]) +
    group('预览', `<div class="office-font-preview" data-font-preview>${h(attrs.sample?.slice(0, 40) || fontSample)}</div>`);
  const values = await dialog('字体', content, {
    className: 'office-native-dialog office-font-dialog',
    setup(root) {
      bindTabs(root);
      const refresh = () => {
        const sample = $('[data-font-preview]', root);
        const styles = valueOf(root, 'fontStyle');
        sample.style.fontFamily = fontName(valueOf(root, 'font'));
        sample.style.fontSize = `${Math.max(8, Math.min(36, Number(valueOf(root, 'size')) || 11))}pt`;
        sample.style.fontWeight = styles.includes('bold') ? '700' : '400';
        sample.style.fontStyle = styles.includes('italic') ? 'italic' : 'normal';
        /// 预览线型与独立颜色，并按是否应用下划线调整颜色控件可用状态。
        const underline=valueOf(root,'underline');
        sample.style.textDecorationLine = [underline!=='none'?'underline':'', checked(root, 'strike')?'line-through':''].filter(Boolean).join(' ') || 'none';
        sample.style.textDecorationStyle = cssUnderlineStyle(underline);
        sample.style.textDecorationThickness = /thick|heavy/i.test(underline)?'2px':'auto';
        sample.style.textDecorationColor=checked(root,'underlineAutomatic')?'currentColor':valueOf(root,'underlineColor');
        root.elements.underlineAutomatic.disabled=underline==='none';
        root.elements.underlineColor.disabled=underline==='none'||checked(root,'underlineAutomatic');
        sample.style.color = checked(root, 'automatic') ? '' : valueOf(root, 'color');
        sample.style.letterSpacing = `${spacingValue(root)}pt`;
        sample.style.transform = checked(root, 'superscript') ? 'translateY(-5px) scale(.82)' : checked(root, 'subscript') ? 'translateY(5px) scale(.82)' : '';
        root.elements.color.disabled = checked(root, 'automatic');
        if (root.elements.spacingPoints) root.elements.spacingPoints.disabled = valueOf(root, 'spacingMode') === 'normal';
      };
      const fontChanged = event => {
        const name = event.target.name;
        if (name === 'sizeChoice') root.elements.size.value = valueOf(root, 'sizeChoice');
        if (name === 'size') {
          const match = [...root.elements.sizeChoice.options].find(item => item.value === valueOf(root, 'size'));
          if (match) root.elements.sizeChoice.value = match.value;
        }
        if (name === 'superscript' && checked(root, name)) root.elements.subscript.checked = false;
        if (name === 'subscript' && checked(root, name)) root.elements.superscript.checked = false;
        refresh();
      };
      root.oninput = fontChanged;
      /// 从其他下划线入口打开时直接定位到线型列表。
      if (attrs.focusField==='underline') root.elements.underline.focus();
      else {
        root.elements.font.focus();
        root.elements.font.select();
      }
      refresh();
    },
  });
  if (!values) return null;
  return {
    font: values.font.trim(), size: Number(values.size),
    bold: values.fontStyle.includes('bold'), italic: values.fontStyle.includes('italic'),
    underline: values.underline !== 'none', underlineStyle: wordUnderlineStyle(values.underline),
    underlineColor:values.underlineAutomatic?null:wordUnderlineColor(values.underlineColor), strike: Boolean(values.strike),
    subscript: Boolean(values.subscript), superscript: Boolean(values.superscript),
    color: values.automatic ? null : values.color,
    ...(attrs.letterSpacing == null ? {} : { letterSpacing: values.spacingMode === 'normal' ? 0 : (values.spacingMode === 'condense' ? -1 : 1) * (Number(values.spacingPoints) || 0) }),
  };
}

function spacingValue(root) {
  const mode = valueOf(root, 'spacingMode');
  return mode === 'normal' ? 0 : (mode === 'condense' ? -1 : 1) * Number(valueOf(root, 'spacingPoints'));
}

const lineSpacings = [['1', '单倍行距'], ['1.5', '1.5 倍行距'], ['2', '2 倍行距'], ['atLeast', '最小值'], ['exact', '固定值'], ['multiple', '多倍行距']];
const fixedLineSpacing = value => value==='atLeast' || value==='exact';
const textAlignments = [['left', '左对齐'], ['center', '居中'], ['right', '右对齐'], ['justify', '两端对齐'], ['justify-all', '分散对齐']];
const paragraphPaging = [
  ['widowControl', '孤行控制(W)'], ['keepNext', '与下段同页(X)'], ['keepLines', '段中不分页(K)'], ['pageBreakBefore', '段前分页(B)'],
  ['suppressLineNumbers', '取消行号(N)'],
];

export async function showParagraphDialog(attrs) {
  const lineHeight = Number(attrs.lineHeight) || 1.16;
  const lineMode = fixedLineSpacing(attrs.lineSpacingRule) && attrs.lineSpacingPoints > 0 ? attrs.lineSpacingRule :
    lineSpacings.some(([value]) => Number(value) === lineHeight) ? String(lineHeight) : 'multiple';
  const specialIndent = Number(attrs.firstLine) || 0;
  const align = attrs.wordDistributed ? 'justify-all' : attrs.textAlign || 'left';
  const supportsPaging = paragraphPaging.some(([key]) => key in attrs);
  const supportsDirection = 'textDirection' in attrs;
  const indents = group('缩进', `<div class="office-two-columns">
    <div>${numberField('左侧(L)', 'indentLeft', attrs.indentLeft || 0, -1584, 1584)}${numberField('右侧(R)', 'indentRight', attrs.indentRight || 0, -1584, 1584)}</div>
    <div>${field('特殊(S)', 'indentType', specialIndent < 0 ? 'hanging' : specialIndent > 0 ? 'first' : 'none', { options: [['none', '(无)'], ['first', '首行缩进'], ['hanging', '悬挂缩进']] })}${numberField('缩进值(Y)', 'indentValue', Math.abs(specialIndent), 0, 300)}</div></div>`);
  const spacing = group('间距', `<div class="office-two-columns">
    <div>${numberField('段前(B)', 'spaceBefore', attrs.spaceBefore ?? 0, 0, 1584)}${numberField('段后(F)', 'spaceAfter', attrs.spaceAfter ?? 8, 0, 1584)}</div>
    <div>${field('行距(N)', 'lineMode', lineMode, { options: lineSpacings })}${numberField('设置值(A)', 'lineHeight', fixedLineSpacing(lineMode)?attrs.lineSpacingPoints:lineHeight, fixedLineSpacing(lineMode)?0.05:0.8, fixedLineSpacing(lineMode)?1584:5)}</div></div>`);
  const basic = group('常规', field('对齐方式(G)', 'textAlign', align, { options: textAlignments })) + indents + spacing;
  const paged = group('分页', paragraphPaging.map(([key, label]) => checkbox(label, key, attrs[key], !(key in attrs))).join(''));
  const chinese = group('文本方向', field('方向', 'textDirection', attrs.textDirection || 'ltr', { options: [['ltr', '从左到右'], ['rtl', '从右到左']], disabled: !supportsDirection }));
  const content = tabPanels([['paragraph', '缩进和间距(I)', basic], ['pagination', '换行和分页(P)', paged], ['cjk', '中文版式(H)', chinese]]) +
    group('预览', '<div class="office-paragraph-preview"><p>正文示例。设置对齐方式、缩进和段落间距后，文字按所选格式排列。正文示例。设置对齐方式、缩进和段落间距后，文字按所选格式排列。</p></div>');
  const values = await dialog('段落', content, {
    className: 'office-native-dialog office-paragraph-dialog',
    setup(root) {
      bindTabs(root);
      const preview = $('.office-paragraph-preview p', root);
      let previousMode=lineMode;
      const refresh = () => {
        const special = valueOf(root, 'indentType');
        const multiplier = valueOf(root, 'lineMode');
        const fixed=fixedLineSpacing(multiplier);
        const setting=root.elements.lineHeight;
        root.elements.indentValue.disabled = special === 'none';
        setting.disabled = !fixed && multiplier !== 'multiple';
        setting.min=fixed ? '0.05' : '0.8';
        setting.max=fixed ? '1584' : '5';
        if (fixed!==fixedLineSpacing(previousMode)) setting.value=String(fixed ? attrs.lineSpacingPoints || 12 : lineHeight);
        previousMode=multiplier;
        preview.style.lineHeight = fixed ? `${setting.value}pt` : multiplier === 'multiple' ? setting.value : multiplier;
        preview.style.textAlign = valueOf(root, 'textAlign').replace('-all', '');
        preview.style.marginLeft = `${Math.min(90, Number(valueOf(root, 'indentLeft')) / 2)}px`;
        preview.style.marginRight = `${Math.min(90, Number(valueOf(root, 'indentRight')) / 2)}px`;
        preview.style.textIndent = `${special === 'none' ? 0 : (special === 'hanging' ? -1 : 1) * Math.min(15, Number(valueOf(root, 'indentValue')) / 2)}px`;
        preview.style.marginTop = `${Math.min(18, Number(valueOf(root, 'spaceBefore')) / 2)}px`;
        preview.style.marginBottom = `${Math.min(18, Number(valueOf(root, 'spaceAfter')) / 2)}px`;
      };
      root.oninput = refresh;
      refresh();
    },
  });
  if (!values) return null;
  return {
    textAlign: values.textAlign.replace('-all', ''),
    wordDistributed: values.textAlign === 'justify-all',
    indentLeft: Number(values.indentLeft), indentRight: Number(values.indentRight),
    firstLine: values.indentType === 'none' ? 0 : (values.indentType === 'hanging' ? -1 : 1) * Number(values.indentValue || 0),
    spaceBefore: Number(values.spaceBefore), spaceAfter: Number(values.spaceAfter),
    lineHeight: fixedLineSpacing(values.lineMode) ? null : Number(values.lineMode === 'multiple' ? values.lineHeight : values.lineMode),
    lineSpacingPoints: fixedLineSpacing(values.lineMode) ? Number(values.lineHeight) : null,
    lineSpacingRule: fixedLineSpacing(values.lineMode) ? values.lineMode : null,
    ...(supportsPaging ? Object.fromEntries(paragraphPaging.filter(([key]) => key in attrs).map(([key]) => [key, Boolean(values[key])])) : {}),
    ...(supportsDirection ? { textDirection: values.textDirection } : {}),
  };
}

const orientationChoice = (value, label, selected) => `<label class="office-orientation"><input type="radio" name="orientation" value="${value}" ${selected === value ? 'checked' : ''}><span class="orientation-paper ${value}" aria-hidden="true"></span><span>${label}</span></label>`;

const pageScopeOptions = [['document', '整篇文档'], ['section', '本节'], ['fromHere', '插入点之后']];
const pageSectionTypes = [['continuous', '接续本页'], ['nextPage', '新建页'], ['evenPage', '偶数页'], ['oddPage', '奇数页']];
const pageGridTypes = [['default', '无网格'], ['linesAndChars', '指定行和字符网格'], ['lines', '只指定行网格'], ['snapToChars', '文字对齐字符网格']];
const pageVerticalAlignment = [['top', '顶端对齐'], ['center', '居中'], ['justify', '两端对齐'], ['bottom', '底端对齐']];

export function pageOptionsDialog(title, body, setup, className = '', leftActions = '') {
  /// 独立入口与页面设置中的子窗口使用同一份表单及确认操作。
  if (!modal.open) return dialog(title,body,{setup,className:'office-native-dialog office-page-subdialog '+className,leftActions});
  const nested=document.createElement('dialog');
  nested.className='word-dialog office-native-dialog office-page-subdialog '+className;
  nested.setAttribute('aria-label',title);
  nested.innerHTML=`<form method="dialog"><div class="dialog-title"><span>${h(title)}</span>${close('dismissPageOptions')}</div>
    <div class="dialog-body">${body}</div><div class="dialog-actions">${leftActions?`<div class="dialog-left-actions">${leftActions}</div>`:''}<button type="submit" class="primary-button" value="accept">确定</button>
    <button type="button" data-action="dismissPageOptions">取消</button></div></form>`;
  document.body.append(nested);
  paintIcons(nested);
  const root=nested.querySelector('form');
  for (const button of root.querySelectorAll('[data-action=dismissPageOptions]')) button.onclick=()=>nested.close();
  return new Promise(resolve=>{
    nested.addEventListener('close',()=>{
      const values=nested.returnValue==='accept' ? Object.fromEntries(new FormData(root)) : null;
      nested.remove();
      resolve(values);
    },{once:true});
    nested.showModal();
    setup?.(root);
  });
}

/**
 * @brief 编辑东亚文档网格使用的正文默认字体。
 * @param {object} value 当前正文的字体和字距设置。
 * @param {string[]} families 本机可用的字体家族。
 * @param {string[]} theme 当前主题的西文与中文正文字体。
 * @returns {Promise<object|null>} 当前子窗口已确认的字体设置。
 */
async function showWordGridFontDialog(value,families,theme) {
  /// 字号、字形和两种主题字体采用原生窗口的默认显示。
  const font=wordFontSettings(value);
  const familyList=`<datalist id="word-grid-font-families">${[...new Set(['+中文正文','+西文正文',...fonts,...families])].map(name=>option(name)).join('')}</datalist>`;
  const familiesFields=`${field('中文字体(T):','chinese',font.chinese||'+中文正文',{list:'word-grid-font-families'})}
    ${field('西文字体(F):','latin',font.latin||'+西文正文',{list:'word-grid-font-families'})}${familyList}`;
  const styles=font.bold?(font.italic?'bolditalic':'bold'):(font.italic?'italic':'regular');
  const points=[...new Set(ribbonFontSizes)].sort((a,b)=>a-b);
  /// 原生字形控件使用当前值和下方的列表，颜色栏从自动或本机调色板中选择。
  const styleList=`<label class="dialog-field word-grid-font-style"><span>字形(Y):</span><output data-grid-font-style></output>
    <select name="fontStyle" size="3" aria-label="字形(Y)">${fontStyles.map(([key,label])=>option(label,key,key===styles)).join('')}</select></label>`;
  const colorField=(label,name,initial)=>`<div class="word-grid-font-color">${field(label,name+'Mode',initial?'custom':'auto',{
    options:[['auto','自动'],['custom','其他颜色…']],
  })}<input type="color" name="${name}" value="${initial||'#000000'}" aria-label="${label}"></div>`;
  const basic=`<div class="word-grid-font-heading"><div>${familiesFields}</div>
    <div>${styleList}</div>
    <div>${numberField('字号(S):','size',font.size,1,1638,.5)}
      ${field('常用字号','sizeChoice',font.size,{options:points.map(size=>[size,String(size)]),rows:3})}</div></div>`+
    group('所有文字',`<div class="word-grid-font-appearance">
      ${colorField('字体颜色(C):','color',font.color)}
      ${field('下划线线型(U):','underline',font.underline||'none',{options:underlineChoices})}
      ${colorField('下划线颜色(I):','underlineColor',font.underlineColor)}
      ${field('着重号(·):','emphasis',font.emphasis||'none',{options:[['none','(无)'],['dot','•'],['comma','﹅'],['circle','○'],['underDot','下加点']]})}
    </div>`)+group('效果',`<div class="office-two-columns"><div>${checkbox('删除线(K)','strike',font.strike)}
      ${checkbox('双删除线(L)','doubleStrike',font.doubleStrike)}${checkbox('上标(P)','superscript',font.vertical==='superscript')}
      ${checkbox('下标(B)','subscript',font.vertical==='subscript')}</div><div>${checkbox('小型大写字母(M)','smallCaps',font.smallCaps)}
      ${checkbox('全部大写字母(A)','caps',font.caps)}${checkbox('隐藏(H)','hidden',font.hidden)}</div></div>`);
  /// 声明高级页的步进边界，并让关闭的子选项保留本次输入。
  const signedUnit=(name,title,points,choices)=>`<div class="word-grid-font-spacing-row">
    ${field(title,name+'Mode',points?points>0?choices[1][0]:choices[2][0]:'normal',{options:choices})}
    ${numberField(name==='spacing'?'磅值(B):':'磅值(Y):',name+'Points',Math.abs(points||0),0,name==='spacing'?100:1584,.05)}</div>`;
  const scale=[50,66,80,90,100,110,125,150,200];
  const advanced=group('字符间距',`<div class="word-grid-font-spacing-row word-grid-font-scale">
    ${field('缩放(C):','scale',`${font.scale??100}%`,{required:true})}
    <select data-grid-font-scales aria-label="缩放预设">${scale.map(number=>option(number+'%',number,number===(font.scale||100))).join('')}</select></div>`+
    signedUnit('spacing','间距(S):',font.letterSpacing,[['normal','标准'],['positive','加宽'],['negative','紧缩']])+
    signedUnit('position','位置(P):',font.position,[['normal','标准'],['positive','提升'],['negative','降低']])+
    `<div class="word-grid-font-spacing-row">${checkbox('为字体调整字间距(K):','hasKerning',font.kerning!==0)}
      ${numberField('磅或更大(O)','kerning',font.kerning||1,1,1638,.5)}</div>`+
    checkbox('如果定义了文档网格，则对齐到网格(W)','snapToGrid',font.snapToGrid!==false))+
    group('OpenType 功能',field('连字(L):','ligatures',font.ligatures||'standardContextual',{options:wordFontLigatures})+
      field('数字间距(M):','numberSpacing',font.numberSpacing||'default',{options:[['default','默认'],['proportional','比例'],['tabular','表格式']]})+
      field('数字形式(F):','numberForm',font.numberForm||'default',{options:[['default','默认'],['lining','对齐'],['oldStyle','旧式']]})+
      field('样式集(T):','stylisticSet',font.stylisticSet||0,{options:[['0','默认'],...Array.from({length:20},(_,index)=>[String(index+1),`样式集 ${index+1}`])]})+
      checkbox('使用上下文替换(A)','contextualAlternates',font.contextualAlternates));
  /// 子窗口保存的显示单位与字体属性一一对应。
  const read=values=>{
    const signed=name=>values[name+'Mode']==='normal'?0:Number(values[name+'Points']||0)*(values[name+'Mode']==='negative'?-1:1);
    return wordFontSettings({
      ...values,themeBody:true,bold:values.fontStyle?.includes('bold'),italic:values.fontStyle?.includes('italic'),
      scale:Number(String(values.scale).trim().replace(/%$/,'')),
      color:values.colorMode==='custom'?values.color:null,underlineColor:values.underlineColorMode==='custom'?values.underlineColor:null,
      ...Object.fromEntries(['strike','doubleStrike','smallCaps','caps','hidden','snapToGrid','contextualAlternates'].map(key=>[key,Boolean(values[key])])),
      vertical:values.superscript?'superscript':values.subscript?'subscript':'baseline',
      letterSpacing:signed('spacing'),position:signed('position'),kerning:values.hasKerning?Number(values.kerning||1):0,
    });
  };
  const preview=group('预览','<div class="office-font-preview"><span data-grid-font-preview>等线</span></div>','word-grid-font-preview');
  const form=await pageOptionsDialog('字体',tabPanels([['font','字体(N)',basic+preview],['fontAdvanced','高级(V)',advanced+preview]]),root=>{
    /// 中西文字体、字号及 OpenType 选项修改后立即刷新同一段预览。
    bindTabs(root);
    const refresh=event=>{
      const key=event?.target.name;
      if (key==='sizeChoice') root.elements.size.value=valueOf(root,'sizeChoice');
      if (key==='size'&&points.includes(Number(valueOf(root,'size')))) root.elements.sizeChoice.value=valueOf(root,'size');
      /// 缩放值和单位共用同一文本框，内置预设回写可编辑的百分比。
      const scaleField=root.elements.scale;
      if (event?.target.hasAttribute('data-grid-font-scales')) scaleField.value=`${event.target.value}%`;
      const scaleValue=scaleField.value.trim();
      const validScale=/^[1-9]\d{0,2}%?$/.test(scaleValue)&&parseInt(scaleValue,10)<=600;
      scaleField.setCustomValidity(validScale?'':'请输入 1% 到 600% 的缩放比例。');
      for (const [first,second] of [['strike','doubleStrike'],['superscript','subscript'],['smallCaps','caps']]) {
        if (key===first&&checked(root,first)) root.elements[second].checked=false;
        if (key===second&&checked(root,second)) root.elements[first].checked=false;
      }
      root.elements.color.hidden=valueOf(root,'colorMode')!=='custom';
      root.elements.underlineColorMode.disabled=valueOf(root,'underline')==='none';
      root.elements.underlineColor.hidden=root.elements.underlineColorMode.disabled||valueOf(root,'underlineColorMode')!=='custom';
      for (const name of ['position','spacing']) root.elements[name+'Points'].disabled=valueOf(root,name+'Mode')==='normal';
      root.elements.kerning.disabled=!checked(root,'hasKerning');
      const sample=read(Object.fromEntries(new FormData(root)));
      /// 保持预览框尺寸稳定，应用纸张正文使用的实际字体和字形。
      $('[data-grid-font-style]',root).textContent=root.elements.fontStyle.selectedOptions[0]?.label||'常规';
      for (const span of root.querySelectorAll('[data-grid-font-preview]')) {
        span.style.cssText=wordFontCssRules({...sample,size:Math.min(30,sample.size)},theme);
        span.style.transform=`scaleX(${(sample.scale||100)/100})`;
        span.textContent=sample.chinese||theme[1]||'等线';
      }
    };
    root.oninput=refresh;
    refresh();
    root.elements.scale.onblur=()=>{
      /// 用户可以键入纯数字，离开控件后恢复百分比单位。
      const scaleField=root.elements.scale;
      if (scaleField.validity.valid) scaleField.value=`${parseInt(scaleField.value,10)}%`;
    };
    /// 将当前字号定位到列表的末行，附近字号仍可连续滚动。
    root.elements.sizeChoice.scrollTop=Math.max(0,root.elements.sizeChoice.selectedIndex-2)*16;
  },'word-grid-font-dialog','<button type="button" disabled>设为默认值(D)</button>');
  return form?read(form):null;
}

/**
 * @brief 编辑应用于当前编辑窗口的对象网格与参考线。
 * @param {object} settings 已保存的绘图配置。
 * @param {boolean} visible 网格线当前是否可见。
 * @param {object} layout 用于计算网格起点的页面版式。
 * @returns {Promise<object|null>} 网格显示状态、间隔和吸附选项。
 */
export async function showDrawingGridDialog(settings,visible,layout) {
  /// 页边距起点反映当前节，显式坐标在切换起点类型时保留。
  const current=drawingGridSettings(settings);
  const checks={guides:'显示对齐参考线(D)',pageGuides:'页面参考线(P)',marginGuides:'边距参考线(A)',
    paragraphGuides:'段落参考线(G)',objectSnap:'对象与其他对象对齐(N)',marginOrigin:'使用页边距(M)',
    displayVertical:'垂直间隔(T)',snapHidden:'网格线未显示时对象与网格对齐(S)'};
  const check=key=>checkbox(checks[key],key,current[key]);
  const spacing=group('网格设置',numberField('水平间距(Z)（字符）','horizontal',current.horizontal,.05,50)+
    numberField('垂直间距(V)（行）','vertical',current.vertical,.05,50));
  const origin=group('网格起点',check('marginOrigin')+
    numberField('水平起点(O)（厘米）','originX',current.originX,0,55.88)+
    numberField('垂直起点(R)（厘米）','originY',current.originY,0,55.88));
  const display=group('显示网格',checkbox('在屏幕上显示网格线(L)','showGrid',visible)+
    `<div class="word-drawing-grid-interval">${check('displayVertical')}${numberField('垂直间隔','verticalEvery',current.verticalEvery,1,32,1)}</div>`+
    numberField('水平间隔(H)','horizontalEvery',current.horizontalEvery,1,32,1)+check('snapHidden'));
  const body=group('对齐参考线',check('guides')+`<div class="word-drawing-grid-indent">${check('pageGuides')}${check('marginGuides')}${check('paragraphGuides')}</div>`)+
    group('对象对齐',check('objectSnap'))+spacing+origin+display+'<input type="hidden" name="setDefault">';
  const result=await pageOptionsDialog('网格线和参考线',body,root=>{
    /// 依据父选项约束子控件，并在使用页边距时显示实际纸张位置。
    const margins=effectiveMargins(layout);
    const refresh=event=>{
      const useMargins=checked(root,'marginOrigin');
      for (const [name,value] of [['originX',margins.left],['originY',margins.top]]) {
        const input=root.elements[name];
        if (!input.disabled && event?.target===input && input.validity.valid && input.value!=='') current[name]=input.valueAsNumber;
        if (useMargins||input.disabled) input.value=String(useMargins?Number((value/10).toFixed(2)):current[name]);
        input.disabled=useMargins;
      }
      for (const key of ['pageGuides','marginGuides','paragraphGuides']) root.elements[key].disabled=!checked(root,'guides');
      for (const key of ['displayVertical','horizontalEvery']) root.elements[key].disabled=!checked(root,'showGrid');
      root.elements.verticalEvery.disabled=!checked(root,'showGrid')||!checked(root,'displayVertical');
    };
    root.oninput=refresh;
    $('[data-drawing-grid-default]',root).onclick=()=>{
      /// 默认值确认后由调用方写入本机配置。
      if (!root.reportValidity()) return;
      root.elements.setDefault.value='true';
      root.requestSubmit(root.querySelector('button[type=submit]'));
    };
    refresh();
  },'word-drawing-grid-dialog','<button type="button" data-drawing-grid-default>设为默认值(E)</button>');
  if (!result) return null;
  /// 已禁用的子控件保留此前有效的设定。
  const flags=Object.fromEntries(Object.keys(checks).map(key=>[key,
    Object.hasOwn(result,key)||(['pageGuides','marginGuides','paragraphGuides'].includes(key)&&!result.guides||
      key==='displayVertical'&&!result.showGrid)&&current[key]]));
  const measurements=Object.fromEntries(['horizontal','vertical','originX','originY','horizontalEvery','verticalEvery'].map(key=>[key,Number(result[key]??current[key])]));
  return {settings:{...flags,...measurements},visible:Boolean(result.showGrid),setDefault:Boolean(result.setDefault)};
}

export async function showLineNumbersDialog(layout) {
  const current=lineNumberSettings(layout);
  const body=checkbox('添加行号(L)','lineNumbers',layout.lineNumbers)+
    group('行号',`<div class="office-two-columns office-line-options"><div>
      ${numberField('起始编号(S)','start',current.start,1,32767,1)}
      ${numberField('行号间隔(C)','countBy',current.countBy,1,32767,1)}</div><div>
      ${checkbox('自动距离(A)','autoDistance',current.distance==null)}
      ${numberField('距正文(D)（磅）','distance',current.distance??0,0,1584)}</div></div>`)+
    group('编号方式',lineRestartModes.map(([key,label])=>
      `<label class="office-grid-choice"><input type="radio" name="restart" value="${key}" ${current.restart===key?'checked':''}>${label}</label>`).join(''));
  const answer=await pageOptionsDialog('行号',body,root=>{
    const refresh=()=>{
      const disabled=!checked(root,'lineNumbers');
      for (const control of root.querySelectorAll('.office-fieldset input')) control.disabled=disabled;
      root.elements.distance.disabled=disabled||checked(root,'autoDistance');
    };
    root.oninput=refresh;
    refresh();
  });
  if (!answer) return null;
  const lineNumbers=Boolean(answer.lineNumbers);
  return {lineNumbers,lineNumbering:lineNumbers?lineNumberSettings({lineNumbering:{
    start:answer.start,countBy:answer.countBy,distance:answer.autoDistance?null:Number(answer.distance),restart:answer.restart,
  }}):current};
}

const borderSideLabels={top:'上',right:'右',bottom:'下',left:'左'};
const pageBorderPresets=[['none','无'],['frame','方框'],['shadow','阴影'],['custom','自定义']];
const pageBorderDisplays=[['allPages','所有页面'],['firstPage','仅首页'],['notFirstPage','除首页外所有页面']];

export async function showPageBorderDialog(layout,{ withScope = true } = {}) {
  const current=pageBorderSettings(layout);
  let sides={...current.sides};
  const first=Object.values(sides)[0]||{style:'single',width:0.5,color:null,spacing:24};
  const edgeChoices=pageBorderStyles.some(([key])=>key===first.style)?pageBorderStyles:[...pageBorderStyles,[first.style,first.style]];
  const allEqual=pageSides.every(side=>JSON.stringify(sides[side])===JSON.stringify(first));
  const preset=Object.keys(sides).length?(allEqual?first.shadow?'shadow':'frame':'custom'):'none';
  const preview=group('预览',`<div class="office-border-preview"><div class="office-border-sample"><span></span></div>
    <div class="office-border-sides">${pageSides.map(side=>checkbox(borderSideLabels[side],side,Boolean(sides[side]))).join('')}</div></div>`);
  const common=group('线条',field('样式(Y)','lineStyle',first.style,{options:edgeChoices})+
    field('颜色(C)','lineColor',first.color||'#000000',{type:'color'})+checkbox('自动颜色(A)','automaticColor',!first.color)+
    numberField('宽度(W)（磅）','lineWidth',first.width,0.25,24));
  const position=group('位置',field('度量基准(M)','offset',current.offset,{options:[['page','页面边缘'],['text','正文'] ]})+
    `<div class="office-two-columns">${pageSides.map(side=>numberField(`${borderSideLabels[side]}（磅）`,'spacing_'+side,sides[side]?.spacing??first.spacing,0,31)).join('')}</div>`+
    checkbox('始终在前显示(F)','front',current.zOrder!=='back'));
  const body=tabPanels([['borderPage','页面边框',`<div class="office-border-layout">${group('设置',field('设置(S)','preset',preset,{options:pageBorderPresets}))}${common}${preview}</div>`+
    position+`<div class="office-two-columns">${field('显示范围','display',current.display,{options:pageBorderDisplays})}
    ${withScope?field('应用于(Y)','applyTo','document',{options:pageScopeOptions.slice(0,2)}):''}</div>`]]);
  const answer=await pageOptionsDialog('边框和底纹',body,root=>{
    const sample=$('.office-border-sample',root);
    const defaults=()=>({
      style:valueOf(root,'lineStyle'),width:Number(valueOf(root,'lineWidth'))||0.5,
      color:checked(root,'automaticColor')?null:valueOf(root,'lineColor'),
    });
    const createSide=side=>({...defaults(),spacing:Number(valueOf(root,'spacing_'+side))||0,
      ...(valueOf(root,'preset')==='shadow'?{shadow:true}:{})});
    const refresh=()=>{
      root.elements.lineColor.disabled=checked(root,'automaticColor');
      for (const side of pageSides) {
        root.elements.namedItem(side).checked=Boolean(sides[side]);
        sample.style.setProperty('border-'+side,sides[side]?borderCss(sides[side]):'0 solid transparent');
      }
      sample.classList.toggle('shadow',Object.values(sides).some(edge=>edge.shadow));
      sample.classList.toggle('from-text',valueOf(root,'offset')==='text');
    };
    root.oninput=event=>{
      const name=event.target.name;
      const mode=valueOf(root,'preset');
      if (name==='preset'&&mode==='none') sides={};
      else if (name==='preset'&&['frame','shadow'].includes(mode)) sides=Object.fromEntries(pageSides.map(side=>[side,createSide(side)]));
      else if (pageSides.includes(name)) {
        root.elements.preset.value='custom';
        if (checked(root,name)) sides[name]=createSide(name);
        else delete sides[name];
      } else if (name.startsWith('spacing_')&&sides[name.slice(8)]) {
        const side=name.slice(8);
        sides[side]={...sides[side],spacing:Number(valueOf(root,name))||0};
      } else if (['lineStyle','lineWidth','lineColor','automaticColor'].includes(name)&&['frame','shadow'].includes(mode)) {
        for (const side of Object.keys(sides)) sides[side]={...sides[side],...defaults()};
      }
      refresh();
    };
    refresh();
  },'office-page-border-dialog');
  if (!answer) return null;
  return {border:Boolean(Object.keys(sides).length),pageBorder:pageBorderSettings({pageBorder:{
    sides,offset:answer.offset,display:answer.display,zOrder:answer.front?'front':'back',
  }}),...(withScope?{applyTo:answer.applyTo}:{})};
}

/**
 * @brief 显示主文档文字方向、示例及应用范围。
 * @param {object} layout 当前节的版式。
 * @param {boolean} multipleSections 文档是否已有多个节。
 * @returns {Promise<object|null>} 选择的方向和应用范围。
 */
export function showSectionTextDirectionDialog(layout,multipleSections) {
  /// 主文档启用水平、垂直和东亚字符旋转，文字对象的旋转按钮保持禁用。
  const choices=[
    ['lrTb','水平'],['btLr','将所有文字旋转 270°',true],['tbRl','垂直'],
    ['tbRlV','将所有文字旋转 90°',true],['lrTbV','将中文字符旋转 270°'],
  ];
  const options=choices.map(([key,label,disabled])=>`<label class="office-direction-option" data-direction="${key}" title="${h(label)}">
    <input type="radio" name="textDirection" value="${key}" aria-label="${h(label)}"
      ${layout.textDirection===key?'checked':''} ${disabled?'disabled':''}><span aria-hidden="true"><span class="word-direction-cjk">文</span><span class="word-direction-cjk">字</span> Abc</span></label>`).join('');
  const scope=multipleSections?'section':'document';
  /// 每个汉字单独旋转，西文与换行保持同一份示例数据。
  const glyphs=[...'示例文字'].map(glyph=>`<span class="word-direction-cjk">${glyph}</span>`).join('');
  const preview=`<div class="office-direction-sample" data-section-direction-preview><div>
    ${glyphs} Sample<br>${glyphs} Sample<br>${glyphs}</div></div>`;
  const body=`<div class="office-direction-columns">${group('方向(O)',`<div class="office-direction-options">${options}</div>`)}
    ${group('预览',preview)}</div>`+
    field('应用于(Y)','applyTo',scope,{options:pageScopeOptions.filter(([value])=>value!=='section'||multipleSections)});
  return dialog('文字方向 - 主文档',body,{
    className:'office-native-dialog office-direction-dialog',
    setup(root) {
      /// 实时换算预览布局，最终选项在确认后由页面设置命令应用。
      const refresh=()=>$('[data-section-direction-preview]',root).dataset.direction=valueOf(root,'textDirection')||layout.textDirection;
      root.oninput=refresh;
      refresh();
    },
  });
}

/**
 * @brief 显示 Word 文档级的断字设置。
 * @param {object} layout 文档断字设置。
 * @returns {Promise<object|null>} 断字设置或手动断字入口。
 */
export function showHyphenationDialog(layout) {
  /// 原生兼容模式中的断字区保持只读，连续次数使用零表示没有限制。
  const body=checkbox('自动断字(A)','hyphens',layout.hyphens)+
    checkbox('单词的字母全部大写时断字(C)','hyphenateCaps',layout.hyphenateCaps)+
    field('断字区(Z):','hyphenationZone','',{type:'number',disabled:true})+
    field('连续断字次数限为(L):','hyphenLimit',layout.hyphenLimit||'',{type:'number',min:0,max:32767})+
    '<input name="manual" type="hidden">';
  return dialog('断字',body,{
    className:'office-native-dialog office-hyphenation-dialog',
    leftActions:'<button type="button" data-hyphenate-manually>手动(M)...</button>',
    setup(root) {
      /// 从同一个设置面板进入手动选点流程，保留已选择的文档设置。
      root.elements.hyphenLimit.placeholder='没有限制';
      $('[data-hyphenate-manually]',root).onclick=()=>{
        root.elements.manual.value='1';
        root.requestSubmit();
      };
    },
  });
}

/**
 * @brief 编辑当前主题的所有文字、背景、强调及超链接颜色。
 * @param {object} layout 文档当前主题方案。
 * @param {string} name 新方案的建议名称。
 * @returns {Promise<object|null>} 保存的方案名称和完整颜色表。
 */
export async function showWordThemeColors(layout,name) {
  /// 对话框遵循原生主题槽位顺序，两个示例同时预览深色和浅色背景。
  const palette=wordDesignPalette(layout);
  const labels=['文字/背景 - 深色 1(I)','文字/背景 - 浅色 1(B)','文字/背景 - 深色 2(D)','文字/背景 - 浅色 2(L)',
    '着色 1(1)','着色 2(2)','着色 3(3)','着色 4(4)','着色 5(5)','着色 6(6)','超链接(H)','已访问的超链接(E)'];
  const rows=labels.map((label,index)=>field(label,'color'+index,palette[index],{type:'color'})).join('');
  const sample=`<div class="word-color-preview" aria-label="主题颜色示例">${['dark','light'].map(tone=>
    `<div class="word-color-preview-card" data-tone="${tone}"><strong>文本</strong><span class="word-color-preview-shapes"></span>
      <span class="word-color-bars">${[9,20,31,25,16,9].map((height,index)=>`<i style="height:${height}px;background:var(--word-color-${index+4})"></i>`).join('')}</span>
      <u>超链接</u><u>已访问</u></div>`).join('')}</div>`;
  const answer=await dialog('新建主题颜色',
    `<div class="word-theme-color-columns">${group('主题颜色',rows)}${group('示例',sample)}</div>${field('名称(N):','name',name,{required:true})}`,{
      className:'office-native-dialog word-theme-colors-dialog',accept:'保存(S)',
      leftActions:'<button type="button" data-reset-theme-colors>重置(R)</button>',
      setup(root) {
        /// 每次选择颜色时更新示例，并在有变更时开放重置按钮。
        const reset=$('[data-reset-theme-colors]',root);
        const example=$('.word-color-preview',root);
        const refresh=()=>{
          const current=palette.map((_,index)=>valueOf(root,'color'+index));
          current.forEach((value,index)=>example.style.setProperty('--word-color-'+index,value));
          reset.disabled=current.every((color,index)=>color.toLowerCase()===palette[index].toLowerCase());
        };
        reset.onclick=()=>{
          palette.forEach((color,index)=>{root.elements.namedItem('color'+index).value=color;});
          refresh();
        };
        root.oninput=refresh;
        root.elements.name.select();
        refresh();
      },
    });
  /// 读取确认时的完整颜色方案，取消操作不写入本机设置。
  return answer?{name:answer.name,colors:palette.map((_,index)=>answer['color'+index])}:null;
}

/**
 * @brief 编辑主题标题及正文的西文和中文字体。
 * @param {object} layout 当前文档主题。
 * @param {string} name 新方案的建议名称。
 * @param {string[]} installed 本机发现的字体。
 * @returns {Promise<object|null>} 保存的字体映射。
 */
export async function showWordThemeFonts(layout,name,installed) {
  /// 分组展示字体映射和与之对应的动态示例。
  const [[majorLatin,majorChinese],[minorLatin,minorChinese]]=wordDesignFonts(layout);
  const families=[...new Set([...installed,...fonts,majorLatin,majorChinese,minorLatin,minorChinese].filter(Boolean).map(fontName))];
  const list=`<datalist id="word-theme-font-families">${families.map(value=>`<option value="${h(value)}"></option>`).join('')}</datalist>`;
  const fields=(key,title,body,text)=>`<div class="word-theme-font-section"><div>
    ${field(`标题字体(${text})`,'major'+key,title,{required:true,list:'word-theme-font-families'})}
    ${field(`正文字体(${text})`,'minor'+key,body,{required:true,list:'word-theme-font-families'})}</div>
    <div><span>示例</span><div class="word-theme-font-preview" data-font-sample="${key}">
      <strong>${key==='Latin'?'Heading':'标题'}</strong><small>${key==='Latin'?'Body text, body text, body text.':'正文文本正文文本。正文文本。'}</small></div></div></div>`;
  const answer=await dialog('新建主题字体',group('西文',fields('Latin',majorLatin,minorLatin,'西文'))+
    group('中文',fields('Chinese',majorChinese,minorChinese,'中文'))+field('名称(N):','name',name,{required:true})+list,{
    className:'office-native-dialog word-theme-fonts-dialog',accept:'保存(S)',
    setup(root) {
      /// 通过逐项设置 DOM 字体属性更新显示，字体名称保持原样供保存。
      const refresh=()=>{
        for (const key of ['Latin','Chinese']) {
          const preview=`[data-font-sample="${key}"]`;
          $(preview+' strong',root).style.fontFamily=JSON.stringify(valueOf(root,'major'+key));
          $(preview+' small',root).style.fontFamily=JSON.stringify(valueOf(root,'minor'+key));
        }
      };
      root.oninput=refresh;
      root.elements.name.select();
      refresh();
    },
  });
  return answer?{name:answer.name,fonts:[[answer.majorLatin,answer.majorChinese],[answer.minorLatin,answer.minorChinese]]}:null;
}

export async function showPageSetupDialog(layout, { scopes = ['document', 'section', 'fromHere'], selectedScope = scopes[0], selectedTab = 'margins',
  drawingGrid,showDrawingGrid=false,documentLayout=layout,fontDefaults=layout.defaultTextFormat,fontFamilies=[] } = {}) {
  const initialMargins = layout.margins || marginPresets.normal;
  /// 文档网格以当前正文的默认字号为字符间距基准。
  let characterSize=wordFontSettings(fontDefaults).size;
  const distance = (label, name, initial, max = 50) => numberField(label, name, initial / 10, 0, max);
  const orientation = layout.orientation || 'portrait';
  const margins = group('页边距', `<div class="office-two-columns">
    <div>${distance('上(T)', 'top', initialMargins.top)}${distance('左(L)', 'left', initialMargins.left)}${distance('装订线(G)', 'gutter', layout.gutter ?? 0)}</div>
    <div>${distance('下(B)', 'bottom', initialMargins.bottom)}${distance('右(R)', 'right', initialMargins.right)}${field('装订线位置(U)', 'gutterPosition', layout.gutterPosition || 'left', { options: [['left', '靠左'], ['top', '靠上']] })}</div></div>`, 'office-page-margins') +
    group('纸张方向', `<div class="office-orientations">${orientationChoice('portrait', '纵向(P)', orientation)}${orientationChoice('landscape', '横向(S)', orientation)}</div>`)+
    group('页码范围',field('多页(M)','multiplePages',layout.multiplePages||'normal',{options:multiplePageModes})+
      field('每册中的页数','bookFoldPages',layout.bookFoldPages||0,{options:[['0','全部'],...[...new Set([4,8,12,16,20,24,28,32,40,48,56,64,layout.bookFoldPages].filter(Boolean))].sort((a,b)=>a-b).map(value=>[value,String(value)])]}));
  /// 宽度和高度以厘米直接编辑，输入新尺寸会切换到自定义纸型。
  let customPaper=layout.customPaper || paperSizes[layout.size] || paperSizes.A4;
  const paperOptions=Object.keys(paperSizes).concat('custom').map(key=>[key,paperNames[key] || key]);
  const paper = group('纸张大小', field('纸张大小(R)', 'size', layout.size || 'A4', { options:paperOptions }) +
    numberField('宽度(W)（厘米）','paperWidth','',2.54,55.88)+numberField('高度(H)（厘米）','paperHeight','',2.54,55.88));
  const pageLayout = group('节', field('节的起始位置(T)', 'sectionType', layout.sectionType || 'nextPage', { options: pageSectionTypes })) +
    group('页眉和页脚', `<div class="office-two-columns office-page-header-settings">
      <div>${checkbox('奇偶页不同(O)', 'evenAndOdd', layout.evenAndOdd)}${checkbox('首页不同(I)', 'differentFirstPage', layout.differentFirstPage)}</div>
      <div><span>距边界</span>${distance('页眉(H)', 'headerDistance', layout.headerDistance ?? 12.7)}${distance('页脚(F)', 'footerDistance', layout.footerDistance ?? 12.7)}</div></div>`) +
    group('页面', field('垂直对齐方式(V)', 'verticalAlign', layout.verticalAlign || 'top', { options: pageVerticalAlignment }));
  const gridType = layout.documentGrid === 'none' ? 'default' : layout.documentGrid || 'default';
  /// 文档网格共享文字方向与分栏数；特殊东亚方向在修改其他参数时保留。
  const verticalText=layout.textDirection==='tbRl';
  const gridDirection=`<div class="office-grid-direction"><span>方向:</span><div>
    <label class="office-grid-choice"><input type="radio" name="gridTextDirection" value="lrTb" ${verticalText?'':'checked'}>水平(Z)</label>
    <label class="office-grid-choice"><input type="radio" name="gridTextDirection" value="tbRl" ${verticalText?'checked':''}>垂直(V)</label>
    </div></div>`;
  const grid=group('文字排列',gridDirection+numberField('栏数(C)','columns',layout.columns||1,1,3,1))+
    group('网格', `<div class="office-two-columns">${pageGridTypes.map(([key, label]) => `<label class="office-grid-choice"><input type="radio" name="documentGrid" value="${key}" ${key === gridType ? 'checked' : ''}>${h(label)}</label>`).join('')}</div>`) +
    group('字符数',`<div class="office-two-columns">${numberField('每行(E)','gridCharacters','',1,999,1)}
      ${numberField('间距(I)（磅）','gridCharacterPitch',roundPoints(Math.max(.5,characterSize+(layout.gridCharacterSpace||0))),.5,characterSize+100)}</div>
      <div class="office-grid-default-spacing">${checkbox('使用默认间距(A)','gridDefaultSpacing',layout.gridDefaultSpacing===true)}</div>`) +
    group('行',`<div class="office-two-columns">${numberField('每页(R)','gridLines','',1,999,1)}
      ${numberField('间距(T)（磅）','gridLinePitch',roundPoints((layout.gridLinePitch??5.5)*72/25.4),roundPoints(2*72/25.4),roundPoints(25*72/25.4))}</div>`);
  const initial = tabPanels([['margins', '页边距', margins], ['paper', '纸张', paper], ['pageLayout', '布局', pageLayout], ['documentGrid', '文档网格', grid]],selectedTab);
  const scopeOptions = pageScopeOptions.filter(([key]) => scopes.includes(key));
  const preview = group('预览', '<div class="office-paper-preview"><div data-paper-sample><span></span></div><div data-paper-sample hidden><span></span></div></div>') +
    `<div class="office-page-scope">${field('应用于(Y)', 'applyTo', selectedScope, { options: scopeOptions.length ? scopeOptions : [pageScopeOptions[0]] })}
    <div data-page-suboptions="pageLayout" ${selectedTab==='pageLayout'?'':'hidden'}><button type="button" data-line-numbers>行号(N)…</button><button type="button" data-section-border>边框(B)…</button></div>
    <div data-page-suboptions="documentGrid" ${selectedTab==='documentGrid'?'':'hidden'}><button type="button" data-page-drawing-grid>绘图网格(W)…</button>
      <button type="button" data-page-grid-font>字体设置(F)…</button></div></div>
    <input type="hidden" name="setDefault" value="">`;
  let childValues={};
  let changedGridLines=false;
  let changedGridCharacters=false;
  let changedTextDirection=false;
  const values = await dialog('页面设置', initial + preview, {
    className: 'office-native-dialog office-page-dialog',
    leftActions: '<button type="button" data-page-default>设为默认值(D)</button>',
    setup(root) {
      /// 各页签显示自己的子窗口入口，共享纸张和应用范围。
      bindTabs(root,key=>{
        for (const options of root.querySelectorAll('[data-page-suboptions]')) options.hidden=key!==options.dataset.pageSuboptions;
      });
      const samples=[...root.querySelectorAll('[data-paper-sample]')];
      let bindingPosition=layout.gutterPosition||'left';
      const refresh = (event) => {
        const changed=event?.target.name;
        if (['gridLines','gridLinePitch'].includes(changed)) changedGridLines=true;
        if (['gridCharacters','gridCharacterPitch'].includes(changed)) changedGridCharacters=true;
        if (changed==='gridDefaultSpacing') changedGridCharacters=true;
        /// 用户在文档网格切换文字排列时，同步本机 Word 使用的纸张方向。
        if (changed==='gridTextDirection') {
          changedTextDirection=true;
          root.elements.orientation.value=valueOf(root,'gridTextDirection')==='tbRl'?'landscape':'portrait';
        }
        if (changed==='gutterPosition') bindingPosition=valueOf(root,'gutterPosition');
        /// 在横向显示下交换宽高，模型始终保存纵向宽高。
        const editedPaper=['paperWidth','paperHeight'].includes(changed);
        if (editedPaper) {
          root.elements.size.value='custom';
          if (!root.elements.paperWidth.validity.valid || !root.elements.paperHeight.validity.valid ||
              !root.elements.paperWidth.value || !root.elements.paperHeight.value) return;
          const typed=[Number(valueOf(root,'paperWidth'))*10,Number(valueOf(root,'paperHeight'))*10];
          customPaper=valueOf(root,'orientation')==='landscape'?typed.reverse():typed;
        }
        const selected={
          size:valueOf(root,'size'),orientation:valueOf(root,'orientation'),multiplePages:valueOf(root,'multiplePages'),
          customPaper,
          margins:Object.fromEntries(pageSides.map(side=>[side,10*Number(valueOf(root,side))])),
          gutter:10*Number(valueOf(root,'gutter')),gutterPosition:valueOf(root,'gutterPosition'),
          documentGrid:valueOf(root,'documentGrid'),
          textDirection:changedTextDirection?valueOf(root,'gridTextDirection'):layout.textDirection,
        };
        selected.gutterPosition=facingPages(selected)?'left':bindingPosition;
        root.elements.gutterPosition.value=selected.gutterPosition;
        root.elements.gutterPosition.disabled=facingPages(selected);
        root.elements.bookFoldPages.closest('.dialog-field').hidden=!isBookFold(selected);
        root.elements.left.previousElementSibling.textContent=facingPages(selected)?'内侧(I)':'左(L)';
        root.elements.right.previousElementSibling.textContent=facingPages(selected)?'外侧(O)':'右(R)';
        const [paperWidth,paperHeight]=sheetDimensions(selected);
        if (!editedPaper) {
          root.elements.paperWidth.value=String(Number((paperWidth/10).toFixed(2)));
          root.elements.paperHeight.value=String(Number((paperHeight/10).toFixed(2)));
        }
        const [width,height]=dimensions(selected);
        const odd=effectiveMargins(selected);
        const bodyHeight=Math.max(1,(height-odd.top-odd.bottom)*72/25.4);
        const columns=Number(valueOf(root,'columns'))||1;
        const bodyWidth=Math.max(1,((width-odd.left-odd.right)*72/25.4-(columns-1)*22.5)/columns);
        const gridHasLines=lineGrid(selected);
        const gridHasChars=characterGrid(selected);
        root.elements.gridLinePitch.disabled=root.elements.gridLines.disabled=!gridHasLines;
        /// 原生默认间距锁定磅值输入，每行字数仍可由键盘或步进按钮修改。
        const defaultSpacing=checked(root,'gridDefaultSpacing');
        root.elements.gridDefaultSpacing.disabled=root.elements.gridCharacters.disabled=!gridHasChars;
        root.elements.gridCharacterPitch.disabled=!gridHasChars||defaultSpacing;
        syncPitch(root,'gridLines','gridLinePitch',bodyHeight,event);
        if (defaultSpacing) root.elements.gridCharacterPitch.value=String(characterSize);
        if (!(defaultSpacing&&changed==='gridCharacters')) syncPitch(root,'gridCharacters','gridCharacterPitch',bodyWidth,event);
        const twoSamples=selected.multiplePages!=='normal';
        samples[1].hidden=!twoSamples;
        const stack=splitSheets(selected)&&selected.orientation!=='landscape';
        $('.office-paper-preview',root).classList.toggle('stack-pages',stack);
        const scale=Math.min((stack?60:128)/height,(twoSamples?110:143)/width);
        const pitch=(Number(valueOf(root,'gridLinePitch'))||15.6)*25.4/72;
        for (const [index,sample] of samples.entries()) {
          const margin=effectiveMargins(selected,index+1);
          sample.style.width=`${Math.round(width*scale)}px`;
          sample.style.height=`${Math.round(height*scale)}px`;
          for (const side of pageSides) sample.style.setProperty(`padding-${side}`,`${Math.min(38,margin[side]*scale)}px`);
          sample.style.setProperty('--office-grid-pitch',`${gridHasLines?Math.max(2,pitch*scale):4}px`);
          sample.dataset.verticalAlign=valueOf(root,'verticalAlign');
          sample.dataset.textDirection=selected.textDirection;
        }
      };
      $('[data-line-numbers]',root).onclick=async()=>{
        const changes=await showLineNumbersDialog({...layout,...childValues});
        if (changes) childValues={...childValues,...changes};
      };
      $('[data-section-border]',root).onclick=async()=>{
        const changes=await showPageBorderDialog({...layout,...childValues},{withScope:false});
        if (changes) childValues={...childValues,...changes};
      };
      $('[data-page-drawing-grid]',root).onclick=async()=>{
        /// 子窗口确认后暂存配置，由页面设置统一提交。
        const previous=childValues.drawingGridChoice;
        const result=await showDrawingGridDialog(previous?.settings||drawingGrid,previous?.visible??showDrawingGrid,layout);
        if (result) childValues.drawingGridChoice=result;
      };
      $('[data-page-grid-font]',root).onclick=async()=>{
        /// 字体子窗口使用同一份草稿，返回时保留已有的字距偏移。
        const value=await showWordGridFontDialog(childValues.defaultTextFormat||fontDefaults,fontFamilies,wordDesignFonts(documentLayout)[1]);
        if (!value) return;
        const offset=Number(valueOf(root,'gridCharacterPitch'))-characterSize;
        childValues.defaultTextFormat=defaultTextFormatSettings({...documentLayout.defaultTextFormat,...value});
        characterSize=value.size;
        root.elements.gridCharacterPitch.max=String(characterSize+100);
        root.elements.gridCharacterPitch.value=String(roundPoints(Math.max(.5,characterSize+offset)));
        changedGridCharacters=true;
        refresh();
      };
      $('[data-page-default]', root).onclick = () => {
        root.elements.setDefault.value = 'true';
        root.requestSubmit($('.dialog-actions [type="submit"]', root));
        if (modal.open) root.elements.setDefault.value = '';
      };
      root.oninput = refresh;
      refresh();
    },
  });
  if (!values) return null;
  const sides = Object.fromEntries(pageSides.map(key => [key, Number(values[key])]));
  return {
    size: values.size, customPaper:values.size==='custom'?customPaper:null, orientation: values.orientation, ...sides,
    applyTo: values.applyTo, setDefault: Boolean(values.setDefault),
    gutter: Number(values.gutter) * 10, gutterPosition: values.gutterPosition || 'left',
    multiplePages:values.multiplePages, bookFoldPages:Number(values.bookFoldPages)||0, columns:Number(values.columns)||1,
    sectionType: values.sectionType,
    differentFirstPage: Boolean(values.differentFirstPage), evenAndOdd: Boolean(values.evenAndOdd),
    headerDistance: Number(values.headerDistance) * 10, footerDistance: Number(values.footerDistance) * 10,
    verticalAlign: values.verticalAlign, documentGrid: values.documentGrid,
    ...(changedTextDirection?{textDirection:values.gridTextDirection}:{}),
    gridLinePitch: changedGridLines&&values.gridLinePitch ? Number(values.gridLinePitch)*25.4/72 : (layout.gridLinePitch??5.5),
    gridCharacterSpace:values.gridDefaultSpacing?0:changedGridCharacters&&values.gridCharacterPitch
      ?roundPoints(Number(values.gridCharacterPitch)-characterSize):(layout.gridCharacterSpace||0),
    gridDefaultSpacing:Boolean(values.gridDefaultSpacing??layout.gridDefaultSpacing),
    ...childValues,
  };
}

const roundPoints = value => Math.round(value*100)/100;

function syncPitch(root,countName,pitchName,available,event) {
  const count=root.elements.namedItem(countName);
  const pitch=root.elements.namedItem(pitchName);
  if (event?.target===count && Number(count.value)>0) {
    const points=Math.min(Number(pitch.max),Math.max(Number(pitch.min),available/Number(count.value)));
    pitch.value=String(roundPoints(points));
  } else {
    const points=Number(pitch.value)||Number(pitch.min);
    count.value=String(Math.max(1,Math.min(999,Math.floor(available/points+0.001))));
  }
}

const findTabs = [['find','查找(D)'], ['replace','替换(P)'], ['goto','定位(G)']];
const searchHistory = [];
const gotoTargets = [
  ['page','页','输入页号(E)'], ['section','节','输入节号(E)'], ['line','行','输入行号(E)'],
  ['bookmark','书签','请输入书签名称(E)'], ['comment','批注','请输入审阅者姓名(E)'],
  ['footnote','脚注','输入脚注编号(E)'], ['endnote','尾注','输入尾注编号(E)'],
  ['field','域','输入域编号(E)'], ['table','表','输入表格编号(E)'], ['picture','图形','输入图形编号(E)'],
  ['heading','标题','输入标题编号(E)'],
];
const fontFormatFlags = [['bold','加粗'], ['italic','倾斜'], ['underline','下划线'], ['strike','删除线']];
const matchFlags = [
  ['matchCase','区分大小写(H)'], ['wholeWord','全字匹配(Y)'], ['wildcards','使用通配符(U)'],
  ['soundsLike','同音字（英文）(L)'], ['allWordForms','查找单词的所有形式（英文）(F)'],
  ['prefix','区分前缀(X)'], ['suffix','区分后缀(T)'], ['matchWidth','区分全/半角(M)'],
  ['ignorePunctuation','忽略标点符号(S)'], ['ignoreSpace','忽略空格(W)'],
];
const specialCharacters = [
  ['^p','段落标记'], ['^t','制表符'], ['^l','手动换行符'], ['^m','手动分页符'],
  ['^n','分栏符'], ['^s','不间断空格'], ['^~','不间断连字符'], ['^-','可选连字符'],
  ['^+','长划线'], ['^=','短划线'], ['^^','脱字号'], ['^r','注册商标'],
];
const wildcardCharacters = [
  ['?','任意字符 ?'], ['[-]','范围内的字符 [-]'], ['<','单词开头 <'], ['>','单词结尾 >'],
  ['()','表达式 ()'], ['[!]','非 [!]'], ['{,}','出现次数范围 {,}'], ['@','前 1 个或多个 @'],
  ['*','零个或多个字符 *'],
];
const literalFindCharacters = [['^?','任意字符'], ['^#','任意数字'], ['^$','任意字母'], ['^w','空白区域']];

function describeFindFormat(format) {
  if (!format || !Object.keys(format).length) return '';
  const labels=fontFormatFlags.filter(([key])=>Object.hasOwn(format,key)).map(([key,label])=>format[key]?label:'非'+label);
  if (format.fontFamily) labels.unshift(format.fontFamily);
  if (Object.hasOwn(format,'color')) labels.push(format.color || '自动颜色');
  if (format.textAlign) labels.push(textAlignments.find(([key])=>key===format.textAlign)?.[1] || format.textAlign);
  return '格式:　'+labels.join('、');
}

function criteriaDialog(kind,replace,format) {
  const layer=document.createElement('dialog');
  layer.className='word-dialog office-native-dialog office-format-criteria';
  layer.setAttribute('aria-labelledby','format-criteria-title');
  const title=(replace?'替换':'查找')+(kind==='font'?'字体':'段落');
  const styles=[['','不限'],['on','设置'],['off','取消']];
  const controls=kind==='font' ?
    group('字体',field('字体','fontFamily',format.fontFamily||'',{list:'format-family-list'})+
      '<datalist id="format-family-list">'+fonts.map(label=>option(label,fontName(label))).join('')+'</datalist>')+
    group('效果','<div class="office-two-columns">'+fontFormatFlags.map(([key,label])=>
      field(label,key,Object.hasOwn(format,key)?format[key]?'on':'off':'',{options:styles})).join('')+'</div>')+
    group('颜色',field('字体颜色','colorMode',Object.hasOwn(format,'color')?format.color?'custom':'auto':'',
      {options:[['','不限'],['auto','自动'],['custom','指定颜色']]})+
      field('颜色','color',pickerColor(format.color)||'#000000',{type:'color'})) :
    group('常规',field('对齐方式','textAlign',format.textAlign||'',{options:[['','不限'],...textAlignments.filter(([key])=>key!=='justify-all')]}));
  layer.innerHTML='<form method="dialog"><div class="dialog-title"><span id="format-criteria-title">'+title+
    '</span><button type="button" class="close-button" data-criteria-cancel aria-label="关闭">×</button></div><div class="dialog-body">'+controls+
    '</div><div class="dialog-actions"><button type="submit" value="ok" class="primary-button">确定</button><button type="button" data-criteria-cancel>取消</button></div></form>';
  document.body.append(layer);
  const local=layer.querySelector('form');
  const refresh=()=>{
    if (local.elements.color) local.elements.color.disabled=valueOf(local,'colorMode')!=='custom';
  };
  local.oninput=refresh;
  refresh();
  for (const button of local.querySelectorAll('[data-criteria-cancel]')) button.onclick=()=>layer.close('cancel');
  return new Promise(resolve=>{
    layer.addEventListener('close',()=>{
      let result=null;
      if (layer.returnValue==='ok') {
        result={...format};
        const keys=kind==='font'?['fontFamily','color',...fontFormatFlags.map(([key])=>key)]:['textAlign'];
        for (const key of keys) delete result[key];
        if (kind==='font') {
          const family=valueOf(local,'fontFamily').trim();
          if (family) result.fontFamily=fontName(family);
          for (const [key] of fontFormatFlags) {
            const value=valueOf(local,key);
            if (value) result[key]=value==='on';
          }
          const mode=valueOf(local,'colorMode');
          if (mode) result.color=mode==='auto'?null:valueOf(local,'color');
        } else if (valueOf(local,'textAlign')) result.textAlign=valueOf(local,'textAlign');
      }
      layer.remove();
      resolve(result);
    },{once:true});
    layer.showModal();
  });
}

const commandButton=(action,label,submit=false)=>'<button type="'+(submit?'submit':'button')+
  '" data-find-action="'+action+'">'+label+'</button>';

function gotoMarkup() {
  return '<div class="office-goto-targets">'+
    field('定位目标(O)','target','page',{options:gotoTargets.map(([key,label])=>[key,label]),rows:7})+
    '<div class="office-goto-value"><label class="dialog-field"><span data-goto-label></span>'+
    '<input type="text" name="page" list="goto-names" autocomplete="off"></label><datalist id="goto-names"></datalist>'+
    '<p data-goto-tip>输入 + 和 – 可将相关内容移至当前位置前后。例如 +4 将向前移四项。</p></div></div>';
}

function advancedFindMarkup(current) {
  const renderFlag=([name,label])=>checkbox(label,name,name==='matchWidth'?current.matchWidth!==false:current[name]);
  const flags='<div class="office-two-columns"><div>'+matchFlags.slice(0,5).map(renderFlag).join('')+
    '</div><div>'+matchFlags.slice(5).map(renderFlag).join('')+'</div></div>';
  const actionMenu='<div class="office-search-format"><select name="formatMenu" aria-label="格式"><option value="">格式(O)</option>'+
    option('字体(F)…','font')+option('段落(P)…','paragraph')+'</select>'+
    '<select name="specialMenu" aria-label="特殊格式"></select>'+commandButton('clearFormat','不限格式(T)')+'</div>';
  return '<div data-find-more hidden>'+
    group('搜索选项',field('搜索','direction',current.direction||'all',{options:[['all','全部'],['up','向上'],['down','向下']]})+flags)+actionMenu+'</div>';
}

function findMarkup(mode,current) {
  const tabs='<div class="office-tabs" role="tablist">'+findTabs.map(([key,label])=>
    '<button type="button" role="tab" data-office-tab="'+key+'" aria-selected="'+(key===mode)+'">'+label+'</button>').join('')+'</div>';
  const fields='<div data-find-text>'+field('查找内容(N)','query',current.query||'',{list:'office-find-history'})+
    '<datalist id="office-find-history">'+searchHistory.map(value=>option(value)).join('')+'</datalist>'+
    '<p class="find-summary" data-find-options></p><p class="find-format-description" data-find-format="query"></p>'+
    '<div data-replace-field>'+field('替换为(I)','replacement',current.replacement||'')+
    '<p class="find-format-description" data-find-format="replacement"></p></div></div>';
  const buttons='<div class="office-find-actions">'+commandButton('more','更多(M) &gt;&gt;')+
    '<div class="find-command-buttons">'+commandButton('replace','替换(R)')+commandButton('replaceAll','全部替换(A)')+
    commandButton('next','查找下一处(F)',true)+commandButton('gotoPrevious','前一处(S)')+
    commandButton('goto','下一处(T)',true)+'<button type="button" data-action="dismissDialog">取消</button></div></div>';
  return tabs+'<div class="office-tab-group word-find-box">'+fields+'<div data-find-goto hidden>'+gotoMarkup()+
    '</div><p class="find-result" role="status" data-find-result></p>'+buttons+advancedFindMarkup(current)+'</div>';
}

export function showFindDialog(mode,current,onAction) {
  if (!findTabs.some(([key])=>key===mode)) mode='find';
  return dialog('查找和替换',findMarkup(mode,current),{
    accept:null,cancel:null,className:'office-native-dialog office-find-dialog',modeless:true,
    setup(root) {
      let selected=mode;
      let expanded=Boolean(current.wildcards||current.soundsLike||current.allWordForms||current.findFormat||current.replaceFormat);
      let lastText=mode==='replace'&&current.replaceFormat?'replacement':'query';
      let targetKey='';
      const formats={query:{...current.findFormat},replacement:{...current.replaceFormat}};
      const status=$('[data-find-result]',root);
      const moreButton=$('[data-find-action=more]',root);
      const goInput=root.elements.page;
      const specials=root.elements.specialMenu;
      const wildcard=()=>checked(root,'wildcards');
      const english=()=>checked(root,'soundsLike')||checked(root,'allWordForms');
      const hasFormat=key=>Object.keys(formats[key]).length>0;
      const canFind=()=>Boolean(valueOf(root,'query')||hasFormat('query'));
      const activeFormat=()=>selected==='replace'?lastText:'query';
      const target=()=>valueOf(root,'target');
      const command=name=>$('[data-find-action='+name+']',root);

      function renderSpecialMenu() {
        const context=activeFormat()+':'+String(wildcard());
        if (specials.dataset.context===context) return;
        const replace=activeFormat()==='replacement';
        const base=specialCharacters.map(([key,label])=>[key==='^p'&&wildcard()&&!replace?'^13':key,label]);
        const choices=replace ? [['^&','查找内容'],...(wildcard()?[['\\1','第一个表达式 \\1']]:[]),...base] :
          [...(wildcard()?wildcardCharacters:literalFindCharacters),...base,['^b','分节符'],['^g','图形'],['^d','域']];
        specials.innerHTML=option('特殊格式(E)','',true)+choices.map(([key,label])=>option(label,key)).join('');
        specials.dataset.context=context;
      }

      function renderTarget() {
        const key=target();
        const prompt=gotoTargets.find(([id])=>id===key)?.[2] || gotoTargets[0][2];
        $('[data-goto-label]',root).textContent=prompt;
        $('[data-goto-tip]',root).hidden=key==='bookmark';
        if (targetKey!==key) {
          targetKey=key;
          goInput.value='';
          const suggestions=key==='bookmark'?current.bookmarks:key==='comment'?current.commentAuthors:[];
          $('#goto-names',root).innerHTML=(suggestions||[]).map(value=>option(value)).join('');
        }
        goInput.placeholder=key==='comment'?'任意审阅者':'';
        const typed=goInput.value.trim();
        const exact=key==='bookmark'||(typed&&key!=='comment');
        command('goto').textContent=exact?'定位(T)':'下一处(T)';
        command('goto').disabled=key==='bookmark'&&!typed;
        command('gotoPrevious').disabled=key==='bookmark';
      }

      function refresh() {
        const go=selected==='goto';
        $('[data-find-goto]',root).hidden=!go;
        $('[data-find-text]',root).hidden=go;
        $('[data-find-more]',root).hidden=go||!expanded;
        $('[data-replace-field]',root).hidden=selected!=='replace';
        moreButton.hidden=go;
        moreButton.textContent=expanded?'<< 更少(L)':'更多(M) >>';
        moreButton.setAttribute('aria-expanded',String(expanded));
        for (const key of ['replace','replaceAll','next']) {
          command(key).hidden=key==='next'?go:selected!=='replace';
          command(key).disabled=!canFind();
        }
        command('goto').hidden=!go;
        command('gotoPrevious').hidden=!go;
        const cancel=$('.find-command-buttons [data-action=dismissDialog]',root);
        cancel.textContent=go?'关闭':'取消';
        if (go) renderTarget();
        for (const name of ['matchCase','wholeWord','prefix','suffix']) root.elements.namedItem(name).disabled=wildcard()||english();
        root.elements.matchWidth.disabled=wildcard();
        const options=matchFlags.filter(([name])=>!root.elements.namedItem(name).disabled&&checked(root,name)).map(([,label])=>label.replace(/\([A-Z]\)$/,''));
        $('[data-find-options]',root).textContent=options.length?'选项:　'+options.join('、'):'';
        for (const key of ['query','replacement']) $('[data-find-format='+key+']',root).textContent=describeFindFormat(formats[key]);
        command('clearFormat').disabled=!hasFormat(activeFormat());
        renderSpecialMenu();
      }

      async function run(action) {
        const go=action==='goto'||action==='gotoPrevious';
        if (!go&&!canFind()) return;
        const query=valueOf(root,'query');
        const key=target();
        const page=goInput.value.trim();
        const named=key==='bookmark'||key==='comment';
        const movement=action==='gotoPrevious'?'previous':key==='bookmark'||(page&&!named)?'exact':'next';
        if (go&&page&&!named&&!/^[+-]?\d+$/.test(page)) {
          status.textContent='请输入有效的编号。';
          return;
        }
        if (go&&key==='bookmark'&&!page) return;
        if (query&&!go&&!searchHistory.includes(query)) {
          searchHistory.unshift(query);
          searchHistory.length=Math.min(12,searchHistory.length);
        }
        try {
          const message=await onAction({
            action:go?'goto':action,query,replacement:valueOf(root,'replacement'),
            target:key,targetValue:page,page,movement,direction:valueOf(root,'direction'),
            wildcards:wildcard(),soundsLike:checked(root,'soundsLike'),allWordForms:checked(root,'allWordForms'),
            matchCase:wildcard()||!english()&&checked(root,'matchCase'),
            wholeWord:!wildcard()&&!english()&&checked(root,'wholeWord'),matchWidth:wildcard()||checked(root,'matchWidth'),
            prefix:!wildcard()&&!english()&&checked(root,'prefix'),suffix:!wildcard()&&!english()&&checked(root,'suffix'),
            ignorePunctuation:checked(root,'ignorePunctuation'),ignoreSpace:checked(root,'ignoreSpace'),
            findFormat:hasFormat('query')?{...formats.query}:null,replaceFormat:hasFormat('replacement')?{...formats.replacement}:null,
          });
          if (root.closest('dialog')?.open) status.textContent=typeof message==='string'?message:'';
        } catch (error) { status.textContent=error?.message||String(error); }
      }

      bindTabs(root,key=>{
        selected=key;
        status.textContent='';
        refresh();
        const input=key==='goto'?goInput:root.elements.query;
        input.focus();
        input.select();
      });
      const tabKey=root.onkeydown;
      root.onkeydown=event=>{
        if (event.key==='Escape') { event.preventDefault(); dismissDialog(); }
        else tabKey(event);
      };
      const focusController=new AbortController();
      modal.addEventListener('close',()=>focusController.abort(),{once:true});
      root.addEventListener('focusin',event=>{
        if (['query','replacement'].includes(event.target.name)) {
          lastText=event.target.name;
          refresh();
        }
      },{signal:focusController.signal});
      root.oninput=event=>{
        const parsingModes=['wildcards','soundsLike','allWordForms'];
        if (event.target.checked && parsingModes.includes(event.target.name)) {
          for (const name of parsingModes) if (name!==event.target.name) root.elements[name].checked=false;
        }
        status.textContent='';
        refresh();
      };
      root.onsubmit=event=>{ event.preventDefault(); void run(selected==='goto'?'goto':'next'); };
      moreButton.onclick=()=>{ expanded=!expanded; refresh(); };
      for (const action of ['replace','replaceAll','gotoPrevious']) command(action).onclick=()=>{ void run(action); };
      command('clearFormat').onclick=()=>{ formats[activeFormat()]={}; refresh(); };
      root.elements.formatMenu.onchange=async event=>{
        const kind=event.target.value;
        event.target.value='';
        if (!kind) return;
        const key=activeFormat();
        const format=await criteriaDialog(kind,key==='replacement',formats[key]);
        if (format) formats[key]=format;
        root.elements.namedItem(key).focus();
        refresh();
      };
      specials.onchange=event=>{
        const value=event.target.value;
        event.target.value='';
        if (!value) return;
        const input=root.elements.namedItem(activeFormat());
        const start=input.selectionStart;
        const selectedText=input.value.slice(start,input.selectionEnd);
        const wraps={ '()':['(',')'],'[-]':['[',']'],'[!]':['[!',']'],'{,}':['{',',}'] }[value];
        const text=wraps?wraps[0]+selectedText+wraps[1]:value;
        input.setRangeText(text,start,input.selectionEnd,'end');
        input.focus();
        if (wraps&&!selectedText) input.setSelectionRange(start+wraps[0].length,start+wraps[0].length);
        refresh();
      };
      refresh();
      const first=selected==='goto'?goInput:root.elements.query;
      first.focus();
      first.select();
    },
  });
}

/**
 * @brief 显示本机样式的缩放窗口。
 * @param {number} zoom 当前显示百分比。
 * @returns {Promise<{mode:string,value:number}|null>} 缩放方式与百分比或并排页数。
 */
export async function showZoomDialog(zoom) {
  /// 预设百分比、适合页面或文字宽度，以及并排页数在同一个对话框中选择。
  const options=[['200','200%'],['100','100%'],['75','75%'],['pageWidth','页宽(P)'],['textWidth','文字宽度(T)'],['whole','整页(W)'],['multiple','多页(M)']];
  const row=([key,label])=>`<label><input type="radio" name="zoomMode" value="${key}" ${String(zoom)===key?'checked':''}>${label}</label>`;
  const body=group('显示比例',`<div class="word-zoom-choices"><div>${options.slice(0,3).map(row).join('')}</div>
    <div>${options.slice(3,6).map(row).join('')}</div><div>${row(options[6])}<label class="word-zoom-pages">
    ${icon('PanelsTopLeft')}<select name="pages" aria-label="选择并排页数">${[1,2,3,4].map(n=>option(`1 × ${n}`,n,n===2)).join('')}</select></label></div></div>
    ${numberField('百分比(E)','value',zoom,10,500,1)}`);
  const data=await dialog('缩放',body,{className:'office-native-dialog word-zoom-dialog',setup(root){
    /// 编辑百分比会回到自定义比例，点选预设时立即更新数值。
    const value=root.elements.namedItem('value');
    const radios=[...root.querySelectorAll('[name="zoomMode"]')];
    root.oninput=event=>{
      if (event.target===value) {
        for (const radio of radios) radio.checked=false;
      } else if (event.target.name==='pages') {
        radios.at(-1).checked=true;
      } else if (event.target.name==='zoomMode'&&Number(event.target.value)) value.value=event.target.value;
    };
  }});
  if (!data) return null;
  const mode=data.zoomMode;
  return {mode:!mode||Number(mode)?'percent':mode,value:Number(mode==='multiple'?data.pages:data.value)};
}

/** @brief 生成 Word 选项页面中的带标题设置组。 */
const optionsSection = (title, content) => `<section class="options-section"><h3>${h(title)}</h3>${content}</section>`;
const userThemes = [['system','使用系统设置'], ['light','白色'], ['dark','深灰色']];
const customizableTabs = [
  ['home','开始'], ['insert','插入'], ['draw','绘图'], ['design','设计'], ['layout','布局'], ['references','引用'],
  ['mailings','邮件'], ['review','审阅'], ['view','视图'], ['help','帮助'],
];

/** @brief 保存选项分类的说明文字和图标，供选项页标题使用。 */
const optionsHeadings = {
  '常规': ['Settings2','使用 Word 时采用的常规选项。'],
  '显示': ['ScanEye','更改文档内容在屏幕上的显示方式和在打印时的显示方式。'],
  '校对': ['SpellCheck','更改 Word 更正文字和设置其格式的方式。'],
  '保存': ['Save','自定义文档保存方式。'],
  '版式': ['PanelsTopLeft','设置新文档的页面版式。'],
  '语言': ['Languages','设置创作和校对语言。'],
  '辅助功能': ['Accessibility','设置 Word 的辅助功能。'],
  '高级': ['Settings','设置编辑和显示选项。'],
  '自定义功能区': ['LayoutPanelTop','自定义功能区。'],
  '快速访问工具栏': ['ListChecks','自定义快速访问工具栏。'],
  '信任中心': ['', '帮助保持文档和计算机的安全以及计算机的状况良好。'],
};

/**
 * @brief 显示 Word 选项并汇总用户在各分类中的更改。
 * @param {object} state 应用状态和当前用户设置。
 * @param {string} [initialPage] 命令直接打开的选项分类。
 * @param {Function} [chooseFolder] 打开本地文件夹选择器的函数。
 * @param {Function} [openTrustCenter] 打开当前应用的信任中心设置。
 * @param {Function} [openTrustInfo] 在默认浏览器中打开 Microsoft 信任中心。
 * @param {Function} [saveUiPreferences] 使用本地对话框保存功能区配置。
 * @returns {Promise<object|null>} 确认后的设置，取消时返回空值。
 */
export async function showOptions(state,initialPage,chooseFolder,openTrustCenter,openTrustInfo,saveUiPreferences) {
  /// 在对话框内部编辑副本，取消时保留原来的设置。
  const prefs = { ...state.prefs };
  /// 快捷键映射使用独立副本，取消 Word 选项时不改变活动按键。
  prefs.shortcutBindings=wordShortcutBindings(prefs.shortcutBindings);
  const defaults = {
    size: state.defaultLayout?.size || 'A4',
    orientation: state.defaultLayout?.orientation || 'portrait',
    margins: { ...marginPresets.normal, ...state.defaultLayout?.margins },
  };
  const tabVisibility = Object.fromEntries(customizableTabs.map(([key]) => [key, !prefs.hiddenRibbonTabs?.includes(key)]));
  const ribbonOrder=[...new Set([...(prefs.ribbonTabOrder||[]),...customizableTabs.map(([key])=>key)])].filter(key=>Object.hasOwn(tabVisibility,key));
  /// 工具栏菜单和选项窗口使用同一份命令清单。
  const quickChoices=wordQuickAccessCommands.map(([key,label])=>[key,label]);
  const quickOrder=wordQuickAccessOrder(prefs.quickOrder);
  const setLabels=new Map(customizableTabs);
  const quickLabels=new Map(quickChoices);
  const pasteOptions=[['source','保留源格式(默认)'],['text','仅保留文本']];
  /**
   * @brief 生成自定义命令列表及移动、添加和删除按钮。
   * @param {string} kind 自定义功能区或快速访问工具栏。
   * @param {string[]} order 排列的命令标识。
   * @param {Map<string,string>} labels 命令名称。
   * @param {Function} row 绘制右栏的单项。
   * @returns {string} 自定义页面两栏内容。
   */
  const customize=(kind,order,labels,row)=>{
    /// 左栏列出可用命令，右栏保留当前配置及其顺序。
    const choices=Array.from(labels,([key,label])=>[key,label]);
    return `<div class="word-options-customize" data-custom-kind="${kind}"><div>
      ${field('从下列位置选择命令','commandSource','popular',{options:[['popular','常用命令'],['all','所有命令']]})}
      <select data-available-commands size="14" aria-label="可用命令">${choices.map(([key,label])=>option(label,key,key===choices[0][0])).join('')}</select></div>
      <div class="word-option-transfer"><button type="button" data-option-transfer="add">添加 &gt;&gt;</button><button type="button" data-option-transfer="remove">&lt;&lt; 删除</button></div>
      <div><label class="word-option-target">${kind==='ribbon'?'自定义功能区':'自定义快速访问工具栏'}</label>
      <div class="word-option-command-list">${order.map(key=>`<div data-custom-key="${key}" tabindex="0">${row(key,labels.get(key))}</div>`).join('')}</div></div>
      <div class="word-option-order"><button type="button" data-option-move="-1" aria-label="上移">▲</button>
      <button type="button" data-option-move="1" aria-label="下移">▼</button></div></div>`;
  };
  const groups = {
    '常规': () =>
      /// 这些选项直接控制选区工具栏、功能区预览、标题栏和屏幕提示。
      optionsSection('用户界面选项',
        checkbox('选择时显示浮动工具栏(M)','showMiniToolbar',prefs.showMiniToolbar!==false)+
        checkbox('启用实时预览(L)','livePreview',prefs.livePreview!==false)+
        checkbox('自动折叠功能区(N)', 'collapsed', prefs.collapsed)+
        checkbox('默认折叠 Microsoft 搜索框(F)','collapseSearch',prefs.collapseSearch)+
        field('屏幕提示样式(R)','screenTips',prefs.screenTips || 'feature',{options:[
          ['feature','在屏幕提示中显示功能说明'],['label','不在屏幕提示中显示功能说明'],['none','不显示屏幕提示'],
        ]})) +
      optionsSection('对 Microsoft Office 进行个性化设置', field('用户名(U)', 'author', prefs.author || '作者') +
        field('缩写(I)','authorInitials',prefs.authorInitials||'')+field('应用主题(T)', 'theme', prefs.theme, { options: userThemes })) +
      optionsSection('启动选项', checkbox('此应用程序启动时显示开始屏幕', 'startScreen', prefs.startScreen !== false)),
    '显示': () =>
      optionsSection('页面显示选项',checkbox('在页面视图中显示页面间空白(W)','pageWhiteSpace',prefs.pageWhiteSpace!==false)+
        checkbox('显示突出显示标记(H)', 'showHighlights', prefs.showHighlights !== false)) +
      optionsSection('始终在屏幕上显示这些格式标记',
        `<div class="word-option-mark">${checkbox('制表符(T)', 'tabMarks', prefs.tabMarks)}<span aria-hidden="true">→</span></div>
        <div class="word-option-mark">${checkbox('空格(S)', 'spaceMarks', prefs.spaceMarks)}<span aria-hidden="true">···</span></div>
        <div class="word-option-mark">${checkbox('段落标记(M)', 'paragraphMarks', prefs.paragraphMarks)}<span aria-hidden="true">¶</span></div>`+
        checkbox('显示所有格式标记(A)', 'marks', prefs.marks)) +
      optionsSection('打印选项',checkbox('打印在 Word 中创建的图形(R)','printDrawings',prefs.printDrawings!==false)+
        checkbox('打印背景色和图像(B)', 'printBackground', prefs.printBackground === true)),
    '校对': () =>
      optionsSection('在 Microsoft Office 程序中更正拼写时', checkbox('标记重复单词(R)', 'repeatedWords', prefs.repeatedWords !== false)) +
      optionsSection('在 Word 中更正拼写和语法时', checkbox('键入时检查拼写(P)', 'spellcheck', prefs.spellcheck !== false)),
    '保存': () =>
      optionsSection('保存文档', field('将文件保存为此格式(F)', 'defaultSaveFormat', prefs.defaultSaveFormat || 'docx', {
        options: [['docx','Word 文档 (*.docx)'], ['docm','Word 启用宏的文档 (*.docm)']],
      })+checkbox('保存自动恢复信息时间间隔(A)','autoRecover',prefs.autoRecover!==false)+
        numberField('分钟','autoRecoverMinutes',prefs.autoRecoverMinutes??10,1,120,1)+
        checkbox('如果我没保存就关闭，请保留上次自动恢复的版本(K)','keepUnsaved',prefs.keepUnsaved)+
        checkbox('使用键盘快捷方式打开或保存文件时不显示 Backstage', 'skipBackstage', prefs.skipBackstage)+
        `<div class="word-preference-folder">${field('默认本地文件位置(I)','defaultSaveDirectory',prefs.defaultSaveDirectory)}${chooseFolder?'<button type="button" data-option-folder>浏览…</button>':''}</div>`+
        checkbox('自动保存已保存的文档', 'autosave', prefs.autosave)),
    '版式': () =>
      optionsSection('新建文档的页面设置', field('纸张大小', 'layout-size', defaults.size, { options: Object.keys(paperSizes) }) +
        field('纸张方向', 'layout-orientation', defaults.orientation, { options: [['portrait', '纵向'], ['landscape', '横向']] }) +
        [['上','top'], ['下','bottom'], ['左','left'], ['右','right']].map(([label,key]) => numberField(`${label}边距（厘米）`, `layout-${key}`, defaults.margins[key] / 10, 0.4, 20)).join('')),
    '语言': () => {
      const currentUiPref = prefs.uiLanguage || getUiLanguagePreference() || 'zh-CN';
      const uiLangRadios = [
        ['system', '匹配 Microsoft Windows', false],
        ...SUPPORTED_UI_LANGUAGES.map(item => [item.code, `${item.native} [${item.code}]`, true]),
      ].map(([code, label, rawNative]) =>
        `<label class="word-options-lang-opt"${rawNative ? ' data-no-i18n' : ''}><input type="radio" name="uiLanguage" value="${h(code)}"${currentUiPref === code ? ' checked' : ''}><span>${h(label)}</span></label>`
      ).join('');
      return optionsSection('Office 显示语言', `<div class="word-options-lang-list">${uiLangRadios}</div>`) +
        optionsSection('Office 创作语言和校对', field('校对语言', 'language', prefs.language, { options: Object.entries(languageLabels) }));
    },
    '辅助功能': () => optionsSection('辅助功能选项',checkbox('减少界面动画', 'reduceMotion', prefs.reduceMotion)+
      checkbox('保存前检查辅助功能','checkAccessibilityOnSave',prefs.checkAccessibilityOnSave)),
    '高级': () =>
      optionsSection('编辑选项',
        checkbox('键入内容替换所选文字(T)','typingReplacesSelection',prefs.typingReplacesSelection!==false)+
        checkbox('选定时自动选定整个单词(W)','selectWholeWord',prefs.selectWholeWord)+
        checkbox('允许拖放式文字编辑(D)','allowTextDrag',prefs.allowTextDrag!==false)+
        checkbox('用 Ctrl + 单击跟踪超链接(H)','linkCtrlClick',prefs.linkCtrlClick!==false)+
        checkbox('用 Insert 键控制改写模式(O)','insertKeyOvertype',prefs.insertKeyOvertype!==false)+
        checkbox('使用改写模式(V)','overtype',prefs.overtype))+
      optionsSection('剪切、复制和粘贴',field('从其他程序粘贴(T)','pasteMode',prefs.pastePlain?'text':'source',{options:pasteOptions})+
        checkbox('用 Insert 键粘贴(Y)','insertKeyPaste',prefs.insertKeyPaste))+
      optionsSection('图像大小和质量',
        checkbox('不压缩文件中的图像(N)','doNotCompressImages',prefs.doNotCompressImages!==false)+
        numberField('默认分辨率（ppi）','imageDpi',prefs.imageDpi||220,96,330,1))+
      optionsSection('显示文档内容',checkbox('在屏幕上显示绘图和文本框','showDrawingObjects',prefs.showDrawingObjects!==false)+
        checkbox('显示裁剪标记','showCropMarks',prefs.showCropMarks!==false))+
      optionsSection('显示',numberField('显示此数目的“最近使用的文档”','recentCount',prefs.recentCount??50,0,50,1)+
        numberField('默认缩放比例 (%)', 'zoom', prefs.zoom, 10, 500, 1) +
        checkbox('显示标尺', 'ruler', prefs.ruler) + checkbox('显示网格线', 'grid', prefs.grid) + checkbox('显示导航窗格', 'navigation', prefs.navigation)),
    '自定义功能区': () =>
      customize('ribbon',ribbonOrder,setLabels,(key,label)=>checkbox(label,`ribbon-${key}`,tabVisibility[key]))+
        checkbox('开发工具', 'developer', prefs.developer)+
        '<div class="word-option-custom-actions"><span>键盘快捷方式</span><button type="button" data-option-shortcuts>自定义(T)…</button>'+
        '<button type="button" data-option-import>导入配置…</button><button type="button" data-option-export>导出配置…</button>'+
        '<input type="file" data-ui-import accept=".json" hidden><output data-ui-status aria-live="polite"></output></div>'+
        '<fieldset class="word-shortcut-editor" hidden><legend>自定义键盘</legend><label>命令<select data-shortcut-command>'+
        Object.entries(wordShortcutCommands).map(([key,[name]])=>option(name,key,false)).join('')+
        '</select></label><label>请按新快捷键<input data-shortcut-key readonly aria-label="请按新快捷键"></label>'+
        '<button type="button" data-shortcut-bind>指定</button><button type="button" data-shortcut-remove>删除</button>'+
        '<p data-shortcut-assignment></p></fieldset>',
    '快速访问工具栏': () =>
      customize('quick',quickOrder,quickLabels,(key,label)=>checkbox(label,key,wordQuickAccessVisible(prefs,wordQuickAccessCommands.find(item=>item[0]===key))))+
      checkbox('在功能区下方显示快速访问工具栏','quickBelowRibbon',prefs.quickBelowRibbon),
    '信任中心': () =>
      /// 选项页用于介绍信任中心，具体策略由独立的设置窗口管理。
      optionsSection('安全和其他信息','<p>请访问 Office.com 以了解有关保护你的隐私和安全的详细信息。</p><button type="button" class="trust-options-link" data-trust-info>Microsoft 信任中心</button>')+
      optionsSection('Microsoft Word 信任中心','<p>信任中心包含安全设置和隐私设置。这些设置有助于保护计算机的安全。建议不要更改这些设置。</p><div class="trust-options-settings"><button type="button" data-trust-center>信任中心设置(T)…</button></div>'),
  };
  const names = Object.keys(groups);
  let current = names.includes(initialPage)?initialPage:names[0];
  /** @brief 保存当前分类中的有效控件值，供切换分类和确认时使用。 */
  function capture(root) {
    /// 每个控件只写入内部副本；页面版式与功能区可见性分别维护。
    for (const input of root.querySelectorAll('[name]')) {
      if (!input.validity.valid||input.name==='commandSource') continue;
      if (input.name.startsWith('ribbon-')) tabVisibility[input.name.slice(7)] = input.checked;
      else if (input.name === 'layout-size') defaults.size = input.value;
      else if (input.name === 'layout-orientation') defaults.orientation = input.value;
      else if (input.name.startsWith('layout-')) defaults.margins[input.name.slice(7)] = Number(input.value) * 10;
      else if (input.name==='pasteMode') prefs.pastePlain=input.value==='text';
      else prefs[input.name] = input.type === 'checkbox' ? input.checked : input.type === 'number' ? Number(input.value) : input.value;
    }
  }
  /// 设置对话框及其辅助技术名称均使用当前产品名称。
  const result = await dialog(`${productName} 选项`, `<div class="dialog-split"><nav class="option-list" aria-label="${h(productName)} 选项类别">${names.map((name,index) =>
    `${['自定义功能区'].includes(name) ? '<div class="options-divider"></div>' : ''}<button type="button" data-option="${index}">${name}</button>`).join('')}</nav><div class="option-body"></div></div>`, {
    className: 'office-native-dialog options-dialog',
    setup(root) {
      /// 绘制当前分类，并在切换时保存上一页的编辑值。
      const box = $('.option-body', root);
      const draw = () => {
        /// 将选项分类的原生风格图标、说明文字和设置组放在同一滚动区域。
        const [glyph,description] = optionsHeadings[current];
        box.innerHTML = `<p class="options-description">${glyph?icon(glyph):trustShield}<span>${h(description)}</span></p>${groups[current]()}`;
        paintIcons(box);
        box.scrollTop=0;
        for (const button of root.querySelectorAll('[data-option]')) {
          const active = names[Number(button.dataset.option)] === current;
          button.classList.toggle('active', active);
          button.setAttribute('aria-current', active ? 'page' : 'false');
        }
      };
      $('.option-list',root).onclick = event => {
        /// 切换分类之前保留用户尚未确认的修改。
        const button = event.target.closest('[data-option]');
        if (!button) return;
        capture(box);
        current = names[Number(button.dataset.option)];
        draw();
      };
      box.onclick=async event=>{
        /// 入口窗口保留当前分类，关闭信任中心后恢复设置入口的焦点。
        if (event.target.closest('[data-trust-center]')) { await openTrustCenter?.(); return; }
        if (event.target.closest('[data-trust-info]')) { await openTrustInfo?.(); return; }
        /// 自定义页按选中项执行添加、移除或重新排列。
        if (event.target.closest('[data-option-folder]')) {
          const location=box.querySelector('[name="defaultSaveDirectory"]');
          const result=await chooseFolder(location.value);
          if (result&&location.isConnected) location.value=result;
          return;
        }
        if(event.target.closest('[data-option-shortcuts]')) {
          /// 在同一设置表单内配置键位，提交前页面状态保持可编辑。
          const panel=$('.word-shortcut-editor',box);
          panel.hidden=!panel.hidden;
          panel.querySelector('[data-shortcut-key]').focus();
          showAssignment();
          return;
        }
        if(event.target.closest('[data-shortcut-bind],[data-shortcut-remove]')) {
          const shortcut=$('[data-shortcut-key]',box).value;
          const command=$('[data-shortcut-command]',box).value;
          if(!shortcut) return;
          /// 指定和删除只更改当前编辑副本。
          if(event.target.closest('[data-shortcut-remove]')) delete prefs.shortcutBindings[shortcut];
          else prefs.shortcutBindings=wordShortcutBindings({...prefs.shortcutBindings,[shortcut]:command});
          showAssignment();
          return;
        }
        if(event.target.closest('[data-option-import]')) { $('[data-ui-import]',box).click(); return; }
        if(event.target.closest('[data-option-export]')) {
          /// 导出当前界面配置的副本，包含尚在此窗口编辑的选择。
          capture(box);
          const value=wordUiPreferences({...prefs,ribbonTabOrder:ribbonOrder,quickOrder,
            hiddenRibbonTabs:Object.keys(tabVisibility).filter(key=>!tabVisibility[key])},customizableTabs.map(([key])=>key),quickChoices.map(([key])=>key));
          const saved=await saveUiPreferences?.(JSON.stringify({version:1,preferences:value},null,2));
          const status=$('[data-ui-status]',box);
          if(saved&&status) status.textContent='已导出功能区配置。';
          return;
        }
        const editor=event.target.closest('[data-custom-kind]');
        if (!editor) return;
        const clicked=event.target.closest('[data-custom-key]');
        if (clicked) {
          editor.querySelector('[data-custom-key].selected')?.classList.remove('selected');
          clicked.classList.add('selected');
          return;
        }
        const move=Number(event.target.closest('[data-option-move]')?.dataset.optionMove);
        const transfer=event.target.closest('[data-option-transfer]')?.dataset.optionTransfer;
        if (!move&&!transfer) return;
        const selected=editor.querySelector('[data-custom-key].selected')?.dataset.customKey;
        const key=transfer==='add'?editor.querySelector('[data-available-commands]').value:selected;
        if (!key) return;
        const isRibbon=editor.dataset.customKind==='ribbon';
        const order=isRibbon?ribbonOrder:quickOrder;
        const position=order.indexOf(key);
        capture(box);
        /// 通过数组顺序和可见性执行修改，刷新后恢复列表选中项。
        if (move) {
          const target=position+move;
          if (target<0||target>=order.length) return;
          [order[position],order[target]]=[order[target],order[position]];
        } else if (isRibbon) tabVisibility[key]=transfer==='add';
        else prefs[key]=transfer==='add';
        draw();
        box.querySelector(`[data-custom-key="${key}"]`)?.classList.add('selected');
      };
      /** @brief 在快捷键编辑区显示正在选择的键位分配。 */
      function showAssignment() {
        const key=$('[data-shortcut-key]',box)?.value;
        const status=$('[data-shortcut-assignment]',box);
        if(!status) return;
        const assignment=prefs.shortcutBindings[key];
        status.textContent=key?(assignment?'当前分配给 '+wordShortcutCommands[assignment][0]:'当前键位可指定'):'';
      }
      box.onkeydown=event=>{
        if(!event.target.hasAttribute('data-shortcut-key')) return;
        const key=wordShortcutKey(event);
        if(!key) return;
        /// 键盘录入阶段只记录键名，不触发该键的既有命令。
        event.preventDefault();
        event.stopPropagation();
        event.target.value=key;
        showAssignment();
      };
      box.onchange=async event=>{
        if(!event.target.hasAttribute('data-ui-import')) return;
        const input=event.target;
        const file=input.files[0];
        if(!file) return;
        try {
          /// 文件只包含此应用的本地界面设置，读取后先校对字段再应用。
          if(file.size>65536) throw new Error('配置文件过大。');
          const config=JSON.parse(await file.text());
          /// 配置格式保持原有版本，提示使用当前产品名称。
          if(config.version!==1||!config.preferences||!input.isConnected) throw new Error(`请选择 ${productName} 导出的界面配置。`);
          const next=wordUiPreferences(config.preferences,customizableTabs.map(([key])=>key),quickChoices.map(([key])=>key));
          Object.assign(prefs,next);
          for(const key of Object.keys(tabVisibility)) tabVisibility[key]=!next.hiddenRibbonTabs.includes(key);
          ribbonOrder.splice(0,ribbonOrder.length,...new Set([...next.ribbonTabOrder,...Object.keys(tabVisibility)]));
          quickOrder.splice(0,quickOrder.length,...new Set([...next.quickOrder,...quickChoices.map(([key])=>key)]));
          draw();
          $('[data-ui-status]',box).textContent='配置已载入。';
        } catch(error) {
          const status=$('[data-ui-status]',box);
          if(status) status.textContent=error.message;
        }
      };
      root.onsubmit = () => capture(box);
      draw();
    }
  });
  /// 取消操作不改变应用状态，确认时统一返回新的设置。
  if (!result) return null;
  return {
    ...prefs,
    defaultLayout: { ...state.defaultLayout, ...defaults },
    hiddenRibbonTabs: customizableTabs.filter(([key]) => !tabVisibility[key]).map(([key]) => key),
    ribbonTabOrder:ribbonOrder,
    quickOrder,
  };
}
