import { colorIsValid, dimensions, effectiveMargins, escapeHtml as h, facingPages, fontName, fonts, isBookFold, languageLabels,
  lineNumberSettings, lineRestartModes, marginPresets, multiplePageModes, pageBorderSettings, pageBorderStyles, pageSides,
  paperSizes, sheetDimensions, sizes, splitSheets } from './model.js';
import { $, close, option, paintIcons } from './ui.js';
import { borderCss, characterGrid, lineGrid } from './page-appearance.js';
import './office-dialogs.css';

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

export function dialog(title, body, { accept = '确定', cancel = '取消', className = '', setup, leftActions = '', modeless = false } = {}) {
  if (modal.open) return Promise.resolve(null);
  form.onsubmit = null;
  form.onkeydown = null;
  form.oninput = null;
  modal.className = `word-dialog ${className}`;
  const actions = `${leftActions ? `<div class="dialog-left-actions">${leftActions}</div>` : ''}${accept ? `<button type="submit" value="accept" class="primary-button">${h(accept)}</button>` : ''}${cancel ? `<button type="button" data-action="dismissDialog">${h(cancel)}</button>` : ''}`;
  form.innerHTML = `<div class="dialog-title"><span id="dialog-title-text">${h(title)}</span>${close('dismissDialog')}</div><div class="dialog-body">${body}</div>${actions ? `<div class="dialog-actions">${actions}</div>` : ''}`;
  modal.setAttribute('aria-labelledby', 'dialog-title-text');
  paintIcons(form);
  modal.returnValue = '';
  return new Promise(resolve => {
    modal.addEventListener('close', () => resolve(modal.returnValue === 'accept' ? Object.fromEntries(new FormData(form)) : null), { once: true });
    if (modeless) modal.show();
    else modal.showModal();
    setup?.(form);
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

const fontSizes = [
  [42, '初号'], [36, '小初'], [26, '一号'], [24, '小一'], [22, '二号'], [18, '小二'], [16, '三号'],
  [15, '小三'], [14, '四号'], [12, '小四'], [10.5, '五号'], [9, '小五'], [7.5, '六号'], [6.5, '小六'],
  [5.5, '七号'], [5, '八号'], ...sizes.map(size => [size, String(size)]),
];
const fontStyles = [['regular', '常规'], ['italic', '倾斜'], ['bold', '加粗'], ['bolditalic', '加粗 倾斜']];
const fontSample = '等线  AaBbCc';

function pickerColor(value) {
  if (colorIsValid(value)) return value;
  if (!value || !CSS.supports('color', value)) return null;
  const context = document.createElement('canvas').getContext('2d');
  context.fillStyle = value;
  return colorIsValid(context.fillStyle) ? context.fillStyle : null;
}

export async function showFontDialog(attrs, families = fonts) {
  const family = attrs.font || attrs.fontFamily || families[0];
  const size = Number.parseFloat(attrs.size ?? attrs.fontSize) || 10.5;
  const style = attrs.bold ? (attrs.italic ? 'bolditalic' : 'bold') : (attrs.italic ? 'italic' : 'regular');
  const color = pickerColor(attrs.color);
  const familyChoices = [...new Set([...families, family])].filter(Boolean);
  const font = field('中文字体(T)', 'font', family, { list: 'office-font-names', required: true }) +
    `<datalist id="office-font-names">${familyChoices.map(name => option(name)).join('')}</datalist>`;
  const sizeChoices = fontSizes.filter(([points], index) => fontSizes.findIndex(([other]) => other === points) === index);
  const effects = checkbox('删除线(K)', 'strike', attrs.strike) + checkbox('上标(P)', 'superscript', attrs.superscript) + checkbox('下标(B)', 'subscript', attrs.subscript);
  const basic = `<div class="word-font-fields">${font}${field('字形(Y)', 'fontStyle', style, { options: fontStyles, rows: 4 })}${field('字号(S)', 'sizeChoice', size, { options: sizeChoices, rows: 4 })}${numberField('自定义字号', 'size', size, 1, 1638)}</div>` +
    group('所有文字', `<div class="office-field-row">${field('字体颜色(C)', 'color', color || '#000000', { type: 'color' })}${checkbox('自动', 'automatic', !color)}${field('下划线线型(U)', 'underline', attrs.underline ? 'single' : 'none', { options: [['none', '(无)'], ['single', '单线']] })}</div>`) +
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
        sample.style.fontSize = `${Math.max(8, Math.min(36, Number(valueOf(root, 'size')) || 10.5))}pt`;
        sample.style.fontWeight = styles.includes('bold') ? '700' : '400';
        sample.style.fontStyle = styles.includes('italic') ? 'italic' : 'normal';
        sample.style.textDecoration = [valueOf(root, 'underline') === 'single' ? 'underline' : '', checked(root, 'strike') ? 'line-through' : ''].filter(Boolean).join(' ') || 'none';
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
      root.elements.font.focus();
      root.elements.font.select();
      refresh();
    },
  });
  if (!values) return null;
  return {
    font: values.font.trim(), size: Number(values.size),
    bold: values.fontStyle.includes('bold'), italic: values.fontStyle.includes('italic'),
    underline: values.underline === 'single', strike: Boolean(values.strike),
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
  const lineHeight = Number(attrs.lineHeight) || 1.15;
  const lineMode = fixedLineSpacing(attrs.lineSpacingRule) && attrs.lineSpacingPoints > 0 ? attrs.lineSpacingRule :
    lineSpacings.some(([value]) => Number(value) === lineHeight) ? String(lineHeight) : 'multiple';
  const specialIndent = Number(attrs.firstLine) || 0;
  const align = attrs.textAlign || 'justify';
  const supportsPaging = paragraphPaging.some(([key]) => key in attrs);
  const supportsDirection = 'textDirection' in attrs;
  const indents = group('缩进', `<div class="office-two-columns">
    <div>${numberField('左侧(L)', 'indentLeft', attrs.indentLeft || 0, -1584, 1584)}${numberField('右侧(R)', 'indentRight', attrs.indentRight || 0, -1584, 1584)}</div>
    <div>${field('特殊(S)', 'indentType', specialIndent < 0 ? 'hanging' : specialIndent > 0 ? 'first' : 'none', { options: [['none', '(无)'], ['first', '首行缩进'], ['hanging', '悬挂缩进']] })}${numberField('缩进值(Y)', 'indentValue', Math.abs(specialIndent), 0, 300)}</div></div>`);
  const spacing = group('间距', `<div class="office-two-columns">
    <div>${numberField('段前(B)', 'spaceBefore', attrs.spaceBefore || 0, 0, 1584)}${numberField('段后(F)', 'spaceAfter', attrs.spaceAfter || 0, 0, 1584)}</div>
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

function pageOptionsDialog(title, body, setup, className = '') {
  if (!modal.open) return dialog(title,body,{setup,className:'office-native-dialog office-page-subdialog '+className});
  const nested=document.createElement('dialog');
  nested.className='word-dialog office-native-dialog office-page-subdialog '+className;
  nested.setAttribute('aria-label',title);
  nested.innerHTML=`<form method="dialog"><div class="dialog-title"><span>${h(title)}</span>${close('dismissPageOptions')}</div>
    <div class="dialog-body">${body}</div><div class="dialog-actions"><button type="submit" class="primary-button" value="accept">确定</button>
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

export async function showPageSetupDialog(layout, { scopes = ['document', 'section', 'fromHere'], selectedScope = scopes[0], selectedTab = 'margins' } = {}) {
  const initialMargins = layout.margins || marginPresets.normal;
  const distance = (label, name, initial, max = 50) => numberField(label, name, initial / 10, 0, max);
  const orientation = layout.orientation || 'portrait';
  const margins = group('页边距', `<div class="office-two-columns">
    <div>${distance('上(T)', 'top', initialMargins.top)}${distance('左(L)', 'left', initialMargins.left)}${distance('装订线(G)', 'gutter', layout.gutter ?? 0)}</div>
    <div>${distance('下(B)', 'bottom', initialMargins.bottom)}${distance('右(R)', 'right', initialMargins.right)}${field('装订线位置(U)', 'gutterPosition', layout.gutterPosition || 'left', { options: [['left', '靠左'], ['top', '靠上']] })}</div></div>`, 'office-page-margins') +
    group('纸张方向', `<div class="office-orientations">${orientationChoice('portrait', '纵向(P)', orientation)}${orientationChoice('landscape', '横向(S)', orientation)}</div>`)+
    group('页码范围',field('多页(M)','multiplePages',layout.multiplePages||'normal',{options:multiplePageModes})+
      field('每册中的页数','bookFoldPages',layout.bookFoldPages||0,{options:[['0','全部'],...[...new Set([4,8,12,16,20,24,28,32,40,48,56,64,layout.bookFoldPages].filter(Boolean))].sort((a,b)=>a-b).map(value=>[value,String(value)])]}));
  const paper = group('纸张大小', field('纸张大小(R)', 'size', layout.size || 'A4', { options: Object.keys(paperSizes) }) +
    field('宽度(W)', 'paperWidth', '', { readonly: true }) + field('高度(H)', 'paperHeight', '', { readonly: true }));
  const pageLayout = group('节', field('节的起始位置(T)', 'sectionType', layout.sectionType || 'nextPage', { options: pageSectionTypes })) +
    group('页眉和页脚', `<div class="office-two-columns office-page-header-settings">
      <div>${checkbox('奇偶页不同(O)', 'evenAndOdd', layout.evenAndOdd)}${checkbox('首页不同(I)', 'differentFirstPage', layout.differentFirstPage)}</div>
      <div><span>距边界</span>${distance('页眉(H)', 'headerDistance', layout.headerDistance ?? 12.7)}${distance('页脚(F)', 'footerDistance', layout.footerDistance ?? 12.7)}</div></div>`) +
    group('页面', field('垂直对齐方式(V)', 'verticalAlign', layout.verticalAlign || 'top', { options: pageVerticalAlignment }));
  const gridType = layout.documentGrid === 'none' ? 'default' : layout.documentGrid || 'default';
  const grid = group('文字排列',numberField('栏数(C)','columns',layout.columns||1,1,3,1))+
    group('网格', `<div class="office-two-columns">${pageGridTypes.map(([key, label]) => `<label class="office-grid-choice"><input type="radio" name="documentGrid" value="${key}" ${key === gridType ? 'checked' : ''}>${h(label)}</label>`).join('')}</div>`) +
    group('字符数',`<div class="office-two-columns">${numberField('每行(E)','gridCharacters','',1,999,1)}
      ${numberField('间距(I)（磅）','gridCharacterPitch',roundPoints(10.5+(layout.gridCharacterSpace||0)),0.5,110.5)}</div>`) +
    group('行',`<div class="office-two-columns">${numberField('每页(R)','gridLines','',1,999,1)}
      ${numberField('间距(T)（磅）','gridLinePitch',roundPoints((layout.gridLinePitch??5.5)*72/25.4),roundPoints(2*72/25.4),roundPoints(25*72/25.4))}</div>`);
  const initial = tabPanels([['margins', '页边距', margins], ['paper', '纸张', paper], ['pageLayout', '布局', pageLayout], ['documentGrid', '文档网格', grid]],selectedTab);
  const scopeOptions = pageScopeOptions.filter(([key]) => scopes.includes(key));
  const preview = group('预览', '<div class="office-paper-preview"><div data-paper-sample><span></span></div><div data-paper-sample hidden><span></span></div></div>') +
    `<div class="office-page-scope">${field('应用于(Y)', 'applyTo', selectedScope, { options: scopeOptions.length ? scopeOptions : [pageScopeOptions[0]] })}
    <div data-page-suboptions ${selectedTab==='pageLayout'?'':'hidden'}><button type="button" data-line-numbers>行号(N)…</button><button type="button" data-section-border>边框(B)…</button></div></div>
    <input type="hidden" name="setDefault" value="">`;
  let childValues={};
  let changedGridLines=false;
  let changedGridCharacters=false;
  const values = await dialog('页面设置', initial + preview, {
    className: 'office-native-dialog office-page-dialog',
    leftActions: '<button type="button" data-page-default>设为默认值(D)</button>',
    setup(root) {
      bindTabs(root,key=>{$('[data-page-suboptions]',root).hidden=key!=='pageLayout';});
      const samples=[...root.querySelectorAll('[data-paper-sample]')];
      let bindingPosition=layout.gutterPosition||'left';
      const refresh = (event) => {
        const changed=event?.target.name;
        if (['gridLines','gridLinePitch'].includes(changed)) changedGridLines=true;
        if (['gridCharacters','gridCharacterPitch'].includes(changed)) changedGridCharacters=true;
        if (changed==='gutterPosition') bindingPosition=valueOf(root,'gutterPosition');
        const selected={
          size:valueOf(root,'size'),orientation:valueOf(root,'orientation'),multiplePages:valueOf(root,'multiplePages'),
          margins:Object.fromEntries(pageSides.map(side=>[side,10*Number(valueOf(root,side))])),
          gutter:10*Number(valueOf(root,'gutter')),gutterPosition:valueOf(root,'gutterPosition'),
          documentGrid:valueOf(root,'documentGrid'),
        };
        selected.gutterPosition=facingPages(selected)?'left':bindingPosition;
        root.elements.gutterPosition.value=selected.gutterPosition;
        root.elements.gutterPosition.disabled=facingPages(selected);
        root.elements.bookFoldPages.closest('.dialog-field').hidden=!isBookFold(selected);
        root.elements.left.previousElementSibling.textContent=facingPages(selected)?'内侧(I)':'左(L)';
        root.elements.right.previousElementSibling.textContent=facingPages(selected)?'外侧(O)':'右(R)';
        const [paperWidth,paperHeight]=sheetDimensions(selected);
        root.elements.paperWidth.value = `${paperWidth / 10} 厘米`;
        root.elements.paperHeight.value = `${paperHeight / 10} 厘米`;
        const [width,height]=dimensions(selected);
        const odd=effectiveMargins(selected);
        const bodyHeight=Math.max(1,(height-odd.top-odd.bottom)*72/25.4);
        const columns=Number(valueOf(root,'columns'))||1;
        const bodyWidth=Math.max(1,((width-odd.left-odd.right)*72/25.4-(columns-1)*22.5)/columns);
        const gridHasLines=lineGrid(selected);
        const gridHasChars=characterGrid(selected);
        root.elements.gridLinePitch.disabled=root.elements.gridLines.disabled=!gridHasLines;
        root.elements.gridCharacterPitch.disabled=root.elements.gridCharacters.disabled=!gridHasChars;
        syncPitch(root,'gridLines','gridLinePitch',bodyHeight,event);
        syncPitch(root,'gridCharacters','gridCharacterPitch',bodyWidth,event);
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
    size: values.size, orientation: values.orientation, ...sides,
    applyTo: values.applyTo, setDefault: Boolean(values.setDefault),
    gutter: Number(values.gutter) * 10, gutterPosition: values.gutterPosition || 'left',
    multiplePages:values.multiplePages, bookFoldPages:Number(values.bookFoldPages)||0, columns:Number(values.columns)||1,
    sectionType: values.sectionType,
    differentFirstPage: Boolean(values.differentFirstPage), evenAndOdd: Boolean(values.evenAndOdd),
    headerDistance: Number(values.headerDistance) * 10, footerDistance: Number(values.footerDistance) * 10,
    verticalAlign: values.verticalAlign, documentGrid: values.documentGrid,
    gridLinePitch: changedGridLines&&values.gridLinePitch ? Number(values.gridLinePitch)*25.4/72 : (layout.gridLinePitch??5.5),
    gridCharacterSpace:changedGridCharacters&&values.gridCharacterPitch ? roundPoints(Number(values.gridCharacterPitch)-10.5) : (layout.gridCharacterSpace||0),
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

const optionsSection = (title, content) => `<section class="options-section"><h3>${h(title)}</h3>${content}</section>`;
const userThemes = [['system','使用系统设置'], ['light','白色'], ['dark','深灰色']];
const customizableTabs = [
  ['home','开始'], ['insert','插入'], ['design','设计'], ['layout','布局'], ['references','引用'],
  ['mailings','邮件'], ['review','审阅'], ['view','视图'], ['help','帮助'],
];

export async function showOptions(state) {
  const prefs = { ...state.prefs };
  const defaults = {
    size: state.defaultLayout?.size || 'A4',
    orientation: state.defaultLayout?.orientation || 'portrait',
    margins: { ...marginPresets.normal, ...state.defaultLayout?.margins },
  };
  const tabVisibility = Object.fromEntries(customizableTabs.map(([key]) => [key, !prefs.hiddenRibbonTabs?.includes(key)]));
  const groups = {
    '常规': () =>
      optionsSection('用户界面选项', checkbox('自动折叠功能区(N)', 'collapsed', prefs.collapsed)) +
      optionsSection('对 Microsoft Office 进行个性化设置', field('用户名(U)', 'author', prefs.author || '作者') + field('Office 主题(T)', 'theme', prefs.theme, { options: userThemes })) +
      optionsSection('启动选项', checkbox('此应用程序启动时显示开始屏幕', 'startScreen', prefs.startScreen !== false)),
    '显示': () =>
      optionsSection('始终在屏幕上显示这些格式标记', checkbox('显示所有格式标记', 'marks', prefs.marks)) +
      optionsSection('打印选项', checkbox('打印背景颜色和图像', 'printBackground', prefs.printBackground !== false)),
    '校对': () => optionsSection('在 Word 中更正拼写和语法时', checkbox('键入时检查拼写', 'spellcheck', prefs.spellcheck !== false)),
    '保存': () =>
      optionsSection('保存文档', checkbox('自动保存已保存的文档', 'autosave', prefs.autosave) +
        checkbox('使用键盘快捷方式打开或保存文件时不显示 Backstage', 'skipBackstage', prefs.skipBackstage)),
    '版式': () =>
      optionsSection('新建文档的页面设置', field('纸张大小', 'layout-size', defaults.size, { options: Object.keys(paperSizes) }) +
        field('纸张方向', 'layout-orientation', defaults.orientation, { options: [['portrait', '纵向'], ['landscape', '横向']] }) +
        [['上','top'], ['下','bottom'], ['左','left'], ['右','right']].map(([label,key]) => numberField(`${label}边距（厘米）`, `layout-${key}`, defaults.margins[key] / 10, 0.4, 20)).join('')),
    '语言': () => optionsSection('Office 创作语言和校对', field('校对语言', 'language', prefs.language, { options: Object.entries(languageLabels) })),
    '辅助功能': () => optionsSection('辅助功能选项', checkbox('减少界面动画', 'reduceMotion', prefs.reduceMotion)),
    '高级': () =>
      optionsSection('显示', numberField('默认缩放比例 (%)', 'zoom', prefs.zoom, 40, 200, 5) +
        checkbox('显示标尺', 'ruler', prefs.ruler) + checkbox('显示网格线', 'grid', prefs.grid) + checkbox('显示导航窗格', 'navigation', prefs.navigation)),
    '自定义功能区': () =>
      optionsSection('自定义功能区　主选项卡', customizableTabs.map(([key,label]) => checkbox(label, `ribbon-${key}`, tabVisibility[key])).join('') +
        checkbox('开发工具', 'developer', prefs.developer)),
    '快速访问工具栏': () =>
      optionsSection('自定义快速访问工具栏', checkbox('新建', 'quickNew', prefs.quickNew) + checkbox('打开', 'quickOpen', prefs.quickOpen) +
        checkbox('快速打印', 'quickPrint', prefs.quickPrint) + checkbox('撤消和恢复', 'quickUndo', prefs.quickUndo !== false)),
  };
  const names = Object.keys(groups);
  let current = names[0];
  function capture(root) {
    for (const input of root.querySelectorAll('[name]')) {
      if (!input.validity.valid) continue;
      if (input.name.startsWith('ribbon-')) tabVisibility[input.name.slice(7)] = input.checked;
      else if (input.name === 'layout-size') defaults.size = input.value;
      else if (input.name === 'layout-orientation') defaults.orientation = input.value;
      else if (input.name.startsWith('layout-')) defaults.margins[input.name.slice(7)] = Number(input.value) * 10;
      else prefs[input.name] = input.type === 'checkbox' ? input.checked : input.type === 'number' ? Number(input.value) : input.value;
    }
  }
  const result = await dialog('Word 选项', `<div class="dialog-split"><nav class="option-list" aria-label="Word 选项类别">${names.map((name,index) =>
    `${['自定义功能区'].includes(name) ? '<div class="options-divider"></div>' : ''}<button type="button" data-option="${index}">${name}</button>`).join('')}</nav><div class="option-body"></div></div>`, {
    className: 'office-native-dialog options-dialog',
    setup(root) {
      const box = $('.option-body', root);
      const draw = () => {
        box.innerHTML = `<p class="options-description">使用 Word 时采用的${current}选项。</p>${groups[current]()}`;
        for (const button of root.querySelectorAll('[data-option]')) button.classList.toggle('active', names[Number(button.dataset.option)] === current);
      };
      $('.option-list',root).onclick = event => {
        const button = event.target.closest('[data-option]');
        if (!button) return;
        capture(box);
        current = names[Number(button.dataset.option)];
        draw();
      };
      root.onsubmit = () => capture(box);
      draw();
    }
  });
  if (!result) return null;
  return {
    ...prefs,
    defaultLayout: { ...state.defaultLayout, ...defaults },
    hiddenRibbonTabs: customizableTabs.filter(([key]) => !tabVisibility[key]).map(([key]) => key),
  };
}
