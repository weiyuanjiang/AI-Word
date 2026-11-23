import { TextSelection } from '@tiptap/pm/state';
import { checkbox, dialog, field } from './dialogs.js';
import { paragraph, textNode } from './model.js';
import { evaluateWordTableFormula, isWordTableFormula, wordTableFormulaContext } from './word-table-formulas.js';
import { numberingPresets } from './list-presets.js';

const captionLabels = ['图','表','公式'];
const styles = [['ARABIC','1, 2, 3, …'],['ROMAN','I, II, III, …'],['roman','i, ii, iii, …'],['ALPHABETIC','A, B, C, …'],['alphabetic','a, b, c, …']];
const formats = ['yyyy-MM-dd','yyyy/M/d','yyyy年M月d日','M月d日','HH:mm','HH:mm:ss','yyyy-MM-dd HH:mm'];
const kinds = [['DATE','DATE（日期）'],['TIME','TIME（时间）'],['TITLE','TITLE（标题）'],['AUTHOR','AUTHOR（作者）'],['FILENAME','FILENAME（文件名）']];
/** @brief 插入编号窗口的本机列表，按显示顺序保存各编号格式。 */
const insertedNumberStyles=[
  ['ARABIC','1, 2, 3, …'],['ALPHABETIC','A, B, C, …'],['alphabetic','a, b, c, …'],
  ['ROMAN','I, II, III, …'],['roman','i, ii, iii, …'],['stems','甲, 乙, 丙 …'],['branches','子, 丑, 寅 …'],
  ['financial','壹, 贰, 叁 …'],['chinese','一, 二, 三 (简)…'],['period','⒈, ⒉, ⒊ …'],
  ['parentheses','⑴, ⑵, ⑶ …'],['circled','①, ②, ③ …'],['chineseParentheses','㈠, ㈡, ㈢ …'],['default','使用默认编号'],
];
/** @brief 封闭字形编号按本机可用的字形数和递增起点记录。 */
const insertedNumberSets={stems:'甲乙丙丁戊己庚辛壬癸',branches:'子丑寅卯辰巳午未申酉戌亥'};
const insertedNumberRanges={period:[0x2488,20],parentheses:[0x2474,20],circled:[0x2460,10],chineseParentheses:[0x3220,10]};

function datetime(date, format) {
  const pad = value=>String(value).padStart(2,'0');
  const parts = {
    yyyy:String(date.getFullYear()),MM:pad(date.getMonth()+1),M:String(date.getMonth()+1),dd:pad(date.getDate()),d:String(date.getDate()),
    HH:pad(date.getHours()),mm:pad(date.getMinutes()),ss:pad(date.getSeconds()),
  };
  return format.replace(/yyyy|MM|dd|HH|mm|ss|M|d/g,token=>parts[token]);
}

/**
 * @brief 转换 Word 的阿拉伯数字、重复字母和罗马数字编号。
 * @param {number} number 正整数编号。
 * @param {string} format Word 编号格式及其大小写。
 * @returns {string} 对应编号文本。
 */
function ordinal(number, format) {
  /// 字母格式在 Z 后使用 AA、BB 等重复字母，序列域和插入编号共用此规则。
  if (format.toUpperCase()==='ARABIC') return String(number);
  let value = '';
  if (format.toUpperCase()==='ALPHABETIC') {
    const digit = (number-1) % 26;
    value=String.fromCharCode(65+digit).repeat(Math.ceil(number/26));
  } else if (format.toUpperCase()==='ROMAN') {
    for (const [amount,symbol] of [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']]) {
      value+=symbol.repeat(Math.floor(number/amount));
      number%=amount;
    }
  }
  return format===format.toLowerCase()?value.toLowerCase():value;
}

/**
 * @brief 生成普通简体或财务大写的中文编号。
 * @param {number} number 正整数编号。
 * @param {boolean} financial 使用财务大写格式时为真。
 * @returns {string} 含进位和必要零位的中文编号。
 */
function chineseOrdinal(number,financial) {
  /// 每四位数字作为一个组，每组单独处理千百十位和省略的零位。
  const digits=financial?'零壹贰叁肆伍陆柒捌玖':'零一二三四五六七八九';
  const units=financial?['','拾','佰','仟']:['','十','百','千'];
  const groups=String(number).match(/\d{1,4}(?=(?:\d{4})*$)/g);
  let result='';
  let zero=false;
  for (const [index,group] of groups.entries()) {
    if (!Number(group)) { zero=Boolean(result); continue; }
    const raw=String(Number(group));
    if (result&&(zero||raw.length<4)) result+=digits[0];
    zero=false;
    for (const [position,char] of [...raw].entries()) {
      const digit=Number(char), power=raw.length-position-1;
      if (!digit) { zero=Boolean(result); continue; }
      if (zero) result+=digits[0];
      zero=false;
      const shortTen=!financial&&!result&&digit===1&&power===1;
      result+=(shortTen?'':digits[digit])+units[power];
    }
    result+=['','万','亿'][groups.length-index-1];
    zero=false;
  }
  return result;
}

/**
 * @brief 获取所选编号类型允许的最大全数字。
 * @param {string} format 本机编号类型。
 * @returns {number} 正整数上限。
 */
function insertedNumberLimit(format) {
  /// 封闭样式按字符数量限定，罗马和重复字母按各自的编号取值范围限定。
  const ordinalLimits={ROMAN:3999,ALPHABETIC:32767};
  return insertedNumberSets[format]?.length??insertedNumberRanges[format]?.[1]??ordinalLimits[format.toUpperCase()]??999999999;
}

/**
 * @brief 校验并格式化“编号”窗口中提供的数字与类型。
 * @param {string} text 输入窗口的值。
 * @param {string} format 选中的本地编号类型。
 * @returns {string|null} 有效的编号文字。
 */
function insertedNumber(text,format) {
  /// 每种封闭字符格式使用实际字符范围，序号不越出对应的字形块。
  const value=text.normalize('NFKC').trim();
  if (!/^\d{1,9}$/.test(value)) return null;
  const number=Number(value);
  if (!number||number>insertedNumberLimit(format)) return null;
  if (insertedNumberSets[format]) return insertedNumberSets[format][number-1];
  const range=insertedNumberRanges[format];
  if (range) return String.fromCodePoint(range[0]+number-1);
  if (format==='financial'||format==='chinese') return chineseOrdinal(number,format==='financial');
  return ordinal(number,format);
}

function evaluated(instruction, state, sequences, date) {
  const code = instruction.trim();
  const sequence = /^SEQ\s+(?:"([^"]+)"|([^\s\\]+))(?:\s+\\\*\s+(ARABIC|ROMAN|ALPHABETIC))?$/i.exec(code);
  if (sequence) {
    const label=(sequence[1]||sequence[2]).toLocaleLowerCase();
    const counter=(sequences.get(label)||0)+1;
    sequences.set(label,counter);
    return ordinal(counter,sequence[3]||'ARABIC');
  }
  const dateCode = /^(DATE|TIME)(?:\s+\\@\s+"([^"]+)")?$/i.exec(code);
  if (dateCode) {
    const format=dateCode[2] || (dateCode[1].toUpperCase()==='TIME'?'HH:mm':'yyyy年M月d日');
    return formats.includes(format)?datetime(date,format):null;
  }
  if (/^TITLE$/i.test(code)) return state.document.title;
  if (/^AUTHOR$/i.test(code)) return state.prefs.author || '作者';
  if (/^FILENAME(?:\s+\\p)?$/i.test(code)) {
    const path=state.document.path || state.document.source;
    return path ? (/\\p$/i.test(code)?path:path.split(/[\\/]/).at(-1)) : state.document.title;
  }
  return null;
}

function codeName(label) {
  return /^[\p{L}_][\p{L}\p{N}_]*$/u.test(label)?label:`"${label.replace(/["\\]/g,'')}"`;
}

function fieldNode(instruction, value = '') {
  return {type:'wordField',attrs:{instruction,value}};
}

export function shownText(node) {
  return node.textBetween(0,node.content.size,'\n',leaf=>leaf.type.name==='wordField'?leaf.attrs.value:leaf.type.name==='mergeField'?`«${leaf.attrs.name}»`:'');
}

function refreshFields(editor,state,wholeDocument) {
  const transaction=editor.state.tr.setMeta('skipRevision',true);
  const {from,to,empty}=transaction.selection;
  const sequences=new Map(), date=new Date();
  let found=0;
  transaction.doc.descendants((node,pos)=>{
    if (node.type.name!=='wordField') return;
    /// 表格计算域需要使用当次事务中的文档位置和引用关系。
    const value=isWordTableFormula(node.attrs.instruction)?
      evaluateWordTableFormula(transaction.doc,pos,node.attrs.instruction):evaluated(node.attrs.instruction,state,sequences,date);
    if (value===null) return;
    if (!wholeDocument && !empty && (pos>=to || pos+node.nodeSize<=from)) return;
    found++;
    if (node.attrs.value!==value) transaction.setNodeMarkup(pos,undefined,{...node.attrs,value});
  });
  if (transaction.docChanged) editor.view.dispatch(transaction);
  return found;
}

function paragraphBoundary(editor, above) {
  const {selection}=editor.state;
  if (selection.node?.type.name==='table') return above?selection.from:selection.to;
  const {$from}=selection;
  for (let depth=1; depth<=$from.depth; depth++) {
    const node=$from.node(depth);
    if (node.type.name==='table' || node.isTextblock) return above?$from.before(depth):$from.after(depth);
  }
  return selection.from;
}

export function fieldActions(app) {
  const {state}=app;
  const insertField = (editor,instruction) => {
    const initial=evaluated(instruction,state,new Map(),new Date()) || '';
    editor.chain().focus().insertContent(fieldNode(instruction,initial)).run();
  };
  return {
    /** @brief 通过 Word 的编号窗口将选中的编号形式作为正文插入。 */
    async insertNumber() {
      /// 记录源编辑器及当前列表编号格式，窗口关闭后只写回同一文档。
      const editor=app.editor;
      if (!app.isEditable()) return;
      const listFormat=numberingPresets[editor.getAttributes('orderedList').numberStyle]?.format;
      const fallback=({
        upperLetter:'ALPHABETIC',lowerLetter:'alphabetic',upperRoman:'ROMAN',lowerRoman:'roman',chineseCounting:'chinese',
      })[listFormat]||'ARABIC';
      /// 默认样式随当前编号列表，普通正文沿用常规数字格式。
      const selectedFormat=format=>format==='default'?fallback:format;
      const result=await dialog('编号',field('编号(N)','number','',{required:true})+
        field('编号类型(T)','format','ARABIC',{options:insertedNumberStyles,rows:6}),{
        className:'office-native-dialog word-insert-number-dialog',
        setup(form) {
          /// 输入值和样式变化时清除上一次验证消息，按确定时校验双方。
          const input=form.elements.number;
          input.inputMode='numeric';
          input.maxLength=9;
          input.focus();
          form.oninput=()=>input.setCustomValidity('');
          form.onsubmit=event=>{
            const format=selectedFormat(form.elements.format.value);
            if (insertedNumber(input.value,format)!==null) return;
            event.preventDefault();
            input.setCustomValidity(`数字必须介于 1 和 ${insertedNumberLimit(format)} 之间。`);
            input.reportValidity();
          };
        },
      });
      if (!result||app.editor!==editor||!app.isEditable()) return;
      const text=insertedNumber(result.number,selectedFormat(result.format));
      if (text!=null) editor.chain().focus().insertContent(textNode(text)).run();
    },
    /** @brief 用原生计算域将当前表格公式插入到单元格。 */
    tableFormula: async () => {
      const editor=app.editor;
      if (!app.isEditable()) return;
      const {from,node}=editor.state.selection;
      const source=editor.state.doc;
      const context=wordTableFormulaContext(source,from);
      if (!context) return;
      /// Word 的表格公式默认从上方或左方的记录汇总。
      const existing=node?.type.name==='wordField'&&isWordTableFormula(node.attrs.instruction)?node.attrs.instruction:'';
      const [expression,pattern]=existing.split(/\s+\\#\s+/);
      const value=expression||'='+((context.top>0||context.left===0)?'SUM(ABOVE)':'SUM(LEFT)');
      const result=await dialog('公式',field('公式(F)','expression',value,{required:true})+
        field('数字格式(N)','numberFormat',pattern?.replace(/^"|"$/g,'')||'')+
        field('粘贴函数(P)','calculation','',{options:[['',''],...['SUM','AVERAGE','COUNT','MIN','MAX','PRODUCT','ROUND','IF'].map(name=>[name,name])] }),
        {className:'office-native-dialog word-table-formula-dialog',setup(form) {
          /// 按选择插入函数模板并保持手动输入焦点。
          const input=form.elements.expression;
          form.elements.calculation.addEventListener('change',event=>{
            if (!event.target.value) return;
            input.value='='+event.target.value+'(ABOVE)';
            input.setCustomValidity('');
            input.focus();
          });
          input.addEventListener('input',()=>input.setCustomValidity(''));
          form.elements.numberFormat.addEventListener('input',()=>input.setCustomValidity(''));
          form.onsubmit=event=>{
            const instruction=tableCode(input.value,form.elements.numberFormat.value);
            if (evaluateWordTableFormula(source,from,instruction)!==null) return;
            event.preventDefault();
            event.stopImmediatePropagation();
            input.setCustomValidity('请检查公式、引用范围和数字格式。');
            input.reportValidity();
          };
        }});
      if (!result || editor!==app.editor || source!==editor.state.doc || !app.isEditable()) return;
      const instruction=tableCode(result.expression,result.numberFormat);
      const calculated=evaluateWordTableFormula(source,from,instruction);
      if (calculated!==null) editor.chain().focus().insertContent(fieldNode(instruction,calculated)).run();
    },
    wordFieldDialog: async () => {
      if (!app.isEditable()) return;
      const editor=app.editor;
      const result=await dialog('域',field('域名','name','DATE',{options:kinds})+
        `<fieldset><legend>域属性</legend>${field('日期或时间格式','format','yyyy年M月d日',{options:formats})}${checkbox('添加路径到文件名','fullPath',false)}</fieldset>`,{
        setup(form) {
          const update=()=>{
            form.elements.format.disabled=!['DATE','TIME'].includes(form.elements.name.value);
            form.elements.fullPath.disabled=form.elements.name.value!=='FILENAME';
          };
          form.elements.name.addEventListener('change',()=>{
            if (form.elements.name.value==='TIME') form.elements.format.value='HH:mm';
            if (form.elements.name.value==='DATE') form.elements.format.value='yyyy年M月d日';
            update();
          });
          update();
        },
      });
      if (!result || editor!==app.editor || !app.isEditable() || !kinds.some(([name])=>name===result.name)) return;
      const dateFormat = ['DATE','TIME'].includes(result.name) && formats.includes(result.format) ? ` \\@ "${result.format}"` : '';
      insertField(editor,`${result.name}${dateFormat}${result.fullPath?' \\p':''}`);
    },
    insertWordDate: () => { if (app.isEditable()) insertField(app.editor,'DATE \\@ "yyyy年M月d日"'); },
    insertWordTime: () => { if (app.isEditable()) insertField(app.editor,'TIME \\@ "HH:mm"'); },
    updateWordFields: () => {
      if (!app.isEditable()) return;
      const found=refreshFields(app.editor,state,false);
      if (found) app.notify(`已更新 ${found} 个域。`);
    },
    dateTime: async () => {
      if (!app.isEditable()) return;
      const editor=app.editor, date=new Date();
      const result=await dialog('日期和时间',field('可用格式','format','yyyy年M月d日',{options:formats.map(format=>[format,datetime(date,format)])})+checkbox('自动更新','dynamic',false));
      if (!result || editor!==app.editor || !app.isEditable() || !formats.includes(result.format)) return;
      if (result.dynamic) insertField(editor,`${result.format.startsWith('HH')?'TIME':'DATE'} \\@ "${result.format}"`);
      else editor.chain().focus().insertContent(textNode(datetime(date,result.format))).run();
    },
    caption: async () => {
      if (!app.isEditable()) return;
      const editor=app.editor;
      const inTable=editor.isActive('table');
      const labels=[...captionLabels.map(label=>[label,label]),['custom','自定义标签']];
      const controls=field('题注文字','caption','')+field('标签','label',inTable?'表':'图',{options:labels})+field('新建标签','custom','')+
        field('位置','position',inTable?'above':'below',{options:[['above','所选项目上方'],['below','所选项目下方']]})+
        field('编号格式','style','ARABIC',{options:styles})+checkbox('题注中不包含标签','excludeLabel',false);
      const result=await dialog('题注',controls,{
        setup(form) {
          const update=()=>{
            const custom=form.elements.label.value==='custom';
            form.elements.custom.disabled=!custom;
            form.elements.custom.required=custom;
          };
          form.elements.label.addEventListener('change',update);
          update();
        },
      });
      if (!result || editor!==app.editor || !app.isEditable()) return;
      const label=String(result.label==='custom'?result.custom:result.label).trim().replace(/["\\]/g,'').slice(0,64);
      if (!label || !styles.some(([style])=>style===result.style)) return;
      const position=paragraphBoundary(editor,result.position==='above');
      const content=[fieldNode(`SEQ ${codeName(label)} \\* ${result.style}`,'1')];
      if (!result.excludeLabel) content.unshift(textNode(`${label} `));
      if (result.caption.trim()) content.push(textNode(` ${result.caption.trim()}`));
      const node=editor.schema.nodeFromJSON({...paragraph('',{paragraphStyle:'caption'}),content});
      const transaction=editor.state.tr.insert(position,node);
      transaction.setSelection(TextSelection.near(transaction.doc.resolve(position+node.nodeSize-1),-1));
      editor.view.dispatch(transaction.scrollIntoView());
      editor.view.focus();
      refreshFields(editor,state,true);
    },
  };
}

/**
 * @brief 构建 Word 表格计算域的表达式和数字格式开关。
 * @param {string} expression 对话框中的公式。
 * @param {string} format 对话框中的数字格式。
 * @returns {string} 可以写回 DOCX 的域指令。
 */
function tableCode(expression,format) {
  /// 将不带开头等号的输入补全，并对数字格式保留标准双引号。
  const code=String(expression||'').trim();
  const numberFormat=String(format||'').trim().replace(/["\\]/g,'');
  return (isWordTableFormula(code)?code:'='+code)+(numberFormat?' \\# "'+numberFormat+'"':'');
}
