import { Fragment } from '@tiptap/pm/model';
import { TextSelection } from '@tiptap/pm/state';
import { CellSelection, isInTable, selectedRect } from '@tiptap/pm/tables';
import { checkbox, choice, dialog, field, prompt } from './dialogs.js';
import { clamp, colorIsValid } from './model.js';
import { defaultCellMargins, sides, textDirections, verticalAlignments } from './table-formatting.js';
import './table-tools.css';

const zoomPixels = 96 / 2.54;
const centimeters = pixels => Number((pixels / zoomPixels).toFixed(2));
const pixels = amount => Math.round(Number(amount) * zoomPixels);
const sizeInput = { type: 'number', min: 0, max: 63.5, step: .01 };
const tableAlignments = [['left','左对齐'],['center','居中'],['right','右对齐']];
const cellAlignments = [['top','顶端对齐'],['center','居中'],['bottom','底端对齐']];
const heightRules = [['atLeast','最小值'],['exact','固定值']];
const delimiters = [['tab','制表符'],['comma','逗号'],['paragraph','段落标记'],['other','其他字符']];
const marginLabels = { top:'上', right:'右', bottom:'下', left:'左' };

function tableContext(editor) {
  if (!editor || !isInTable(editor.state)) return null;
  const selected = selectedRect(editor.state);
  const { table, tableStart, map } = selected;
  const positions = [];
  table.forEach((_row, offset) => positions.push(tableStart + offset));
  return { ...selected, positions, cells: [...new Set(map.map)].map(pos => ({ pos, ...map.findCell(pos) })) };
}

function tableCells(context, rectangle = context) {
  return context.cells.filter(cell => cell.left < rectangle.right && cell.right > rectangle.left && cell.top < rectangle.bottom && cell.bottom > rectangle.top);
}

function updateCells(transaction, context, attrs, rectangle = context) {
  for (const cell of tableCells(context, rectangle)) {
    const pos = context.tableStart + cell.pos;
    const node = transaction.doc.nodeAt(pos);
    if (node) transaction.setNodeMarkup(pos, undefined, { ...node.attrs, ...attrs });
  }
}

function updateRows(transaction, context, getAttributes, from = context.top, to = context.bottom) {
  for (let index = from; index < to; index++) {
    const pos = context.positions[index];
    const row = transaction.doc.nodeAt(pos);
    transaction.setNodeMarkup(pos, undefined, { ...row.attrs, ...getAttributes(row, index) });
  }
}

function writeColumns(transaction, context, widths) {
  for (const cell of context.cells) {
    const pos = context.tableStart + cell.pos;
    const node = transaction.doc.nodeAt(pos);
    const values = Array.from({ length: node.attrs.colspan }, (_, index) => widths.get(cell.left + index) ?? node.attrs.colwidth?.[index] ?? 0);
    if (!values.some(Boolean) && !node.attrs.colwidth) continue;
    transaction.setNodeMarkup(pos, undefined, { ...node.attrs, colwidth: values.some(Boolean) ? values : null });
  }
}

function measureColumn(editor, context, column) {
  const cell = context.cells.find(item => item.left <= column && item.right > column);
  if (!cell) return 75;
  const pos = context.tableStart + cell.pos;
  const element = editor.view.nodeDOM(pos);
  const node = editor.state.doc.nodeAt(pos);
  return node.attrs.colwidth?.[column - cell.left] || Math.round((element?.offsetWidth || 75) / (cell.right - cell.left));
}

function commit(editor, transaction, focus = true) {
  if (transaction.docChanged || transaction.selectionSet) editor.view.dispatch(transaction.scrollIntoView());
  if (focus) editor.view.focus();
}

function tabbedBody(panels) {
  const controls = panels.map(([title], index) => `<button type="button" role="tab" data-table-tab="${index}" aria-selected="${index===0}" aria-controls="table-props-panel-${index}">${title}</button>`).join('');
  const content = panels.map(([title, body], index) => `<section id="table-props-panel-${index}" role="tabpanel" aria-label="${title}" ${index===0?'':'hidden'}>${body}</section>`).join('');
  return `<div class="word-table-settings"><div class="word-table-properties-tabs" role="tablist">${controls}</div>${content}</div>`;
}

function marginFields(margins, prefix) {
  return sides.map(side => field(`${marginLabels[side]}（厘米）`, `${prefix}${side}`, centimeters(margins[side]), sizeInput)).join('');
}

function installTabs(form, changed) {
  const root = form.querySelector('.word-table-settings');
  const tabs = Array.from(root.querySelectorAll('[role=tab]'));
  const panels = Array.from(root.querySelectorAll('[role=tabpanel]'));
  const activate = index => {
    tabs.forEach((tab, tabIndex) => {
      tab.setAttribute('aria-selected', String(tabIndex === index));
      tab.tabIndex = tabIndex === index ? 0 : -1;
      panels[tabIndex].hidden = tabIndex !== index;
    });
  };
  root.addEventListener('click', event => {
    const index = event.target.closest('[data-table-tab]')?.dataset.tableTab;
    if (index !== undefined) activate(Number(index));
  });
  root.addEventListener('keydown', event => {
    const index = tabs.indexOf(event.target);
    if (index < 0 || !['ArrowLeft','ArrowRight','Home','End'].includes(event.key)) return;
    event.preventDefault();
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? tabs.length - 1 : (index + (event.key === 'ArrowLeft' ? -1 : 1) + tabs.length) % tabs.length;
    activate(next);
    tabs[next].focus();
  });
  for (const eventName of ['input','change']) root.addEventListener(eventName, event => {
    if (event.target.name) changed.add(event.target.name);
  });
  activate(0);
}

async function tableProperties(editor, context) {
  const { table, map, top, left, tableStart } = context;
  const attrs = table.attrs;
  const row = table.child(top);
  const first = editor.state.doc.nodeAt(tableStart + map.map[top * map.width + left]);
  const width = attrs.preferredWidth;
  const tableMargins = {...defaultCellMargins,...attrs.cellMargins};
  const cellMargins = {...tableMargins,...first.attrs.cellMargins};
  const columnWidth = centimeters(measureColumn(editor, context, left));
  const cellWidth = centimeters(Array.from({ length: first.attrs.colspan }, (_, index) => measureColumn(editor, context, left + index)).reduce((sum, value) => sum + value, 0));
  const panels = [
    ['表格', `<fieldset><legend>大小</legend>${checkbox('指定宽度','setWidth',Boolean(width))}${field('首选宽度','width',width?.unit==='pct'?width.value:centimeters(width?.value??240),{ ...sizeInput,max:100 })}${field('度量单位','widthUnit',width?.unit||'px',{ options:[['px','厘米'],['pct','百分比']] })}</fieldset>
      <fieldset><legend>对齐方式</legend>${field('表格对齐','alignment',attrs.alignment||'left',{options:tableAlignments})}${field('左缩进（厘米）','indent',centimeters(attrs.indent||0),sizeInput)}</fieldset>
      <details><summary>选项…</summary><fieldset><legend>默认单元格边距</legend>${marginFields(tableMargins,'tableMargin-')}${checkbox('自动重调尺寸以适应内容','autoFit',attrs.layout==='autofit')}</fieldset></details>`],
    ['行', `<fieldset><legend>大小</legend>${checkbox('指定高度','setRowHeight',row.attrs.rowHeight!=null)}${field('高度（厘米）','rowHeight',centimeters(row.attrs.rowHeight||24),sizeInput)}${field('行高值是','heightRule',row.attrs.heightRule||'atLeast',{options:heightRules})}</fieldset>
      <fieldset><legend>选项</legend>${checkbox('允许跨页断行','canSplit',!row.attrs.cantSplit)}${checkbox('在各页顶端以标题行形式重复出现','repeatHeader',headerRow(row))}</fieldset>`],
    ['列', `<fieldset><legend>大小</legend>${field('首选宽度（厘米）','columnWidth',columnWidth,sizeInput)}</fieldset>`],
    ['单元格', `<fieldset><legend>大小</legend>${field('首选宽度（厘米）','cellWidth',cellWidth,sizeInput)}</fieldset><fieldset><legend>垂直对齐方式</legend>${field('垂直对齐','verticalAlign',first.attrs.verticalAlign||'top',{options:cellAlignments})}</fieldset>
      <details><summary>选项…</summary><fieldset><legend>单元格边距</legend>${checkbox('与整张表格相同','sameMargins',!first.attrs.cellMargins)}${marginFields(cellMargins,'cellMargin-')}</fieldset></details>`],
    ['可选文字', `<fieldset><legend>可选文字</legend>${field('标题','altTitle',attrs.altTitle)}${field('说明','altDescription',attrs.altDescription,{type:'textarea'})}</fieldset>`],
  ];
  const changed = new Set();
  const result = await dialog('表格属性', tabbedBody(panels), { className:'word-table-properties', setup:form=>installTabs(form,changed) });
  if (!result || !changed.size || editor.state.doc.nodeAt(tableStart-1) !== table) return;
  const transaction = editor.state.tr;
  const tableValues = {};
  if (['setWidth','width','widthUnit'].some(key=>changed.has(key))) {
    tableValues.preferredWidth = result.setWidth || !changed.has('setWidth') ? { value:result.widthUnit==='pct'?clamp(Number(result.width),1,100):Math.max(12,pixels(result.width)),unit:result.widthUnit } : null;
  }
  if (changed.has('alignment')) tableValues.alignment = result.alignment;
  if (changed.has('indent')) tableValues.indent = pixels(result.indent);
  if (changed.has('autoFit')) tableValues.layout = result.autoFit ? 'autofit' : 'fixed';
  if (sides.some(side=>changed.has(`tableMargin-${side}`))) tableValues.cellMargins = Object.fromEntries(sides.map(side=>[side,pixels(result[`tableMargin-${side}`])]));
  for (const key of ['altTitle','altDescription']) if (changed.has(key)) tableValues[key] = result[key];
  if (Object.keys(tableValues).length) transaction.setNodeMarkup(tableStart-1, undefined, {...table.attrs,...tableValues});
  const rowValues = {};
  if (['setRowHeight','rowHeight','heightRule'].some(key=>changed.has(key))) {
    rowValues.rowHeight = result.setRowHeight || !changed.has('setRowHeight') ? pixels(result.rowHeight) : null;
    rowValues.heightRule = rowValues.rowHeight===null ? null : result.heightRule;
  }
  if (changed.has('canSplit')) rowValues.cantSplit = !result.canSplit;
  if (changed.has('repeatHeader')) rowValues.repeatHeader = Boolean(result.repeatHeader);
  if (Object.keys(rowValues).length) updateRows(transaction,context,()=>rowValues);
  if (changed.has('columnWidth') || changed.has('cellWidth')) {
    const width = changed.has('cellWidth') ? Number(result.cellWidth)/first.attrs.colspan : Number(result.columnWidth);
    const values = new Map(Array.from({ length:context.right-left },(_item,index)=>[left+index,Math.max(12,pixels(width))]));
    writeColumns(transaction,context,values);
  }
  const cellValues = {};
  if (changed.has('verticalAlign')) cellValues.verticalAlign = result.verticalAlign;
  if (['sameMargins',...sides.map(side=>`cellMargin-${side}`)].some(key=>changed.has(key))) {
    cellValues.cellMargins = result.sameMargins && changed.has('sameMargins') ? null : Object.fromEntries(sides.map(side=>[side,pixels(result[`cellMargin-${side}`])]));
  }
  if (Object.keys(cellValues).length) updateCells(transaction,context,cellValues);
  commit(editor,transaction);
}

function headerRow(row) {
  return row.attrs.repeatHeader ?? (row.childCount>0 && Array.from({length:row.childCount},(_item,index)=>row.child(index)).every(cell=>cell.type.name==='tableHeader'));
}

function splitAtRow(editor, context) {
  const { table, tableStart, top, positions } = context;
  const paragraph = editor.schema.nodes.paragraph.create();
  if (top===0) {
    const transaction = editor.state.tr.insert(tableStart-1,paragraph);
    transaction.setSelection(TextSelection.create(transaction.doc,tableStart));
    commit(editor,transaction);
    return;
  }
  const continuations = [];
  const above = [], below = [];
  table.forEach((row, _offset, rowIndex) => {
    const cells = [];
    row.forEach((cell, cellOffset) => {
      const position = positions[rowIndex] - tableStart + 1 + cellOffset;
      const rect = context.map.findCell(position);
      if (rowIndex < top && rect.bottom > top) {
        cells.push({ col:rect.left, node:cell.type.create({...cell.attrs,rowspan:top-rowIndex},cell.content) });
        continuations.push({ col:rect.left, node:cell.type.create({...cell.attrs,rowspan:rect.bottom-top},paragraph) });
      } else cells.push({ col:rect.left,node:cell });
    });
    if (rowIndex === top) cells.push(...continuations);
    const nextRow = row.copy(Fragment.fromArray(cells.sort((a,b)=>a.col-b.col).map(cell=>cell.node)));
    (rowIndex < top ? above : below).push(nextRow);
  });
  const upper = table.copy(Fragment.fromArray(above));
  const lower = table.copy(Fragment.fromArray(below));
  const position = tableStart-1;
  const transaction = editor.state.tr.replaceWith(position,position+table.nodeSize,[upper,paragraph,lower]);
  transaction.setSelection(TextSelection.near(transaction.doc.resolve(position+upper.nodeSize+paragraph.nodeSize+1),1));
  commit(editor,transaction);
}

function divide(start, end, count) {
  return Array.from({ length:count+1 }, (_unused,index)=>Number((start+(end-start)*index/count).toFixed(9)));
}

function subdivideCells(editor, context, rowCount, columnCount) {
  const { table, tableStart, map } = context;
  const targets = new Set(tableCells(context).map(cell=>cell.pos));
  const rowPoints = new Set(Array.from({length:map.height+1},(_item,index)=>index));
  const colPoints = new Set(Array.from({length:map.width+1},(_item,index)=>index));
  const pieces = [];
  for (const rect of context.cells) {
    const cell = editor.state.doc.nodeAt(tableStart+rect.pos);
    if (!targets.has(rect.pos)) { pieces.push({...rect,cell}); continue; }
    const rows = divide(rect.top,rect.bottom,rowCount);
    const columns = divide(rect.left,rect.right,columnCount);
    rows.forEach(point=>rowPoints.add(point));
    columns.forEach(point=>colPoints.add(point));
    const blank = cell.type.createAndFill(cell.attrs);
    for (let row=0; row<rowCount; row++) {
      for (let col=0; col<columnCount; col++) {
        pieces.push({ top:rows[row], bottom:rows[row+1], left:columns[col], right:columns[col+1], cell:row===0&&col===0?cell:blank });
      }
    }
  }
  const rows = [...rowPoints].sort((a,b)=>a-b);
  const columns = [...colPoints].sort((a,b)=>a-b);
  if (columns.length>64) return false;
  const rowCells = rows.slice(0,-1).map(()=>[]);
  const widths = Array.from({length:map.width},(_item,col)=>measureColumn(editor,context,col));
  for (const { top,bottom,left,right,cell } of pieces) {
    const rowIndex = rows.indexOf(top);
    const colIndex = columns.indexOf(left);
    const colEnd = columns.indexOf(right);
    const colwidth = columns.slice(colIndex,colEnd).map((column,index)=>Math.round(widths[Math.floor(column)] * (columns[colIndex+index+1]-column)));
    rowCells[rowIndex].push({ col:colIndex, node:cell.type.create({...cell.attrs,colspan:colEnd-colIndex,rowspan:rows.indexOf(bottom)-rowIndex,colwidth},cell.content) });
  }
  const nextRows = rowCells.map((items,index)=>{
    const row = table.child(Math.floor(rows[index]));
    const newHeight = row.attrs.rowHeight == null ? null : row.attrs.rowHeight * (rows[index+1]-rows[index]);
    return row.type.create({ ...row.attrs,rowHeight:newHeight },items.sort((a,b)=>a.col-b.col).map(item=>item.node));
  });
  const nextTable = table.copy(Fragment.fromArray(nextRows));
  const transaction = editor.state.tr.replaceWith(tableStart-1,tableStart-1+table.nodeSize,nextTable);
  transaction.setSelection(TextSelection.near(transaction.doc.resolve(tableStart+1),1));
  commit(editor,transaction);
  return true;
}

function tableDefaultWidth(editor, context, mode) {
  const transaction = editor.state.tr;
  const { table, tableStart, map } = context;
  const columns = Array.from({length:map.width},(_item,index)=>index);
  const widths = new Map(columns.map(col=>[col,mode==='fixed'?measureColumn(editor,context,col):0]));
  writeColumns(transaction,context,widths);
  const preferredWidth = mode==='content' ? null : mode==='window' ? { value:100,unit:'pct' } : { value:[...widths.values()].reduce((sum,width)=>sum+width,0),unit:'px' };
  transaction.setNodeMarkup(tableStart-1,undefined,{...table.attrs,layout:mode==='fixed'?'fixed':'autofit',preferredWidth});
  commit(editor,transaction);
}

function tableSize(editor, context, axis, value) {
  const transaction = editor.state.tr;
  if (axis==='row') updateRows(transaction,context,()=>({rowHeight:Math.max(0,pixels(value)),heightRule:'atLeast'}));
  else writeColumns(transaction,context,new Map(Array.from({length:context.right-context.left},(_it,index)=>[context.left+index,Math.max(12,pixels(value))])));
  commit(editor,transaction);
}

function chooseCells(editor, context, direction) {
  const { map, tableStart, top, left, bottom, right } = context;
  const columns = direction==='column', rows = direction==='row', all = direction==='table'||!direction;
  const limits = { top:columns||all?0:top,left:rows||all?0:left,bottom:columns||all?map.height:bottom,right:rows||all?map.width:right };
  const anchor = tableStart+map.map[limits.top*map.width+limits.left];
  const head = tableStart+map.map[(limits.bottom-1)*map.width+limits.right-1];
  commit(editor,editor.state.tr.setSelection(CellSelection.create(editor.state.doc,anchor,head)));
}

function prioritizeCells(editor, context, verticalAlign, horizontal) {
  if (!verticalAlignments.includes(verticalAlign) || !['left','center','right'].includes(horizontal)) return;
  const transaction = editor.state.tr;
  updateCells(transaction,context,{verticalAlign});
  for (const rectangle of tableCells(context)) {
    const pos = context.tableStart+rectangle.pos;
    transaction.doc.nodeAt(pos).descendants((node,offset)=>{
      if (node.isTextblock && 'textAlign' in node.attrs) transaction.setNodeMarkup(pos+offset+1,undefined,{...node.attrs,textAlign:horizontal});
      return !node.isTextblock;
    });
  }
  commit(editor,transaction);
}

function cellSeparator(kind, value) {
  return kind==='tab'?'\t':kind==='comma'?',':kind==='other'?value:null;
}

function cellInlineContent(editor, cell) {
  const line = [];
  const schema = editor.schema;
  cell.forEach((block, _offset, index)=>{
    if (index>0 && schema.nodes.hardBreak) line.push(schema.nodes.hardBreak.create());
    if (block.isTextblock) block.forEach(node=>line.push(node));
    else if (block.textContent) line.push(schema.text(block.textContent));
  });
  return line;
}

export function tableActions(app) {
  const getEditor = () => app.isEditable() ? app.editor : null;
  const inTable = action => (...args) => {
    const editor = getEditor();
    const context = tableContext(editor);
    if (context) return action(editor,context,...args);
  };
  const updateTable = inTable((editor,context,attrs)=>commit(editor,editor.state.tr.setNodeMarkup(context.tableStart-1,undefined,{...context.table.attrs,...attrs})));
  const changeSize = axis => inTable(async(editor,context,input)=>{
    const isRow = axis==='row';
    const current = isRow ? context.table.child(context.top).attrs.rowHeight || 24 : measureColumn(editor,context,context.left);
    const value = input ?? await prompt(isRow?'表格行高':'表格列宽','尺寸（厘米）',centimeters(current),sizeInput);
    if (value!==null && value!=='' && Number.isFinite(Number(value))) tableSize(editor,context,axis,value);
  });

  const splitCells = inTable(async(editor,context)=>{
    const result = await dialog('拆分单元格',field('列数','columns',2,{...sizeInput,min:1,max:63,step:1})+field('行数','rows',1,{...sizeInput,min:1,max:100,step:1}));
    if (!result || editor.state.doc.nodeAt(context.tableStart-1)!==context.table) return;
    const rows = clamp(Number(result.rows)||1,1,100), columns = clamp(Number(result.columns)||1,1,63);
    if (rows===1 && columns===1) return;
    if (!subdivideCells(editor,context,rows,columns)) app.notify('Word 表格最多包含 63 列。');
  });

  return {
    tableDialog: async () => {
      const editor = getEditor();
      if (!editor) return;
      const context = tableContext(editor);
      if (context) return tableProperties(editor,context);
      const result = await dialog('插入表格',field('列数','columns',3,{...sizeInput,min:1,max:63,step:1})+field('行数','rows',2,{...sizeInput,min:1,max:100,step:1})+
        field('“自动调整”操作','layout','window',{options:[['fixed','固定列宽'],['content','根据内容调整表格'],['window','根据窗口调整表格']]}));
      if (!result) return;
      editor.chain().focus().insertTable({rows:clamp(Number(result.rows)||1,1,100),cols:clamp(Number(result.columns)||1,1,63),withHeaderRow:false}).run();
      const inserted = tableContext(editor);
      if (inserted) tableDefaultWidth(editor,inserted,result.layout);
    },
    selectTable: inTable(chooseCells),
    splitTable: inTable(splitAtRow),
    tableSplitCells: splitCells,
    tableGridlines: inTable((editor,context)=>updateTable({gridlines:!context.table.attrs.gridlines})),
    tableAutoFit: inTable((editor,context,mode)=>tableDefaultWidth(editor,context,mode)),
    tableRowHeight: changeSize('row'),
    tableColumnWidth: changeSize('column'),
    tableDistribute: inTable((editor,context,axis)=>{
      const transaction = editor.state.tr;
      if (axis==='rows') {
        const positions = context.positions.slice(context.top,context.bottom);
        const average = Math.round(positions.reduce((sum,pos)=>sum+(editor.view.nodeDOM(pos)?.offsetHeight||24),0)/positions.length);
        updateRows(transaction,context,()=>({rowHeight:average,heightRule:'atLeast'}));
      } else {
        const columns = Array.from({length:context.right-context.left},(_item,index)=>context.left+index);
        const average = Math.round(columns.reduce((sum,column)=>sum+measureColumn(editor,context,column),0)/columns.length);
        writeColumns(transaction,context,new Map(columns.map(col=>[col,average])));
      }
      commit(editor,transaction);
    }),
    tableRepeatHeader: inTable((editor,context)=>{
      const last = context.top===0 ? context.bottom : 1;
      const repeat = !headerRow(context.table.child(0));
      const transaction = editor.state.tr;
      updateRows(transaction,context,()=>({repeatHeader:repeat}),0,last);
      commit(editor,transaction);
    }),
    tableCellAlign: inTable((editor,context,value)=>prioritizeCells(editor,context,...String(value).split('-'))),
    tableTextDirection: inTable((editor,context,arg)=>{
      const node = editor.state.doc.nodeAt(context.tableStart + tableCells(context)[0].pos);
      const existing = node.attrs.textDirection || textDirections[0];
      const direction = textDirections.includes(arg) ? arg : textDirections[(textDirections.indexOf(existing)+1)%textDirections.length];
      const transaction = editor.state.tr;
      updateCells(transaction,context,{textDirection:direction});
      commit(editor,transaction);
    }),
    tableCellMargins: inTable(async(editor,context)=>{
      const initial = {...defaultCellMargins,...context.table.attrs.cellMargins};
      const result = await dialog('表格选项',`<fieldset><legend>默认单元格边距</legend>${marginFields(initial,'margin-')}</fieldset>`);
      if (result) updateTable({cellMargins:Object.fromEntries(sides.map(side=>[side,pixels(result[`margin-${side}`])]))});
    }),
    tableShade: inTable(async(editor,context,arg)=>{
      const value = arg ?? await prompt('底纹','填充颜色','#deeaf6',{type:'color'});
      if (value!=='none'&&!colorIsValid(value)) return;
      const transaction = editor.state.tr;
      updateCells(transaction,context,{backgroundColor:value==='none'?null:value});
      commit(editor,transaction);
    }),
    tableSort: inTable(async(editor,context)=>{
      if (context.cells.some(cell=>cell.bottom-cell.top>1 || cell.right-cell.left>1)) { app.notify('请先拆分合并的单元格再排序。'); return; }
      const columns = Array.from({length:context.map.width},(_value,index)=>[String(index),`列 ${index+1}`]);
      const result = await dialog('排序',field('主要关键字','column',String(context.left),{options:columns})+
        field('类型','kind','text',{options:[['text','文字'],['number','数字'],['date','日期']]})+
        field('顺序','direction','asc',{options:[['asc','升序'],['desc','降序']]})+checkbox('有标题行','header',headerRow(context.table.child(0))));
      if (!result || editor.state.doc.nodeAt(context.tableStart-1)!==context.table) return;
      const rows = Array.from({length:context.table.childCount},(_item,index)=>context.table.child(index));
      const header = result.header ? rows.shift() : null;
      const key = row => row.child(Number(result.column)).textContent.trim();
      const collator = new Intl.Collator('zh-CN',{numeric:true});
      const converter = result.kind==='date'?value=>Date.parse(value):Number;
      const compare = result.kind==='text' ? (a,b)=>collator.compare(a,b) : (a,b)=>(converter(a)||0)-(converter(b)||0);
      rows.sort((a,b)=>(result.direction==='desc'?-1:1)*compare(key(a),key(b)));
      if (header) rows.unshift(header);
      const transaction = editor.state.tr.replaceWith(context.tableStart,context.tableStart+context.table.content.size,rows);
      transaction.setSelection(TextSelection.near(transaction.doc.resolve(context.tableStart+1)));
      commit(editor,transaction);
    }),
    tableConvertText: inTable(async(editor,context)=>{
      const result = await dialog('将表格转换成文本',field('文字分隔符','kind','tab',{options:delimiters})+field('其他字符','custom',';'));
      if (!result || editor.state.doc.nodeAt(context.tableStart-1)!==context.table) return;
      const separator = cellSeparator(result.kind,result.custom||';');
      const paragraph = editor.schema.nodes.paragraph;
      const resultNodes = [];
      context.table.forEach(row=>{
        const line = [];
        row.forEach((cell,_offset,index)=>{
          const content = cellInlineContent(editor,cell);
          if (separator===null) resultNodes.push(paragraph.create({},content));
          else {
            if (index>0) line.push(editor.schema.text(separator));
            line.push(...content);
          }
        });
        if (separator!==null) resultNodes.push(paragraph.create({},line));
      });
      commit(editor,editor.state.tr.replaceWith(context.tableStart-1,context.tableStart-1+context.table.nodeSize,resultNodes));
    }),
    textConvertTable: async () => {
      const editor = getEditor();
      if (!editor) return;
      const { from,to } = editor.state.selection;
      const text = editor.state.doc.textBetween(from,to,'\n');
      if (!text) { app.notify('请选择要转换成表格的文本。'); return; }
      const result = await dialog('将文本转换成表格',field('文字分隔符','kind',text.includes('\t')?'tab':text.includes(',')?'comma':'paragraph',{options:delimiters})+field('其他字符','custom',';'));
      if (!result) return;
      const separator = cellSeparator(result.kind,result.custom||';');
      const rows = text.split('\n').map(line=>separator===null?[line]:line.split(separator));
      const count = Math.max(...rows.map(row=>row.length));
      if (count>63) { app.notify('Word 表格最多包含 63 列。'); return; }
      const schema = editor.schema;
      const content = rows.map(row=>schema.nodes.tableRow.create({},Array.from({length:count},(_item,index)=>schema.nodes.tableCell.create({},schema.nodes.paragraph.create({},row[index]?schema.text(row[index]):null)))));
      commit(editor,editor.state.tr.replaceRangeWith(from,to,schema.nodes.table.create({},content)));
    },
  };
}
