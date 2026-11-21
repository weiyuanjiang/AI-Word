import { strFromU8, unzipSync } from 'fflate';
import { all, attr, child, elements } from './word-xml.js';

const sheetType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const packageType='http://schemas.openxmlformats.org/officeDocument/2006/relationships/package';
const imageType='http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const previewPart=/^(?:xl\/(?:workbook\.xml|_rels\/workbook\.xml\.rels|styles\.xml|sharedStrings\.xml|worksheets\/sheet\d+\.xml))$/;
const byteLimit=20*1024*1024;
const clamp=(value,min,max)=>Math.max(min,Math.min(max,value));
const nodes=(parent,name)=>elements(parent).filter(item=>item.localName===name);

export function oleSheetParts(attrs) {
  if (attrs?.linked || attrs?.programId?.toLowerCase()!=='excel.sheet.12') return null;
  const record=attrs.nativeDrawing;
  const payload=record?.references?.find(ref=>ref.type===packageType&&!ref.external&&Number.isInteger(ref.asset));
  const preview=record?.references?.find(ref=>ref.type===imageType&&!ref.external&&Number.isInteger(ref.asset));
  const part=record?.assets?.[payload?.asset];
  if (part?.type!==sheetType || part.extension!=='xlsx' || !part.data) return null;
  return {record,payloadIndex:payload.asset,previewIndex:preview?.asset,workbook:part};
}

const unbase64=source=>Uint8Array.from(atob(source),character=>character.charCodeAt(0));

function worksheetParts(encoded) {
  if (encoded.length>Math.ceil(byteLimit/3)*4) return null;
  let expanded=0;
  const parts=unzipSync(unbase64(encoded),{filter(entry){
    if (!previewPart.test(entry.name)) return false;
    expanded+=entry.originalSize;
    if (expanded>byteLimit) throw new Error('工作表预览过大');
    return true;
  }});
  const parser=new DOMParser();
  const read=part=>{
    if (!parts[part]) return null;
    const xml=strFromU8(parts[part]);
    if (/<!DOCTYPE|<!ENTITY/i.test(xml)) return null;
    const root=parser.parseFromString(xml,'application/xml').documentElement;
    return root?.localName==='parsererror'?null:root;
  };
  const workbook=read('xl/workbook.xml');
  const sheets=nodes(child(workbook,'sheets'),'sheet');
  const active=Number(attr(child(child(workbook,'bookViews'),'workbookView'),'activeTab'))||0;
  const sheet=sheets[active]||sheets[0];
  const key=attr(sheet,'id');
  const relations=elements(read('xl/_rels/workbook.xml.rels'));
  const target=attr(relations.find(rel=>attr(rel,'Id')===key),'Target')||'worksheets/sheet1.xml';
  const sheetPart=target.startsWith('/')?target.slice(1):'xl/'+target;
  return {sheet:read(sheetPart),styles:read('xl/styles.xml'),strings:read('xl/sharedStrings.xml')};
}

function coordinate(source) {
  const match=/^\$?([A-Z]{1,3})\$?(\d{1,7})$/i.exec(source||'');
  if (!match) return null;
  let col=0;
  for (const char of match[1].toUpperCase()) col=col*26+char.charCodeAt(0)-64;
  return {col:col-1,row:Number(match[2])-1};
}

const fontColor = (node, fallback) => {
  const color=attr(node,'rgb');
  return /^[a-f\d]{8}$/i.test(color||'')?'#'+color.slice(2):fallback;
};

function rasterSheet(sheet,style,strings,width,height) {
  if (!sheet) return '';
  const canvas=document.createElement('canvas');
  canvas.width=clamp(Math.floor(width*2),160,1400);
  canvas.height=clamp(Math.floor(height*2),90,1000);
  const context=canvas.getContext('2d');
  const w=canvas.width,h=canvas.height;
  const dimension=(attr(child(sheet,'dimension'),'ref')||'A1:C4').split(':');
  const first=coordinate(dimension[0])||{col:0,row:0};
  const last=coordinate(dimension.at(-1))||first;
  const rows=clamp(last.row-first.row+1,2,14);
  const cols=clamp(last.col-first.col+1,2,12);
  const cellW=w/cols,cellH=h/rows;
  const cells=new Map();
  const visibleStrings=nodes(strings,'si');
  const formats=nodes(child(style,'cellXfs'),'xf');
  const fonts=nodes(child(style,'fonts'),'font');
  const fills=nodes(child(style,'fills'),'fill');
  const position=(row,col)=>row*cols+col;
  for (const row of nodes(child(sheet,'sheetData'),'row')) {
    const rowIndex=Number(attr(row,'r'))-1-first.row;
    if (rowIndex<0||rowIndex>=rows) continue;
    for (const item of nodes(row,'c')) {
      const point=coordinate(attr(item,'r'));
      if (!point || point.col<first.col || point.col>=first.col+cols) continue;
      cells.set(position(rowIndex,point.col-first.col),item);
    }
  }
  const merged=new Map(), covered=new Set();
  for (const merge of nodes(child(sheet,'mergeCells'),'mergeCell')) {
    const [from,to]=(attr(merge,'ref')||'').split(':').map(coordinate);
    if (!from||!to||from.row<first.row||from.col<first.col) continue;
    const row=from.row-first.row,col=from.col-first.col;
    if (row>=rows||col>=cols||to.row<from.row||to.col<from.col) continue;
    const bottom=Math.min(rows-1,to.row-first.row),right=Math.min(cols-1,to.col-first.col);
    merged.set(position(row,col),{width:(right-col+1)*cellW,height:(bottom-row+1)*cellH});
    for (let y=row;y<=bottom;y++) for (let x=col;x<=right;x++) if (y!==row||x!==col) covered.add(position(y,x));
  }
  context.fillStyle='#ffffff';
  context.fillRect(0,0,w,h);
  context.strokeStyle='#dddddd';
  context.lineWidth=1;
  context.textBaseline='middle';
  const size=clamp(cellH*.57,9,24);
  const textOf=node=>all(node,'t').map(t=>t.textContent).join('');
  for (let row=0;row<rows;row++) {
    for (let col=0;col<cols;col++) {
      const index=position(row,col);
      if (covered.has(index)) continue;
      const x=col*cellW,y=row*cellH,box=merged.get(index)||{width:cellW,height:cellH};
      const cell=cells.get(index);
      const format=formats[Number(attr(cell,'s'))||0];
      const fill=fills[Number(attr(format,'fillId'))||0];
      const font=fonts[Number(attr(format,'fontId'))||0];
      const pattern=child(fill,'patternFill');
      if (attr(pattern,'patternType')==='solid') {
        context.fillStyle=fontColor(child(pattern,'fgColor'),'#e8eeea');
        context.fillRect(x,y,box.width,box.height);
      }
      context.strokeRect(x+.5,y+.5,box.width,box.height);
      if (!cell) continue;
      const raw=child(cell,'v')?.textContent||'';
      const type=attr(cell,'t');
      const value=(type==='s'?textOf(visibleStrings[Number(raw)]):type==='inlineStr'?textOf(child(cell,'is')):
        type==='b'?(raw==='1'?'TRUE':'FALSE'):raw).trim().slice(0,140);
      context.font=(child(font,'b')?'bold ':'')+size+'px Calibri, Arial, sans-serif';
      context.fillStyle=fontColor(child(font,'color'),'#171717');
      const align=attr(child(format,'alignment'),'horizontal');
      context.textAlign=align==='center'?'center':align==='right'||(!type&&raw!==''&&Number.isFinite(Number(raw)))?'right':'left';
      const edge=context.textAlign==='center'?x+box.width/2:context.textAlign==='right'?x+box.width-5:x+5;
      context.fillText(value,edge,y+box.height/2,Math.max(1,box.width-10));
    }
  }
  return canvas.toDataURL('image/png');
}

export function worksheetPreview(attrs) {
  try {
    const parts=oleSheetParts(attrs);
    if (!parts) return '';
    const {sheet,styles,strings}=worksheetParts(parts.workbook.data)||{};
    return rasterSheet(sheet,styles,strings,Number(attrs.width)||240,Number(attrs.height)||112);
  } catch { return ''; }
}

export function mergeWorksheet(source, edited) {
  const before=oleSheetParts(source),after=oleSheetParts(edited);
  if (!before||!after) return null;
  const icon=/\bDrawAspect=["']Icon["']/i.test(before.record.markup);
  const fresh=after.record.assets[after.previewIndex];
  if (!icon && (before.previewIndex==null||!fresh?.data)) return null;
  const nativeDrawing={...before.record,assets:before.record.assets.map((asset,index)=>{
    if (index===before.payloadIndex) return {...asset,data:after.workbook.data};
    if (!icon&&index===before.previewIndex) return {...asset,type:fresh.type,extension:fresh.extension,data:fresh.data};
    return asset;
  })};
  const next={...source,nativeDrawing};
  if (!icon) next.preview=edited.preview||worksheetPreview(next);
  return next;
}

export function insertWorksheetPreview(attrs) {
  const parts=oleSheetParts(attrs);
  const preview=worksheetPreview(attrs);
  if (!parts||!preview||parts.previewIndex==null) return attrs;
  return {...attrs,preview,nativeDrawing:{...parts.record,assets:parts.record.assets.map((asset,index)=>
    index===parts.previewIndex?{...asset,data:preview.split(',')[1]}:asset)}};
}
