const { crc32, deflateSync, inflateRawSync } = require('node:zlib');

const maxWorkbookBytes = 20 * 1024 * 1024;
const maxExpandedBytes = 80 * 1024 * 1024;
const packageRels = 'http://schemas.openxmlformats.org/package/2006/relationships';
const officeRels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const sheetType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const wordType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const xmlHeader = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const xmlDecode = new TextDecoder('utf-8', { fatal:true });
const safeFormulaFunctions = new Set(('ABS AND AVERAGE AVERAGEIF AVERAGEIFS CEILING CHOOSE CONCAT CONCATENATE COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS DATE DAY DAYS EDATE EOMONTH EXACT FILTER FIND FLOOR HLOOKUP HOUR IF IFS IFERROR IFNA INDEX INT ISBLANK ISERROR ISNA ISNUMBER ISTEXT LARGE LEFT LEN LET LOWER MATCH MAX MAXIFS MEDIAN MID MIN MINIFS MINUTE MOD MONTH MROUND NOT NOW OFFSET OR PI POWER PRODUCT PROPER RAND RANDBETWEEN REPLACE REPT RIGHT ROUND ROUNDDOWN ROUNDUP SEARCH SECOND SEQUENCE SIGN SMALL SORT SQRT SUBSTITUTE SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT TEXT TEXTJOIN TIME TODAY TRANSPOSE TRIM TRUNC UNIQUE UPPER VALUE VLOOKUP WEEKDAY XLOOKUP XMATCH XOR YEAR').split(' '));

const invalid = () => { throw new Error('此工作簿包含当前嵌入编辑无法处理的内容'); };
const u16 = (bytes, offset) => bytes.readUInt16LE(offset);
const u32 = (bytes, offset) => bytes.readUInt32LE(offset);
const put16 = (bytes, offset, value) => bytes.writeUInt16LE(value, offset);
const put32 = (bytes, offset, value) => bytes.writeUInt32LE(value, offset);

function safePartName(name) {
  return /^[\w[\].+ @()/-]+$/.test(name) && !name.startsWith('/') &&
    name.split('/').filter(Boolean).every(segment => segment !== '..' && segment !== '.');
}

function validateExtras(data,offset,length) {
  const end=offset+length;
  while (offset<end) {
    // Office uses A220 local padding in its workbook ZIP entries.
    if (offset+4>end || ![0x000a,0x5455,0xa220].includes(u16(data,offset))) invalid();
    offset+=4+u16(data,offset+2);
  }
  if (offset!==end) invalid();
}

function readOfficeArchive(input) {
  const data = Buffer.from(input);
  if (data.length < 22 || data.length > maxWorkbookBytes) invalid();
  const minimum = Math.max(0, data.length - 65557);
  let end = data.length - 22;
  for (; end >= minimum; end--) {
    if (u32(data,end) === 0x06054b50 && end + 22 + u16(data,end+20) === data.length) break;
  }
  if (end < minimum || u16(data,end+4) || u16(data,end+6) || u16(data,end+8) !== u16(data,end+10)) invalid();
  const count = u16(data,end+10);
  const directory = u32(data,end+16);
  if (!count || count > 1000 || directory + u32(data,end+12) !== end) invalid();
  const entries = new Map();
  const names = new Set();
  const extents = [];
  let offset = directory;
  let expanded = 0;
  for (let index = 0; index < count; index++) {
    if (offset + 46 > end || u32(data,offset) !== 0x02014b50) invalid();
    const flags = u16(data,offset+8);
    const method = u16(data,offset+10);
    const hash = u32(data,offset+16);
    const packedSize = u32(data,offset+20);
    const size = u32(data,offset+24);
    const nameLength = u16(data,offset+28);
    const local = u32(data,offset+42);
    const next = offset+46+nameLength+u16(data,offset+30)+u16(data,offset+32);
    if (flags & ~0x080e || ![0,8].includes(method) || next > end || local+30 > directory || u16(data,offset+34)) invalid();
    const nameBytes = data.subarray(offset+46, offset+46+nameLength);
    const name = xmlDecode.decode(nameBytes);
    if (!safePartName(name) || names.has(name.toLowerCase())) invalid();
    names.add(name.toLowerCase());
    validateExtras(data,offset+46+nameLength,u16(data,offset+30));
    if (u32(data,local) !== 0x04034b50 || u16(data,local+6) !== flags ||
        u16(data,local+8) !== method || u16(data,local+26) !== nameLength ||
        !data.subarray(local+30,local+30+nameLength).equals(nameBytes)) invalid();
    const start = local+30+nameLength+u16(data,local+28);
    let last = start+packedSize;
    if (last > directory || (method === 0 && size !== packedSize)) invalid();
    validateExtras(data,local+30+nameLength,u16(data,local+28));
    let descriptor=local+14;
    if (flags&8) {
      if (last+12>directory) invalid();
      descriptor=u32(data,last)===0x08074b50?last+4:last;
      last=descriptor+12;
      if (last>directory) invalid();
    }
    if (u32(data,descriptor)!==hash || u32(data,descriptor+4)!==packedSize || u32(data,descriptor+8)!==size) invalid();
    expanded += size;
    if (expanded > maxExpandedBytes) invalid();
    extents.push({ start:local, end:last });
    if (!name.endsWith('/')) entries.set(name, {
      read() {
        const payload = data.subarray(start,start+packedSize);
        const output = method === 8 ? inflateRawSync(payload,{ maxOutputLength:Math.max(1,size) }) : payload;
        if (output.length !== size || crc32(output) !== hash) invalid();
        return output;
      },
    });
    offset=next;
  }
  extents.sort((a,b)=>a.start-b.start);
  if (offset !== end || extents.some((item,index)=>index && item.start < extents[index-1].end)) invalid();
  return entries;
}

function sourceXml(entry) {
  if (!entry) invalid();
  const text=xmlDecode.decode(entry.read());
  if (/\0|<!DOCTYPE|<!ENTITY|<!\[CDATA\[|<!--/i.test(text)) invalid();
  return text;
}

function entityText(text) {
  const entities = { lt:'<',gt:'>',amp:'&',apos:"'",quot:'"' };
  return text.replace(/&(#x[\da-f]+|#\d+|lt|gt|amp|apos|quot);/gi,(_,tag)=>{
    if (tag[0]!=='#') return entities[tag];
    const code=Number(tag[1]==='x'?'0x'+tag.slice(2):tag.slice(1));
    if (!Number.isInteger(code) || code<1 || code>0x10ffff) invalid();
    return String.fromCodePoint(code);
  });
}

function validateRelations(text) {
  for (const [, declaration] of text.matchAll(/<(?:[\w.-]+:)?Relationship\b([^<>]*?)\/?>/g)) {
    const attrs = new Map();
    for (const [, key, , value] of declaration.matchAll(/([\w.-]+)\s*=\s*(["'])(.*?)\2/gs)) {
      if (attrs.has(key)) invalid();
      attrs.set(key,entityText(value));
    }
    const target = attrs.get('Target');
    const mode = attrs.get('TargetMode');
    if (!target || (mode && mode !== 'Internal') || !/^(?!\/\/)[\w[\].+ @()/-]+$/.test(target)) invalid();
    if (/external|vba|activeX|oleObject|macro|connection|customUi/i.test(attrs.get('Type') || '')) invalid();
  }
}

function validateFormulas(text) {
  if (/\bname\s*=\s*["'](?:_xlnm\.)?Auto_(?:Open|Close)\b/i.test(text)) invalid();
  for (const match of text.matchAll(/<((?:[\w.-]+:)?(?:f|formula|definedName|formula1|formula2|calculatedColumnFormula|totalsRowFormula))(?=[\s/>])[^<>]*>/gi)) {
    if (match[0].endsWith('/>')) continue;
    const start=match.index+match[0].length;
    const end=text.indexOf('<',start);
    if (end<0 || !text.startsWith('</'+match[1],end)) invalid();
    const formula=text.slice(start,end);
    const source=entityText(formula).replace(/"(?:[^"]|"")*"/g,'""');
    if (/[\[\]|\\]|:\//.test(source)) invalid();
    const value=source.replace(/'[^']*'(?=!)/g,"''");
    for (const [, name] of value.matchAll(/([\p{L}\d_.]+)\s*\(/gu)) {
      if (!safeFormulaFunctions.has(name.toUpperCase().replace(/^(?:_XLFN\.|_XLWS\.)+/g,''))) invalid();
    }
  }
}

function validateWorkbook(input) {
  const parts=readOfficeArchive(input);
  const types=entityText(sourceXml(parts.get('[Content_Types].xml')));
  if (!types.includes(sheetType+'.main+xml') ||
      /macroEnabled|vbaProject|activeX|controlproperties|externalLink|connections|oleObject|webextension|taskpane|customUi/i.test(types) ||
      !parts.has('xl/workbook.xml') || !parts.has('xl/_rels/workbook.xml.rels') || !parts.has('_rels/.rels')) invalid();
  for (const [part, entry] of parts) {
    if (!/^(?:\[Content_Types\]\.xml|_rels\/\.rels|docProps\/[\w.-]+\.xml|xl\/[a-z\d_./-]+)$/i.test(part)) invalid();
    if (/macro|vba|activeX|controls|connections|queryTables|externalLinks|externalData|embeddings|webextensions|taskpanes|customUi|richData|model\//i.test(part)) invalid();
    if (/\.(?:xml|rels)$/i.test(part)) {
      const text=sourceXml(entry);
      if (/\.rels$/i.test(part)) validateRelations(text);
      else if (part.startsWith('xl/')) validateFormulas(text);
    } else if (!/^xl\/(?:media\/[\w.-]+\.(?:png|jpe?g|gif|bmp|emf|wmf|tiff?)|printerSettings\/printerSettings\d+\.bin)$/i.test(part)) invalid();
  }
  return Buffer.from(input);
}

function storeZip(parts) {
  const files = [], directory = [];
  let offset = 0, directorySize = 0;
  for (const [name, value] of Object.entries(parts)) {
    const key=Buffer.from(name), bytes=Buffer.from(value), hash=crc32(bytes);
    const local=Buffer.alloc(30), row=Buffer.alloc(46);
    put32(local,0,0x04034b50);
    put16(local,4,20);
    put32(local,14,hash);
    put32(local,18,bytes.length);
    put32(local,22,bytes.length);
    put16(local,26,key.length);
    put32(row,0,0x02014b50);
    put16(row,4,20);
    put16(row,6,20);
    put32(row,16,hash);
    put32(row,20,bytes.length);
    put32(row,24,bytes.length);
    put16(row,28,key.length);
    put32(row,42,offset);
    files.push(local,key,bytes);
    directory.push(row,key);
    offset+=local.length+key.length+bytes.length;
    directorySize+=row.length+key.length;
  }
  const end=Buffer.alloc(22);
  put32(end,0,0x06054b50);
  put16(end,8,directory.length/2);
  put16(end,10,directory.length/2);
  put32(end,12,directorySize);
  put32(end,16,offset);
  return Buffer.concat([...files,...directory,end]);
}

function worksheetPlaceholder() {
  const width=240,height=112,stride=width*3+1;
  const pixels=Buffer.alloc(stride*height);
  for (let y=0; y<height; y++) {
    for (let x=0; x<width; x++) {
      const dark=y===0||y===height-1||x===0||x===width-1;
      const grid=y%22===0||x%59===0;
      const [r,g,b]=dark?[34,112,75]:grid?[199,220,211]:y<22?[226,239,233]:[255,255,255];
      const i=y*stride+x*3+1;
      pixels[i]=r; pixels[i+1]=g; pixels[i+2]=b;
    }
  }
  const chunk=(name, data)=>{
    const header=Buffer.alloc(8), end=Buffer.alloc(4);
    header.writeUInt32BE(data.length,0);
    header.write(name,4);
    end.writeUInt32BE(crc32(data,crc32(header.subarray(4))));
    return Buffer.concat([header,data,end]);
  };
  const info=Buffer.alloc(13);
  info.writeUInt32BE(width,0);
  info.writeUInt32BE(height,4);
  info[8]=8; info[9]=2;
  return Buffer.concat([Buffer.from([137,80,78,71,13,10,26,10]),chunk('IHDR',info),
    chunk('IDAT',deflateSync(pixels)),chunk('IEND',Buffer.alloc(0))]);
}

const staticPreview = worksheetPlaceholder();
const relationship = (id,type,target) => '<Relationship Id="'+id+'" Type="'+officeRels+'/'+type+'" Target="'+target+'"/>';
const relationships = entries => xmlHeader+'<Relationships xmlns="'+packageRels+'">'+entries.join('')+'</Relationships>';
const typeDefault = (extension,type) => '<Default Extension="'+extension+'" ContentType="'+type+'"/>';

function editWordPackage(workbook,geometry={},guide=false) {
  const width=Math.round(Math.max(64,Math.min(640,Number(geometry.width)||240))*15);
  const height=Math.round(Math.max(32,Math.min(480,Number(geometry.height)||112))*15);
  const instructions=guide?'<w:p><w:r><w:t>双击工作表编辑，完成后保存并关闭此文档。</w:t></w:r></w:p>':'';
  const drawing='<w:object w:dxaOrig="'+width+'" w:dyaOrig="'+height+'">'+
    '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m,l,21600,21600,21600,21600,xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>'+
    '<v:shape id="_x0000_i1027" type="#_x0000_t75" style="width:'+width/20+'pt;height:'+height/20+'pt" o:ole=""><v:imagedata r:id="rId1" o:title=""/></v:shape>'+
    '<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1027" DrawAspect="Content" ObjectID="_1856777222" r:id="rId2"/></w:object>';
  return storeZip({
    '[Content_Types].xml':xmlHeader+'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+
      typeDefault('rels','application/vnd.openxmlformats-package.relationships+xml')+typeDefault('xml','application/xml')+
      typeDefault('png','image/png')+typeDefault('xlsx',sheetType)+'<Override PartName="/word/document.xml" ContentType="'+wordType+'"/></Types>',
    '_rels/.rels':relationships([relationship('rId1','officeDocument','word/document.xml')]),
    'word/document.xml':xmlHeader+'<w:document xmlns:w="'+wordNs+'" xmlns:r="'+officeRels+'" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml"><w:body>'+
      instructions+'<w:p><w:r>'+drawing+'</w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>',
    'word/_rels/document.xml.rels':relationships([relationship('rId1','image','media/sheet.png'),relationship('rId2','package','embeddings/Worksheet.xlsx')]),
    'word/media/sheet.png':staticPreview,
    'word/embeddings/Worksheet.xlsx':workbook,
  });
}

module.exports={maxWorkbookBytes,readOfficeArchive,sourceXml,validateWorkbook,editWordPackage};
