/** @file word-table-styles.js
 *  @brief 定义表格样式族、条件式外观以及 Word 文档样式部件。
 */
import {esc,W} from './word-xml.js';

/** @brief 表格样式预设共享的边框范围。 */
const outline=['top','left','bottom','right'];
const grid=[...outline,'insideH','insideV'];
const horizontal=['top','bottom','insideH'];
const columns=['top','bottom','insideV'];

/** @brief 六个表格设计选项对应的 Word 条件名称及显示标签。 */
export const tableLookOptions=[
  ['firstRow','标题行',0x0020],['lastRow','汇总行',0x0040],['bandH','镶边行',0x0200],
  ['firstColumn','第一列',0x0080],['lastColumn','最后一列',0x0100],['bandV','镶边列',0x0400],
];

/** @brief 本机 Word 新表格的默认样式条件。 */
const initialLook={firstRow:true,lastRow:false,bandH:true,firstColumn:true,lastColumn:false,bandV:false};

/**
 * @brief 从表格的原生选择位或显式标志恢复样式选项。
 * @param {object} look Word 的 tblLook 节点。
 * @returns {object} 样式选项的可读布尔值。
 */
export function tableLookFlags(look) {
  /// 新文档和只有位掩码的旧文档均拥有完整的六种条件。
  const flags=look?.attributes||{};
  const mask=/^[A-F0-9]{4}$/i.test(flags.val||'')?parseInt(flags.val,16):null;
  return Object.fromEntries(tableLookOptions.map(([key,,bit])=>{
    const band=key==='bandH'||key==='bandV';
    const field=band?(key==='bandH'?'noHBand':'noVBand'):key;
    const value=flags[field];
    const set=value!=null?['1','true','on'].includes(String(value)):mask!=null?Boolean(mask&bit):null;
    return [key,set===null?initialLook[key]:band?!set:set];
  }));
}

/**
 * @brief 将六种表格样式条件编码为可供 Word 保存的节点。
 * @param {object} flags 所选样式条件。
 * @returns {object} 文档表格的 tblLook 数据。
 */
export function nativeTableLook(flags) {
  /// 位掩码和显式属性同时写入，以便兼容不同版本的 Word。
  const mask=tableLookOptions.reduce((value,[key,,bit])=>value|((key.startsWith('band')?!flags[key]:flags[key])?bit:0),0);
  return {name:'tblLook',attributes:{val:mask.toString(16).toUpperCase().padStart(4,'0'),
    firstRow:Number(flags.firstRow),lastRow:Number(flags.lastRow),
    firstColumn:Number(flags.firstColumn),lastColumn:Number(flags.lastColumn),
    noHBand:Number(!flags.bandH),noVBand:Number(!flags.bandV)},children:[]};
}

/** @brief 普通表格预设的稳定样式名与边框。 */
const plains=[
  {id:'TableGrid',label:'表格网格',name:'Table Grid',edges:grid,border:0},
  {id:'PlainTable1',label:'无格式表格 1',name:'Plain Table 1',edges:grid,border:58},
  {id:'PlainTable2',label:'无格式表格 2',name:'Plain Table 2',edges:columns,border:65},
  {id:'PlainTable3',label:'无格式表格 3',name:'Plain Table 3',edges:horizontal,border:0},
  {id:'PlainTable4',label:'无格式表格 4',name:'Plain Table 4',edges:['top','bottom','insideV'],border:32},
  {id:'PlainTable5',label:'无格式表格 5',name:'Plain Table 5',edges:['insideH'],border:52},
  {id:'TableNormal',label:'普通表格',name:'Normal Table',edges:[],border:0,plain:true},
];

/** @brief 网格表和列表表使用相同的色板，各族保留独立的线条与条件着色。 */
const gridProfiles=[
  {id:'1Light',label:'1 浅色',name:'1 Light',edges:grid,border:60,band:null},
  {id:'2',label:'2',name:'2',edges:grid,border:60,band:80,header:70,headerDark:false},
  {id:'3',label:'3',name:'3',edges:columns,border:60,band:80,header:65,headerDark:false},
  {id:'4',label:'4',name:'4',edges:grid,border:40,band:80,header:0,headerDark:true},
  {id:'5Dark',label:'5 深色',name:'5 Dark',edges:grid,border:60,band:80,header:0,headerDark:true,first:5},
  {id:'6Colorful',label:'6 彩色',name:'6 Colorful',edges:grid,border:65,band:80,header:35,first:51},
  {id:'7Colorful',label:'7 彩色',name:'7 Colorful',edges:horizontal,border:50,band:72,header:20,headerDark:true},
];
const listProfiles=gridProfiles.map((style,index)=>({...style,
  edges:index===0?['bottom']:index===4?['left','bottom','insideH']:horizontal,
  first:index===2?70:style.first,
}));

/**
 * @brief 生成某一族在中性及六种主题着色中的独立样式。
 * @param {object[]} profiles 样式族。
 * @param {string} prefix 文档样式标识的前缀。
 * @param {string} label 中文样式族名称。
 * @param {string} name Word 内置的名称前缀。
 * @returns {object[]} 图库的按组顺序排列的条目。
 */
function expandStyles(profiles,prefix,label,name) {
  /// 以原生图库的顺序展开每种外观，七列对应中性和主题强调色。
  return profiles.flatMap(profile=>Array.from({length:7},(_,accent)=>({...profile,accent,
    id:prefix+profile.id+(accent?'-Accent'+accent:''),
    label:label+' '+profile.label+(accent?' - 着色 '+accent:''),
    name:name+' '+profile.name+(accent?' Accent '+accent:''),
  })));
}

/** @brief 图库分类按本机 Word 的普通表格、网格表和列表表顺序排列。 */
export const tableStyleGroups=[
  ['普通表格',plains.map(item=>({...item,accent:0,plain:true}))],
  ['网格表',expandStyles(gridProfiles,'GridTable','网格表','Grid Table')],
  ['列表表',expandStyles(listProfiles,'ListTable','列表表','List Table')],
];

/** @brief 使用样式标识或内置名称匹配中英文 Word 保存的表格。 */
const styles=tableStyleGroups.flatMap(([,items])=>items);
const stylesById=new Map(styles.map(style=>[style.id,style]));
const stylesByName=new Map(styles.map(style=>[style.name.toLowerCase(),style]));
const neutral='#202020';

/**
 * @brief 根据已保存的 Word 表格属性找到相同的图库样式。
 * @param {object} attrs 表格节点属性。
 * @returns {object|undefined} 已知的内置样式。
 */
export function wordTableStyle(attrs) {
  /// 英文名称使本机 Word 的本地化样式编号也能稳定对应到图库。
  return stylesById.get(attrs?.wordTableStyleId)||stylesByName.get(String(attrs?.wordTableStyleName||'').toLowerCase());
}

/**
 * @brief 根据 Word 的色调比例计算主题色的浅色变体。
 * @param {string} color 六位 RGB 颜色。
 * @param {number} tint 亮度调整百分比。
 * @returns {string} 变体的十六进制颜色。
 */
export function tableStyleTint(color,tint) {
  /// 使用 HSL 明度变化保留色相和饱和度，与着色样式的颜色层次对应。
  const rgb=[1,3,5].map(offset=>parseInt(color.slice(offset,offset+2),16)/255);
  const light=(Math.min(...rgb)+Math.max(...rgb))/2;
  const next=light+(1-light)*tint/100;
  const width=1-Math.abs(2*light-1);
  const scale=width?(1-Math.abs(2*next-1))/width:0;
  return '#'+rgb.map(channel=>Math.min(255,Math.max(0,Math.round(((channel-light)*scale+next)*255))).toString(16).padStart(2,'0')).join('');
}

/**
 * @brief 解析在实际表格及缩略图中使用的主题色。
 * @param {object} style 表格样式。
 * @param {string[]} palette 文档主题色。
 * @returns {object} 边框与各条件使用的颜色。
 */
export function tableStylePaint(style,palette) {
  /// 固定黑色普通表格不受文档强调色的变化影响。
  const accent=style.accent?palette[style.accent+3]||'#156082':neutral;
  const color=tint=>tint==null?'':tableStyleTint(accent,tint);
  return {accent,border:color(style.border),header:color(style.header),band:color(style.band),first:color(style.first)};
}

/** @brief 样式预设所使用的固定色调，编辑器与打印共用对应主题色变量。 */
const styleTints=[...new Set(styles.flatMap(style=>[style.border,style.header,style.band,style.first]).filter(value=>value!=null))];

/**
 * @brief 为表格样式生成当前文档的主题色变量。
 * @param {string[]} palette 文档主题中的强调色。
 * @returns {string} 可写入当前文档容器的 CSS 声明。
 */
export function tableStyleTheme(palette) {
  /// 为每个着色及色调计算一次，多个表格可立即同步主题变化。
  return Array.from({length:7},(_,accent)=>styleTints.map(tint=>
    '--word-tbl-tone-'+accent+'-'+tint+':'+tableStyleTint(accent?palette[accent+3]||'#156082':neutral,tint)+';').join('')).join('');
}

/**
 * @brief 为有内置样式的表格生成渲染属性及条件变量。
 * @param {object} attrs 表格的文档属性。
 * @returns {object} 可复用于编辑器和打印 HTML 的属性。
 */
export function tableStylePresentation(attrs) {
  /// 文档样式之外的底纹和边框由单元格直接设置继续覆盖；非图库内置的自定义/旧版 Word 表格样式输出作用域属性供 styles.xml 条件规则匹配。
  const style=wordTableStyle(attrs);
  const flags=tableLookFlags(attrs.wordTableLook);
  const lookStr=Object.keys(flags).filter(key=>flags[key]).join(' ');
  if (!style) {
    const rawId=attrs?.wordTableStyleId;
    return typeof rawId==='string' && /^[\w-]{1,100}$/.test(rawId)
      ? {'data-word-custom-table-style':rawId,'data-word-table-look':lookStr}
      : {};
  }
  const color=tint=>tint==null?'transparent':'var(--word-tbl-tone-'+style.accent+'-'+tint+','+tableStyleTint(neutral,tint)+')';
  const border=style.edges.length?'.5pt solid '+color(style.border):'none';
  const lines=grid.map(edge=>'--word-style-border-'+edge+':'+(style.edges.includes(edge)?border:'none'));
  return {'data-word-table-style':style.id,'data-word-table-look':Object.keys(flags).filter(key=>flags[key]).join(' '),
    ...(style.first!=null?{'data-word-table-first-fill':'true'}:{}),
    style:[...lines,'--word-style-header:'+color(style.header),'--word-style-header-text:'+(style.headerDark?'#fff':'#202020'),
      '--word-style-banded:'+color(style.band),'--word-style-first:'+color(style.first),
      '--word-style-accent:'+color(0),style.plain?'--word-style-weight:inherit':'--word-style-weight:700',
      '--word-style-total-border:'+(style.plain?'none':'.5pt double '+color(0))].join(';')};
}

/**
 * @brief 为文档中使用的内置表格样式补齐可在 Word 中识别的定义。
 * @param {string} id 表格样式标识。
 * @param {string[]} palette 当前文档的主题色。
 * @returns {string} Word 样式 XML。
 */
export function writeTableStyle(id,palette) {
  /// 直接写入条件式样式及主题色信息，手工更改的单元格属性仍优先。
  const style=stylesById.get(id);
  if (!style) return '';
  const paint=tableStylePaint(style,palette);
  /** @brief 生成实色回退与对应的 Word 主题色属性。 */
  const shade=(kind,tint,color)=>{
    /// 保留主题编号，Word 更换主题时可以重算色调。
    const main=kind==='color'?'color':'fill';
    const hex=String(color).slice(1).toUpperCase();
    const theme=style.accent?' w:theme'+(kind==='color'?'Color':'Fill')+'="accent'+style.accent+'"':'';
    const light=style.accent&&tint?' w:theme'+(kind==='color'?'Tint':'FillTint')+'="'+Math.round((1-tint/100)*255).toString(16).toUpperCase().padStart(2,'0')+'"':'';
    return ' w:'+main+'="'+hex+'"'+theme+light;
  };
  /** @brief 构造某个边缘的单线或双线。 */
  const edge=(name,tint,color,kind='single')=>
    '<w:'+name+' w:val="'+kind+'" w:sz="4" w:space="0"'+shade('color',tint,color)+'/>';
  /** @brief 为指定条件生成底纹、字形及边框。 */
  const condition=(type,{fill='',tint=0,bold=false,dark=false,border=''}={})=>{
    /// 段落样式仅影响标题等所选条件，其他单元格继承原文字格式。
    const run=(bold?'<w:b/><w:bCs/>':'')+(dark?'<w:color w:val="FFFFFF" w:themeColor="background1"/>':'');
    const shd=fill?'<w:shd w:val="clear" w:color="auto"'+shade('fill',tint,fill)+'/>':'';
    const cell=(border?'<w:tcBorders>'+border+'</w:tcBorders>':'')+shd;
    return run||cell?'<w:tblStylePr w:type="'+type+'">'+(run?'<w:rPr>'+run+'</w:rPr>':'')+(cell?'<w:tcPr>'+cell+'</w:tcPr>':'')+'</w:tblStylePr>':'';
  };
  const borders=style.edges.length?'<w:tblBorders>'+style.edges.map(name=>edge(name,style.border,paint.border)).join('')+'</w:tblBorders>':'';
  const row='<w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/>';
  const base='<w:tblPr>'+row+borders+'</w:tblPr>';
  const headerBorder=style.headerDark?outline.map(name=>edge(name,0,paint.accent)).join(''):'';
  const dark=style.headerDark===true;
  const conditions=style.plain?'':[
    condition('firstRow',{fill:paint.header,tint:style.header,bold:true,dark,border:headerBorder}),
    condition('lastRow',{bold:true,border:edge('top',0,paint.accent,'double')}),
    condition('firstCol',{fill:paint.first,tint:style.first,bold:true}),
    condition('lastCol',{bold:true}),
    condition('band1Vert',{fill:paint.band,tint:style.band}),
    condition('band1Horz',{fill:paint.band,tint:style.band}),
  ].join('');
  return '<w:style xmlns:w="'+W+'" w:type="table" w:styleId="'+id+'"><w:name w:val="'+esc(style.name)+'"/>'+
    (id==='TableNormal'?'':'<w:basedOn w:val="TableNormal"/>')+
    '<w:uiPriority w:val="49"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'+base+conditions+'</w:style>';
}
