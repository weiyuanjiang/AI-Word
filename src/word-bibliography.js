/**
 * @file word-bibliography.js
 * @brief 引文来源的结构、格式和 Word 书目部件。
 */
import { attr, child, children, esc } from './word-xml.js';

/** @brief Word 书目部件以及其来源架构。 */
export const bibliographyNamespace='http://schemas.openxmlformats.org/officeDocument/2006/bibliography';
export const bibliographyStyles=[
  ['APA','APASixthEditionOfficeOnline.xsl'],['Chicago','Chicago.xsl'],['GB7714','GB7714.xsl'],
  ['GOST - 名称排序','GostNameSort.xsl'],['GOST - 标题排序','GostTitleSort.xsl'],['Harvard - Anglia','HarvardAnglia2008OfficeOnline.xsl'],
  ['IEEE','IEEE2006OfficeOnline.xsl'],['ISO 690 - 第一个元素和日期','ISO690FirstElementDate.xsl'],
  ['ISO 690 - 数字引用','ISO690NumericalReference.xsl'],['MLA','MLASeventhEditionOfficeOnline.xsl'],
  ['SIST02','SIST02.xsl'],['Turabian','Turabian.xsl'],
];
export const bibliographyTypes=[
  ['Book','书籍'],['BookSection','书籍章节'],['JournalArticle','期刊文章'],['ArticleInAPeriodical','杂志文章'],
  ['ConferenceProceedings','会议论文集'],['Report','报告'],['InternetSite','网站'],['DocumentFromInternetSite','网站上的文档'],
  ['ElectronicSource','电子来源'],['Art','艺术品'],['SoundRecording','声音记录'],['Performance','表演'],
  ['Film','电影'],['Interview','采访'],['Patent','专利'],['Case','案例'],['Misc','其他'],
];

/** @brief 标准书目元素和编辑窗中的显示名称。 */
export const bibliographyFields={
  title:['Title','标题'],year:['Year','年份'],city:['City','市/县'],publisher:['Publisher','出版商'],
  book:['BookTitle','书名'],journal:['JournalName','期刊名称'],periodical:['PeriodicalTitle','杂志标题'],
  pages:['Pages','页码'],volume:['Volume','卷'],issue:['Issue','期'],website:['InternetSiteTitle','网站名称'],
  url:['URL','URL'],month:['Month','月份'],day:['Day','日期'],edition:['Edition','版本'],
  conference:['ConferenceName','会议名称'],institution:['Institution','机构'],number:['StandardNumber','标准编号'],
  short:['ShortTitle','短标题'],comments:['Comments','备注'],district:['StateProvince','省/市/自治区'],
  country:['CountryRegion','国家/地区'],department:['Department','部门'],thesis:['ThesisType','论文类型'],
};

/** @brief 从全称、旧版标签或 Word XSL 文件名解析样式。 */
export function bibliographyStyle(value) {
  /// 兼容早期便携版的国标命名与原生文档的样式文件名。
  if (value==='GB/T 7714') return 'GB7714';
  return bibliographyStyles.find(([name,file])=>name===value||file.toLowerCase()===String(value).toLowerCase())?.[0]||'APA';
}

/**
 * @brief 将本地及外部来源限制为结构确定的书目字段。
 * @param {object} value 文件或用户提供的来源。
 * @param {string} fallback 默认书目标识。
 * @returns {object} 可用于文档及主列表的来源。
 */
export function normalizeBibliographySource(value,fallback='Source1') {
  /// 标记作为原生域参数，保留 Word 支持的字母、数字和连接字符。
  const tag=String(value?.tag||fallback).trim().replace(/[^\p{L}\p{N}_-]/gu,'_').slice(0,64)||fallback;
  const fields=Object.fromEntries(Object.keys(bibliographyFields).map(key=>[key,String(value?.[key]||'').trim().slice(0,4096)]));
  return {...fields,tag,type:bibliographyTypes.some(([key])=>value?.type===key)?value.type:'Book',
    language:/^\d{1,5}$/.test(value?.language)?value.language:'',
    author:String(value?.author||'').trim().slice(0,4096),corporate:Boolean(value?.corporate),placeholder:Boolean(value?.placeholder)};
}

/** @brief 解析正文中单一引文域的来源标记。 */
export function citationTag(instruction) {
  /// Word 按空格区分标记与页码等附加开关。
  return /^CITATION\s+(?:"([^"]+)"|([^\s\\]+))/i.exec(String(instruction||'').trim())?.slice(1).find(Boolean)||'';
}

/** @brief 依据来源、样式和引用序号生成正文中的可显示结果。 */
export function formattedCitation(source,style,index) {
  /// 作者姓名可由分号分隔，引用式中使用姓氏或机构作者。
  const names=source.author.split(';').map(name=>name.trim()).filter(Boolean).map(name=>source.corporate?name:name.split(',')[0]);
  const author=names.length>2?`${names[0]} et al.`:names.join(style==='APA'?' & ':'、');
  const name=author||source.short||source.title||source.tag;
  if (source.placeholder) return `(${source.title||source.tag})`;
  if (['GB7714','IEEE','ISO 690 - 数字引用','GOST - 名称排序','GOST - 标题排序'].includes(style)) return `[${index+1}]`;
  if (style==='MLA') return `(${[name,source.pages].filter(Boolean).join(' ')})`;
  if (['Chicago','Harvard - Anglia','ISO 690 - 第一个元素和日期','Turabian'].includes(style)) {
    return `(${[name,source.year].filter(Boolean).join(' ')})`;
  }
  return `(${[name,source.year||'n.d.'].join(', ')})`;
}

/** @brief 生成条目预览，选择对应的题名、出版者及可用定位数据。 */
export function formattedBibliography(source,style,index) {
  /// 期刊、网站与书籍从同一记录提取对应的载体名称。
  const work=source.journal||source.periodical||source.book||source.website||source.conference;
  const publisher=[source.city,source.publisher||source.institution].filter(Boolean).join(': ');
  const locator=[source.volume,source.issue&&`(${source.issue})`,source.pages].filter(Boolean).join(', ');
  const numeric=['GB7714','IEEE','ISO 690 - 数字引用'].includes(style);
  const date=[source.year,source.month,source.day].filter(Boolean).join('-');
  if (numeric) {
    const type=({Book:'M',BookSection:'M',JournalArticle:'J',ArticleInAPeriodical:'J',Report:'R',Patent:'P',
      ConferenceProceedings:'C',InternetSite:'EB/OL',DocumentFromInternetSite:'EB/OL'})[source.type]||'Z';
    const title=style==='GB7714'?`${source.title}[${type}]`:`“${source.title}”`;
    return `[${index+1}] ${[source.author,title,work,[publisher,date,locator].filter(Boolean).join(', '),source.url].filter(Boolean).join('. ')}.`;
  }
  const author=source.author||source.title;
  const title=source.author?source.title:'';
  const year=style==='APA'?`(${date||'n.d.'})`:date;
  const ordered=style==='MLA'?[author,title,work,publisher,year,locator,source.url]:[author,year,title,work,locator,publisher,source.url];
  return ordered.filter(Boolean).join('. ')+'.';
}

/**
 * @brief 读取 Word 文档书目部件或本机源列表文件。
 * @param {Element} root XML 文档元素。
 * @returns {object|null} 样式与来源数据。
 */
export function readBibliography(root) {
  /// 校验书目命名空间，普通自定义 XML 不作为书目解释。
  if (root?.localName!=='Sources'||![bibliographyNamespace,'http://schemas.microsoft.com/office/word/2004/10/bibliography'].includes(root.namespaceURI)) return null;
  const sources=children(root,'Source').slice(0,2000).map((entry,index)=>{
    const node=child(child(entry,'Author'),'Author');
    const corporate=child(node,'Corporate')?.textContent;
    const people=children(child(node,'NameList'),'Person').map(person=>{
      const last=child(person,'Last')?.textContent;
      const first=['First','Middle'].map(name=>child(person,name)?.textContent).filter(Boolean).join(' ');
      return [last,first].filter(Boolean).join(', ');
    });
    const fields=Object.fromEntries(Object.entries(bibliographyFields).map(([key,[tag]])=>[key,child(entry,tag)?.textContent]));
    return normalizeBibliographySource({...fields,tag:child(entry,'Tag')?.textContent,type:child(entry,'SourceType')?.textContent,
      language:child(entry,'LCID')?.textContent,author:corporate||people.join('; '),corporate:Boolean(corporate),
      placeholder:Boolean(child(entry,'Year')?.textContent==='0000'&&!node)},`Source${index+1}`);
  });
  return {style:bibliographyStyle(attr(root,'SelectedStyle')||attr(root,'StyleName')),sources};
}

/** @brief 为 Word 的源管理器写入可编辑的结构化来源。 */
export function writeBibliography(value,style) {
  /// 逐项写成标准书目元素，已经录入的字段和书目格式一并保存。
  const emitted=new Set();
  const items=(value||[]).slice(0,2000).map((entry,index)=>{
    const source=normalizeBibliographySource(entry,`Source${index+1}`);
    if (emitted.has(source.tag)) return '';
    emitted.add(source.tag);
    const values=Object.entries(bibliographyFields).map(([key,[tag]])=>source[key]?`<b:${tag}>${esc(source[key])}</b:${tag}>`:'').join('');
    const people=source.author.split(';').map(name=>name.trim()).filter(Boolean).map(name=>{
      const [last,...first]=name.split(',');
      return `<b:Person><b:Last>${esc(last)}</b:Last>${first.length?`<b:First>${esc(first.join(',').trim())}</b:First>`:''}</b:Person>`;
    }).join('');
    const author=source.author?`<b:Author><b:Author>${source.corporate?`<b:Corporate>${esc(source.author)}</b:Corporate>`:
      `<b:NameList>${people}</b:NameList>`}</b:Author></b:Author>`:'';
    return `<b:Source><b:Tag>${esc(source.tag)}</b:Tag><b:SourceType>${source.type}</b:SourceType>`+
      (source.language?`<b:LCID>${source.language}</b:LCID>`:'')+author+values+`</b:Source>`;
  }).join('');
  const name=bibliographyStyle(style);
  const file=bibliographyStyles.find(([key])=>key===name)[1];
  return `<b:Sources xmlns:b="${bibliographyNamespace}" SelectedStyle="${esc(file)}" StyleName="${esc(name)}">${items}</b:Sources>`;
}
