/** @file office-tab-vectors.js
 *  @brief 提供文档设计、引用、邮件、审阅、视图和图表命令的可缩放图标。
 */

/** @brief 图标随浅色和深色界面切换的填充与强调色。 */
const paper = 'var(--office-vector-paper)';
const accent = 'var(--office-vector-accent)';
const blue = '#5ca9d1';
const green = '#44845c';
const red = '#b94e51';
const gray = '#9a9897';

/**
 * @brief 生成基于 32 像素视图框的轮廓。
 * @param {string} path 轮廓路径。
 * @param {string} color 线条颜色。
 * @param {number} width 线宽。
 * @returns {string} SVG 标记。
 */
const stroke = (path, color = 'currentColor', width = 1.35) =>
  `<path d="${path}" fill="none" stroke="${color}" stroke-width="${width}" stroke-linecap="round" stroke-linejoin="round"/>`;

/**
 * @brief 为窗口、书页和表格构造带实色底板的矩形。
 * @param {number} x 左边缘。
 * @param {number} y 上边缘。
 * @param {number} width 宽度。
 * @param {number} height 高度。
 * @param {string} [fill] 填充颜色。
 * @param {string} [edge] 边框颜色。
 * @returns {string} SVG 标记。
 */
const rect = (x,y,width,height,fill=paper,edge='currentColor') =>
  `<rect x="${x}" y="${y}" width="${width}" height="${height}" fill="${fill}" stroke="${edge}" stroke-width="1.25"/>`;

/** @brief 多个命令共用的纸张、窗口、信封和表格轮廓。 */
const page = `<path d="M6 2.5h13l7 7v20H6Z" fill="${paper}" stroke="currentColor" stroke-width="1.25"/>`+stroke('M19 2.5v7h7');
const lines = stroke('M10 12h11m-11 4h11m-11 4h9m-9 4h7');
const envelope = rect(2.5,7.5,27,18)+stroke('m3 8 13 10L29 8M3 25l9-9m17 9-9-9');
const windowFrame = rect(2.5,4.5,27,23)+stroke('M3 10h26M6 7h1m3 0h1');
const grid = rect(3.5,5.5,25,21)+stroke('M4 13h24M4 20h24M12 6v20M20 6v20');
const check = stroke('m18 22 3.8 4 7.3-9',green,2);
const cross = stroke('m19 19 8 8m0-8-8 8',red,2);
const magnifier = `<circle cx="13" cy="13" r="8" fill="${paper}" stroke="currentColor" stroke-width="1.5"/>`+stroke('m19 19 8.5 8.5',accent,2.3);

/** @brief 从命令标识到矢量素材的映射，大小受功能区槽位控制。 */
export const officeTabVectors = {
  /** @brief 文档主题、字体、主题色和段落间距。 */
  ThemesGallery: rect(1.5,1.5,29,29)+rect(25,2,5,28,'#2b5771','none')+
    stroke('M6 9h14m-13 4h9m-9 4h12M8 21l3 3 3-5 3 3',gray,1)+
    ['#153a51','#d7613f','#167e8f','#70ae48','#674f82'].map((color,index)=>rect(5+index*4,26,3.5,2.5,color,'none')).join(''),
  ThemeColorsGallery: ['#12384f','#e6e7e9','#087895','#d86b3e'].map((color,index)=>
    rect(1.5+index%2*14.5,1.5+Math.floor(index/2)*14.5,14.5,14.5,color,'none')).join('')+
    stroke('M1.5 1.5h29v29h-29zM16 1.5v29M1.5 16h29','#304b58',.65),
  ThemeFontsGallery: stroke('M1.5 1.5h29M1.5 30h4m21 0h4',gray,.9)+
    stroke('m13.8 5.6 4.2 3M6 11.5h20m-16.6 1c1.5 7.4 8.8 13.9 16 16.3m-2.6-16.3C20.3 20 13.2 26.2 6 28.5','currentColor',1.45),
  ParagraphSpacingGallery: stroke('M2 5h24M2 11h21M2 17h12M2 23h8')+
    stroke('m13 24 13-13 4 4-13 13-5 1zM24 13l4 4','#135e85',1.8),
  ThemeEffectsGallery: rect(2.5,2.5,27,27)+
    `<circle cx="16" cy="16" r="12" fill="#72a4b3" stroke="#185273" stroke-width="1.6"/><ellipse cx="12" cy="10.5" rx="6" ry="4" fill="#bdd6dd" opacity=".8"/>`,
  SetAsDefault: `<circle cx="16" cy="16" r="13.5" fill="${paper}" stroke="${green}" stroke-width="1.7"/>`+
    stroke('m8.5 16 4.9 4.9 10.1-11',green,2.1),
  /** @brief 目录、脚注和索引使用的页内标记。 */
  TableOfContentsGallery: page+stroke('M9 10h7m-7 5h9m-9 5h9m-9 5h9')+stroke('M21 15h2m-2 5h2m-2 5h2',accent,2),
  TableOfContentsAddTextGallery: page+lines+stroke('M23 19v9m-4.5-4.5h9',green,1.8),
  TableOfContentsUpdate: page+lines+stroke('M22 19a5 5 0 1 1-4 7m4-10v3h-3',green,1.6),
  FootnoteInsert: '<text x="2" y="26" font-family="Segoe UI Light,Segoe UI,sans-serif" font-size="24" fill="currentColor">ab</text>'+
    '<text x="25" y="11" font-family="Segoe UI,sans-serif" font-size="11" fill="#b04444">1</text>',
  EndnoteInsert: page+stroke('M10 11h11m-11 4h11m-11 9h13')+stroke('M18 19q2-3 3 0c0 1-2 1-3 3h4',accent,1.5),
  FootnoteNext: stroke('M5 8h14m-14 5h10m-10 7h11m-11 5h10')+stroke('M17 21h12m-5-5 5 5-5 5',accent,1.7),
  FootnoteShow: page+stroke('M10 11h12m-12 5h12')+rect(10,20,12,5,blue,accent),
  CitationInsert: page+stroke('M12 12q-3 0-3 4v2l-2 1 2 1v2q0 4 3 4m8-14q3 0 3 4v2l2 1-2 1v2q0 4-3 4',red,1.3)+check,
  BibliographyGallery: page+stroke('M13 10h10m-10 5h10m-10 5h10m-10 5h10')+stroke('M9 10h1m-1 5h1m-1 5h1m-1 5h1',accent,2),
  CaptionInsert: page+rect(10,10,12,8,blue,accent)+stroke('M10 22h12m-12 4h8'),
  TableOfFiguresInsert: page+rect(10,10,5,5,blue,accent)+stroke('M18 12h5m-13 7h13m-13 5h13'),
  TableOfFiguresUpdate: page+rect(10,10,10,6,blue,accent)+check,
  CrossReference: page+stroke('M10 12h12m-12 4h12')+stroke('M16 25h12m-5-5 5 5-5 5',accent,1.8),
  IndexMarkEntry: page+lines+stroke('M24 17v12m-5-6h10',green,1.8),
  IndexInsert: page+stroke('M10 10h5m3 0h5m-13 4h5m3 0h5m-13 4h5m3 0h5m-13 4h5m3 0h5',accent),
  IndexUpdate: page+lines+check,
  TableOfAuthoritiesMarkCitation: page+stroke('M11 11h5m-5 4h10m-10 4h10')+stroke('M24 18v11m-5-6h10',green,1.8),
  TableOfAuthoritiesInsert: page+lines,
  TableOfAuthoritiesUpdate: page+lines+check,
  /** @brief 信封、标签、收件人及数据合并命令。 */
  EnvelopesAndLabels: envelope,
  EnvelopeChineseDialog: rect(2.5,6,27,20)+stroke('M3 24h26M7 10h6m-6 3h4m5 6h9')+
    rect(23,9,4.5,4,'#d3eaf7',accent),
  Labels: rect(4,3,24,26)+stroke('M4 12h24M4 20h24M16 3v26',accent),
  MailMergeStartMailMergeMenu: rect(6,3,19,21)+stroke('M9 7h12m-12 4h12')+rect(3,15,26,13)+stroke('m4 16 12 7 12-7',accent),
  MailMergeSelectRecipientsMenu: grid+rect(4,6,24,6,blue,'none')+stroke('m9 22 4 4 8-9',green,1.6),
  MailMergeRecipientsEditList: grid+rect(4,6,24,6,blue,'none')+stroke('m18 25 9-9 3 3-9 9-4 1Z',accent,1.5),
  MailMergeHighlightMergeFields: stroke('m6 21 13-14 7 7-14 13H6Z')+stroke('M4 28h13','#e4b231',3),
  MailMergeInsertAddressBlock: envelope+stroke('M20 12h5m-5 3h5',accent),
  MailMergeInsertGreetingLine: page+stroke('M10 13h12m-12 4h12m-12 4h8',accent),
  MailMergeMergeFieldInsert: page+stroke('m14 14-4 4 4 4m4-8 4 4-4 4',accent,1.7),
  MailMergeRulesMenu: page+stroke('M10 12h12m-12 6h5m2 0 4 4 4-4m-4 4v5',accent),
  MailMergeMatchFields: grid+stroke('m12 15 4 4 8-9',green,1.7),
  MailMergeUpdateLabels: rect(4,3,24,26)+stroke('M4 12h24M4 20h24M16 3v26',accent)+check,
  MailMergePreviewResults: stroke('m11 7-5 4 5 4m4-8-5 4 5 4m3-8 5 4-5 4m4-8 5 4-5 4',accent,1.2)+
    '<text x="4" y="27" font-family="Segoe UI,sans-serif" font-size="11" fill="currentColor">ABC</text>',
  MailMergeFindRecipient: magnifier+stroke('M10 12h6m-6 4h6'),
  MailMergeCheckForErrors: page+lines+check,
  MailMergeFinishAndMergeMenu: envelope+check,
  /** @brief 校对和修订的文档、批注和筛选器。 */
  SpellingAndGrammar: stroke('m4 16 4-10 4 10m-6-4h4m5-6h4q6 0 3 4-1 1-4 1h-3v5h4q6 0 4-4-1-2-5-1')+stroke('m13 22 5 5 10-10',green,2.1),
  WordCount: stroke('M2 5h26M2 9h20M2 13h14M2 17h9M2 21h6M2 25h6')+
    '<text x="12" y="27" font-family="Segoe UI,sans-serif" font-size="11" fill="#267998">123</text>',
  ReviewEditor: stroke('M3 29h17m-13-5h17M10 19h19M13 14h17','#2471b4',2)+
    '<path d="m1.5 29.5 3.2-8.4L20.8 1.3l5.1 4.1L10 25.5z" fill="#2876c1" stroke="#1b5c9c" stroke-width=".85"/>',
  ReadAloud: stroke('M3 29 12 6l9 23M7 20h10')+
    stroke('M22 10q5 5 0 10m3-13q7 8 0 16m3-18q9 10 0 20',accent,1.2),
  Thesaurus: stroke('M16 8Q10 4 3 6v20q7-2 13 2 6-4 13-2V6q-7-2-13 2Zm0 0v20')+stroke('M6 11h6m-6 5h6m8-5h6m-6 5h6',accent),
  ReviewFilterMarkup: stroke('M4 4h24l-9 11v11l-6-3v-8Z',accent,1.65)+stroke('M4 29h24',gray),
  ReviewShowMarkup: page+stroke('M10 12h12m-12 5h12m-12 5h12')+stroke('M7 14v9',red,2.5),
  ReviewingPane: windowFrame+rect(20,11,8,15,blue,'none')+stroke('M6 14h10m-10 5h10m-10 4h7'),
  ReviewAcceptChange: page+lines+check,
  ReviewRejectChange: page+lines+cross,
  ReviewPreviousChange: page+lines+stroke('M28 24H17m0 0 5-5m-5 5 5 5',accent,1.7),
  ReviewNextChange: page+lines+stroke('M17 24h11m0 0-5-5m5 5-5 5',accent,1.7),
  ReviewCompare: rect(3,3,17,20)+rect(11,8,17,20)+stroke('M14 13h10m-10 4h10m-10 4h10')+stroke('M12 15v9',red,1.8),
  /** @brief 视图切换、缩放和页面组。 */
  ZoomDialog: magnifier,
  ZoomOnePage: page+lines,
  ViewMultiplePages: rect(3,7,12,18)+rect(17,7,12,18)+stroke('M6 11h6m-6 4h6m8-4h6m-6 4h6',accent),
  ZoomPageWidth: page+stroke('M3 18h26m-22-4-4 4 4 4m18-8 4 4-4 4',accent,1.6),
  OutlineView: page+stroke('M10 11h11m-8 5h9m-9 4h9m-12 5h11',accent),
  DraftView: page+stroke('M9 11h13m-13 4h13m-13 4h13m-13 4h10',gray),
  WindowNew: windowFrame+stroke('M23 18v12m-6-6h12',green,1.8),
  WindowSplit: windowFrame+stroke('M3 19h26',accent,2),
  ViewSideBySide: windowFrame+stroke('M16 10v17',accent,2),
  /** @brief 图表工具的样式、数据和类型命令。 */
  ChartAddElement: stroke('M4 5v23h24')+rect(8,17,4,10,blue,accent)+rect(15,11,4,16,blue,accent)+stroke('M25 4v10m-5-5h10',green,1.7),
  ChartQuickLayout: stroke('M4 6h24M4 10h24M4 13v15h24')+rect(8,20,4,7,blue,accent)+rect(15,16,4,11,blue,accent)+rect(22,18,4,9,blue,accent),
  ChartChangeColors: `<path d="M15 3C6 3 2 10 3 17c1 6 7 9 12 10q5 1 5-4c0-4 3-3 6-5 6-4 1-14-11-15Z" fill="${paper}" stroke="currentColor" stroke-width="1.3"/>`+
    ['#5ca9d1','#5f9e72','#e9b164','#cf6869','#8f77ae'].map((color,index)=>`<circle cx="${[8,11,17,23,26][index]}" cy="${[13,8,7,9,14][index]}" r="1.7" fill="${color}"/>`).join(''),
  ChartSelectData: grid+rect(4,6,15,13,blue,accent)+rect(20,14,8,12,paper,accent),
  ChartEditData: grid+stroke('m12 25 12-12 4 4-12 12-6 1Z',accent,1.6),
  ChartChangeType: stroke('M4 4v24h25')+rect(8,15,5,12,blue,accent)+rect(16,8,5,19,paper,accent)+rect(24,12,5,15,blue,accent),
};
