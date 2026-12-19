import index from './office-icon-index.json';
import modernIndex from './office-modern-icon-index.json';
import { officeFontVectors } from './office-font-vectors.js';
import { officeInsertVectors } from './office-insert-vectors.js';
import { officePageVectors } from './office-page-vectors.js';
import { officeParagraphVectors } from './office-paragraph-vectors.js';
import { officeReviewVectors } from './office-review-vectors.js';
import { officeTabVectors } from './office-tab-vectors.js';
import { officeModelVectors } from './word-model-icons.js';
import { officeHomeVectors } from './office-home-vectors.js';
import { officeWindowVectors } from './office-window-vectors.js';
import wordMainRibbonControls from './word-main-ribbon-controls.json';

export const wordCommandImages = {
  /** @brief 三维对象的图标独立于通用重置和替换文字图标。 */
  resetModel3D:'ModelReset',modelReset:'ModelReset',modelAlt:'ModelAltText',
  save:'FileSave', undo:'Undo', redo:'RedoOrRepeat', new:'FileNewDefault', openFromShortcut:'FileOpen', closeDocument:'FileClose',
  'openBackstage:print':'PrintPreviewAndPrint', 'openBackstage:saveAs':'FileSaveAs', 'openBackstage:open':'FileOpenUsingBackstage',
  'quickSetting:quickOpen':'FileOpen', 'quickSetting:quickNew':'FileNewDefault', 'quickSetting:quickPrint':'FilePrint',
  print:'FilePrint', nativeLayout:'PrintPreviewAndPrint', nextMatch:'FindNext',
  'clipboard:paste':'Paste', 'clipboard:copy':'Copy', 'clipboard:cut':'Cut', paste:'Paste',
  pasteText:'PasteTextOnly', formatPainter:'FormatPainter', clipboardPane:'ShowClipboard',
  'mark:bold':'Bold', 'mark:italic':'Italic', 'mark:underline':'Underline', 'mark:strike':'Strikethrough',
  'mark:subscript':'Subscript', 'mark:superscript':'Superscript', clearFormat:'ClearFormatting',
  fontColor:'FontColorPicker', highlight:'TextHighlightColorPicker', case:'ChangeCase',textEffects:'TextEffectsGallery',
  growFont:'FontSizeIncrease', shrinkFont:'FontSizeDecrease', shadeText:'CharacterShading',
  ruby:'PhoneticGuide', enclose:'EncloseCharacters', characterBorder:'CharacterBorder', fontDialog:'FontDialog',
  bulletList:'Bullets', orderedList:'Numbering', lists:'MultilevelList', horizontal:'HorizontalLineInsert',
  'listDepth:sink':'IndentIncrease', 'listDepth:lift':'IndentDecrease',
  'indent:-18':'IndentDecrease', 'indent:18':'IndentIncrease',
  'align:left':'AlignLeft', 'align:center':'AlignCenter', 'align:right':'AlignRight', 'align:justify':'AlignJustify',
  'align:distributed':'ParagraphDistributed',
  spacing:'LineSpacingGallery', shade:'Shading', borders:'BordersGallery',paragraphBorder:'BordersGallery',asianLayout:'FirstLineIndent', firstLine:'IndentIncrease',
  sort:'SortDialog', marks:'ShowAll', paragraphDialog:'ParagraphDialog',
  styles:'QuickStylesGallery', stylesPane:'StylesPane', search:'NavigationPaneFind', find:'NavigationPaneFind', findDialog:'AdvancedFind',
  newQuickStyle:'QuickStylesNew', applyStyles:'QuickStylesApply', selectObjects:'SelectMenu',
  replaceDialog:'ReplaceDialog', select:'SelectMenu', selectAll:'SelectAll', editing:'NavigationPaneFind',
  dictation:'Dictate', dictate:'Dictate', proof:'Editor', goto:'GoTo',
  cover:'CoverPageInsertGallery', blankPage:'BlankPageInsert', pageBreak:'PageBreakInsertWord',
  /// 插入表格、属性、绘制和转换使用各自的 Word 命令图标。
  insertTable:'TableInsertGallery', tableDialog:'TableInsertDialogWord', tableProperties:'TableProperties',
  drawTable:'TableDrawTable', textConvertTable:'TableConvertTextToTable', quickTables:'TableInsertGallery',
  pictures:'PictureInsertFromFile', insertOleWorksheet:'TableExcelSpreadsheetInsert',
  picture:'PictureInsertFromFile', shapes:'ShapesInsertGallery', insertIcons:'IconInsertFromFile',
  insertModel3D:'Insert3DModel', modelSources:'Insert3DModel', diagram:'SmartArtInsert', chart:'ChartInsert', screenImage:'ScreenshotInsertGallery',
  links:'HyperlinkInsert', link:'HyperlinkInsert', bookmark:'BookmarkInsert',
  crossReference:'CrossReferenceInsert', newComment:'InsertNewComment',
  headers:'HeaderInsertGallery', footers:'FooterInsertGallery', pageNumbers:'PageNumberInsertGallery',
  textBox:'TextBoxInsertGallery', parts:'QuickPartsInsertGallery', wordArt:'WordArtInsertGallery', dropCap:'DropCapGallery',
  signature:'SignatureLineInsert', dateTime:'DateAndTimeInsert', storyDate:'DateAndTimeInsert',
  insertObject:'ObjectInsert', insertFileText:'TextFromFileInsert', equations:'EquationInsertGallery', symbols:'SymbolInsertGallery',
  'pageNumber:none':'PageNumbersRemove', 'pageNumber:footer':'PageNumberInsertGallery', 'pageNumber:header':'PageNumberInsertGallery',
  themes:'ThemesGallery', themeColors:'ThemeColorsGallery', themeFonts:'ThemeFontsGallery', defaultStyle:'SetAsDefault',
  watermarks:'WatermarkGallery', pageColor:'PageColorPicker', pageBorder:'PageBorders',
  margins:'PageMarginsGallery', orientation:'PageOrientationGallery',
  size:'PageSizeGallery', columns:'ColumnsGallery', columnsDialog:'ColumnsGallery', breaks:'BreaksGallery', lineNumbers:'LineNumberingGallery',
  'layoutValue:orientation,portrait':'PageOrientation', 'layoutValue:orientation,landscape':'PageOrientation',
  hyphenation:'HyphenationGallery', pageSetup:'PageSetupDialog', grid:'GenkoSettings',
  objectPosition:'ObjectPositionGallery', objectWrap:'TextWrappingGallery', editWrapPoints:'ObjectEditPoints',
  objectForward:'ObjectBringForwardMenu', objectBackward:'ObjectSendBackwardMenu', objects:'SelectionPane',
  objectAlign:'ObjectsAlignMenu', objectGroup:'ObjectsGroupMenu', groupObjects:'ObjectsGroup',
  'objectAlign:center':'ObjectsAlignCenterHorizontalSmart', 'objectAlign:right':'ObjectsAlignRightSmart',
  'objectAlign:top':'ObjectsAlignTopSmart', 'objectAlign:middle':'ObjectsAlignMiddleVerticalSmart', 'objectAlign:bottom':'ObjectsAlignBottomSmart',
  'objectAlign:distribute-horizontal':'AlignDistributeHorizontally', 'objectAlign:distribute-vertical':'AlignDistributeVertically',
  'objectLayer:forward':'ObjectBringForward', 'objectLayer:front':'ObjectBringToFront',
  'objectLayer:backward':'ObjectSendBackward', 'objectLayer:back':'ObjectSendToBack',
  ungroupObjects:'ObjectsUngroup', regroupObjects:'ObjectsRegroup', rotate:'ObjectRotateGallery',
  'rotateObject:90':'ObjectRotateRight90', 'rotateObject:-90':'ObjectRotateLeft90',
  'rotateObject:flipHorizontal':'ObjectFlipHorizontal', 'rotateObject:flipVertical':'ObjectFlipVertical',
  objectLayout:'FormatObject', toc:'TableOfContentsGallery', headingLevels:'TableOfContentsAddTextGallery',
  insertToc:'TableOfContentsGallery', updateToc:'TableOfContentsUpdate', footnote:'FootnoteInsert', endnote:'EndnoteInsert',
  nextNote:'FootnoteNext', notes:'FootnoteShow', citation:'CitationInsert', sources:'CitationManageSources',
  bibliography:'BibliographyGallery', caption:'CaptionInsert', tableIndex:'TableOfFiguresInsert',
  insertIndex:'IndexInsert', envelope:'EnvelopesAndLabels', labels:'Labels',
  mergeStart:'MailMergeStartMailMergeMenu', mergeRecipients:'MailMergeSelectRecipientsMenu',
  loadRecipients:'MailMergeRecepientsUseExistingList', newRecipients:'MailMergeCreateList',
  'mergeType:信函':'MailMergeStartLetters', 'mergeType:目录':'MailMergeWizard',
  finishMerge:'MailMergeMergeToDocument', saveMerge:'MailMergeMergeToDocument',
  recipients:'MailMergeRecipientsEditList', highlightFields:'MailMergeHighlightMergeFields',
  addressBlock:'MailMergeInsertAddressBlock', greeting:'MailMergeInsertGreetingLine',
  mergeFields:'MailMergeMergeFieldInsert', mergeRules:'MailMergeRulesMenu',
  mergePreview:'MailMergePreviewResults', mergeFinish:'MailMergeFinishAndMergeMenu', checkMerge:'MailMergeCheckForErrors',
  'mergeNavigate:first':'MailMergeGoToFirstRecord', 'mergeNavigate:last':'MailMergeGoToLastRecord',
  'mergeNavigate:-1':'MailMergeGoToPreviousRecord', 'mergeNavigate:1':'MailMergeGoToNextRecord',
  wordCount:'WordCount', thesaurus:'Thesaurus', readAloud:'ReadAloud', accessibility:'AccessibilityChecker',
  translate:'TranslateMenu', deleteComment:'ReviewDeleteComment', comments:'ShowCommentGutter',
  'commentNavigate:-1':'ReviewPreviousCommentWord', 'commentNavigate:1':'ReviewNextCommentWord',
  tracking:'ReviewTrackChanges', reviewDisplay:'ReviewDisplayForReview', revisions:'ReviewingPane',
  accept:'ReviewAcceptChange', reject:'ReviewRejectChange', 'revisionNavigate:-1':'ReviewPreviousChange',
  'revisionNavigate:1':'ReviewNextChange', compare:'ReviewCompare', restrict:'RestrictEditing',
  readMode:'ReadingMode', printMode:'PrintLayoutView', webMode:'WebLayoutView', outline:'OutlineView',
  'navTab:headings':'ViewDocumentActionsPane', 'navTab:pages':'ViewMultiplePages', 'navTab:results':'FindDialog',
  draftMode:'DraftView', focus:'FocusMode', vertical:'PageMovementVertical', multiplePages:'ViewMultiplePages',
  zoomDialog:'ZoomDialog', zoom100:'Zoom100', onePage:'ZoomOnePage', pageWidth:'ZoomPageWidth',
  newWindow:'WindowNew', arrangeAll:'WindowArrangeAll', toggleSplit:'WindowSplit', sideBySide:'ViewSideBySide',
  syncScroll:'SynchronousScrolling', resetComparison:'ResetWindowPosition', windowSwitch:'WindowSwitchMenu',
  macros:'MacrosMenu', macroList:'Macros', macroRecord:'MacroRecord', macroStop:'MacroStopRecording',
  macroPause:'MacroPauseRecording', macroVisualBasic:'VisualBasic', macroRun:'Macros',
  help:'Help', tableRepeatHeader:'TableRepeatHeaderRows', tableGridlines:'TableShowGridlines',
  tableShade:'TableShadingColorPicker', tableSelect:'TableSelectMenu', tableDelete:'TableDeleteMenu',
  'tableOp:addRowBefore':'TableInsertRowsAbove', 'tableOp:addRowAfter':'TableInsertRowsBelow',
  'tableOp:addColumnBefore':'TableInsertColumnsLeft', 'tableOp:addColumnAfter':'TableInsertColumnsRight',
  'tableOp:mergeCells':'TableMergeCells', tableSplitCells:'TableSplitCells', splitTable:'TableSplitTable',
  tableAutoFit:'TableAutoFitMenu', tableRowHeight:'TableRowHeight', tableColumnWidth:'TableColumnWidth',
  'tableDistribute:rows':'TableDistributeRows', 'tableDistribute:columns':'TableDistributeColumns',
  'tableCellAlign:top-left':'TableCellAlignTopLeft', 'tableCellAlign:top-center':'TableCellAlignTopCenter',
  'tableCellAlign:top-right':'TableCellAlignTopRight', 'tableCellAlign:center-left':'TableCellAlignCenterLeft',
  'tableCellAlign:center-center':'TableCellAlignCenter', 'tableCellAlign:center-right':'TableCellAlignCenterRight',
  'tableCellAlign:bottom-left':'TableCellAlignBottomLeft', 'tableCellAlign:bottom-center':'TableCellAlignBottomCenter',
  'tableCellAlign:bottom-right':'TableCellAlignBottomRight', tableTextDirection:'TableTextDirection',
  tableCellMargins:'TableCellMargins', tableSort:'SortDialog', tableConvertText:'TableConvertToText',
  pictureCorrections:'PictureCorrectionsGallery', pictureColor:'PictureColorGallery',
  pictureTransparency:'PictureTransparencyGallery', pictureCompress:'PicturesCompress', pictureReset:'PictureReset',
  pictureBorder:'PictureBorderColorPicker', imageAlt:'AltTextPane', pictureCrop:'PictureCropMenu', imageSize:'SizeAndPositionDialog',
  cropImage:'PictureCrop', 'pictureReset:size':'PictureResetAndSize',
  'customColor:fontColor':'FontColorMoreColorsDialog', 'customColor:pictureBorder':'ObjectBorderOutlineColorMoreColorsDialog',
  editTextBox:'EditText', textBoxFormat:'FormatShape', header:'HeaderFooterGoToHeader', footer:'HeaderFooterGoToFooter',
  'storySection:-1':'HeaderFooterPreviousSection', 'storySection:1':'HeaderFooterNextSection',
  endStory:'HeaderFooterClose', storyImage:'PictureInsertFromFile', insertNamedField:'FieldInsert', wordFieldDialog:'FieldInsert',
};

export const wordLabelImages = {
  '文字效果':'TextEffectsGallery', '字体颜色':'FontColorPicker', '效果':'ThemeEffectsGallery',
  '段落间距':'ParagraphSpacingGallery', '分散对齐':'DistributeHorizontally',
  '中文信封':'EnvelopesAndLabels', '匹配域':'MailMergeMatchFields', '更新标签':'MailMergeUpdateLabels',
  '标记条目':'IndexMarkEntry', '更新索引':'IndexUpdate', '更新表格':'TableOfFiguresUpdate',
  '标记引文':'TableOfAuthoritiesMarkCitation', '插入引文目录':'TableOfAuthoritiesInsert',
  '更新引文目录':'TableOfAuthoritiesUpdate', '并排':'PageMovementSideToSide', '沉浸式阅读器':'ImmersiveReader',
  '反馈':'FileFeedback', '显示培训':'HelpTraining', '新增功能':'WhatsNew',
  '更改图片':'PictureChange', '编号':'Numbering', '选择对象':'ObjectsSelect',
  '插入表格…':'TableInsertDialogWord', '重设图片和大小':'PictureResetAndSize',
  '图片更正选项…':'PictureCorrectionsDialog', '图片颜色选项…':'PictureRecolorMoreColorsDialog',
  '删除页码':'PageNumbersRemove', '查看网格线':'ViewGridlines',
};

export const wordFallbackImages = {
  Clipboard:'Paste', Copy:'Copy', Scissors:'Cut', Paintbrush:'FormatPainter', Save:'FileSave',
  FolderOpen:'FileOpen', FilePlus2:'FileNewDefault', Printer:'PrintPreviewAndPrint', Undo2:'Undo', Redo2:'RedoOrRepeat',
  Search:'NavigationPaneFind', Replace:'ReplaceDialog', Layers:'SelectionPane', Image:'PictureInsertFromFile',
  Folder:'FileOpen', Files:'FileSaveAs', FileText:'FileNewDefault', House:'FileNewDefault',
  Link2:'HyperlinkInsert', Table:'TableInsertGallery', ChartColumn:'ChartInsert', BookOpen:'ReadingMode',
  Globe:'WebLayoutView', MessageSquarePlus:'InsertNewComment', CircleHelp:'Help', Mic:'Dictate',
  TextWrap:'TextWrappingGallery', Group:'ObjectsGroup', Ungroup:'ObjectsUngroup', RotateCw:'ObjectRotateRight90',
};

const wordImageAliases = {
  DistributeHorizontally:'AlignDistributeHorizontally', DraftView:'ViewDraftView', EndnoteInsert:'EndnoteInsertWord',
  Labels:'LabelInsert', MacroPauseRecording:'MacroRecorderPause', MacroStopRecording:'MacroRecordOrStop',
  Macros:'MacroPlay', MacrosMenu:'MacroPlay', MailMergeCheckForErrors:'MailMergeAutoCheckForErrors',
  MailMergeGoToLastRecord:'MailMergeGotToLastRecord', MailMergeInsertAddressBlock:'MailMergeAddressBlockInsert',
  MailMergeInsertGreetingLine:'MailMergeGreetingLineInsert',
  MailMergePreviewResults:'MailMergeResultsPreview', MailMergeSelectRecipientsMenu:'MailMergeRecepientsUseExistingList',
  MultilevelList:'MultilevelListGallery', ObjectInsert:'OleObjectInsertMenu', ObjectsAlignMenu:'ObjectsAlignLeftSmart',
  OutlineView:'ViewOutlineView', PictureColorGallery:'PictureColorDialog', PrintLayoutView:'ViewPrintLayoutView',
  WebLayoutView:'ViewWebLayoutView', TableSplitCells:'SplitCells',
};

const wordModernAliases = {
  FontSizeIncrease:'FontSizeIncreaseWord', FontSizeDecrease:'FontSizeDecreaseWord',
  ChangeCase:'ChangeCaseGallery', PhoneticGuide:'AsianLayoutPhoneticGuide',
  EncloseCharacters:'AsianLayoutCharactersEnclose', Bullets:'BulletsGalleryWord',
  Numbering:'NumberingGalleryWord', MultilevelList:'MultilevelListGallery',
  IndentIncrease:'IndentIncreaseWord', IndentDecrease:'IndentDecreaseWord',
  SortDialog:'SortDialogClassic', ShowAll:'EastAsianEditingMarks',
  DistributeHorizontally:'ParagraphDistributed', PictureInsertFromFile:'FlyoutAnchorInsertPictures',
  Insert3DModel:'Insert3DModelDefault', PageNumberInsertGallery:'HeaderFooterPageNumberInsert',
  DropCapGallery:'DropCapInsertGallery', ObjectInsert:'OleObjectctInsert',
  ParagraphSpacingGallery:'ParagraphSpacing', SetAsDefault:'QuickStylesSetAsDefault',
  PageBorders:'PageBorderAndShadingDialog', ColumnsGallery:'TableColumnsGallery',
  LineNumberingGallery:'LineNumbersMenu', HyphenationGallery:'HyphenationMenu',
  ObjectPositionGallery:'PicturePositionGallery', TextWrappingGallery:'TextWrapGallery',
  ObjectsAlignMenu:'ObjectAlignMenu',
};

const wordLayoutInputImages = {
  indentLeft:'ParagraphIndentLeft', indentRight:'ParagraphIndentRight',
  spaceBefore:'ParagraphSpaceBefore', spaceAfter:'ParagraphSpaceAfter',
};
/** @brief 布局功能区的原生图标及已采集的命令状态。 */
const wordNativeLayoutGlyphs = {
  large:{
    writingDirection:0,margins:1,orientation:2,size:3,columns:4,grid:5,
    ':objectPosition':6,':objectWrap':7,':objectLayer:forward':8,':objectLayer:backward':9,objects:10,
    objectPosition:11,objectWrap:12,'objectLayer:forward':13,'objectLayer:backward':14,
    ':writingDirection':15,':columns':16,
  },
  small:{breaks:0,lineNumbers:1,hyphenation:2,objectAlign:3,':objectGroup':4,':rotate':5,
    indentLeft:6,indentRight:7,spaceBefore:8,spaceAfter:9,rotate:10},
};
/** @brief 每份功能区图集的逻辑宽度及可复用范围。 */
const nativeRibbonSheets={
  layout:{width:544},
  document:{width:1184},
  main:{width:wordMainRibbonControls.width},
};

/**
 * @brief 查找独立于显示比例的原生功能区图标。
 * @param {HTMLButtonElement|null} control 所属按钮。
 * @param {string} tab 功能区标签标识。
 * @param {string} command 命令及可选参数。
 * @returns {object|null} 图集、逻辑大小、索引及禁用图像状态。
 */
function nativeRibbonGlyph(control,tab,command) {
  /// 对象格式标签与布局标签共用排列命令和同一份图标。
  const layout=tab==='layout'||Boolean(control?.closest('.r-layout-arrange'));
  const documentGlyphs=wordNativeDocumentGlyphs[tab];
  const sheet=layout?'layout':documentGlyphs?'document':'main';
  const bands=layout?wordNativeLayoutGlyphs:documentGlyphs||wordMainRibbonControls.tabs[tab];
  const large=Boolean(control?.classList.contains('large')||control?.closest('.r-split-large'));
  const entries=bands?.[large?'large':'small'];
  const disabledSlot=control?.disabled?entries?.[':'+command]:undefined;
  const slot=disabledSlot??entries?.[command];
  if (slot==null) return null;
  return {sheet,slot,large,width:nativeRibbonSheets[sheet].width,disabled:disabledSlot!=null};
}
/** @brief 按选项卡、控件和启用状态索引本机浅色 144 DPI 图标。 */
const wordNativeDocumentGlyphs = {
  references:{
    large:{toc:0,footnote:1,citation:2,caption:3,markIndexEntry:4,markCitation:5},
    small:{headingLevels:0,updateToc:1,endnote:2,nextNote:3,':notes':4,sources:5,citationStyle:6,
      bibliographyMenu:7,tableIndex:8,':tableIndex:update':9,crossReference:10,insertIndex:11,
      ':insertIndex:update':12,insertAuthorities:13,':insertAuthorities:update':14},
  },
  mailings:{
    large:{chineseEnvelope:6,envelope:7,labels:8,mergeStart:9,mergeRecipients:10,':recipients':11,
      ':highlightFields':12,':addressBlock':13,':greeting':14,':insertDefaultField':15,':mergePreview':16,':mergeFinish':17},
    small:{':mergeRules':15,':matchMergeFields':16,':updateMergeLabels':17,':mergeNavigate:first':18,
      ':mergeNavigate:-1':19,':mergeNavigate:1':20,':mergeNavigate:last':21,':findRecipient':22,':checkMerge':23},
  },
  review:{
    large:{proof:18,spellOptions:19,thesaurus:20,wordCount:21,readAloud:22,accessibility:23,language:24,
      newComment:25,':deleteComment':26,':commentNavigate:-1':27,':commentNavigate:1':28,comments:29,
      markupFilter:30,tracking:31,'applySelectedRevision:keep,,next':32,'applySelectedRevision:discard,,next':33,
      compareMenu:34,restrict:35,inkVisibility:36},
    small:{'convertChinese:simplified':24,'convertChinese:traditional':25,chineseConvertDialog:26,reviewDisplay:27,
      reviewMarkup:28,revisions:29,'revisionNavigate:-1':30,'revisionNavigate:1':31},
  },
};
/** @brief 将功能区大型图标及其原始坐标统一登记。 */
const officeLargeVectors={...officeInsertVectors,...officeReviewVectors,...officeTabVectors,...officeModelVectors,...officeHomeVectors};

/** @brief 汇总各选项卡的可缩放图标，保留每个命令各自的坐标系。 */
const wordVectorImages={...officeFontVectors,...officeParagraphVectors,...officePageVectors,...officeWindowVectors,...officeLargeVectors};

/** @brief 扩展命令使用各自的 Word 矢量图标标识。 */
const wordTabImages = {
  nextNotes:'FootnoteNext', footnoteSettings:'FootnoteShow', bibliographyMenu:'BibliographyGallery',
  chineseEnvelope:'EnvelopeChineseDialog', matchMergeFields:'MailMergeMatchFields', updateMergeLabels:'MailMergeUpdateLabels', findRecipient:'MailMergeFindRecipient',
  spellOptions:'SpellingAndGrammar',reviewMarkup:'ReviewShowMarkup',markupFilter:'ReviewFilterMarkup',
  reviewPane:'ReviewingPane', compareMenu:'ReviewCompare', protectMenu:'RestrictEditing', sidePages:'PageMovementSideToSide',
  applySelectedRevision:'ReviewAcceptChange',commentDisplay:'ShowCommentGutter',deleteComments:'ReviewDeleteComment',
  quickChartLayout:'ChartQuickLayout', chartElements:'ChartAddElement', chartColors:'ChartChangeColors',
  selectChartData:'ChartSelectData', editChartDataMenu:'ChartEditData', chartEditData:'ChartEditData', chartChangeType:'ChartChangeType',
};

/**
 * @brief 以功能区控件的命令及语义定位适合的图标。
 * @param {HTMLElement} marker 图标占位元素。
 * @returns {object|null} 矢量绘制信息或备用图集位置。
 */
export function nativeImageFor(marker) {
  const glyph=marker.dataset.icon;
  /// 文件导航、搜索框和 AI 协作界面使用现代线条矢量图标，避免被误映射为旧版功能区命令位图。
  if (marker.closest('.backstage-nav, .recent-search, .nav-search, .ai-sidebar, .ai-inline-bar, .ai-canvas-review-bar, .ai-settings-dialog, .ai-entry-btn, .ai-mini-trigger')) return null;
  if (glyph==='ChevronDown' || marker.classList.contains('chevron') || marker.closest('.close-button, .window-button')) return null;
  const control=marker.closest('button');
  const action=control?.dataset.menu||control?.dataset.action;
  const arg=control?.dataset.arg;
  const title=(control?.getAttribute('aria-label')||control?.title||control?.textContent||'').trim();
  const tab=marker.closest('[data-ribbon-tab]')?.dataset.ribbonTab;
  const layoutInput=marker.closest('.r-number')?.querySelector('input[data-change]')?.dataset.change.replace(/Lines$/,'');
  const contextImage = layoutInput ? wordLayoutInputImages[layoutInput]
    : tab==='insert' && action==='insertNumber' ? 'NumberInsert'
    : tab==='home' && action==='firstLine' ? 'FirstLineIndent'
    : tab==='review'&&action==='proof' ? 'ReviewEditor'
    : tab==='review'&&action==='applySelectedRevision'&&arg?.startsWith('discard') ? 'ReviewRejectChange'
    : tab==='review'&&action==='reviewDisplay' ? 'ReviewShowMarkup'
    : tab==='references'&&action==='crossReference' ? 'CrossReferenceInsert'
    : tab==='references'&&marker.closest('.r-citation-style') ? 'BibliographyGallery'
    : action==='writingDirection' ? 'TextDirectionGalleryWord' : undefined;
  const candidates = [
    marker.dataset.officeIcon, contextImage, wordLabelImages[title],
    wordCommandImages[`${action}:${arg}`], wordTabImages[action], wordCommandImages[action], wordFallbackImages[glyph],
  ];
  const hasSwatch=control?.classList.contains('split-main')&&control.querySelector('.command-swatch');
  /// 区分拆分按钮主命令、正文测量框和引文样式选择框。
  const command=layoutInput||(marker.closest('.r-citation-style')?'citationStyle':action)+(arg==null?'':':'+arg);
  const nativeGlyph=nativeRibbonGlyph(control,tab,command);
  for (const candidate of candidates.filter(Boolean)) {
    const modern=wordModernAliases[candidate]||candidate;
    const baseName=`${modern}Base`;
    /// 优先查找精确命令矢量，其次查找设备支持的现代图集。
    const modernName=hasSwatch&&(Object.hasOwn(wordVectorImages,baseName)||Object.hasOwn(modernIndex,baseName))?baseName:Object.hasOwn(officeLargeVectors,candidate)?candidate:modern;
    if (Object.hasOwn(wordVectorImages,modernName)) {
      const viewBox=Object.hasOwn(officeLargeVectors,modernName)?'0 0 32 32':'0 0 16 16';
      return {name:modernName,vector:wordVectorImages[modernName],viewBox,nativeGlyph};
    }
    if (Object.hasOwn(modernIndex,modernName)) {
      const value=modernIndex[modernName];
      return {name:modernName,column:value%16,row:Math.floor(value/16),modern:true,nativeGlyph};
    }
    const legacy=wordImageAliases[candidate]||candidate;
    if (Object.hasOwn(index,legacy)) {
      const value=index[legacy];
      return {name:legacy,column:value%16,row:Math.floor(value/16),nativeGlyph};
    }
  }
  /// 原生图集也可提供独立的命令图标。
  return nativeGlyph?{nativeGlyph}:null;
}
