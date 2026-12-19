/** @file ai-agent.js
 *  @brief Cursor 风格的 Word-Native 多轮 Tool-Calling Agent 编排器。
 *  @details 负责组装 Skill 规范、文档初始快照与标准 MCP Word 工具集，驱动多轮「模型决策 -> 执行原生 Word 工具 -> 实时渲染到画布 -> 回传结果」循环，并在极少数不支持原生 tools 的中转接口上自动优雅降级。
 */
import {
  buildAgentMessages,
  buildAskMessages,
  parseStructuredEditResponse,
  runApiStream,
  runApiTurn,
} from './ai-engine.js';
import {
  extractEditableBlocks,
  finalizeAiHunkStreaming,
  groupContiguousEdits,
  streamDiffIntoRange,
  streamWordBlocks,
} from './ai-diff.js';
import { getSkillById } from './ai-skills.js';
import { extractStoryRichConfig } from './header-footer-story.js';
import { detectCoverFormMisalignment, findWordTool, getWordToolSchemas, listTopLevelBlocks } from './ai-word-tools.js';

const MAX_AGENT_TURNS = 25;

const ALIGN_LABEL_MAP = {
  left: '左对齐',
  center: '居中',
  right: '右对齐',
  justify: '两端对齐',
  distributed: '分散对齐',
};

/**
 * @brief 从流式传输中的半成品工具 JSON 参数里实时抽取可读中文/正文与版式参数预览，避免把原始 JSON 括号展示给用户。
 */
function extractReadableToolPreview(rawTail) {
  const src = String(rawTail || '');
  if (!src) return '';
  const pieces = [];
  const regex = /"(?:title|subtitle|sectionTitle|caption|text|newText|summary|header|footer|boldPrefix|label|desc|prompt|templateName|finalReply)"\s*:\s*"((?:[^"\\]|\\.)*)(?:"|$)/g;
  let m;
  while ((m = regex.exec(src)) !== null) {
    const val = m[1]
      .replace(/\\n/g, ' ')
      .replace(/\\"/g, '"')
      .replace(/\\\\/g, '\\')
      .trim();
    if (val && val.length >= 2 && !val.startsWith('<svg')) {
      pieces.push(val);
    }
  }
  if (pieces.length) return pieces.slice(-3).join('\n');

  // 提取排版/版式/表格/图形关键参数摘要，确保纯格式化工具流式传输时也有直观进度反馈
  const metaHints = [];
  const idxMatch = src.match(/"(?:blockIndices|replaceBlockIndices)"\s*:\s*\[([^\]]{1,36})/);
  if (idxMatch?.[1]?.trim()) metaHints.push(`区块 [${idxMatch[1].trim()}]`);
  const singleIdx = src.match(/"blockIndex"\s*:\s*(\d+)/);
  if (singleIdx?.[1]) metaHints.push(`区块 #${singleIdx[1]}`);
  const fontMatch = src.match(/"fontFamily"\s*:\s*"([^"\\]{1,24})"/);
  if (fontMatch?.[1]) metaHints.push(`字体 ${fontMatch[1]}`);
  const sizeMatch = src.match(/"fontSize"\s*:\s*"?(\d+(?:\.\d+)?(?:pt|px)?)"?/);
  if (sizeMatch?.[1]) metaHints.push(`字号 ${sizeMatch[1]}`);
  const alignMatch = src.match(/"align"\s*:\s*"(left|center|right|justify|distributed)"/);
  if (alignMatch?.[1]) metaHints.push(ALIGN_LABEL_MAP[alignMatch[1]] || alignMatch[1]);
  const lhMatch = src.match(/"lineHeight"\s*:\s*(\d+(?:\.\d+)?)/);
  if (lhMatch?.[1]) metaHints.push(`${lhMatch[1]} 倍行距`);
  const lspMatch = src.match(/"lineSpacingPoints"\s*:\s*(\d+(?:\.\d+)?)/);
  if (lspMatch?.[1]) metaHints.push(`固定行距 ${lspMatch[1]}pt`);
  const styleMatch = src.match(/"style"\s*:\s*"([^"\\]{2,24})"/);
  if (styleMatch?.[1]) metaHints.push(`样式 ${styleMatch[1]}`);
  if (/"svg(?:Illustration)?"\s*:\s*"<svg/i.test(src)) metaHints.push('正在绘制高清矢量图形元素…');
  if (metaHints.length) return metaHints.slice(0, 5).join(' · ');

  /// 若尚未匹配到具名字段，提取列表/表格字符串项
  const strRegex = /"([^"\\]{3,80})"(?:\s*,|\s*\])/g;
  while ((m = strRegex.exec(src)) !== null) {
    const v = m[1].trim();
    if (v && !/^(paragraph|heading|bulletList|orderedList|table|callout|center|left|right|justify|portrait|landscape|normal|footer|header|accent_grid|three_line|clean_classic|cover_form|borderless|info|tip)$/i.test(v)) {
      pieces.push(v);
    }
  }
  return pieces.slice(-4).join(' · ');
}

function describeBlockTag(b) {
  if (b.nodeType === 'heading') return `H${b.level || 1}`;
  if (b.nodeType === 'orderedList') return `OrderedList:${b.node?.childCount || 0}项`;
  if (b.nodeType === 'bulletList') return `BulletList:${b.node?.childCount || 0}项`;
  if (b.nodeType === 'table') return `Table:${b.tableRows || 0}行`;
  if (b.nodeType === 'wordChart') return 'Chart';
  if (b.nodeType === 'wordGroup') return 'NativeDiagram';
  if (b.nodeType === 'image') return 'Image';
  if (b.nodeType === 'wordTextBox') return 'TextBox';
  if (b.nodeType === 'tableOfContents') return 'TOC';
  if (b.nodeType === 'pageBreak') return 'PageBreak';
  if (b.paragraphStyle === 'title') return 'Title';
  if (b.paragraphStyle === 'subtitle') return 'Subtitle';
  if (b.shade) return `P·底纹${b.shade}`;
  return 'P';
}

function describeBlockFormatHints(b) {
  const hints = [];
  if (b.align === 'center') hints.push('居中');
  else if (b.align === 'right') hints.push('右对齐');
  else if (b.align === 'distributed') hints.push('分散对齐');
  if (b.dropCap?.mode) hints.push(`首字下沉${b.dropCap.lines || 3}行`);
  if (b.wrapMode && b.wrapMode !== 'inline') hints.push(`环绕:${b.wrapMode}`);
  if (b.fontFamily) hints.push(String(b.fontFamily).replace(/\s*\(.*\)/, ''));
  if (b.fontSize) hints.push(String(b.fontSize));
  if (b.firstLine > 0) hints.push(`首行${Math.round(b.firstLine)}pt`);
  const sb = Number(b.node?.attrs?.spaceBefore) || 0;
  const sa = Number(b.node?.attrs?.spaceAfter) || 0;
  if (sb >= 16) hints.push(`段前${Math.round(sb)}pt`);
  if (sa >= 16) hints.push(`段后${Math.round(sa)}pt`);
  if (b.node?.attrs?.paragraphBorders?.bottom) hints.push('底边线');
  if (b.nodeType === 'table') {
    const pct = b.node?.attrs?.preferredWidth?.value;
    if (pct && pct < 100) hints.push(`${pct}%宽`);
  }
  return hints.join('·');
}

function formatBlockBriefLine(b, maxLen = 92, { includeFormat = true } = {}) {
  const baseTag = describeBlockTag(b);
  const pagePrefix = b.page ? `P${b.page}·` : '';
  const breakFlags = [
    b.pageBreakBefore ? '段前分页' : '',
    b.pageBreakAfter ? '段后分页' : '',
  ].filter(Boolean).join(',');
  const fmtHints = includeFormat ? describeBlockFormatHints(b) : '';
  const fullTag = [
    `${pagePrefix}${baseTag}`,
    breakFlags,
    fmtHints,
  ].filter(Boolean).join('·');
  const pending = b.pendingChange ? `[${b.pendingChange}]` : '';
  const flat = String(b.text || '').replace(/\s*\n\s*/g, ' ⏎ ').trim();
  const limit = (b.nodeType === 'wordGroup' || b.nodeType === 'image') ? Math.max(maxLen, 260) : maxLen;
  return `[${b.index}][${fullTag}]${pending} ${flat.slice(0, limit)}${flat.length > limit ? '…' : ''}`;
}

/**
 * @brief 通用文档版面与结构完整性检查（不绑定任何特定文体，适用于任意 Word 编辑任务）。
 */
function detectGeneralDocumentAnomalies(blocks, layout = {}, userPrompt = '') {
  const issues = [];
  for (const w of detectCoverFormMisalignment(blocks)) {
    issues.push(w.issue);
  }

  // 1. 检测相邻或近邻重复标题/重复段落（典型因忘记传 replaceBlockIndices 导致新旧内容上下堆叠）
  const normText = s => String(s || '').replace(/[\s\u3000.,，。：:|｜—\-()（）[\]【】]+/g, '').toLowerCase();
  for (let i = 0; i < blocks.length; i++) {
    const a = blocks[i];
    const na = normText(a.text);
    if (na.length < 4 || a.nodeType === 'tableOfContents' || a.nodeType === 'pageBreak') continue;
    const isTitleOrHeadingA = a.nodeType === 'heading' || a.paragraphStyle === 'title' || a.paragraphStyle === 'subtitle' || a.align === 'center';
    if (!isTitleOrHeadingA) continue;
    for (let j = i + 1; j <= Math.min(blocks.length - 1, i + 5); j++) {
      const b = blocks[j];
      if (b.nodeType === 'tableOfContents' || b.nodeType === 'pageBreak') break;
      const nb = normText(b.text);
      if (nb.length >= 4 && na === nb) {
        issues.push(`区块 [${a.index}] 与 [${b.index}] 出现完全重复的标题/居中文本（「${String(a.text || '').trim().slice(0, 28)}」），说明新增区块后未替换/移除被替代的旧区块，导致新旧内容上下重复堆叠，请清理多余旧块。`);
        break;
      }
    }
  }

  // 2. 检测独立首页（扉页/封面）是否仍残留全局页眉或页码
  if (blocks.length >= 2) {
    let firstBreakIdx = -1;
    for (let i = 0; i < Math.min(blocks.length - 1, 10); i++) {
      if (blocks[i].nodeType === 'heading' || blocks[i].nodeType === 'tableOfContents') break;
      if (blocks[i].pageBreakAfter || blocks[i].nodeType === 'pageBreak' || blocks[i + 1]?.pageBreakBefore) {
        firstBreakIdx = i;
        break;
      }
    }
    const hasStory = Boolean(layout?.header || layout?.footer || layout?.pageNumber);
    if (firstBreakIdx >= 0 && hasStory && !layout?.differentFirstPage) {
      issues.push(`区块 [0..${firstBreakIdx}] 已独立占第 1 页，但当前页面设置 differentFirstPage=false，第 1 页仍会显示正文页眉/页码；若第 1 页为独立封面或扉页，建议调用 word_set_page_layout({ differentFirstPage: true }) 隐藏首页页眉页码。`);
    }
  }

  // 3. 检测未按要求完成的生硬占位符
  if (!/(?:空白模版|填空|请填写)/.test(String(userPrompt || ''))) {
    const rawPlaceholderBlocks = blocks.filter(b => /(?:（请填写）|\(请填写\)|\[请填写\]|【请填写】)/.test(String(b.text || '')));
    if (rawPlaceholderBlocks.length) {
      issues.push(`区块 [${rawPlaceholderBlocks.map(b => b.index).join(', ')}] 含生硬的「（请填写）」文字；建议改为留空的下划线表单格或结合文档主题拟定得体内容。`);
    }
  }

  return issues;
}

/**
 * @brief 写操作执行后的闭环版面与内容核验快照，让智能体实时看见修改后的真实区块排布、页码变化与潜在版面异常。
 */
function buildPostEditVerification(host, touchedHintIndices = [], userPrompt = '') {
  const editor = host.getEditor?.();
  if (!editor) return null;
  const docMeta = host.getDocument?.() || {};
  const layout = docMeta.layout || {};
  const blocks = listTopLevelBlocks(editor, { pageAt: host.getPageAtPos });
  const totalPages = host.getPageCount?.() || 1;

  const validHints = touchedHintIndices.filter(i => Number.isInteger(i) && i >= 0);
  const minIdx = validHints.length ? Math.max(0, Math.min(...validHints) - 2) : 0;
  const maxIdx = validHints.length
    ? Math.min(blocks.length - 1, Math.max(...validHints) + 6)
    : Math.min(blocks.length - 1, 10);

  const previewSet = new Map();
  // 若触及了文档前部，始终附带前 8 块以便完整核验首页/目录衔接关系
  if (minIdx <= 6) {
    for (let i = 0; i <= Math.min(blocks.length - 1, Math.max(7, maxIdx)); i++) {
      previewSet.set(i, formatBlockBriefLine(blocks[i], 120));
    }
  } else {
    for (let i = minIdx; i <= maxIdx; i++) {
      previewSet.set(i, formatBlockBriefLine(blocks[i], 120));
    }
  }

  const qualityChecks = detectGeneralDocumentAnomalies(blocks, layout, userPrompt);

  const headerRich = extractStoryRichConfig(layout, 'header', 'default');
  const footerRich = extractStoryRichConfig(layout, 'footer', 'default');
  return {
    layoutState: {
      totalPages,
      totalBlocks: blocks.length,
      header: layout.header || '',
      headerHasLogo: headerRich.hasLogo,
      footer: layout.footer || '',
      footerHasLogo: footerRich.hasLogo,
      pageNumber: layout.pageNumber || '',
      differentFirstPage: Boolean(layout.differentFirstPage),
    },
    resultingBlocksPreview: [...previewSet.values()],
    ...(qualityChecks.length ? { qualityChecks } : {}),
  };
}

const ATOMIC_SINGLE_TURN_TOOLS = new Set([
  'word_edit_selection',
  'word_replace_blocks',
  'word_format_blocks',
  'word_manage_pagination',
  'word_find_replace',
  'word_delete_blocks',
  'word_format_table',
  'word_edit_table',
  'word_resize_diagram',
  'word_insert_textbox_or_image',
  'word_generate_and_insert_image',
  'word_set_page_layout',
  'word_add_comment',
]);

/**
 * @brief 按当前指令、技能、选区与文档对象类型做按需专有工具裁剪，在不损失任何所需能力的前提下剔除无关重型 Schema（如 12KB 流程图/生图/模版训练定义），将单轮预填充体积降低 65%~80%。
 */
function buildContextAwareToolSet({ blocks, isEmpty, prompt, selection, skillId, images = [] }) {
  const text = String(prompt || '');
  const hasImages = Array.isArray(images) && images.length > 0;
  const hasTableInDoc = blocks.some(b => b.nodeType === 'table');
  const hasTocInDoc = blocks.some(b => b.nodeType === 'tableOfContents');
  const hasDiagramOrImgInDoc = blocks.some(b => b.nodeType === 'wordGroup' || b.nodeType === 'image');
  const hasTextBoxInDoc = blocks.some(b => b.nodeType === 'wordTextBox');
  const hasChartInDoc = blocks.some(b => b.nodeType === 'wordChart');

  const toolSet = new Set([
    'word_get_document_state',
    'word_read_blocks',
    'word_set_page_layout',
    'word_insert_title_block',
    'word_insert_section',
    'word_replace_blocks',
    'word_find_replace',
    'word_delete_blocks',
    'word_manage_pagination',
    'word_format_blocks',
  ]);

  if (blocks.length > 45 || /(?:搜索|检索|查找)/i.test(text)) {
    toolSet.add('word_search_document');
  }

  if (selection?.text) {
    toolSet.add('word_edit_selection');
  }

  const isBroadDocDraftOrRefactor = isEmpty
    || (skillId && skillId !== 'word-pro' && skillId !== 'format-only')
    || /(?:起草|撰写|写一|生成|新建|重构|改版|封面|扉页|首页|论文|公文|报告|方案|教程|手册|指南|白皮书|合同|协议|招标|投标|简历)/i.test(text);

  if (isBroadDocDraftOrRefactor || hasTocInDoc || /(?:目录|toc)/i.test(text)) {
    toolSet.add('word_insert_toc');
  }

  if (isBroadDocDraftOrRefactor || /(?:提示框|摘要框|引用框|注意|警告|结论框|callout)/i.test(text)) {
    toolSet.add('word_insert_callout');
  }

  const wantsTable = isBroadDocDraftOrRefactor
    || hasTableInDoc
    || /(?:表|行|列|单元格|对比|清单|明细|统计|签章|签字|信息栏|元信息)/i.test(text);
  if (wantsTable) {
    toolSet.add('word_insert_table');
    if (hasTableInDoc || isBroadDocDraftOrRefactor) {
      toolSet.add('word_edit_table');
      toolSet.add('word_format_table');
    }
  }

  const wantsDiagram = skillId === 'diagram-pro'
    || skillId === 'business-report'
    || hasDiagramOrImgInDoc
    || /(?:图|画|流程|架构|框架|拓扑|泳道|示意|路线|导图|层级|树状|组件|形状|报告|方案|白皮书|设计|diagram|flowchart|svg)/i.test(text);
  if (wantsDiagram) {
    toolSet.add('word_insert_diagram');
    toolSet.add('word_resize_diagram');
  }

  const wantsImageOrTextbox = hasImages
    || hasDiagramOrImgInDoc
    || hasTextBoxInDoc
    || skillId === 'illustrated-doc'
    || /(?:图|照片|插画|配图|生图|横幅|海报|封面|logo|徽标|图标|文本框|侧边栏|环绕|混排|签章|image|textbox|illustration)/i.test(text);
  if (wantsImageOrTextbox) {
    toolSet.add('word_insert_textbox_or_image');
  }

  const wantsAiImageGen = skillId === 'illustrated-doc'
    || /(?:配图|插图|插画|生图|生成.*图|画.*图|图文并茂|横幅图|封面图|海报|illustration)/i.test(text);
  if (wantsAiImageGen) {
    toolSet.add('word_generate_and_insert_image');
    toolSet.add('word_insert_textbox_or_image');
  }

  const wantsChart = skillId === 'business-report'
    || hasChartInDoc
    || /(?:图表|柱状|折线|饼图|雷达|趋势|统计|占比|可视化|数据|报告|方案|chart)/i.test(text);
  if (wantsChart) {
    toolSet.add('word_insert_chart');
  }

  if (/(?:批注|审阅|评论|意见|comment)/i.test(text)) {
    toolSet.add('word_add_comment');
  }

  if (skillId === 'template-train' || /(?:模版|模板|训练|保存样式|提取样式|沉淀.*样式|template)/i.test(text)) {
    toolSet.add('word_save_system_template');
  }

  return toolSet;
}

/**
 * @brief 自动识别任务复杂度（无需任何手动开关）：
 *  - 局部选区润色/改格式、单句局部替换/排版/删块/缩放等简单任务自动启用超轻量工具集与单轮直达；
 *  - 多步或综合任务自动按上下文裁剪无关专有重型工具 Schema，同时保持完整多轮闭环与写后核验能力。
 */
function resolveAutomaticTaskProfile({ host, prompt, selection, skillId, readOnlyMode, images = [] }) {
  const editor = host.getEditor();
  const blocks = listTopLevelBlocks(editor);
  const fullText = editor.state.doc.textContent || '';
  const isEmpty = !fullText.trim() && blocks.length <= 1;
  const text = String(prompt || '').trim();

  if (readOnlyMode) {
    const isShortDirectAsk = blocks.length <= 35 && fullText.length <= 6000 && text.length <= 120;
    return { autoFast: isShortDirectAsk, isSimpleAtomic: false, leanToolNames: null };
  }

  const contextTools = buildContextAwareToolSet({ blocks, isEmpty, prompt: text, selection, skillId, images });

  if (Array.isArray(images) && images.length > 0) {
    return { autoFast: false, isSimpleAtomic: false, leanToolNames: contextTools };
  }

  const isNonDefaultSkill = skillId && skillId !== 'word-pro';
  // 凡涉及改版、重构、文体/格式转换、整体排版优化、新建章节/图表/封面或复合修改的指令，进入多步闭环模式（按需挂载上下文相关工具 + 写后核验自检）
  const needsMultiStepDesignOrCheck = isEmpty
    || isNonDefaultSkill
    || text.length > 46
    || /(?:起草|撰写|写一|生成|新建|重构|重排|改版|设计|优化|美化|整理|规范|标准|风格|体裁|格式|版式|排版|封面|扉页|首页|全文|章节|论文|公文|报告|方案|教程|手册|指南|合同|协议|招标|投标|简历|图表|流程图|架构图|框架图|公式|logo|徽标|图标|页眉.*图|补充|丰富|扩写|重写|先.*再|然后|同时|并且)/i.test(text);

  if (needsMultiStepDesignOrCheck) {
    return { autoFast: false, isSimpleAtomic: false, leanToolNames: contextTools };
  }

  // 针对极其明确、单一机械动作的微调指令（如选区加粗/翻译/润色单句、调表格行高、缩放单个图形、删除指定块、目录独占一页）启用极简工具集极速直达
  const isLocalSelectionMicroEdit = Boolean(selection?.text) && selection.text.length <= 400 && text.length <= 36;
  const isNarrowMechanicalTweak = text.length <= 36
    && /(?:加粗|斜体|下划线|高亮|字号|字体|行距|行高|紧凑|缩小|放大|删除|删掉|移除|单独占一页|独占一页|替换成|替换为|页码|水印)/i.test(text);

  if (!isLocalSelectionMicroEdit && !isNarrowMechanicalTweak) {
    return { autoFast: false, isSimpleAtomic: false, leanToolNames: contextTools };
  }

  const lean = new Set([
    'word_replace_blocks',
    'word_format_blocks',
    'word_manage_pagination',
    'word_find_replace',
    'word_delete_blocks',
  ]);
  if (selection?.text) lean.add('word_edit_selection');
  if (blocks.some(b => b.nodeType === 'table') || /(?:表|行|列|单元格)/.test(text)) {
    lean.add('word_edit_table');
    lean.add('word_format_table');
  }
  if (blocks.some(b => b.nodeType === 'wordGroup' || b.nodeType === 'image' || b.nodeType === 'wordChart' || b.nodeType === 'wordTextBox') || /(?:图|文本框|环绕|缩小|放大|紧凑|尺寸)/.test(text)) {
    lean.add('word_resize_diagram');
    lean.add('word_insert_textbox_or_image');
  }
  if (/(?:页眉|页脚|页码|边距|纸张|横向|纵向|分栏|水印)/.test(text)) {
    lean.add('word_set_page_layout');
  }

  return {
    autoFast: true,
    isSimpleAtomic: true,
    leanToolNames: lean,
  };
}

/**
 * @brief 构建精准、无歧义的当前 Word 文档状态与区块索引快照，使模型无需多余读取即可一步执行到位。
 */
function buildInitialContextBrief(host, selection, { readOnlyMode = false, autoFast = false, images = [] } = {}) {
  const editor = host.getEditor();
  const docMeta = host.getDocument?.() || {};
  const blocks = listTopLevelBlocks(editor, { pageAt: host.getPageAtPos });
  const fullText = editor.state.doc.textContent || '';
  const isEmpty = !fullText.trim() && blocks.length <= 1;
  const pageCount = host.getPageCount?.() || 1;

  const layout = docMeta.layout || {};
  const margins = layout.margins || {};
  const marginBrief = margins.top != null ? `上${margins.top}/下${margins.bottom}/左${margins.left}/右${margins.right}mm` : '标准';
  const headerRich = extractStoryRichConfig(layout, 'header', 'default');
  const footerRich = extractStoryRichConfig(layout, 'footer', 'default');
  const storyBrief = [
    `页眉:${layout.header ? `「${String(layout.header).slice(0, 24)}」` : '无'}${headerRich.hasLogo ? '(含Logo图)' : ''}${headerRich.includeChapter ? '(含章节STYLEREF)' : ''}`,
    `页脚:${layout.footer ? `「${String(layout.footer).slice(0, 24)}」` : '无'}${footerRich.hasLogo ? '(含Logo图)' : ''}`,
    `页码:${layout.pageNumber || '无'}${layout.pageNumberFormat && layout.pageNumberFormat !== 'decimal' ? `(${layout.pageNumberFormat})` : ''}`,
    `首页不同(differentFirstPage):${Boolean(layout.differentFirstPage)}`,
    ...(layout.border ? ['页面边框:开启'] : []),
    ...(layout.lineNumbers ? ['页面行号:开启'] : []),
  ].join(' | ');

  const lines = [
    `【当前 Word 文档状态】标题：${docMeta.title || '文档1'} | 纸张：${layout.size || 'A4'} ${layout.orientation === 'landscape' ? '横向' : '纵向'}（边距 ${marginBrief}） | ${storyBrief} | 总页数：${pageCount} 页 | 区块总数：${blocks.length} | 字数：${fullText.trim().length}`,
  ];

  if (Array.isArray(images) && images.length > 0) {
    const imgDescs = images.map((img, i) => `  - uploadedImageIndex=${i}：${img.name || `附图${i + 1}`}（${img.width || '?'}×${img.height || '?'}px, ${img.mimeType || 'image/png'}）`).join('\n');
    lines.push(
      readOnlyMode
        ? `【用户在本次对话中附带了 ${images.length} 张图片（已同步提供多模态视觉画面）】\n${imgDescs}`
        : `【用户在本次对话中发送/粘贴了 ${images.length} 张图片（已同步提供多模态视觉画面，且可直接无损插入 Word）】\n${imgDescs}\n  * 操作提示：若用户希望将附图插入正文或四周环绕混排，请调用 word_insert_textbox_or_image({ objectKind: "image", uploadedImageIndex: 0, ... })；若希望将附图设为页眉/页脚 Logo，请调用 word_set_page_layout({ headerLogoUploadedIndex: 0, ... })；若希望识别图中文字/表格/版式并还原为可编辑 Word 内容，请直接观察图片内容并用 word_insert_section / word_insert_table 原生还原！`,
    );
  }

  const editorSel = editor.state.selection;
  const selectedObjectBlock = (!selection?.text && editorSel)
    ? blocks.find(b => (
      (b.nodeType === 'wordGroup' || b.nodeType === 'image' || b.nodeType === 'wordChart' || b.nodeType === 'wordTextBox')
      && editorSel.from >= b.from && editorSel.to <= b.to
    ))
    : null;

  if (selectedObjectBlock) {
    const objectEditHint = (selectedObjectBlock.nodeType === 'wordTextBox' || selectedObjectBlock.nodeType === 'image')
      ? `word_insert_textbox_or_image(action:"update_existing", blockIndex:${selectedObjectBlock.index}) 或 word_resize_diagram`
      : `word_resize_diagram 或 word_insert_diagram(replaceBlockIndices:[${selectedObjectBlock.index}])`;
    lines.push(
      readOnlyMode
        ? `【当前用户已在画布选中图形对象（索引 ${selectedObjectBlock.index}）】`
        : `【当前用户已在画布选中图形对象（索引 ${selectedObjectBlock.index}，可直接调用 ${objectEditHint} 原地修改）】`,
      formatBlockBriefLine(selectedObjectBlock, 280),
    );
  }

  if (selection?.text) {
    let hitBlocks = blocks.filter(b => selection.from < b.to && selection.to > b.from);
    if (!hitBlocks.length) {
      const fallback = blocks.find(b => selection.from >= b.from && selection.from <= b.to);
      if (fallback) hitBlocks = [fallback];
    }
    const hitIndices = hitBlocks.map(b => b.index);
    const hitTypes = hitBlocks.map(b => `${b.index}(${describeBlockTag(b)})`).join(', ');
    lines.push(
      readOnlyMode
        ? '【当前用户选区（只读问答模式；若仅围绕选区提问可直接作答，如需查阅全文其他章节可调用只读工具）】'
        : '【当前用户选区（局部改写或局部加粗/高亮/调字号请优先调用 word_edit_selection 并填写 finalReply 一步极速完成；整块结构替换则按块索引操作）】',
      `选中覆盖顶层块索引：[${hitIndices.join(', ')}] | 节点类型：${hitTypes}`,
      `选中文本内容：\n${selection.text.slice(0, 1600)}`
    );
    if (hitIndices.length) {
      const minIdx = Math.max(0, Math.min(...hitIndices) - 2);
      const maxIdx = Math.min(blocks.length - 1, Math.max(...hitIndices) + 2);
      const neighbors = blocks.slice(minIdx, maxIdx + 1).map(b => formatBlockBriefLine(b, 180));
      lines.push(`【选区及前后邻近区块明细（索引 ${minIdx}..${maxIdx}）】\n${neighbors.join('\n')}`);
    }
  } else if (isEmpty) {
    lines.push(
      readOnlyMode
        ? '【当前为空白文档（只读问答模式）】请直接回答用户问题。'
        : '【当前为空白文档】请直接通过 Word MCP 工具设置版式并构建专业 Word 文档，无需调用读取工具。',
    );
  } else if (readOnlyMode && blocks.length <= 35 && fullText.length <= 6000) {
    const fullLines = blocks.map(b => formatBlockBriefLine(b, 600));
    lines.push(
      `【完整文档全文内容（共 ${blocks.length} 个区块，已完整展开，无需再调读取工具即可直接快速作答；仅在需核查字体字号行距等精细排版属性或批注详情时调用只读工具）】\n${fullLines.join('\n')}`,
    );
  } else if (blocks.length <= 45) {
    const lineLimit = autoFast ? 240 : 120;
    const allLines = blocks.map(b => formatBlockBriefLine(b, lineLimit));
    lines.push(
      readOnlyMode
        ? `【完整文档区块索引快照（共 ${blocks.length} 个区块；若需查看被省略的长段原文、表格二维数据 tableData、排版属性或批注详情，可随时调用 word_read_blocks 或 word_get_document_state）】\n${allLines.join('\n')}`
        : `【完整文档区块索引快照（已完整列出全部 ${blocks.length} 个区块的页码、节点类型、对齐/字号/边框格式与正文摘要，可直接据此规划并执行修改；仅在某长段文字被截断或需读取表格二维单元格 tableData 时按需调用 word_read_blocks）】\n${allLines.join('\n')}`,
    );
  } else {
    const preview = blocks.slice(0, 24).map(b => formatBlockBriefLine(b, 84));
    const restHeadings = blocks
      .slice(24)
      .filter(b => b.nodeType === 'heading' || b.nodeType === 'table' || b.nodeType === 'wordGroup' || b.nodeType === 'image' || b.nodeType === 'wordChart' || b.nodeType === 'wordTextBox')
      .map(b => formatBlockBriefLine(b, 72));
    preview.push(`...（后文共 ${blocks.length - 24} 个区块；可调用 word_search_document 快速检索关键词，或调用 word_read_blocks 按需读取指定章节与表格数据）`);
    if (restHeadings.length) {
      preview.push('【后文章节标题、表格与流程图索引】', ...restHeadings);
    }
    lines.push(`【文档区块预览】\n${preview.join('\n')}`);
  }

  if (!readOnlyMode && !isEmpty) {
    const layoutDiagnostics = detectGeneralDocumentAnomalies(blocks, layout);
    if (layoutDiagnostics.length > 0) {
      lines.push(
        `【当前文档版面诊断提示】\n${layoutDiagnostics.map(w => `- ${w}`).join('\n')}`,
      );
    }
  }

  return lines.join('\n');
}

/**
 * @brief 当小众中转接口拒绝原生 tools（HTTP 400）或模型未调用任何写工具却输出了正文时，使用结构化 Word 块引擎平滑兜底。
 */
async function applyFallbackTextOutput(host, rawText, selection, { signal, onSync }) {
  const editor = host.getEditor();
  const parsed = parseStructuredEditResponse(rawText);
  if (!parsed) return { explanation: rawText.trim(), mutated: false };

  let mutated = false;
  if (selection && parsed.action === 'edit' && Array.isArray(parsed.edits) && parsed.edits.length) {
    const first = parsed.edits[0];
    if (typeof first?.newText === 'string') {
      const res = await streamDiffIntoRange(editor, {
        from: selection.from,
        to: selection.to,
        newText: first.newText,
        summary: first.summary || '改写选中内容',
        style: first.style || null,
        signal,
      });
      mutated = res.changed;
      onSync?.();
    }
  } else if (parsed.action === 'edit' && Array.isArray(parsed.edits) && parsed.edits.length) {
    const blocks = extractEditableBlocks(editor);
    const groups = groupContiguousEdits(parsed.edits, blocks).reverse();
    for (const group of groups) {
      for (const edit of [...group.items].reverse()) {
        const currentBlocks = extractEditableBlocks(editor);
        const blk = currentBlocks.find(b => b.index === edit.index);
        if (!blk) continue;
        const res = await streamDiffIntoRange(editor, {
          from: blk.from,
          to: blk.to,
          newText: edit.newText,
          summary: group.summary,
          style: edit.style || null,
          hunkId: group.hunkId,
          finalize: false,
          signal,
        });
        if (res.changed) mutated = true;
      }
      finalizeAiHunkStreaming(editor, group.hunkId);
      onSync?.();
    }
  } else if (Array.isArray(parsed.blocks) && parsed.blocks.length) {
    const inserted = await streamWordBlocks(editor, {
      blocks: parsed.blocks,
      replaceDoc: parsed.action === 'replace_doc',
      summary: parsed.explanation?.slice(0, 18) || 'Word 文档内容',
      signal,
      onHunkReady: () => onSync?.(),
    });
    mutated = inserted.length > 0;
  }

  return { explanation: parsed.explanation || '已按 Word 排版规范应用到文档。', mutated };
}

/**
 * @brief 执行一轮完整的 Word-Native 多步 Tool-Calling Agent 任务。
 */
export async function runWordAgentTask({
  desktop,
  endpoint,
  host,
  stage,
  prompt,
  images = [],
  skillId = 'word-pro',
  selection = null,
  history = [],
  extraTools = [],
  readOnlyMode = false,
  signal,
  onAssistantText,
  onThoughtUpdate,
  onStreamUpdate,
  onToolStep,
  onSync,
}) {
  const normalizedImages = Array.isArray(images) ? images.filter(img => img && (img.dataBase64 || img.dataUrl)) : [];
  const effectivePrompt = String(prompt || '').trim() || (normalizedImages.length
    ? (readOnlyMode ? '请识别并详细说明这张图片的内容。' : '请结合当前文档上下文，将这张图片合理排版插入到文档中（或根据图片内容处理）。')
    : '');
  const systemTemplates = host.getSystemTemplates?.() || [];
  const docMetaForSkill = host.getDocument?.() || {};
  const effectiveSkillId = (skillId === 'word-pro' && docMetaForSkill.systemTemplateId)
    ? `tpl:${docMetaForSkill.systemTemplateId}`
    : skillId;

  const { autoFast, isSimpleAtomic, leanToolNames } = resolveAutomaticTaskProfile({
    host,
    prompt: effectivePrompt,
    selection,
    skillId: effectiveSkillId,
    readOnlyMode,
    images: normalizedImages,
  });

  const baseSkill = getSkillById('word-pro', systemTemplates);
  const activeSkill = getSkillById(effectiveSkillId, systemTemplates);

  // 若用户在空白/未套版文档上选用了已训练的系统模版，执行前先自动同步该模版的原版页面版式、页眉徽标、主题与原生样式表，确保生成结果 100% 继承原模版骨架
  if (!readOnlyMode && activeSkill.isSystemTemplate && activeSkill.template) {
    const curDoc = host.getDocument?.();
    if (curDoc && curDoc.systemTemplateId !== activeSkill.template.id) {
      host.applySystemTemplatePackage?.(activeSkill.template, stage);
    }
  }
  const systemParts = readOnlyMode
    ? [
      '你是运行在真实桌面 Word 客户端内的 AI-Word 文档助手，当前处于【只读问答模式】。',
      '- 若消息开头的文档内容已足够回答问题，请直接作答，不要做多余的工具调用；若文档较长未展开或需要检索关键词、查阅完整表格二维数据（tableData）、段落排版属性或批注脚注，可随时调用只读工具（word_get_document_state、word_read_blocks、word_search_document）。',
      '- 当前只读模式不直接修改文档；请用准确、清晰、条理分明的中文直接解答问题（回答中可正常使用 Markdown 列表、表格或代码块）。',
    ]
    : [baseSkill.rules];
  if (!readOnlyMode && activeSkill.id !== baseSkill.id) {
    systemParts.push('', activeSkill.rules);
  }
  if (endpoint.systemPrompt?.trim()) {
    systemParts.push('', `【用户全局写作偏好】\n${endpoint.systemPrompt.trim()}`);
  }

  const contextBrief = buildInitialContextBrief(host, selection, { readOnlyMode, autoFast, images: normalizedImages });
  /// 仅保留已完成问答闭环（user -> assistant 均有非空正文）的最近历史对，剔除曾因网络/参数报错留下的孤立 user 消息，防止连续 user 角色触发 Anthropic/Reasoner 400。
  const pairedHistory = [];
  for (let i = 0; i < history.length; i++) {
    const cur = history[i];
    if (!cur || !cur.text) continue;
    if (cur.role === 'user') {
      const next = history[i + 1];
      if (next && next.role === 'assistant' && next.text) {
        pairedHistory.push(
          { role: 'user', content: String(cur.text).slice(0, 2400) },
          { role: 'assistant', content: String(next.text).slice(0, 2400) },
        );
        i++;
      }
    }
  }
  const recent = pairedHistory.slice(autoFast ? -4 : -12);

  const userTurnMsg = {
    role: 'user',
    content: `${contextBrief}\n\n【用户指令】\n${effectivePrompt}`,
  };
  if (normalizedImages.length) {
    userTurnMsg.images = normalizedImages.map(img => ({
      mimeType: img.mimeType || 'image/png',
      dataBase64: img.dataBase64 || '',
      dataUrl: img.dataUrl || '',
    }));
  }

  const messages = [
    { role: 'system', content: systemParts.join('\n') },
    ...recent,
    userTurnMsg,
  ];

  const initialEditor = host.getEditor();
  const initialBlockCount = initialEditor ? listTopLevelBlocks(initialEditor).length : 1;
  const initialPageCount = host.getPageCount?.() || 1;
  const contextMeta = readOnlyMode
    ? `已就绪文档上下文（${initialBlockCount} 块 · ${initialPageCount} 页 · 只读问答）`
    : `已解析文档快照（${initialBlockCount} 块 · ${initialPageCount} 页${selection?.text ? ` · 选区 ${selection.text.length} 字` : ''}）`;

  const toolSchemas = getWordToolSchemas(extraTools, {
    readOnlyOnly: readOnlyMode,
    leanToolNames: !readOnlyMode ? leanToolNames : null,
    enableFinalReplyShortcut: !readOnlyMode,
  });
  const modelShort = String(endpoint?.model || '模型').split('/').pop();
  const toolSteps = [];
  let mutatedCount = 0;
  let postMutationVerifyReads = 0;
  let forceFinalSummaryNextTurn = false;
  const targetWriteCounter = new Map();
  let finalText = '';
  let totalThought = '';
  let accThoughtMs = 0;

  onStreamUpdate?.({
    active: true,
    phase: 'connecting',
    contextMeta,
    title: `正在连接 ${modelShort}…`,
    lines: '',
  });

  for (let turn = 0; turn < MAX_AGENT_TURNS; turn++) {
    if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');

    const turnDrafts = new Map();
    let turnReasoning = '';
    let turnHasVisibleOutput = false;
    let turnThoughtStart = 0;
    let turnThoughtClosed = false;
    const closeTurnThought = () => {
      if (turnThoughtClosed) return;
      turnThoughtClosed = true;
      if (turnThoughtStart) {
        accThoughtMs += Math.max(120, Date.now() - turnThoughtStart);
        turnThoughtStart = 0;
      }
      if (turnReasoning) {
        totalThought = totalThought ? `${totalThought}\n\n${turnReasoning}` : turnReasoning;
        onThoughtUpdate?.({ active: false, text: totalThought, durationMs: accThoughtMs });
      }
    };

    if (turn > 0) {
      onStreamUpdate?.({
        active: true,
        phase: 'verifying',
        contextMeta,
        title: mutatedCount > 0 ? `正在核验修改后的版面与分页（第 ${turn + 1} 轮）…` : `正在基于读取结果规划下一步操作…`,
        lines: '',
      });
    }

    let result;
    try {
      result = await runApiTurn(desktop, endpoint, messages, {
        tools: toolSchemas,
        toolChoice: forceFinalSummaryNextTurn ? 'none' : 'auto',
        fastMode: autoFast && turn === 0,
        signal,
        onPhase: ev => {
          if (turnHasVisibleOutput || turnDrafts.size > 0 || turnReasoning) return;
          if (ev.phase === 'connecting') {
            onStreamUpdate?.({
              active: true,
              phase: 'connecting',
              contextMeta,
              title: turn === 0 ? `正在连接 ${modelShort}…` : `正在回传工具执行结果至 ${modelShort}…`,
              lines: '',
            });
          } else if (ev.phase === 'retrying') {
            onStreamUpdate?.({
              active: true,
              phase: 'retrying',
              contextMeta,
              title: `正在自动适配 ${modelShort} 接口参数并重连…`,
              lines: '',
            });
          } else if (ev.phase === 'connected') {
            onStreamUpdate?.({
              active: true,
              phase: 'connected',
              contextMeta,
              title: turn === 0
                ? (readOnlyMode ? `已连接 ${modelShort}，正在分析文档与组织回答…` : `已连接 ${modelShort}，正在推理与规划 Word 操作…`)
                : `已连接 ${modelShort}，正在核验文档版面与生成结论…`,
              lines: '',
            });
          } else if (ev.phase === 'heartbeat') {
            onStreamUpdate?.({
              active: true,
              phase: 'reasoning',
              contextMeta,
              title: turn === 0
                ? `${modelShort} 正在云端深度推理与编排文档结构…`
                : `${modelShort} 正在云端核验版面效果…`,
              lines: '',
            });
          }
        },
        onReasoning: (_chunk, fullReasoning) => {
          turnHasVisibleOutput = true;
          if (!turnThoughtStart) turnThoughtStart = Date.now();
          turnReasoning = fullReasoning;
          const combined = totalThought ? `${totalThought}\n\n${fullReasoning}` : fullReasoning;
          onThoughtUpdate?.({
            active: true,
            text: combined,
            durationMs: accThoughtMs + (Date.now() - turnThoughtStart),
          });
        },
        onToolProgress: prog => {
          turnHasVisibleOutput = true;
          closeTurnThought();
          const toolMeta = findWordTool(prog.name, extraTools);
          const label = toolMeta?.label || prog.name || 'Word 工具';
          const preview = extractReadableToolPreview(prog.rawTail);
          turnDrafts.set(prog.index, { label, preview, argLength: prog.argLength || 0 });
          const draftLines = [...turnDrafts.values()]
            .map(d => d.preview ? `▸ ${d.label}\n${d.preview}` : `▸ ${d.label}…`)
            .join('\n');
          const totalChars = [...turnDrafts.values()].reduce((s, d) => s + d.argLength, 0);
          onStreamUpdate?.({
            active: true,
            phase: 'streaming_tool',
            contextMeta,
            title: totalChars > 0 ? `正在生成操作：${label}（已接收 ${totalChars} 字符）…` : `正在准备调用：${label}…`,
            lines: draftLines,
          });
        },
        onDelta: (_chunk, full) => {
          turnHasVisibleOutput = true;
          closeTurnThought();
          /// 只读问答模式直接流式呈现；编辑模式仅在模型未输出 JSON 源码时流式呈现自然语言汇报
          if (full && (readOnlyMode || !full.trimStart().startsWith('{'))) {
            onAssistantText?.(full);
          }
        },
      });
      closeTurnThought();
    } catch (err) {
      closeTurnThought();
      const errMsg = String(err?.message || '');
      /// 仅当上游明确报错拒绝 tools / function calling（且非 temperature/额度/鉴权/参数类 400）时，才平滑降级。
      const isToolUnsupported = turn === 0
        && /tool_calls|tool_choice|tools|function_call|functions|input_schema|tool_use/i.test(errMsg)
        && !/temperature|max_tokens|api[_\s-]?key|unauthorized|forbidden|quota|balance|credit|rate[_\s-]?limit/i.test(errMsg);
      if (isToolUnsupported) {
        if (readOnlyMode) {
          const askMsgs = buildAskMessages({
            prompt: effectivePrompt,
            fullText: host.getEditor()?.state?.doc?.textContent || '',
            selection,
            customSystemPrompt: endpoint.systemPrompt,
            history,
            images: normalizedImages,
          });
          const raw = await runApiStream(desktop, endpoint, askMsgs, {
            signal,
            onDelta: (_c, full) => onAssistantText?.(full),
          });
          return {
            text: (raw || '').trim(),
            toolSteps,
            mutatedCount: 0,
            usedFallback: true,
          };
        }
        const fallbackStep = {
          id: crypto.randomUUID(),
          name: 'fallback_mode',
          label: '接口不支持原生工具，自动切换结构化 Word 模式',
          status: 'running',
          summary: '',
        };
        toolSteps.push(fallbackStep);
        onToolStep?.([...toolSteps]);

        try {
          const blocks = extractEditableBlocks(host.getEditor());
          const fbMsgs = buildAgentMessages({
            prompt: `${activeSkill.id !== 'word-pro' ? `[${activeSkill.name}] ` : ''}${prompt}`,
            blocks,
            selection,
            customSystemPrompt: endpoint.systemPrompt,
            history,
          });
          const raw = await runApiStream(desktop, endpoint, fbMsgs, { signal });
          const applied = await applyFallbackTextOutput(host, raw, selection, { signal, onSync });
          fallbackStep.status = 'done';
          fallbackStep.summary = applied.mutated ? '已按 Word 结构写入' : '完成';
          onToolStep?.([...toolSteps]);
          return {
            text: applied.explanation,
            toolSteps,
            mutatedCount: applied.mutated ? 1 : 0,
            usedFallback: true,
          };
        } catch (fbErr) {
          fallbackStep.status = 'error';
          fallbackStep.summary = '失败';
          onToolStep?.([...toolSteps]);
          throw fbErr;
        }
      }
      throw err;
    }

    const calls = Array.isArray(result.toolCalls) ? result.toolCalls : [];
    if (!calls.length) {
      finalText = (result.content || '').trim();
      /// 仅当模型未执行任何工具且直接输出了结构化 blocks/edits JSON 或多章节完整 Markdown 文稿时，才自动转为原生 Word 结构落盘；绝不误拦截正常的分点答复、审阅建议或追问。
      const isRawEditJson = /^\s*(?:```(?:json)?\s*)?\{\s*"(?:action|blocks|edits|insertParagraphs)"\s*:/m.test(finalText);
      const mdHeadingCount = (finalText.match(/^#{1,3}\s+\S/gm) || []).length;
      const looksLikeDocDump = !readOnlyMode && mutatedCount === 0 && toolSteps.length === 0 && (
        isRawEditJson
        || (mdHeadingCount >= 2 && finalText.length > 260)
      );
      if (looksLikeDocDump) {
        const step = {
          id: crypto.randomUUID(),
          name: 'word_structure_convert',
          label: '自动转换为原生 Word 结构',
          status: 'running',
          summary: '',
        };
        toolSteps.push(step);
        onToolStep?.([...toolSteps]);
        const applied = await applyFallbackTextOutput(host, finalText, selection, { signal, onSync });
        step.status = 'done';
        step.summary = applied.mutated ? '已写入文档' : '完成';
        onToolStep?.([...toolSteps]);
        if (applied.mutated) mutatedCount++;
        finalText = applied.explanation;
      }
      break;
    }

    onStreamUpdate?.({ active: false, title: '', lines: '' });

    const intermediatePlanNote = (result.content || '').trim();
    if (intermediatePlanNote && !intermediatePlanNote.startsWith('{')) {
      toolSteps.push({
        id: crypto.randomUUID(),
        kind: 'note',
        phase: turn === 0 ? '规划' : (mutatedCount > 0 ? '核验' : '分析'),
        label: turn === 0 ? '分析诉求与制定修改方案' : (mutatedCount > 0 ? '核验版面并补充调整' : '分析文档结构'),
        status: 'done',
        summary: intermediatePlanNote.replace(/\s+/g, ' ').slice(0, 220),
      });
      onAssistantText?.('');
      onToolStep?.([...toolSteps]);
    }

    messages.push({
      role: 'assistant',
      content: result.content || '',
      tool_calls: calls,
      ...(result.reasoning ? { reasoning_content: result.reasoning } : {}),
      ...(Array.isArray(result.thinkingBlocks) && result.thinkingBlocks.length
        ? { thinking_blocks: result.thinkingBlocks }
        : {}),
    });

    let allTurnToolsOk = true;
    let turnHadReadOnly = false;
    let turnHadWrite = false;
    let maxSameTargetHits = 0;
    const turnTouchedIndices = [];
    const turnFinalReplies = [];
    const hadMutationBeforeTurn = mutatedCount > 0;

    // 记录本轮初始区块内部探针坐标锚点：长块取内部 b.from + 1 (assoc=-1)，单字节原子块取 b.from (assoc=1)，确保前置插入、删除、原地替换或首字下沉 1→2 拆分后均精确命中目标块
    const liveEditor = host.getEditor();
    const turnAnchors = liveEditor
      ? listTopLevelBlocks(liveEditor).map(b => {
          const span = b.to - b.from;
          return {
            origIndex: b.index,
            probe: span > 1 ? b.from + 1 : b.from,
            assoc: span > 1 ? -1 : 1,
          };
        })
      : [];
    let mutatedInThisTurn = false;
    const onTurnTransaction = ({ transaction }) => {
      if (!transaction?.docChanged) return;
      mutatedInThisTurn = true;
      const maxPos = transaction.doc.content.size;
      for (const a of turnAnchors) {
        a.probe = Math.max(0, Math.min(transaction.mapping.map(a.probe, a.assoc), maxPos));
      }
    };
    liveEditor?.on?.('transaction', onTurnTransaction);
    const mapBlockIndex = idx => {
      if (!Number.isInteger(idx) || !mutatedInThisTurn || !liveEditor) return idx;
      if (idx < 0 || idx >= turnAnchors.length) return idx;
      const anchor = turnAnchors[idx];
      const latest = listTopLevelBlocks(liveEditor);
      const hit = latest.find(b => anchor.probe >= b.from && anchor.probe < b.to);
      return hit ? hit.index : idx;
    };

    try {
      for (const tc of calls) {
        if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');
        const tool = findWordTool(tc.name, extraTools);
        const stepPhase = tool?.readOnly
          ? '读取'
          : (tc.name === 'word_set_page_layout' || tc.name === 'word_manage_pagination')
            ? '版式'
            : (hadMutationBeforeTurn ? '修正' : '写入');
        const step = {
          id: tc.id || crypto.randomUUID(),
          kind: 'tool',
          phase: stepPhase,
          name: tc.name,
          label: tool?.label || tc.name,
          status: 'running',
          summary: '',
          unitId: '',
          args: tc.arguments || {},
        };
        toolSteps.push(step);
        onToolStep?.([...toolSteps]);

        let toolOutput;
        if (!tool) {
          toolOutput = { ok: false, error: `未知工具：${tc.name}` };
          step.status = 'error';
          step.summary = toolOutput.error;
          allTurnToolsOk = false;
        } else if (readOnlyMode && !tool.readOnly) {
          toolOutput = { ok: false, error: '当前处于只读问答模式，不能直接修改文档；如需修改请提示用户切换至「编辑」模式' };
          step.status = 'error';
          step.summary = '只读模式已拦截写操作';
          allTurnToolsOk = false;
        } else {
          if (tool.readOnly) turnHadReadOnly = true;
          try {
            toolOutput = await tool.execute(tc.arguments || {}, {
              host,
              stage,
              desktop,
              endpoint,
              uploadedImages: normalizedImages,
              selection,
              signal,
              userPrompt: effectivePrompt,
              speedMs: autoFast ? 0 : 2,
              mapBlockIndex,
            });
            step.status = toolOutput?.ok === false ? 'error' : 'done';
            step.summary = toolOutput?.summary || toolOutput?.error || '已完成';
            step.unitId = toolOutput?.unitId || '';
            if (toolOutput?.ok === false) {
              allTurnToolsOk = false;
            } else if (!tool.readOnly) {
              turnHadWrite = true;
              mutatedCount++;
              onSync?.();
              const rawArgs = tc.arguments || {};
              for (const candidate of [
                rawArgs.blockIndex,
                rawArgs.beforeBlockIndex,
                rawArgs.afterBlockIndex,
                rawArgs.startBlockIndex,
                rawArgs.endBlockIndex,
                ...(Array.isArray(rawArgs.blockIndices) ? rawArgs.blockIndices : []),
                ...(Array.isArray(rawArgs.replaceBlockIndices) ? rawArgs.replaceBlockIndices : []),
                ...(Array.isArray(rawArgs.replacements) ? rawArgs.replacements.map(r => r?.blockIndex) : []),
              ]) {
                if (Number.isInteger(candidate)) turnTouchedIndices.push(candidate);
              }
              const sigKey = JSON.stringify([
                tc.name,
                rawArgs.blockIndex ?? null,
                rawArgs.blockIndices ?? rawArgs.replaceBlockIndices ?? null,
                rawArgs.startBlockIndex ?? null,
                rawArgs.endBlockIndex ?? null,
              ]);
              const hits = (targetWriteCounter.get(sigKey) || 0) + 1;
              targetWriteCounter.set(sigKey, hits);
              if (hits > maxSameTargetHits) maxSameTargetHits = hits;

              if (liveEditor && toolOutput && typeof toolOutput === 'object' && hits >= 3) {
                toolOutput.convergenceNotice = '当前修改已在文档中原地生效（无旧块残影占高，页数与最终确认后完全一致）。同一目标已连续调整多次，若已完成用户诉求请直接输出简短总结收尾，无需反复回读微调。';
              }
              const fr = typeof tc.arguments?.finalReply === 'string' ? tc.arguments.finalReply.trim() : '';
              if (fr && !turnFinalReplies.includes(fr)) turnFinalReplies.push(fr);
            }
          } catch (err) {
            if (err?.name === 'AbortError') throw err;
            toolOutput = { ok: false, error: err?.message || String(err) };
            step.status = 'error';
            step.summary = toolOutput.error;
            allTurnToolsOk = false;
          }
        }

        onToolStep?.([...toolSteps]);
        messages.push({
          role: 'tool',
          tool_call_id: tc.id,
          name: tc.name,
          content: JSON.stringify(toolOutput),
        });
      }
    } finally {
      liveEditor?.off?.('transaction', onTurnTransaction);
    }

    // 本轮执行了写操作后，向本轮最后一条工具响应自动注入实时闭环版面快照与异常诊断，使智能体直接看见修改结果并自主决定「修正瑕疵」或「达标收尾」
    let lastVerification = null;
    if (turnHadWrite) {
      lastVerification = buildPostEditVerification(host, turnTouchedIndices, prompt);
      if (lastVerification) {
        for (let mIdx = messages.length - 1; mIdx >= 0; mIdx--) {
          if (messages[mIdx].role === 'tool') {
            try {
              const parsedOut = JSON.parse(messages[mIdx].content);
              parsedOut.postEditVerification = lastVerification;
              messages[mIdx].content = JSON.stringify(parsedOut);
            } catch {}
            break;
          }
        }
      }
    }

    if (hadMutationBeforeTurn && turnHadReadOnly && !turnHadWrite) {
      postMutationVerifyReads++;
      if (postMutationVerifyReads >= 2) {
        const lastMsg = messages.at(-1);
        if (lastMsg && lastMsg.role === 'tool') {
          try {
            const parsedOut = JSON.parse(lastMsg.content);
            parsedOut.convergenceNotice = '修改已在画布原地生效且分页实时准确，你已多次回读核对。若无需补充修正，请直接输出最终简短答复收尾，切勿陷入反复读取确认循环。';
            lastMsg.content = JSON.stringify(parsedOut);
          } catch {}
        }
      }
      if (postMutationVerifyReads >= 3) {
        forceFinalSummaryNextTurn = true;
      }
    } else if (maxSameTargetHits >= 4) {
      forceFinalSummaryNextTurn = true;
    }

    // 经写后实时版面核验无异常（0 项 qualityChecks 警告）时：若模型已显式填写 finalReply，或属于首轮单一机械微调任务，直接单轮极速完结（省去第 2 轮冗余 API 等待）；若检测到任何重复块/对齐/封面页眉异常则自动进入下一轮自我修正！
    const postEditHasIssues = Boolean(lastVerification?.qualityChecks?.length);
    const allAtomicWriteCalls = calls.every(tc => ATOMIC_SINGLE_TURN_TOOLS.has(tc.name));
    if (
      !postEditHasIssues
      && allTurnToolsOk
      && !turnHadReadOnly
      && mutatedCount > 0
      && (turnFinalReplies.length > 0 || (isSimpleAtomic && turn === 0 && allAtomicWriteCalls))
    ) {
      const inlineNote = (result.content || '').trim();
      const autoSummary = toolSteps
        .filter(s => s.kind !== 'note')
        .map(s => s.summary || s.label)
        .filter(Boolean)
        .join('、');
      finalText = turnFinalReplies.join('\n\n')
        || inlineNote
        || `已完成${autoSummary ? `「${autoSummary}」` : '修改'}，请在文档中审阅并选择接受或拒绝。`;
      onAssistantText?.(finalText);
      break;
    }
  }

  if (!finalText) {
    finalText = mutatedCount > 0
      ? `已完成 ${mutatedCount} 项 Word 原生操作，请在文档中逐块审阅并选择「接受」或「拒绝」。`
      : '已完成文档检查，当前未做改动。';
  }

  return {
    text: finalText,
    toolSteps,
    mutatedCount,
    usedFallback: false,
  };
}
