/** @file ai-engine.js
 *  @brief 多服务商（DeepSeek / Kimi / OpenAI / Claude / Gemini / OpenRouter / 硅基流动 / 通义千问 / 智谱 / 自定义）API 配置与流式客户端。
 *  @note 严格要求填写真实 API Key (sk) 后才拉取并展示可用模型，不包含本地模型或演示模型。
 */

export const AI_PROVIDERS = [
  { id: 'deepseek', name: 'DeepSeek', group: 'direct', protocol: 'openai', baseUrl: 'https://api.deepseek.com/v1', keyPlaceholder: 'sk-...' },
  { id: 'kimi', name: 'Kimi', group: 'direct', protocol: 'openai', baseUrl: 'https://api.moonshot.cn/v1', keyPlaceholder: 'sk-...' },
  { id: 'openai', name: 'OpenAI', group: 'direct', protocol: 'openai', baseUrl: 'https://api.openai.com/v1', keyPlaceholder: 'sk-...' },
  { id: 'claude', name: 'Claude', group: 'direct', protocol: 'anthropic', baseUrl: 'https://api.anthropic.com/v1', keyPlaceholder: 'sk-ant-...' },
  { id: 'gemini', name: 'Gemini', group: 'direct', protocol: 'gemini', baseUrl: 'https://generativelanguage.googleapis.com/v1beta', keyPlaceholder: 'AIza...' },
  { id: 'qwen', name: '通义千问', group: 'direct', protocol: 'openai', baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1', keyPlaceholder: 'sk-...' },
  { id: 'zhipu', name: '智谱 GLM', group: 'direct', protocol: 'openai', baseUrl: 'https://open.bigmodel.cn/api/paas/v4', keyPlaceholder: '填写 API Key' },
  { id: 'openrouter', name: 'OpenRouter', group: 'aggregator', protocol: 'openai', baseUrl: 'https://openrouter.ai/api/v1', keyPlaceholder: 'sk-or-...' },
  { id: 'siliconflow', name: '硅基流动', group: 'aggregator', protocol: 'openai', baseUrl: 'https://api.siliconflow.cn/v1', keyPlaceholder: 'sk-...' },
  { id: 'custom', name: '自定义 / 中转 API', group: 'aggregator', protocol: 'openai', baseUrl: '', keyPlaceholder: 'sk-...' },
];

export const MODEL_VENDORS = [
  { id: 'claude', name: 'Claude (Anthropic)', shortName: 'Claude', match: m => /claude|anthropic/i.test(m) },
  { id: 'openai', name: 'OpenAI (GPT / o系列)', shortName: 'OpenAI', match: m => /(?:^|\/)(?:openai\/|gpt-|chatgpt-|codex|o1(?:[-.]|$)|o3(?:[-.]|$)|o4(?:[-.]|$)|o5(?:[-.]|$))/i.test(m) },
  { id: 'deepseek', name: 'DeepSeek (深度求索)', shortName: 'DeepSeek', match: m => /deepseek/i.test(m) },
  { id: 'gemini', name: 'Gemini (Google)', shortName: 'Gemini', match: m => /gemini|gemma|learnlm|google\//i.test(m) },
  { id: 'kimi', name: 'Kimi (月之暗面)', shortName: 'Kimi', match: m => /kimi|moonshot/i.test(m) },
  { id: 'qwen', name: '通义千问 (Qwen)', shortName: '通义千问', match: m => /qwen|qwq|qvq|tongyi|alibaba/i.test(m) },
  { id: 'zhipu', name: '智谱 (GLM)', shortName: '智谱 GLM', match: m => /glm|chatglm|codegeex|zhipu|charglm|thudm/i.test(m) },
  { id: 'grok', name: 'Grok (xAI)', shortName: 'Grok', match: m => /grok|x-ai\//i.test(m) },
  { id: 'doubao', name: '豆包 (字节跳动)', shortName: '豆包', match: m => /doubao|bytedance/i.test(m) },
  { id: 'minimax', name: 'MiniMax', shortName: 'MiniMax', match: m => /minimax|abab/i.test(m) },
  { id: 'llama', name: 'Llama (Meta)', shortName: 'Llama', match: m => /llama|meta-llama/i.test(m) },
  { id: 'mistral', name: 'Mistral', shortName: 'Mistral', match: m => /mistral|mixtral|codestral|pixtral/i.test(m) },
  { id: 'yi', name: '零一万物 (Yi)', shortName: '零一万物', match: m => /(?:^|\/)yi-|01-ai/i.test(m) },
];

const FALLBACK_VENDOR = { id: 'other', name: '其他厂商模型', shortName: '其他' };

/**
 * @brief 根据模型 ID 自动识别其所属的模型厂商分类（如 Claude / OpenAI / DeepSeek / Gemini / Kimi / 通义千问 / 智谱等）。
 */
export function classifyModelVendor(modelId, fallbackProviderId = '') {
  const m = String(modelId || '').trim().toLowerCase();
  for (const v of MODEL_VENDORS) {
    if (v.match(m)) return { id: v.id, name: v.name, shortName: v.shortName };
  }
  const byProvider = MODEL_VENDORS.find(v => v.id === fallbackProviderId);
  if (byProvider) return { id: byProvider.id, name: byProvider.name, shortName: byProvider.shortName };
  return FALLBACK_VENDOR;
}

/**
 * @brief 将同一接口下的模型列表按「哪家模型厂商」分组，实现「先选哪家厂商 → 再选哪一款模型」的两级分类选择。
 */
export function groupModelsByVendor(models = [], fallbackProviderId = '') {
  const buckets = new Map();
  for (const raw of (Array.isArray(models) ? models : [])) {
    const id = String(raw || '').trim();
    if (!id) continue;
    const vendor = classifyModelVendor(id, fallbackProviderId);
    let group = buckets.get(vendor.id);
    if (!group) {
      group = { vendorId: vendor.id, vendorName: vendor.name, shortName: vendor.shortName, models: [] };
      buckets.set(vendor.id, group);
    }
    if (!group.models.includes(id)) group.models.push(id);
  }
  const order = [...MODEL_VENDORS.map(v => v.id), 'other'];
  return [...buckets.values()].sort((a, b) => order.indexOf(a.vendorId) - order.indexOf(b.vendorId));
}

export function providerById(id) {
  return AI_PROVIDERS.find(item => item.id === id) || AI_PROVIDERS[0];
}

/**
 * @brief 按服务商类别过滤模型 ID：配置在 Claude 下只展示 Claude 模型，OpenAI/DeepSeek/Kimi/Gemini/千问/智谱同理；聚合与自定义接口保留全部对话模型。
 */
export function modelMatchesProvider(providerId, modelId) {
  const m = String(modelId || '').trim().toLowerCase();
  if (!m) return false;
  /// 剔除纯图像、语音、向量嵌入与内容审核等非文本对话模型
  if (/(?:^|\/)(?:whisper|tts-|dall-e|gpt-image|imagen|veo-|sora|text-embedding|embedding-|bge-|rerank|omni-moderation|text-moderation)/i.test(m)) {
    return false;
  }
  switch (providerId) {
    case 'claude':
      return /claude|anthropic/i.test(m);
    case 'deepseek':
      return /deepseek/i.test(m);
    case 'kimi':
      return /kimi|moonshot/i.test(m);
    case 'openai':
      return /(?:^|\/)(?:gpt-|chatgpt-|codex|o1(?:[-.]|$)|o3(?:[-.]|$)|o4(?:[-.]|$)|o5(?:[-.]|$))/i.test(m);
    case 'gemini':
      return /gemini|gemma|learnlm/i.test(m);
    case 'qwen':
      return /qwen|qwq|qvq|tongyi/i.test(m);
    case 'zhipu':
      return /glm|chatglm|codegeex|zhipu|charglm/i.test(m);
    default:
      return true;
  }
}

export function filterModelsForProvider(providerId, models = []) {
  if (!Array.isArray(models)) return [];
  const seen = new Set();
  const out = [];
  for (const raw of models) {
    const id = String(raw || '').trim();
    if (!id || seen.has(id)) continue;
    if (modelMatchesProvider(providerId, id)) {
      seen.add(id);
      out.push(id);
    }
  }
  return out;
}

export function createDefaultAiConfig() {
  const providers = {};
  for (const item of AI_PROVIDERS) {
    providers[item.id] = {
      baseUrl: item.baseUrl,
      apiKey: '',
      protocol: item.protocol,
      models: [],
    };
  }
  return {
    version: 2,
    activeProvider: '',
    activeModel: '',
    imageModel: '',
    temperature: 0.4,
    systemPrompt: '',
    providers,
  };
}

/**
 * @brief 将磁盘载入的配置规范化为多服务商结构，无 SK 的服务商始终不保留模型列表。
 */
export function normalizeAiConfig(saved) {
  const base = createDefaultAiConfig();
  if (!saved || typeof saved !== 'object') return base;

  if (saved.version === 2 && saved.providers && typeof saved.providers === 'object') {
    for (const item of AI_PROVIDERS) {
      const incoming = saved.providers[item.id];
      if (!incoming || typeof incoming !== 'object') continue;
      const apiKey = String(incoming.apiKey || '').trim();
      const models = apiKey && Array.isArray(incoming.models)
        ? filterModelsForProvider(item.id, incoming.models)
        : [];
      base.providers[item.id] = {
        baseUrl: String(incoming.baseUrl || item.baseUrl).trim(),
        apiKey,
        protocol: ['openai', 'anthropic', 'gemini'].includes(incoming.protocol) ? incoming.protocol : item.protocol,
        models,
      };
    }
    base.temperature = Number.isFinite(Number(saved.temperature)) ? Number(saved.temperature) : 0.4;
    base.systemPrompt = String(saved.systemPrompt || '');
    base.activeProvider = String(saved.activeProvider || '');
    base.activeModel = String(saved.activeModel || '');
    base.imageModel = String(saved.imageModel || '').trim();
  }

  /// 校验当前选中的 provider + model 是否仍有效（必须有 SK 且属于该服务商）
  const activeEntry = base.providers[base.activeProvider];
  if (!activeEntry?.apiKey) {
    const firstValid = AI_PROVIDERS.find(p => base.providers[p.id]?.apiKey && base.providers[p.id]?.models?.length);
    if (firstValid) {
      base.activeProvider = firstValid.id;
      base.activeModel = base.providers[firstValid.id].models[0] || '';
    } else {
      base.activeProvider = '';
      base.activeModel = '';
    }
  } else if (activeEntry.models.length && !activeEntry.models.includes(base.activeModel)) {
    base.activeModel = activeEntry.models[0];
  }
  return base;
}

/**
 * @brief 获取所有已填写 SK 且拥有可用模型的分组列表（用于模型下拉菜单，严格按各服务商过滤）。
 */
export function getConfiguredModelGroups(config) {
  if (!config?.providers) return [];
  const groups = [];
  for (const provider of AI_PROVIDERS) {
    const entry = config.providers[provider.id];
    if (!entry?.apiKey || !entry.models?.length) continue;
    const filtered = filterModelsForProvider(provider.id, entry.models);
    if (!filtered.length) continue;
    groups.push({
      providerId: provider.id,
      providerName: provider.name,
      models: filtered,
    });
  }
  return groups;
}

/**
 * @brief 将所有已配置 SK 的可用模型统一按「模型厂商（哪家）」聚合分组，用于左下角两级分类选模型面板。
 */
export function getConfiguredVendorGroups(config) {
  const providerGroups = getConfiguredModelGroups(config);
  const buckets = new Map();
  for (const pg of providerGroups) {
    for (const modelId of pg.models) {
      const vendor = classifyModelVendor(modelId, pg.providerId);
      let bucket = buckets.get(vendor.id);
      if (!bucket) {
        bucket = {
          vendorId: vendor.id,
          vendorName: vendor.name,
          shortName: vendor.shortName,
          items: [],
        };
        buckets.set(vendor.id, bucket);
      }
      bucket.items.push({
        providerId: pg.providerId,
        providerName: pg.providerName,
        modelId,
      });
    }
  }
  const order = [...MODEL_VENDORS.map(v => v.id), 'other'];
  return [...buckets.values()].sort((a, b) => order.indexOf(a.vendorId) - order.indexOf(b.vendorId));
}

/**
 * @brief 判断是否已有可用的已配置模型（必须同时具备有效 SK 与已选模型）。
 */
export function getActiveEndpoint(config) {
  if (!config?.activeProvider || !config?.activeModel) return null;
  const entry = config.providers?.[config.activeProvider];
  if (!entry?.apiKey || !entry?.baseUrl) return null;
  return {
    providerId: config.activeProvider,
    providerName: providerById(config.activeProvider).name,
    protocol: entry.protocol || providerById(config.activeProvider).protocol,
    baseUrl: entry.baseUrl,
    apiKey: entry.apiKey,
    model: config.activeModel,
    imageModel: config.imageModel || '',
    temperature: config.temperature ?? 0.4,
    systemPrompt: config.systemPrompt || '',
  };
}

export function activeModelLabel(config) {
  const endpoint = getActiveEndpoint(config);
  return endpoint ? endpoint.model : '';
}

const activeStreamListeners = new Map();
let streamEventBound = false;

export function bindAiStreamEvents(desktop) {
  if (streamEventBound || !desktop?.onAiStreamEvent) return;
  streamEventBound = true;
  desktop.onAiStreamEvent(event => {
    if (!event?.requestId) return;
    activeStreamListeners.get(event.requestId)?.(event);
  });
}

/**
 * @brief 实时拆分部分中转接口内嵌在普通 delta 文本流开头的 `<think>...</think>` 思考块，避免前端长时间假死或将 `<think>` 原文吐入对话气泡。
 */
function extractInlineThinkParts(rawText) {
  const src = String(rawText || '');
  if (!src) return { inlineThink: '', visibleText: '', isThinkingPrefix: false };
  const trimmed = src.trimStart();
  if (!trimmed.startsWith('<')) {
    return { inlineThink: '', visibleText: src, isThinkingPrefix: false };
  }
  const lower = trimmed.toLowerCase();
  if ('<think>'.startsWith(lower)) {
    return { inlineThink: '', visibleText: '', isThinkingPrefix: true };
  }
  if (!lower.startsWith('<think>')) {
    return { inlineThink: '', visibleText: src, isThinkingPrefix: false };
  }
  const closeIdx = lower.indexOf('</think>', 7);
  if (closeIdx === -1) {
    // 剥离末尾尚未拼完整的半截 `</thi` 标签，防止闪烁到思考流中
    const body = trimmed.slice(7).replace(/<\/?(?:t(?:h(?:i(?:n(?:k)?)?)?)?)?$/i, '');
    return { inlineThink: body, visibleText: '', isThinkingPrefix: false };
  }
  return {
    inlineThink: trimmed.slice(7, closeIdx),
    visibleText: trimmed.slice(closeIdx + 8).replace(/^\s+/, ''),
    isThinkingPrefix: false,
  };
}

/**
 * @brief 通过原生桌面网关发起多协议流式请求（支持原生 Tool Calling、阶段状态推送与内联 `<think>` 实时分流），返回完整文本与工具调用列表。
 */
export function runApiTurn(desktop, endpoint, messages, { tools = null, toolChoice = 'auto', fastMode = false, signal, onPhase, onDelta, onReasoning, onToolProgress } = {}) {
  return new Promise((resolve, reject) => {
    const requestId = crypto.randomUUID();
    let rawFull = '';
    let prevVisibleText = '';
    let prevInlineThink = '';
    let nativeReasoning = '';
    let settled = false;

    const cleanup = () => {
      signal?.removeEventListener('abort', onAbort);
    };

    const onAbort = () => {
      desktop.aiStreamAbort?.(requestId).catch(() => {});
      if (!settled) {
        settled = true;
        cleanup();
        reject(new DOMException('已停止生成', 'AbortError'));
      }
    };

    if (signal?.aborted) {
      reject(new DOMException('已停止生成', 'AbortError'));
      return;
    }
    signal?.addEventListener('abort', onAbort, { once: true });

    const combineReasoning = inlinePart => {
      if (!inlinePart) return nativeReasoning;
      return nativeReasoning ? `${nativeReasoning}\n${inlinePart}` : inlinePart;
    };

    activeStreamListeners.set(requestId, event => {
      if (settled) return;
      if (event.type === 'phase') {
        onPhase?.(event);
      } else if (event.type === 'delta') {
        rawFull += event.content || '';
        const { inlineThink, visibleText, isThinkingPrefix } = extractInlineThinkParts(rawFull);
        if (inlineThink.length > prevInlineThink.length) {
          const thinkChunk = inlineThink.slice(prevInlineThink.length);
          prevInlineThink = inlineThink;
          onReasoning?.(thinkChunk, combineReasoning(inlineThink));
        }
        if (!isThinkingPrefix && visibleText !== prevVisibleText) {
          const deltaChunk = visibleText.slice(prevVisibleText.length);
          prevVisibleText = visibleText;
          onDelta?.(deltaChunk, visibleText);
        }
      } else if (event.type === 'reasoning') {
        const chunk = event.content || '';
        nativeReasoning += chunk;
        onReasoning?.(chunk, combineReasoning(prevInlineThink));
      } else if (event.type === 'tool_progress') {
        onToolProgress?.(event);
      } else if (event.type === 'done') {
        settled = true;
        activeStreamListeners.delete(requestId);
        cleanup();
        const rawFinal = typeof event.content === 'string' && event.content.length >= rawFull.length
          ? event.content
          : rawFull;
        const finalSplit = extractInlineThinkParts(rawFinal);
        const finalContent = finalSplit.isThinkingPrefix ? '' : finalSplit.visibleText;
        const baseNative = typeof event.reasoning === 'string' && event.reasoning.length >= nativeReasoning.length
          ? event.reasoning
          : nativeReasoning;
        const finalReasoning = finalSplit.inlineThink
          ? (baseNative ? `${baseNative}\n${finalSplit.inlineThink}` : finalSplit.inlineThink)
          : baseNative;
        resolve({
          content: finalContent,
          reasoning: finalReasoning,
          thinkingBlocks: Array.isArray(event.thinkingBlocks) ? event.thinkingBlocks : [],
          toolCalls: Array.isArray(event.toolCalls) ? event.toolCalls : [],
          finishReason: event.finishReason || 'stop',
        });
      } else if (event.type === 'aborted') {
        settled = true;
        activeStreamListeners.delete(requestId);
        cleanup();
        reject(new DOMException('已停止生成', 'AbortError'));
      } else if (event.type === 'error') {
        settled = true;
        activeStreamListeners.delete(requestId);
        cleanup();
        const err = new Error(event.error || '模型调用失败');
        if (event.status) err.status = event.status;
        reject(err);
      }
    });

    desktop.aiStreamStart({
      requestId,
      protocol: endpoint.protocol,
      baseUrl: endpoint.baseUrl,
      apiKey: endpoint.apiKey,
      model: endpoint.model,
      temperature: endpoint.temperature,
      fastMode: Boolean(fastMode),
      messages,
      ...(Array.isArray(tools) && tools.length ? { tools, toolChoice } : {}),
    }).catch(err => {
      if (!settled) {
        settled = true;
        activeStreamListeners.delete(requestId);
        cleanup();
        reject(err);
      }
    });
  });
}

/**
 * @brief 纯文本流式调用快捷封装（用于问答模式与降级单轮模式）。
 */
export async function runApiStream(desktop, endpoint, messages, opts = {}) {
  const result = await runApiTurn(desktop, endpoint, messages, opts);
  return result.content;
}

/**
 * @brief 构造「编辑模式」的专业 Word 文档生成与改写系统提示词。
 */
export function buildAgentMessages({ prompt, blocks, selection, surroundingContext = '', customSystemPrompt, history = [] }) {
  const hasDocContent = Boolean(blocks?.some(b => b.text?.trim()));
  const baseSystem = [
    '你是 AI-Word 专业 Word 文档写作与排版专家。你生成和修改的是【正式的 Microsoft Word 文档】，绝不是 Markdown 笔记。',
    '核心原则：',
    '1. 严格、完整、逐项落实用户提示词中的所有要求（包括主题、内容要点、视角语气、结构章节、具体案例/数据、表格/列表要求、字号字体对齐缩进等排版要求），严禁偷工减料或忽略用户指令。',
    '2. 绝对禁止在任何文本内容中输出原始 Markdown 符号（严禁出现 #、##、**、```、> 、- 、|---| 等源码符号）。所有标题、加粗、列表、表格、引用都必须使用下方 JSON 的结构化 Word 节点来表达！',
    '3. 当起草完整 Word 文档（如方案、报告、指南、合同、公文、论文、简历等）时，请主动设计专业 Word 排版：居中的主标题（title）、可选副标题/元信息（subtitle）、层次分明的一/二级标题（heading）、中文正文首行缩进两字符（firstLine: 22）且行距舒适（lineHeight: 1.5）、关键信息用加粗 runs 突出、适合结构化对比/清单的内容使用真正的 Word 表格（table）或项目符号/编号列表（bulletList / orderedList）、重要提示用 quote 块。',
    '',
    '请严格只输出一个合法 JSON 对象（不要在 JSON 外面加任何解释文字）：',
    '{',
    '  "explanation": "用1-2句中文简述已落实的内容与排版结构",',
    '  "action": "insert" | "replace_doc" | "edit",',
    '  "blocks": [',
    '    { "type": "title", "text": "文档主标题", "align": "center", "fontFamily": "黑体", "fontSize": "22pt", "color": "#111827" },',
    '    { "type": "subtitle", "text": "副标题或编制说明", "align": "center" },',
    '    { "type": "heading", "level": 1, "text": "一、章节标题" },',
    '    { "type": "heading", "level": 2, "text": "1.1 小节标题" },',
    '    { "type": "paragraph", "firstLine": 22, "lineHeight": 1.5, "align": "justify", "runs": [ { "text": "重点词：", "bold": true }, { "text": "正常正文内容……" } ] },',
    '    { "type": "bulletList", "items": [ { "boldPrefix": "要点一：", "text": "具体说明" }, "要点二具体说明" ] },',
    '    { "type": "orderedList", "items": [ "第一步具体操作", "第二步具体操作" ] },',
    '    { "type": "table", "headers": ["项目", "说明", "备注"], "rows": [ ["示例A", "内容A", "备注A"] ] },',
    '    { "type": "quote", "text": "注意事项或核心结论提示" },',
    '    { "type": "divider" }',
    '  ],',
    '  "edits": [',
    '    { "index": 0, "newText": "修改后的段落纯文本", "summary": "4-10字修改摘要", "style": { "align": "center", "firstLine": 22, "headingLevel": 1, "bold": true, "fontFamily": "微软雅黑", "fontSize": "14pt", "color": "#111827" } }',
    '  ]',
    '}',
    '',
    'action 选择规则：',
    '- 若用户选中了局部文本（【选中文本】）：使用 "edit"，仅输出 1 项 edits（index=0），可附带 style。',
    '- 若当前为空白文档，或用户要求“起草/撰写/生成/续写/插入表格或章节”：使用 "insert"，通过 blocks 输出完整的专业 Word 结构块。',
    '- 若文档已有内容，但用户要求“全文重写/按标准 Word 重新排版/重构整篇文档/改成报告或公文格式”：使用 "replace_doc"，通过 blocks 输出重构后的完整 Word 文档。',
    '- 若文档已有内容，且用户要求局部润色、纠错、改写某些段落：使用 "edit"，通过 edits 返回需要修改的段落 index（保持未改动段落不动）。',
    customSystemPrompt ? `用户全局写作偏好：${customSystemPrompt}` : '',
  ].filter(Boolean).join('\n');

  const docContext = selection
    ? `${surroundingContext ? `【选区前后邻近段落（仅供上下文语境参考，请只改写下方选中文本）】\n${surroundingContext}\n\n` : ''}【选中文本】\n${selection.text}`
    : surroundingContext
      ? `【当前光标位置前后邻近段落（仅供承接上下文参考，请仅输出需在当前光标处新插入的 blocks）】\n${surroundingContext}`
      : hasDocContent
        ? `【当前文档结构（按 index 编号）】\n${blocks.map(b => `[${b.index}][${b.type === 'heading' ? `H${b.level || 1}` : 'P'}] ${b.text}`).join('\n')}`
        : '【当前为空白文档】';

  const recent = history.slice(-4).map(m => ({ role: m.role, content: m.text }));
  return [
    { role: 'system', content: baseSystem },
    ...recent,
    { role: 'user', content: `${docContext}\n\n【用户指令（请严格落实每一项要求）】\n${prompt}` },
  ];
}

/**
 * @brief 构造「Alt+K 行内选区极速改写」轻量直出提示词（省去冗长 JSON 包裹，直接输出替换后的纯文本，大幅降低首字与完成耗时）。
 */
export function buildFastInlineRewriteMessages({ prompt, selectedText, surroundingContext = '', customSystemPrompt = '' }) {
  const system = [
    '你是 AI-Word 行内文字润色与改写助手。',
    '请直接输出用于替换【选中文本】的最终纯文本结果：不要输出任何解释前言、引号包裹、JSON 或 Markdown 标记（严禁出现 **、```、# 等符号）。',
    customSystemPrompt ? `用户写作偏好：${customSystemPrompt}` : '',
  ].filter(Boolean).join('\n');

  const userParts = [];
  if (surroundingContext) {
    userParts.push(`【上下文参考（请勿输出上下文，仅改写下方选中文本）】\n${surroundingContext}`);
  }
  userParts.push(`【选中文本】\n${selectedText}`);
  userParts.push(`【修改要求】\n${prompt}`);

  return [
    { role: 'system', content: system },
    { role: 'user', content: userParts.join('\n\n') },
  ];
}

/**
 * @brief 构造「问答模式」提示词。
 */
export function buildAskMessages({ prompt, fullText, selection, customSystemPrompt, history = [], images = [] }) {
  const system = [
    '你是 AI-Word 文档助手，当前为只读问答模式，请用简洁清晰、条理分明的中文作答（支持基础 Markdown；若用户附带了图片，请结合图片视觉内容准确回答）。',
    customSystemPrompt ? `用户写作偏好：${customSystemPrompt}` : '',
  ].filter(Boolean).join('\n');

  const contextBlock = selection
    ? `【选中片段】\n${selection.text}`
    : fullText?.trim()
      ? `【文档内容】\n${fullText.slice(0, 8000)}`
      : '【当前为空白文档】';

  const recent = history.slice(-6).map(m => ({ role: m.role, content: m.text }));
  const userMsg = {
    role: 'user',
    content: `${contextBlock}\n\n【问题】\n${prompt || (images.length ? '请解析并说明这张图片的内容。' : '')}`,
  };
  if (Array.isArray(images) && images.length) {
    userMsg.images = images.map(img => ({
      mimeType: img.mimeType || 'image/png',
      dataBase64: img.dataBase64 || '',
      dataUrl: img.dataUrl || '',
    }));
  }
  return [
    { role: 'system', content: system },
    ...recent,
    userMsg,
  ];
}

/**
 * @brief 将文本中偶发夹杂的行内 Markdown（[链接](url)、**加粗**、*斜体*、`行内代码`）转为真正的 Word 行内 runs，杜绝源码符号出现在 Word 中。
 */
export function parseInlineRuns(rawText) {
  const text = String(rawText ?? '');
  if (!text) return [];
  const runs = [];
  const pattern = /(\[([^\]\n]+)\]\((https?:\/\/[^\s)]+|mailto:[^\s)]+)\)|\*\*([^*]+)\*\*|`([^`]+)`|\*([^*\n]+)\*)/g;
  let lastIndex = 0;
  let match;
  while ((match = pattern.exec(text)) !== null) {
    if (match.index > lastIndex) {
      runs.push({ text: text.slice(lastIndex, match.index) });
    }
    if (match[2] != null && match[3] != null) {
      runs.push({ text: match[2], href: match[3], underline: true });
    } else if (match[4] != null) {
      runs.push({ text: match[4], bold: true });
    } else if (match[5] != null) {
      runs.push({ text: match[5], fontFamily: 'Consolas', color: '#1f2937', highlight: '#f3f4f6' });
    } else if (match[6] != null) {
      runs.push({ text: match[6], italic: true });
    }
    lastIndex = pattern.lastIndex;
  }
  if (lastIndex < text.length) {
    runs.push({ text: text.slice(lastIndex) });
  }
  return runs.filter(r => r.text);
}

/**
 * @brief 当模型未按 JSON 输出而直接返回 Markdown 文本时，自动将其完整解析为结构化 Word 文档块（标题、列表、表格、引用、缩进正文），绝不把原始 MD 源码写进 Word。
 */
export function parseMarkdownToWordBlocks(rawMarkdown) {
  const lines = String(rawMarkdown || '').replace(/\r\n/g, '\n').split('\n');
  const blocks = [];
  let i = 0;
  let sawTitle = false;

  const isTableSep = line => /^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)+\|?\s*$/.test(line);
  const splitTableRow = line => line.trim().replace(/^\|/, '').replace(/\|$/, '').split('|').map(c => c.trim());

  while (i < lines.length) {
    const raw = lines[i];
    const trimmed = raw.trim();
    if (!trimmed) { i++; continue; }

    /// 代码块 -> 转为等宽字体的 Word 提示块，绝不保留 ``` 符号
    if (/^```/.test(trimmed)) {
      i++;
      const codeLines = [];
      while (i < lines.length && !/^```/.test(lines[i].trim())) {
        codeLines.push(lines[i]);
        i++;
      }
      if (i < lines.length) i++;
      const codeText = codeLines.join('\n').trim();
      if (codeText) {
        blocks.push({
          type: 'paragraph',
          shading: '#f4f6f8',
          lineHeight: 1.4,
          runs: [{ text: codeText, fontFamily: 'Consolas', fontSize: '10pt', color: '#1e293b' }],
        });
      }
      continue;
    }

    /// 分隔线
    if (/^[-*_]{3,}$/.test(trimmed)) {
      blocks.push({ type: 'divider' });
      i++;
      continue;
    }

    /// Markdown 表格
    if (trimmed.includes('|') && i + 1 < lines.length && isTableSep(lines[i + 1])) {
      const headers = splitTableRow(trimmed);
      i += 2;
      const rows = [];
      while (i < lines.length && lines[i].trim().includes('|') && !isTableSep(lines[i])) {
        const cells = splitTableRow(lines[i]);
        if (cells.some(Boolean)) rows.push(cells);
        i++;
      }
      blocks.push({ type: 'table', headers, rows });
      continue;
    }

    /// Markdown 标题
    const hMatch = trimmed.match(/^(#{1,4})\s+(.+)$/);
    if (hMatch) {
      const level = hMatch[1].length;
      const text = hMatch[2].replace(/\*\*([^*]+)\*\*/g, '$1').trim();
      if (level === 1 && !sawTitle && blocks.length === 0) {
        sawTitle = true;
        blocks.push({ type: 'title', text, align: 'center' });
      } else {
        blocks.push({ type: 'heading', level: Math.min(3, Math.max(1, sawTitle ? level - 1 : level)), text });
      }
      i++;
      continue;
    }

    /// 引用块
    if (/^>\s?/.test(trimmed)) {
      const qLines = [];
      while (i < lines.length && /^>\s?/.test(lines[i].trim())) {
        qLines.push(lines[i].trim().replace(/^>\s?/, ''));
        i++;
      }
      blocks.push({ type: 'quote', text: qLines.join(' ').trim() });
      continue;
    }

    /// 无序列表
    if (/^[-*•]\s+/.test(trimmed)) {
      const items = [];
      while (i < lines.length && /^[-*•]\s+/.test(lines[i].trim())) {
        items.push(lines[i].trim().replace(/^[-*•]\s+/, ''));
        i++;
      }
      blocks.push({ type: 'bulletList', items });
      continue;
    }

    /// 有序列表
    if (/^\d+[.)、]\s+/.test(trimmed)) {
      const items = [];
      while (i < lines.length && /^\d+[.)、]\s+/.test(lines[i].trim())) {
        items.push(lines[i].trim().replace(/^\d+[.)、]\s+/, ''));
        i++;
      }
      blocks.push({ type: 'orderedList', items });
      continue;
    }

    /// 中文一级章节（如“一、概述”）自动识别为 Word 标题 1
    if (/^[一二三四五六七八九十百]+[、.．]\s*\S/.test(trimmed) && trimmed.length <= 36 && !/[。！？]$/.test(trimmed)) {
      blocks.push({ type: 'heading', level: 1, text: trimmed.replace(/\*\*([^*]+)\*\*/g, '$1') });
      i++;
      continue;
    }

    /// 普通正文段落（带首行缩进与行距，并将行内 **加粗** 转为真正的 Word 加粗 run）
    blocks.push({
      type: 'paragraph',
      firstLine: trimmed.length > 24 ? 22 : 0,
      lineHeight: 1.5,
      runs: parseInlineRuns(trimmed),
    });
    i++;
  }

  return blocks;
}

/**
 * @brief 宽容提取模型返回的结构化 JSON 编辑方案；若模型返回了纯 Markdown，则自动降级转换为结构化 Word 块。
 */
export function parseStructuredEditResponse(rawText) {
  const trimmed = String(rawText || '').trim();
  if (!trimmed) return null;

  const fenced = trimmed.match(/```(?:json)?\s*([\s\S]*?)```/i);
  const candidate = fenced ? fenced[1].trim() : trimmed;
  const start = candidate.indexOf('{');
  const end = candidate.lastIndexOf('}');
  if (start >= 0 && end > start) {
    try {
      const parsed = JSON.parse(candidate.slice(start, end + 1));
      if (parsed && typeof parsed === 'object') {
        /// 兼容旧版 insertParagraphs：自动转为规范化 Word blocks
        if (!Array.isArray(parsed.blocks) && Array.isArray(parsed.insertParagraphs)) {
          parsed.blocks = parseMarkdownToWordBlocks(parsed.insertParagraphs.join('\n'));
        }
        return parsed;
      }
    } catch {
      /// JSON 解析失败则走下方 Markdown -> Word 块转换。
    }
  }

  const fallbackBlocks = parseMarkdownToWordBlocks(trimmed);
  if (fallbackBlocks.length) {
    return {
      explanation: '已按 Word 排版规范自动转换为结构化文档内容。',
      action: 'insert',
      blocks: fallbackBlocks,
    };
  }
  return null;
}
