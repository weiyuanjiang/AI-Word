/** @file ai-agent.js
 *  @brief Cursor 风格的 Word-Native 多轮 Tool-Calling Agent 编排器。
 *  @details 负责组装 Skill 规范、文档初始快照与标准 MCP Word 工具集，驱动多轮「模型决策 -> 执行原生 Word 工具 -> 实时渲染到画布 -> 回传结果」循环，并在极少数不支持原生 tools 的中转接口上自动优雅降级。
 */
import {
  buildAgentMessages,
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
import { findWordTool, getWordToolSchemas, listTopLevelBlocks } from './ai-word-tools.js';

const MAX_AGENT_TURNS = 12;

/**
 * @brief 从流式传输中的半成品工具 JSON 参数里实时抽取可读中文/正文预览，避免把原始 JSON 括号展示给用户。
 */
function extractReadableToolPreview(rawTail) {
  const src = String(rawTail || '');
  if (!src) return '';
  const pieces = [];
  const regex = /"(?:title|subtitle|sectionTitle|caption|text|summary|header|boldPrefix)"\s*:\s*"((?:[^"\\]|\\.)*)(?:"|$)/g;
  let m;
  while ((m = regex.exec(src)) !== null) {
    const val = m[1]
      .replace(/\\n/g, ' ')
      .replace(/\\"/g, '"')
      .replace(/\\\\/g, '\\')
      .trim();
    if (val && val.length >= 2) pieces.push(val);
  }
  if (pieces.length) return pieces.slice(-3).join('\n');
  /// 若尚未匹配到具名字段，提取列表/表格字符串项
  const strRegex = /"([^"\\]{3,80})"(?:\s*,|\s*\])/g;
  while ((m = strRegex.exec(src)) !== null) {
    const v = m[1].trim();
    if (v && !/^(paragraph|heading|bulletList|orderedList|table|callout|center|left|right|justify|portrait|landscape|normal|footer|header|accent_grid|three_line|info|tip)$/i.test(v)) {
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
  if (b.nodeType === 'tableOfContents') return 'TOC';
  if (b.paragraphStyle === 'title') return 'Title';
  if (b.paragraphStyle === 'subtitle') return 'Subtitle';
  if (b.shade) return `P·底纹${b.shade}`;
  return 'P';
}

function formatBlockBriefLine(b, maxLen = 92) {
  const tag = describeBlockTag(b);
  const pending = b.pendingChange ? `[${b.pendingChange}]` : '';
  const flat = String(b.text || '').replace(/\s*\n\s*/g, ' ⏎ ').trim();
  return `[${b.index}][${tag}]${pending} ${flat.slice(0, maxLen)}${flat.length > maxLen ? '…' : ''}`;
}

/**
 * @brief 构建精准、无歧义的当前 Word 文档状态与区块索引快照，使模型无需多余读取即可一步执行到位。
 */
function buildInitialContextBrief(host, selection) {
  const editor = host.getEditor();
  const docMeta = host.getDocument?.() || {};
  const blocks = listTopLevelBlocks(editor);
  const fullText = editor.state.doc.textContent || '';
  const isEmpty = !fullText.trim() && blocks.length <= 1;

  const lines = [
    `【当前 Word 文档状态】标题：${docMeta.title || '文档1'} | 纸张：${docMeta.layout?.size || 'A4'} ${docMeta.layout?.orientation === 'landscape' ? '横向' : '纵向'} | 区块总数：${blocks.length} | 字数：${fullText.trim().length}`,
  ];

  if (selection?.text) {
    let hitBlocks = blocks.filter(b => selection.from < b.to && selection.to > b.from);
    if (!hitBlocks.length) {
      const fallback = blocks.find(b => selection.from >= b.from && selection.from <= b.to);
      if (fallback) hitBlocks = [fallback];
    }
    const hitIndices = hitBlocks.map(b => b.index);
    const hitTypes = hitBlocks.map(b => `${b.index}(${describeBlockTag(b)})`).join(', ');
    lines.push(
      `【当前用户选区（已锁定准确块索引，请直接调用写工具一步执行，勿再调用 word_read_blocks）】`,
      `选中覆盖顶层块索引：[${hitIndices.join(', ')}] | 节点类型：${hitTypes}`,
      `选中文本内容：\n${selection.text.slice(0, 1200)}`
    );
    if (hitIndices.length) {
      const minIdx = Math.max(0, Math.min(...hitIndices) - 2);
      const maxIdx = Math.min(blocks.length - 1, Math.max(...hitIndices) + 2);
      const neighbors = blocks.slice(minIdx, maxIdx + 1).map(b => formatBlockBriefLine(b, 160));
      lines.push(`【选区及前后邻近区块明细（索引 ${minIdx}..${maxIdx}）】\n${neighbors.join('\n')}`);
    }
  } else if (isEmpty) {
    lines.push('【当前为空白文档】请直接通过 Word MCP 工具设置版式并构建专业 Word 文档，无需调用读取工具。');
  } else if (blocks.length <= 45) {
    const allLines = blocks.map(b => formatBlockBriefLine(b, 96));
    lines.push(`【完整文档区块索引快照（已列出全部 ${blocks.length} 个区块，请直接按索引调用写工具，无需再调 word_get_document_state / word_read_blocks）】\n${allLines.join('\n')}`);
  } else {
    const preview = blocks.slice(0, 24).map(b => formatBlockBriefLine(b, 84));
    const restHeadings = blocks
      .slice(24)
      .filter(b => b.nodeType === 'heading' || b.nodeType === 'table')
      .map(b => formatBlockBriefLine(b, 72));
    preview.push(`...（后文共 ${blocks.length - 24} 个区块；仅在目标位于后文未展开段落时按需调用一次 word_read_blocks）`);
    if (restHeadings.length) {
      preview.push('【后文章节标题与表格索引】', ...restHeadings);
    }
    lines.push(`【文档区块预览】\n${preview.join('\n')}`);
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
  skillId = 'word-pro',
  selection = null,
  history = [],
  extraTools = [],
  signal,
  onAssistantText,
  onThoughtUpdate,
  onStreamUpdate,
  onToolStep,
  onSync,
}) {
  const baseSkill = getSkillById('word-pro');
  const activeSkill = getSkillById(skillId);
  const systemParts = [baseSkill.rules];
  if (activeSkill.id !== baseSkill.id) {
    systemParts.push('', activeSkill.rules);
  }
  if (endpoint.systemPrompt?.trim()) {
    systemParts.push('', `【用户全局写作偏好】\n${endpoint.systemPrompt.trim()}`);
  }

  const contextBrief = buildInitialContextBrief(host, selection);
  /// 仅保留已完成问答闭环（user -> assistant 均有非空正文）的最近历史对，剔除曾因网络/参数报错留下的孤立 user 消息，防止连续 user 角色触发 Anthropic/Reasoner 400。
  const pairedHistory = [];
  for (let i = 0; i < history.length; i++) {
    const cur = history[i];
    if (!cur || !cur.text) continue;
    if (cur.role === 'user') {
      const next = history[i + 1];
      if (next && next.role === 'assistant' && next.text) {
        pairedHistory.push(
          { role: 'user', content: String(cur.text).slice(0, 1200) },
          { role: 'assistant', content: String(next.text).slice(0, 1200) },
        );
        i++;
      }
    }
  }
  const recent = pairedHistory.slice(-4);

  const messages = [
    { role: 'system', content: systemParts.join('\n') },
    ...recent,
    { role: 'user', content: `${contextBrief}\n\n【用户指令（请通过调用原生 Word MCP 工具直接完成）】\n${prompt}` },
  ];

  const toolSchemas = getWordToolSchemas(extraTools);
  const toolSteps = [];
  let mutatedCount = 0;
  let finalText = '';
  let totalThought = '';
  let accThoughtMs = 0;

  for (let turn = 0; turn < MAX_AGENT_TURNS; turn++) {
    if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');

    const turnDrafts = new Map();
    let turnReasoning = '';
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

    let result;
    try {
      result = await runApiTurn(desktop, endpoint, messages, {
        tools: toolSchemas,
        toolChoice: 'auto',
        signal,
        onReasoning: (_chunk, fullReasoning) => {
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
            title: `正在构思：${label}（${totalChars} 字符）…`,
            lines: draftLines,
          });
        },
        onDelta: (_chunk, full) => {
          closeTurnThought();
          /// 仅在模型尚未输出 JSON 源码时直接流式呈现自然语言汇报
          if (full && !full.trimStart().startsWith('{')) {
            onAssistantText?.(full);
          }
        },
      });
      closeTurnThought();
    } catch (err) {
      closeTurnThought();
      const errMsg = String(err?.message || '');
      /// 仅当上游明确报错拒绝 tools / function calling（且非 temperature/额度/鉴权/参数类 400）时，才平滑降级为单轮结构化模式。
      const isToolUnsupported = turn === 0
        && /tool_calls|tool_choice|tools|function_call|functions|input_schema|tool_use/i.test(errMsg)
        && !/temperature|max_tokens|api[_\s-]?key|unauthorized|forbidden|quota|balance|credit|rate[_\s-]?limit/i.test(errMsg);
      if (isToolUnsupported) {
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
      /// 兜底防线：若整轮下来模型未调用任何写工具，却输出了一大段文档内容或 Markdown，自动转为原生 Word 结构落盘，绝不留在侧边栏当纯文本。
      const looksLikeDocDump = mutatedCount === 0 && finalText.length > 80 && (
        /^#{1,3}\s+/m.test(finalText)
        || /^\s*\{[\s\S]*"blocks"\s*:/m.test(finalText)
        || finalText.split('\n').filter(l => l.trim()).length >= 4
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

    messages.push({
      role: 'assistant',
      content: result.content || '',
      tool_calls: calls,
      ...(result.reasoning ? { reasoning_content: result.reasoning } : {}),
      ...(Array.isArray(result.thinkingBlocks) && result.thinkingBlocks.length
        ? { thinking_blocks: result.thinkingBlocks }
        : {}),
    });

    for (const tc of calls) {
      if (signal?.aborted) throw new DOMException('已停止生成', 'AbortError');
      const tool = findWordTool(tc.name, extraTools);
      const step = {
        id: tc.id || crypto.randomUUID(),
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
      } else {
        try {
          toolOutput = await tool.execute(tc.arguments || {}, {
            host,
            stage,
            signal,
            userPrompt: prompt,
            speedMs: 6,
          });
          step.status = toolOutput?.ok === false ? 'error' : 'done';
          step.summary = toolOutput?.summary || toolOutput?.error || '已完成';
          step.unitId = toolOutput?.unitId || '';
          if (!tool.readOnly && toolOutput?.ok !== false) {
            mutatedCount++;
            onSync?.();
          }
        } catch (err) {
          if (err?.name === 'AbortError') throw err;
          toolOutput = { ok: false, error: err?.message || String(err) };
          step.status = 'error';
          step.summary = toolOutput.error;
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
