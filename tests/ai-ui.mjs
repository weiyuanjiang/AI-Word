/** @file ai-ui.mjs
 *  @brief 端到端验证：
 *   1. 规划阶段流式滚动展示（reasoning + tool_calls 实时可读预览，无闪烁）；
 *   2. Cursor 风格【连续变动区自动合并】（多工具连续写入只合并为 1 个变动块与 1 条拒绝/接受栏）；
 *   3. 表格智能比例列宽、垂直居中、水平对齐、舒适内边距、深色表头高对比度及 word_format_table 原地美化与无损回滚。
 */
import { launchRustWordApp } from './rust-app-harness.mjs';
import { strict as assert } from 'node:assert';
import { createServer } from 'node:http';
import { mkdtemp, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const captureDir = process.env.AI_CAPTURE_DIR || '';
const dataDirectory = await mkdtemp(join(tmpdir(), 'ai-word-mcp-v4-'));

const delay = ms => new Promise(r => setTimeout(r, ms));

async function sendSseToolCalls(res, toolCalls, { reasoning = '', chunkDelayMs = 15 } = {}) {
  res.writeHead(200, { 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache' });
  if (reasoning) {
    const rParts = reasoning.match(/.{1,18}/g) || [reasoning];
    for (const part of rParts) {
      res.write(`data: ${JSON.stringify({ choices: [{ delta: { reasoning_content: part } }] })}\n\n`);
      if (chunkDelayMs) await delay(chunkDelayMs);
    }
  }
  for (let index = 0; index < toolCalls.length; index++) {
    const tc = toolCalls[index];
    const argStr = JSON.stringify(tc.arguments || {});
    const chunks = argStr.match(/.{1,48}/g) || ['{}'];
    res.write(`data: ${JSON.stringify({
      choices: [{ delta: { tool_calls: [{ index, id: tc.id, type: 'function', function: { name: tc.name, arguments: '' } }] } }],
    })}\n\n`);
    for (const part of chunks) {
      res.write(`data: ${JSON.stringify({
        choices: [{ delta: { tool_calls: [{ index, function: { arguments: part } }] } }],
      })}\n\n`);
      if (chunkDelayMs) await delay(chunkDelayMs);
    }
  }
  res.write(`data: ${JSON.stringify({ choices: [{ delta: {}, finish_reason: 'tool_calls' }] })}\n\n`);
  res.write('data: [DONE]\n\n');
  res.end();
}

function sendSseText(res, text) {
  res.writeHead(200, { 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache' });
  const parts = text.match(/[\s\S]{1,40}/g) || [text];
  for (const piece of parts) {
    res.write(`data: ${JSON.stringify({ choices: [{ delta: { content: piece } }] })}\n\n`);
  }
  res.write(`data: ${JSON.stringify({ choices: [{ delta: {}, finish_reason: 'stop' }] })}\n\n`);
  res.write('data: [DONE]\n\n');
  res.end();
}

const mockServer = createServer((req, res) => {
  if (req.method === 'GET' && req.url?.startsWith('/v1/models')) {
    const authOk = req.headers.authorization === 'Bearer sk-real-verify-key' || req.headers['x-api-key'] === 'sk-real-verify-key';
    if (!authOk) {
      res.writeHead(401, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ error: { message: 'Invalid API key' } }));
      return;
    }
    res.writeHead(200, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify({
      data: [{ id: 'deepseek-chat' }, { id: 'deepseek-reasoner' }, { id: 'claude-opus-5.5' }, { id: 'claude-future-x' }],
    }));
    return;
  }

  if (req.method === 'POST' && req.url === '/v1/chat/completions') {
    let body = '';
    req.on('data', chunk => { body += chunk; });
    req.on('end', () => {
      const parsed = JSON.parse(body || '{}');
      if (!parsed.stream) {
        res.writeHead(200, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ choices: [{ message: { content: 'OK' } }] }));
        return;
      }

      const msgs = parsed.messages || [];
      const hasTools = Array.isArray(parsed.tools) && parsed.tools.length > 0;
      if (!hasTools) {
        sendSseText(res, JSON.stringify({
          explanation: '已精简润色选中内容。',
          action: 'edit',
          edits: [{ index: 0, newText: 'WSL 2 提供完整 Linux 内核，兼顾 Windows 办公与开发体验。', summary: '行内精简' }],
        }));
        return;
      }

      assert.ok(parsed.tools.length >= 16, `应携带 16 个内置 Word MCP 工具（含 word_edit_table / word_insert_diagram / word_resize_diagram），实际为 ${parsed.tools.length}`);

      const userMsg = [...msgs].reverse().find(m => m.role === 'user')?.content || '';
      const toolResults = msgs.filter(m => m.role === 'tool');

      /// 场景 C：多页长文档 + 全文批量格式精排（验证 0px 占位、多页分页符/页眉/页码绝不与正文重叠、批量格式仅 1 条审阅栏）
      if (userMsg.includes('长文档多页排版')) {
        if (toolResults.length === 0) {
          const blocks = [];
          for (let sec = 2; sec <= 6; sec++) {
            blocks.push({ type: 'heading', level: 1, text: `第 ${sec} 章 进阶配置与日常运维要点` });
            blocks.push({
              type: 'paragraph',
              firstLine: 24,
              lineHeight: 1.5,
              text: `本章节详细介绍第 ${sec} 阶段的 WSL 运行机制、网络端口转发、磁盘挂载性能调优以及企业级安全加固规范，确保开发环境长期稳定高效运行。`,
            });
            blocks.push({
              type: 'orderedList',
              items: [
                `检查系统版本与内核更新状态，执行 wsl --update 确保第 ${sec} 项组件为最新稳定版本。`,
                `在用户主目录配置 .wslconfig 限制最大内存占用与处理器核心数，避免影响宿主机日常办公。`,
                `定期导出核心开发镜像快照，便于团队统一环境与快速灾备恢复。`,
              ],
            });
          }
          void sendSseToolCalls(res, [
            { id: 'call_mp_1', name: 'word_insert_section', arguments: { sectionTitle: '第 2-6 章完整内容', blocks } },
          ], { chunkDelayMs: 2 });
          return;
        }
        sendSseText(res, '已补充第 2–6 章完整多页内容。');
        return;
      }

      if (userMsg.includes('生成原生流程图与图片框架图')) {
        if (toolResults.length === 0) {
          void sendSseToolCalls(res, [
            {
              id: 'call_diag_1',
              name: 'word_insert_diagram',
              arguments: {
                diagramType: 'flowchart',
                renderMode: 'native',
                title: 'WSL 自动化部署流程',
                caption: '图 1：WSL 自动化部署原生流程图',
                nodes: [
                  { id: 'start', label: '开始部署', kind: 'start' },
                  { id: 'check', label: '支持虚拟化？', kind: 'decision' },
                  { id: 'install', label: '执行 wsl --install', kind: 'process' },
                  { id: 'done', label: '部署完成', kind: 'end' },
                ],
                edges: [
                  { from: 'start', to: 'check' },
                  { from: 'check', to: 'install', label: '是' },
                  { from: 'check', to: 'done', label: '否' },
                  { from: 'install', to: 'done' },
                ],
              },
            },
            {
              id: 'call_diag_2',
              name: 'word_insert_diagram',
              arguments: {
                diagramType: 'architecture',
                renderMode: 'image',
                title: 'WSL 混合开发分层框架图',
                caption: '图 2：WSL 混合开发高清图片框架图',
                layers: [
                  { name: '开发交互层', modules: [{ title: 'VS Code Remote' }, { title: 'Windows Terminal' }] },
                  { name: '内核运行层', modules: [{ title: 'WSL 2 Linux 内核', highlight: true }, { title: 'Docker Engine' }] },
                ],
              },
            },
            {
              id: 'call_diag_3',
              name: 'word_insert_diagram',
              arguments: {
                diagramType: 'custom',
                renderMode: 'native',
                title: '自由画布双端闭环框图',
                elements: [
                  { id: 'win', kind: 'shape', shapeType: 'roundRect', x: 10, y: 10, width: 130, height: 34, text: 'Windows 宿主机', fill: '#eff6ff', borderColor: '#2563eb' },
                  { id: 'wsl', kind: 'shape', shapeType: 'roundRect', x: 210, y: 10, width: 130, height: 34, text: 'WSL 2 容器子系统', fill: '#f0fdf4', borderColor: '#16a34a' },
                  { kind: 'connector', from: 'win', to: 'wsl', fromPort: 'right', toPort: 'left', bidirectional: true, label: '9P / localhost' },
                ],
              },
            },
            {
              id: 'call_diag_4',
              name: 'word_insert_diagram',
              arguments: {
                title: '自定义 SVG 架构徽标示意图',
                width: 320,
                svg: '<svg viewBox="0 0 320 72" xmlns="http://www.w3.org/2000/svg"><rect x="4" y="4" width="312" height="64" rx="8" fill="#f8fafc" stroke="#475569" stroke-width="1.5"/><text x="160" y="42" text-anchor="middle" font-size="14" fill="#0f172a">SVG Custom Vector Diagram</text></svg>',
              },
            },
          ], { reasoning: '正在按 Word 原生可编辑形状组合、自由 2D 画布与 SVG 矢量转 3× 高清图片绘制流程图与框架图…', chunkDelayMs: 4 });
          return;
        }
        sendSseText(res, '已为您生成 Word 原生可编辑部署流程图与高清图片分层框架图。');
        return;
      }

      if (userMsg.includes('把刚才的原生流程图改小变得紧凑一些')) {
        if (toolResults.length === 0) {
          const mDiag = userMsg.match(/\[(\d+)\]\[NativeDiagram\].*WSL 自动化部署流程/);
          assert.ok(mDiag, `长文档快照也必须完整列出 NativeDiagram 索引与尺寸，实际:\n${userMsg}`);
          void sendSseToolCalls(res, [
            {
              id: 'call_diag_resize_1',
              name: 'word_resize_diagram',
              arguments: {
                blockIndex: Number(mDiag[1]),
                compactGaps: true,
                targetGap: 10,
                scale: 0.72,
                summary: '收紧连接线间距并将部署流程图缩小至 72%',
              },
            },
          ], { reasoning: '已锁定部署流程图块索引，直接调用 word_resize_diagram 原地压缩连接线间距并等比例缩小至 72%…', chunkDelayMs: 3 });
          return;
        }
        sendSseText(res, '已原地收紧流程图间距并缩小为紧凑尺寸，可点击「⇄ 对比原样」查看前后对比。');
        return;
      }

      if (userMsg.includes('给表格新增一列并补充公式与分页符')) {
        if (toolResults.length === 0) {
          void sendSseToolCalls(res, [
            {
              id: 'call_tbl_edit_1',
              name: 'word_edit_table',
              arguments: {
                insertColumns: [{ header: '推荐指数', values: ['★★★★★', '★★★★☆', '★★★★☆', '★★★★☆', '★★★★★'], align: 'center' }],
                appendRows: [['Fedora WSL', '紧跟上游内核特性', '云原生开发', '★★★★☆']],
                setCells: [{ row: 1, col: 0, text: 'Ubuntu LTS', bold: true }],
                summary: '新增推荐指数列并追加 Fedora 行',
              },
            },
            {
              id: 'call_sec_eq_1',
              name: 'word_insert_section',
              arguments: {
                sectionTitle: '性能模型公式与参考文献',
                blocks: [
                  { type: 'pageBreak', kind: 'page' },
                  {
                    type: 'paragraph',
                    lineSpacingPoints: 28,
                    lineSpacingRule: 'exact',
                    runs: [
                      { text: '吞吐率计算遵循阿姆达尔定律（加速比 S' },
                      { text: 'max', subscript: true },
                      { text: ' 见参考文献' },
                      { text: '[1]', superscript: true },
                      { text: '）：' },
                    ],
                  },
                  { type: 'equation', expression: 'S=1/((1-p)+p/N)', number: '(1)' },
                ],
              },
            },
          ], { chunkDelayMs: 3 });
          return;
        }
        sendSseText(res, '已完成表格原地增列与原生数学公式写入。');
        return;
      }

      if (userMsg.includes('仅在对话中给出四条审阅建议')) {
        sendSseText(res, '当前文档整体结构清晰，建议如下：\n1. 第一章可补充硬件内存基线要求。\n2. 表格列宽比例已较为均衡。\n3. 流程图与公式编号连贯。\n4. 附录可按需增加排障速查。');
        return;
      }

      if (userMsg.includes('将标题序号改为 1. / 2. 格式')) {
        if (toolResults.length === 0) {
          const m1 = userMsg.match(/\[(\d+)\]\[H1\]\s*一、WSL 简介与发行版选择/);
          const m2 = userMsg.match(/\[(\d+)\]\[H1\]\s*第 2 章 进阶配置与日常运维要点/);
          assert.ok(m1 && m2, `应从快照匹配到两个黑色一级标题，实际:\n${userMsg}`);
          void sendSseToolCalls(res, [
            {
              id: 'call_hnum_1',
              name: 'word_replace_blocks',
              arguments: {
                summary: '修改标题序号与黑体字号',
                replacements: [
                  {
                    blockIndex: Number(m1[1]),
                    newText: '1. WSL 简介与发行版选择',
                    /// 仅传字号与黑体，不传 color（复现原本 buildRunMarks 覆盖丢失 color 导致序号 "1. " 回退为默认蓝色的场景）
                    style: { fontFamily: '黑体', fontSize: '18pt', bold: true },
                  },
                  {
                    blockIndex: Number(m2[1]),
                    newText: '2. 进阶配置与日常运维要点',
                    /// 同时模拟模型擅自传入蓝色 #2f5496 且提示词含「黑体」关键字的场景
                    style: { fontFamily: '黑体', fontSize: '18pt', bold: true, color: '#2f5496' },
                  },
                ],
              },
            },
          ], { chunkDelayMs: 3 });
          return;
        }
        sendSseText(res, '已将标题序号统一调整为 1. / 2. 格式并保持纯黑标题样式。');
        return;
      }

      if (userMsg.includes('原地替换为带圈数字')) {
        if (toolResults.length === 0) {
          const match = userMsg.match(/\[(\d+)\]\[OrderedList:3项\]/);
          assert.ok(match, `初始上下文应直接给出 OrderedList 准确块索引，实际上下文:\n${userMsg}`);
          const targetIdx = Number(match[1]);
          void sendSseToolCalls(res, [
            {
              id: 'call_rep_list_1',
              name: 'word_insert_section',
              arguments: {
                sectionTitle: '第 2 章步骤与代码块精排',
                replaceBlockIndices: [targetIdx],
                blocks: [
                  { type: 'paragraph', firstLine: 0, lineHeight: 1.5, text: '① 检查系统版本与内核更新状态，确保组件为最新稳定版本。' },
                  { type: 'paragraph', firstLine: 0, lineHeight: 1.5, text: '② 在用户主目录配置 .wslconfig 限制最大内存占用与处理器核心数。' },
                  { type: 'paragraph', firstLine: 0, lineHeight: 1.5, text: '③ 定期导出核心开发镜像快照，便于团队统一环境与快速灾备恢复。' },
                  { type: 'code', theme: 'dark', text: 'wsl --install\nwsl --set-default-version 2' },
                  { type: 'callout', title: '注意事项', text: '执行上述命令后请重启终端以使内核配置生效。' },
                ],
              },
            },
          ], {
            reasoning: '已从上下文快照直接锁定第 2 章 OrderedList 块索引，直接调用一次 word_insert_section(replaceBlockIndices) 原地替换为 ①~③ 段落、深色代码框与提示框。',
            chunkDelayMs: 6,
          });
          return;
        }
        sendSseText(res, '已完成以下原地排版调整：\n- 将原编号列表原地替换为 ①~③ 独立段落\n- 合并双行命令为深色背景白色等宽字体代码块\n- 补充带舒适留白的注意事项提示框');
        return;
      }

      if (userMsg.includes('清理空白表格')) {
        if (toolResults.length === 0) {
          void sendSseToolCalls(res, [
            { id: 'call_et_1', name: 'word_read_blocks', arguments: { startIndex: 0, endIndex: 40 } },
          ], { chunkDelayMs: 2 });
          return;
        }
        if (toolResults.length === 1) {
          const readData = JSON.parse(toolResults[0].content || '{}');
          const emptyTableBlk = (readData?.data?.blocks || []).find(b => b.nodeType === 'table' && !b.text.trim());
          assert.ok(emptyTableBlk, '应读取到待清理的空白表格');
          void sendSseToolCalls(res, [
            {
              id: 'call_et_2',
              name: 'word_delete_blocks',
              arguments: { blockIndices: [emptyTableBlk.index], summary: '删除残留空白表格' },
            },
          ], { chunkDelayMs: 2 });
          return;
        }
        sendSseText(res, '已将残留空白表格标记为待删除，点击「接受」即可彻底移除。');
        return;
      }

      if (userMsg.includes('插入空白测试表')) {
        if (toolResults.length === 0) {
          void sendSseToolCalls(res, [
            {
              id: 'call_et_ins',
              name: 'word_insert_table',
              arguments: { headers: ['', '', ''], rows: [['', '', ''], ['', '', '']] },
            },
          ], { chunkDelayMs: 2 });
          return;
        }
        sendSseText(res, '已插入空白测试表。');
        return;
      }

      if (userMsg.includes('统一优化全部标题')) {
        if (toolResults.length === 0) {
          void sendSseToolCalls(res, [
            {
              id: 'call_allh_1',
              name: 'word_format_blocks',
              arguments: {
                targetFilter: 'all_headings',
                summary: '全部一级标题统一黑体加粗',
                format: { fontFamily: '黑体', fontSize: '15pt', bold: true, spaceBefore: 14, spaceAfter: 6 },
              },
            },
          ], { chunkDelayMs: 2 });
          return;
        }
        sendSseText(res, '已统一优化全文全部一级标题格式。');
        return;
      }

      /// 场景 B：原地美化表格（调用 word_format_table 切换为经典三线表，支持画布实时「对比原样 ↔ 查看新效果」）
      if (userMsg.includes('美化表格')) {
        if (toolResults.length === 0) {
          void sendSseToolCalls(res, [
            {
              id: 'call_tbl_fmt_1',
              name: 'word_format_table',
              arguments: {
                style: 'three_line',
                columnWidths: [18, 42, 40],
                columnAligns: ['center', 'left', 'left'],
                verticalAlign: 'center',
                padding: 'relaxed',
                headerRowHeight: 38,
                rowHeight: 34,
                summary: '切换为经典三线表并优化列宽与间距',
              },
            },
          ], { reasoning: '正在检查表格列宽与对齐比例，准备原地切换为素雅经典三线表并优化行距与列宽…', chunkDelayMs: 8 });
          return;
        }
        sendSseText(res, '已原地优化为经典三线表（18% / 42% / 40% 列宽、垂直居中、宽松间距），可点击「⇄ 对比原样」实时对照修改前后效果。');
        return;
      }

      /// 场景 A：生成完整 WSL 标准教程（默认沉稳深黑标题 + 素雅灰白细线表 + Cursor 连续合并为 1 块）
      if (toolResults.length === 0) {
        void sendSseToolCalls(res, [
          { id: 'call_w1', name: 'word_get_document_state', arguments: {} },
          {
            id: 'call_w2',
            name: 'word_set_page_layout',
            arguments: {
              size: 'A4',
              orientation: 'portrait',
              marginPreset: 'normal',
              header: 'Windows 子系统 Linux (WSL) 标准安装教程',
              pageNumber: 'footer',
              summary: '设置标准 A4 页面、页眉与页码',
            },
          },
        ], {
          reasoning: '正在规划整篇 WSL 标准 Word 教程的结构：先设置 A4 页边距与页眉页码，再构建居中深黑主标题与自动目录，最后撰写核心章节与素雅对比表。',
          chunkDelayMs: 24,
        });
        return;
      }

      if (toolResults.length === 2) {
        void sendSseToolCalls(res, [
          {
            id: 'call_w3',
            name: 'word_insert_title_block',
            arguments: {
              title: 'Windows 子系统 Linux（WSL）标准安装教程',
              subtitle: '面向 Windows 10 / Windows 11 的标准操作手册',
              meta: '版本：v2.0  |  适用环境：Windows 11 / 10 (2004+)',
              align: 'center',
            },
          },
          {
            id: 'call_w4',
            name: 'word_insert_toc',
            arguments: { title: '目录', levels: 2 },
          },
          {
            id: 'call_w5',
            name: 'word_insert_section',
            arguments: {
              sectionTitle: '一、WSL 简介与发行版选择',
              blocks: [
                /// 故意模拟模型习惯性传入蓝色 #1f4e79，验证系统在用户未指定颜色时自动强制归黑！
                { type: 'heading', level: 1, text: '一、WSL 简介与发行版选择', color: '#1f4e79' },
                { type: 'heading', level: 2, text: '1.1 WSL 2 核心架构优势', color: '#156082' },
                {
                  type: 'paragraph',
                  firstLine: 24,
                  lineHeight: 1.5,
                  align: 'justify',
                  runs: [
                    { text: 'Windows Subsystem for Linux（WSL 2）', bold: true, color: '#156082' },
                    { text: '允许开发者在 Windows 桌面直接运行原生 Linux 内核与命令行生态，无需繁重的虚拟机切换，显著提升研发与运维效率。' },
                  ],
                },
              ],
            },
          },
          {
            id: 'call_w6',
            name: 'word_insert_table',
            arguments: {
              caption: '表 1：常用 Linux 发行版简介',
              /// 故意模拟模型传入 accent_grid，验证用户未指定彩色时自动降级为素雅灰白细线表！
              style: 'accent_grid',
              headers: ['发行版', '特点', '适用场景'],
              rows: [
                ['Ubuntu', '用户众多、资料丰富、上手友好', '新手入门与日常开发首选'],
                ['Debian', '稳定可靠、软件包规范严谨', '服务器与追求稳定性的环境'],
                ['Kali Linux', '内置大量安全测试与审计工具', '网络安全与渗透测试'],
                ['openSUSE', '企业级、工具链完善', '企业开发与系统管理'],
                ['Alpine', '体积小巧、资源占用极低', '容器镜像与轻量运行环境'],
              ],
            },
          },
        ], { reasoning: '页面与页眉已就绪，开始顺序写入深黑主标题、自动目录、第一章正文与素雅灰白对比表…', chunkDelayMs: 8 });
        return;
      }

      sendSseText(res, '已按 Word 排版规范完成《WSL 标准安装教程》与发行版对比表，文档内连续修改已自动合并为 1 个整体变动块，请审阅。');
    });
    return;
  }

  /// 模拟新一代 Claude 中转接口（/v1/messages）：对任何携带 temperature 的请求一律返回 400 "`temperature` is deprecated for this model."，并验证 thinking + signature + tool_use 多轮闭环
  if (req.method === 'POST' && req.url === '/v1/messages') {
    let body = '';
    req.on('data', chunk => { body += chunk; });
    req.on('end', () => {
      const parsed = JSON.parse(body || '{}');
      assert.equal(req.headers['x-api-key'], 'sk-real-verify-key', 'Anthropic 协议应携带 x-api-key');
      assert.equal(req.headers.authorization, 'Bearer sk-real-verify-key', 'Anthropic 中转兼容应同时携带 Bearer 鉴权头');
      if (Object.hasOwn(parsed, 'temperature')) {
        res.writeHead(400, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({
          error: { type: '<nil>', message: '`temperature` is deprecated for this model. (request id: mock-claude-relay)' },
        }));
        return;
      }
      const msgs = parsed.messages || [];
      const lastMsg = msgs.at(-1);
      const hasToolResult = Array.isArray(lastMsg?.content) && lastMsg.content.some(b => b.type === 'tool_result');
      res.writeHead(200, { 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache' });
      if (!hasToolResult) {
        assert.ok(Array.isArray(parsed.tools) && parsed.tools.length >= 12, 'Claude 中转首轮应正常携带原生 Word MCP tools');
        const events = [
          { type: 'message_start', message: { id: 'msg_claude_1', role: 'assistant', model: parsed.model } },
          { type: 'content_block_start', index: 0, content_block: { type: 'thinking', thinking: '', signature: '' } },
          { type: 'content_block_delta', index: 0, delta: { type: 'thinking_delta', thinking: '正在使用 Claude 原生工具直接插入排版提示框并精排全部原生列表…' } },
          { type: 'content_block_delta', index: 0, delta: { type: 'signature_delta', signature: 'sig_claude_verified_123' } },
          { type: 'content_block_stop', index: 0 },
          { type: 'content_block_start', index: 1, content_block: { type: 'tool_use', id: 'toolu_claude_1', name: 'word_insert_callout' } },
          { type: 'content_block_delta', index: 1, delta: { type: 'input_json_delta', partial_json: JSON.stringify({ title: 'Claude 中转验证', text: '无 temperature 参数与 thinking 签名多轮工具调用完全正常。' }) } },
          { type: 'content_block_stop', index: 1 },
          { type: 'content_block_start', index: 2, content_block: { type: 'tool_use', id: 'toolu_claude_2', name: 'word_format_blocks' } },
          { type: 'content_block_delta', index: 2, delta: { type: 'input_json_delta', partial_json: JSON.stringify({ targetFilter: 'all_lists', summary: '统一精排全部列表行距与编号样式', format: { fontFamily: '微软雅黑', fontSize: '11pt', lineHeight: 1.6, numberStyle: '1-paren' } }) } },
          { type: 'content_block_stop', index: 2 },
          { type: 'message_delta', delta: { stop_reason: 'tool_use' } },
          { type: 'message_stop' },
        ];
        for (const ev of events) {
          res.write(`event: ${ev.type}\ndata: ${JSON.stringify(ev)}\n\n`);
        }
        res.end();
        return;
      }
      /// 验证第二轮 assistant 历史中已完整回传带 signature 的 thinking 块
      const prevAssistant = msgs.at(-2);
      assert.ok(
        Array.isArray(prevAssistant?.content)
          && prevAssistant.content.some(b => b.type === 'thinking' && b.signature === 'sig_claude_verified_123'),
        `Anthropic 多轮工具回传应保留带 signature 的 thinking 块，实际: ${JSON.stringify(prevAssistant)}`
      );
      const replyEvents = [
        { type: 'message_start', message: { id: 'msg_claude_2', role: 'assistant', model: parsed.model } },
        { type: 'content_block_start', index: 0, content_block: { type: 'text', text: '' } },
        { type: 'content_block_delta', index: 0, delta: { type: 'text_delta', text: '已通过 Claude 原生工具完成排版优化。' } },
        { type: 'content_block_stop', index: 0 },
        { type: 'message_delta', delta: { stop_reason: 'end_turn' } },
        { type: 'message_stop' },
      ];
      for (const ev of replyEvents) {
        res.write(`event: ${ev.type}\ndata: ${JSON.stringify(ev)}\n\n`);
      }
      res.end();
    });
    return;
  }

  res.writeHead(404);
  res.end();
});

await new Promise(resolve => mockServer.listen(0, '127.0.0.1', resolve));
const { port } = mockServer.address();
const mockBaseUrl = `http://127.0.0.1:${port}/v1`;

/// 预先写入一份旧版 Word Electron 的 settings.json，验证纯 Rust 内核启动时 100% 自动无感继承历史配置与 SK！
await writeFile(join(dataDirectory, 'settings.json'), JSON.stringify({
  recent: [],
  preferences: { author: 'Rust迁移验证用户' },
  macros: [],
  ai: {
    version: 2,
    activeProvider: 'deepseek',
    activeModel: 'deepseek-chat',
    temperature: 0.4,
    systemPrompt: '',
    providers: {
      deepseek: {
        baseUrl: mockBaseUrl,
        apiKey: 'sk-inherited-legacy-key',
        protocol: 'openai',
        models: ['deepseek-chat'],
      },
    },
  },
}));

const application = await launchRustWordApp({ userDataDir: dataDirectory });
const { page } = application;
const errors = [];
page.on('pageerror', error => errors.push(error.message));

async function snap(name) {
  if (!captureDir) return;
  await page.screenshot({ path: join(captureDir, `${name}.png`) });
}

try {
  await page.setViewportSize({ width: 1480, height: 900 });
  /// 验证历史 settings.json 中的 AI 配置与47px标题栏窗口控件已被纯 Rust 内核无损加载
  const inheritedAi = await page.evaluate(() => window.desktop.aiGetConfig());
  assert.equal(inheritedAi?.providers?.deepseek?.apiKey, 'sk-inherited-legacy-key', '应自动无感继承原有已保存的 API Key');
  assert.equal(await page.locator('#ai-word-caption-controls .ai-word-caption-btn').count(), 3, '应挂载 47px 原生风格最小化/最大化/关闭三按钮');
  const fonts = await page.evaluate(() => window.desktop.installedFonts());
  assert.ok(Array.isArray(fonts) && fonts.length > 5, 'DirectWrite 原生字体枚举应返回系统字体列表');

  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await page.locator('.document').waitFor();

  /// 配置 SK 与模型（并验证继承的旧版 SK 已自动激活底部模型选择器）
  if (await page.locator('#ai-sidebar').isHidden()) {
    await page.locator('#ai-toggle-btn').click();
  }
  await page.locator('#ai-sidebar:not([hidden])').waitFor();
  assert.ok((await page.locator('#ai-model-trigger').textContent()).includes('deepseek-chat'), '继承的历史模型应直接显示在模型触发器上');
  await page.locator('#ai-sidebar [data-ai-cmd="openSettings"]').first().click();
  await page.locator('#ai-settings-dialog[open]').waitFor();
  await page.locator('#ai-cfg-url').fill(mockBaseUrl);
  await page.locator('#ai-cfg-key').fill('sk-real-verify-key');
  await page.locator('#ai-settings-dialog [data-ai-modal="fetchModels"]').click();
  await page.locator('#ai-cfg-model-select').waitFor({ timeout: 10000 });
  await page.locator('#ai-cfg-model-select').selectOption('deepseek-chat');
  await page.locator('#ai-settings-dialog [data-ai-modal="save"]').click();
  await page.waitForFunction(() => !document.querySelector('#ai-settings-dialog')?.open);

  /// 1. 发起生成指令并捕获「可折叠思考卡片流式展示」实况（确认 .ai-thought-card 实时流式出字且完成后自动收起）
  await page.locator('#ai-composer-input').fill('请你帮我生成一版标准的 WSL 安装教程');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => {
    const card = document.querySelector('.ai-thought-card');
    const body = card?.querySelector('.ai-thought-body');
    return Boolean(card?.open && (body?.textContent || '').length >= 16);
  }, null, { timeout: 10000 });
  await snap('01-live-streaming-planning');

  /// 2. 等待多轮工具全部完成，并验证思考卡片已自动收起为「已思考」且点击可展开查看完整推理
  await page.waitForFunction(() => (
    document.querySelectorAll('.ai-tool-step.is-done').length >= 6
    && document.querySelectorAll('.document table[data-word-table-style="TableGrid"]').length === 1
    && !document.querySelector('.ai-live-stream')
    && document.querySelector('.ai-thought-card')
    && !document.querySelector('.ai-thought-card').open
  ), null, { timeout: 25000 });
  const thoughtCheck = await page.evaluate(() => {
    const card = document.querySelector('.ai-thought-card');
    return {
      open: card.open,
      title: card.querySelector('.ai-thought-title')?.textContent || '',
      bodyLen: (card.querySelector('.ai-thought-body')?.textContent || '').length,
    };
  });
  assert.equal(thoughtCheck.open, false, '思考结束后思考卡片应自动收起，保持对话区清爽');
  assert.ok(thoughtCheck.title.includes('已思考'), `收起标题应显示已思考，实际: ${thoughtCheck.title}`);
  assert.ok(thoughtCheck.bodyLen >= 40, '收起的思考卡片内部应完整保留全部推理文本，不丢失前文');

  /// 3. 关键断言：Cursor 风格连续合并 —— 标题 + 目录 + 章节 + 表题 + 表格连在一起，画布上必须只有【1】条接受/拒绝操作栏！
  const canvasBarCount = await page.locator('.document [data-ai-accept-hunk]').count();
  assert.equal(canvasBarCount, 1, `连续写入的整篇文档在画布上应合并为 1 条接受/拒绝栏，实际为 ${canvasBarCount} 条`);

  /// 4. 关键断言：表格素雅灰白风格、比例列宽、垂直居中与舒适内边距生效
  const tableMetrics = await page.evaluate(() => {
    const tbl = document.querySelector('.document table');
    const cols = [...tbl.querySelectorAll('col')].map(c => parseFloat(c.style.width) || 0);
    const firstTh = tbl.querySelector('th');
    const firstTd = tbl.querySelector('tbody td');
    const cs = getComputedStyle(firstTd);
    return {
      cols,
      headerBg: firstTh?.dataset?.wordCellColor || '',
      paddingTop: parseFloat(cs.paddingTop),
      paddingLeft: parseFloat(cs.paddingLeft),
      verticalAlign: cs.verticalAlign,
      firstColTextAlign: getComputedStyle(firstTd.querySelector('p')).textAlign,
      secondColTextAlign: getComputedStyle(tbl.querySelectorAll('tbody tr:nth-child(2) td')[1].querySelector('p')).textAlign,
    };
  });
  assert.equal(tableMetrics.headerBg, '#f4f5f7', '默认表格应为素雅浅灰表头而非花哨深蓝');
  assert.ok(tableMetrics.cols.length === 3 && tableMetrics.cols[0] < tableMetrics.cols[1], `列宽应按内容比例分配，实际: ${JSON.stringify(tableMetrics.cols)}`);
  assert.ok(tableMetrics.paddingTop >= 7 && tableMetrics.paddingLeft >= 10, `表格应具备舒适内边距，实际 top=${tableMetrics.paddingTop}, left=${tableMetrics.paddingLeft}`);
  assert.equal(tableMetrics.verticalAlign, 'middle', '表格单元格应垂直居中');
  assert.equal(tableMetrics.firstColTextAlign, 'center', '短标签首列应自动居中');
  assert.equal(tableMetrics.secondColTextAlign, 'left', '长描述列应左对齐');

  await page.locator('.document table').scrollIntoViewIfNeeded();
  await page.waitForTimeout(220);
  await snap('02-clean-classic-table-and-single-block');

  /// 一键点画布上唯一的那条「接受」按钮即可接受整个连续块，再点「全部接受」接受版式
  await page.locator('.document [data-ai-accept-hunk]').first().click();
  await page.waitForFunction(() => document.querySelectorAll('.document [data-ai-accept-hunk]').length === 0);
  await page.locator('#ai-canvas-review-bar [data-ai-cmd="acceptAll"]').click();
  await page.waitForFunction(() => document.querySelector('#ai-canvas-review-bar').hidden === true);

  /// 确认接受后主标题、一/二级标题、书籍目录均严格为沉稳深黑（零默认蓝色、零灰盒边框）
  const typographyCheck = await page.evaluate(() => {
    const titleSpan = document.querySelector('.document [data-paragraph-style="title"] span');
    const h1Span = document.querySelector('.document h1 span');
    const h2Span = document.querySelector('.document h2 span');
    const toc = document.querySelector('.document .word-toc');
    const tocHeading = toc?.querySelector('.word-toc-heading');
    const tocLines = [...(toc?.querySelectorAll('.word-toc-line') || [])];
    return {
      titleColor: titleSpan ? getComputedStyle(titleSpan).color : '',
      h1Color: h1Span ? getComputedStyle(h1Span).color : '',
      h2Color: h2Span ? getComputedStyle(h2Span).color : '',
      tocBg: toc ? getComputedStyle(toc).backgroundColor : '',
      tocHeadingAlign: tocHeading ? getComputedStyle(tocHeading).textAlign : '',
      tocHeadingColor: tocHeading ? getComputedStyle(tocHeading).color : '',
      tocLineColors: tocLines.map(el => getComputedStyle(el).color),
      tocLevels: tocLines.map(el => el.dataset.tocLevel),
    };
  });
  assert.equal(typographyCheck.titleColor, 'rgb(17, 24, 39)', `默认主标题应为沉稳深黑，实际: ${typographyCheck.titleColor}`);
  assert.equal(typographyCheck.h1Color, 'rgb(17, 24, 39)', `默认一级标题应强制归黑（屏蔽模型习惯性蓝色），实际: ${typographyCheck.h1Color}`);
  assert.equal(typographyCheck.h2Color, 'rgb(17, 24, 39)', `默认二级标题应强制归黑，实际: ${typographyCheck.h2Color}`);
  assert.equal(typographyCheck.tocBg, 'rgba(0, 0, 0, 0)', '书籍目录应无灰底盒子背景');
  assert.equal(typographyCheck.tocHeadingAlign, 'center', '书籍目录标题应居中');
  assert.equal(typographyCheck.tocHeadingColor, 'rgb(17, 24, 39)', '书籍目录标题应为深黑色');
  assert.deepEqual(typographyCheck.tocLevels, ['1', '2'], '书籍目录应呈现 1 级和 2 级层级');
  assert.ok(typographyCheck.tocLineColors.every(c => c === 'rgb(17, 24, 39)' || c === 'rgb(31, 41, 55)'), `书籍目录条目绝不可出现蓝色: ${JSON.stringify(typographyCheck.tocLineColors)}`);
  await page.evaluate(() => { document.querySelector('#canvas').scrollTop = 0; });
  await page.waitForTimeout(200);
  await snap('03-book-toc-and-all-black-doc');

  /// 5. 测试 word_format_table 原地切换经典三线表 + 实时「⇄ 对比原样 ↔ 查看新效果」对比与无损回滚
  await page.locator('#ai-composer-input').fill('请帮我原地美化表格：换经典三线表并加宽行距和间距');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => document.querySelectorAll('.document [data-ai-compare-hunk]').length === 1, null, { timeout: 15000 });
  assert.equal(await page.locator('.document table').count(), 1, '原地美化表格绝不应产生重复的第二张表');
  assert.equal(await page.locator('.document table[data-word-table-style="PlainTable3"]').count(), 1, '应实时切换为经典三线表');
  await page.locator('.document table').scrollIntoViewIfNeeded();
  await page.waitForTimeout(220);
  await snap('04-three-line-table-after');

  /// 点击「⇄ 对比原样」-> 画布瞬间切回修改前原样（TableGrid 浅灰表头），且侧边栏显示「原样 / 新样」对比行
  await page.locator('.document [data-ai-compare-hunk]').click();
  await page.waitForFunction(() => document.querySelectorAll('.document table[data-word-table-style="TableGrid"]').length === 1);
  assert.ok((await page.locator('.document [data-ai-compare-hunk]').textContent()).includes('查看新效果'));
  await page.waitForTimeout(180);
  await snap('05-comparing-original-table');

  /// 再点一次「⇄ 查看新效果」切回三线表，然后点「拒绝」验证 100% 还原原表
  await page.locator('.document [data-ai-compare-hunk]').click();
  await page.waitForFunction(() => document.querySelectorAll('.document table[data-word-table-style="PlainTable3"]').length === 1);
  await page.locator('.document .ai-block-kind-format [data-ai-reject-hunk]').click();
  await page.waitForFunction(() => document.querySelectorAll('.document table[data-word-table-style="TableGrid"]').length === 1);

  /// 6. 多页长文档 + 批量 all_headings 格式修改：验证 .ai-block-bar 0px 占位、仅 1 条审阅栏、且页眉/页码/分页符与正文 0 重叠！
  await page.locator('#ai-composer-input').fill('请补充长文档多页排版内容');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => document.querySelectorAll('.document h1').length >= 6 && document.querySelectorAll('.document [data-ai-accept-hunk]').length === 1, null, { timeout: 25000 });
  await page.locator('.document [data-ai-accept-hunk]').first().click();
  await page.waitForFunction(() => document.querySelectorAll('.document [data-ai-accept-hunk]').length === 0);

  await page.locator('#ai-composer-input').fill('请统一优化全部标题格式');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => document.querySelectorAll('.document .ai-diff-format').length >= 6, null, { timeout: 15000 });
  await page.waitForTimeout(300);

  const layoutCheck = await page.evaluate(() => {
    const bars = [...document.querySelectorAll('.document .ai-block-bar')];
    const barHeights = bars.map(el => el.getBoundingClientRect().height);
    const spacers = [...document.querySelectorAll('.document .page-spacer')].map(el => el.getBoundingClientRect());
    const textBlocks = [...document.querySelectorAll('.document > p, .document > h1, .document > ol, .document > ul')].map(el => ({
      tag: el.tagName,
      text: el.textContent.slice(0, 18),
      rect: el.getBoundingClientRect(),
    }));
    const overlaps = [];
    for (const sp of spacers) {
      for (const blk of textBlocks) {
        if (blk.rect.height < 4) continue;
        const overlapY = Math.min(sp.bottom, blk.rect.bottom) - Math.max(sp.top, blk.rect.top);
        if (overlapY > 4) overlaps.push({ text: blk.text, overlapY: Math.round(overlapY) });
      }
    }
    return { barCount: bars.length, barHeights, spacerCount: spacers.length, overlaps };
  });
  assert.equal(layoutCheck.barCount, 1, `批量全部标题格式修改只应渲染 1 条审阅栏，实际为 ${layoutCheck.barCount}`);
  assert.ok(layoutCheck.barHeights.every(h => h === 0), `.ai-block-bar 必须零占位高度，实际: ${JSON.stringify(layoutCheck.barHeights)}`);
  assert.ok(layoutCheck.spacerCount >= 1, '多页长文档应触发真实 A4 分页间隙 (.page-spacer)');
  assert.deepEqual(layoutCheck.overlaps, [], `分页符/页眉/页码绝不可与正文重叠: ${JSON.stringify(layoutCheck.overlaps)}`);

  await page.locator('.document .page-spacer').first().scrollIntoViewIfNeeded();
  await page.waitForTimeout(220);
  await snap('06-multipage-zero-overlap');

  /// 接受上述标题格式修改，再验证「空白表格」通过 word_delete_blocks 标记待删除并在点击「接受」后彻底移除！
  await page.locator('.document [data-ai-accept-hunk]').first().click();
  await page.waitForFunction(() => document.querySelectorAll('.document [data-ai-accept-hunk]').length === 0);

  await page.locator('#ai-composer-input').fill('请插入空白测试表');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => document.querySelectorAll('.document table').length === 2, null, { timeout: 15000 });
  /// 注意：纯空表本身也没有文字，直接继续调用清理空白表格验证 delete_block
  await page.locator('#ai-composer-input').fill('请帮我清理空白表格');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => document.querySelectorAll('.document .ai-diff-delete-block').length === 1, null, { timeout: 15000 });
  assert.equal(await page.locator('.document [data-ai-accept-hunk]').count(), 1, '空白表格待删除应渲染 1 条审阅栏');
  await page.locator('.document .ai-diff-delete-block').first().scrollIntoViewIfNeeded();
  await page.waitForTimeout(180);
  await snap('07-empty-table-delete-staged');
  await page.locator('.document [data-ai-accept-hunk]').first().click();
  await page.waitForFunction(() => document.querySelectorAll('.document table').length === 1, null, { timeout: 10000 });
  assert.equal(await page.locator('.document .ai-diff-delete-block').count(), 0);

  /// 7. 关键回归验证：文档中部多段原地替换（replaceBlockIndices）绝不漂移到文末 + 单一审阅块合并 + 黑底白字多行代码块 + 边框底纹舒适留白 + 侧边栏单换行列表 Markdown 渲染
  await page.locator('#ai-composer-input').fill('请把第 2 章的编号列表原地替换为带圈数字 ①~③ 段落，并附上黑色背景白色字体代码块与注意事项提示框');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => (
    document.querySelectorAll('.document [data-ai-accept-hunk]').length === 1
    && document.querySelector('.document p[data-word-shaded="true"] br')
    && !document.querySelector('.ai-live-stream')
    && !document.querySelector('#ai-send-btn.is-stop')
  ), null, { timeout: 20000 });

  const midReplaceMetrics = await page.evaluate(() => {
    const topNodes = [...document.querySelectorAll('.document > *')].filter(el => !el.classList.contains('page-spacer'));
    const idxOf = pred => topNodes.findIndex(pred);
    const idxCh2 = idxOf(el => el.tagName === 'H1' && el.textContent.includes('第 2 章'));
    const idxCh3 = idxOf(el => el.tagName === 'H1' && el.textContent.includes('第 3 章'));
    const idxC1 = idxOf(el => el.tagName === 'P' && el.textContent.includes('① 检查系统版本'));
    const idxC2 = idxOf(el => el.tagName === 'P' && el.textContent.includes('② 在用户主目录'));
    const idxC3 = idxOf(el => el.tagName === 'P' && el.textContent.includes('③ 定期导出核心'));
    const codeP = topNodes.find(el => el.tagName === 'P' && el.dataset.wordShaded === 'true' && el.textContent.includes('wsl --install'));
    const calloutP = topNodes.find(el => el.tagName === 'P' && el.dataset.wordShaded === 'true' && el.textContent.includes('注意事项：'));
    const idxCode = topNodes.indexOf(codeP);
    const idxCallout = topNodes.indexOf(calloutP);

    const codeCs = codeP ? getComputedStyle(codeP) : null;
    const codeSpanCs = codeP?.querySelector('span') ? getComputedStyle(codeP.querySelector('span')) : null;
    const calloutCs = calloutP ? getComputedStyle(calloutP) : null;

    const lastAssistantBody = [...document.querySelectorAll('#ai-thread .ai-assistant-body')].at(-1);
    return {
      idxCh2,
      idxCh3,
      idxC1,
      idxC2,
      idxC3,
      idxCode,
      idxCallout,
      hunkBars: document.querySelectorAll('.document [data-ai-accept-hunk]').length,
      codeBg: codeCs?.backgroundColor || '',
      codePadTop: parseFloat(codeCs?.paddingTop || '0'),
      codePadLeft: parseFloat(codeCs?.paddingLeft || '0'),
      codeTextColor: codeSpanCs?.color || '',
      codeHasBr: Boolean(codeP?.querySelector('br')),
      calloutPadLeft: parseFloat(calloutCs?.paddingLeft || '0'),
      calloutPadTop: parseFloat(calloutCs?.paddingTop || '0'),
      sidebarListItems: lastAssistantBody ? lastAssistantBody.querySelectorAll('ul > li').length : 0,
    };
  });

  assert.equal(midReplaceMetrics.hunkBars, 1, '原地替换旧列表与插入多段/代码框/提示框必须合并为 1 个审阅块');
  assert.ok(
    midReplaceMetrics.idxCh2 >= 0
      && midReplaceMetrics.idxC1 > midReplaceMetrics.idxCh2
      && midReplaceMetrics.idxC2 === midReplaceMetrics.idxC1 + 1
      && midReplaceMetrics.idxC3 === midReplaceMetrics.idxC2 + 1
      && midReplaceMetrics.idxCode === midReplaceMetrics.idxC3 + 1
      && midReplaceMetrics.idxCallout === midReplaceMetrics.idxCode + 1
      && midReplaceMetrics.idxCallout < midReplaceMetrics.idxCh3,
    `多段插入必须全部严格停留在第 2 章内部（绝不可漂移到文末），实际位置: ${JSON.stringify(midReplaceMetrics)}`
  );
  assert.equal(midReplaceMetrics.codeBg, 'rgb(30, 30, 30)', `深色代码块底纹应为 #1e1e1e，实际: ${midReplaceMetrics.codeBg}`);
  assert.equal(midReplaceMetrics.codeTextColor, 'rgb(248, 250, 252)', `深色代码块文字应为白色 #f8fafc，实际: ${midReplaceMetrics.codeTextColor}`);
  assert.equal(midReplaceMetrics.codeHasBr, true, '多行代码块应渲染真实 <br> 换行');
  assert.ok(midReplaceMetrics.codePadTop >= 6 && midReplaceMetrics.codePadLeft >= 10, `代码块应具备舒适四边留白，实际 top=${midReplaceMetrics.codePadTop}, left=${midReplaceMetrics.codePadLeft}`);
  assert.ok(midReplaceMetrics.calloutPadLeft >= 9 && midReplaceMetrics.calloutPadTop >= 6, `提示框左边框与文字之间应有 w:space 留白，实际 top=${midReplaceMetrics.calloutPadTop}, left=${midReplaceMetrics.calloutPadLeft}`);
  assert.equal(midReplaceMetrics.sidebarListItems, 3, '侧边栏单换行衔接的 - 列表应正确渲染为 <ul><li>');

  /// 点击接受后，旧的编号列表应被彻底移除，新段落与深色代码块无损保留在第 2 章原位
  const olBeforeAccept = await page.locator('.document > ol').count();
  await page.locator('.document [data-ai-accept-hunk]').first().click();
  await page.waitForFunction(() => document.querySelectorAll('.document [data-ai-accept-hunk]').length === 0);
  const olAfterAccept = await page.locator('.document > ol').count();
  assert.equal(olAfterAccept, olBeforeAccept - 1, '接受原地替换后应彻底移除被替换的旧编号列表');

  /// 8. 关键回归验证：原本黑色的标题在让 AI 修改标题格式与序号（1. / 2.）并点击「接受」后，新增序号绝不可变成默认蓝色 #2f5496！
  await page.locator('#ai-composer-input').fill('请把黑色的标题修改为黑体 18pt，并将标题序号改为 1. / 2. 格式');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => (
    document.querySelectorAll('.document [data-ai-accept-hunk]').length >= 1
    && !document.querySelector('#ai-send-btn.is-stop')
  ), null, { timeout: 20000 });
  await page.locator('#ai-canvas-review-bar [data-ai-cmd="acceptAll"]').click();
  await page.waitForFunction(() => document.querySelectorAll('.document [data-ai-accept-hunk]').length === 0);

  const headingNumColors = await page.evaluate(() => {
    const h1List = [...document.querySelectorAll('.document h1')].filter(el =>
      el.textContent.startsWith('1. WSL') || el.textContent.startsWith('2. 进阶配置')
    );
    return h1List.map(h1 => ({
      text: h1.textContent,
      spanColors: [...h1.querySelectorAll('span')].map(sp => ({
        t: sp.textContent,
        color: getComputedStyle(sp).color,
        fontSize: getComputedStyle(sp).fontSize,
      })),
    }));
  });
  assert.equal(headingNumColors.length, 2, '应找到修改后的两个一级标题');
  for (const hInfo of headingNumColors) {
    assert.ok(hInfo.spanColors.length >= 1, `标题应包含带样式的 span: ${JSON.stringify(hInfo)}`);
    for (const sp of hInfo.spanColors) {
      assert.equal(
        sp.color,
        'rgb(17, 24, 39)',
        `标题序号与标题正文均必须保持深黑色 rgb(17, 24, 39)，严禁出现蓝色: ${JSON.stringify(hInfo)}`
      );
    }
  }

  /// 8.5 关键验证：AI 双模式绘制流程图与分层框架图（Word 原生 <wpg:wgp> 可编辑形状组件 + 3× 高清图片模式）
  await page.locator('#ai-composer-input').fill('请帮我生成原生流程图与图片框架图');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => (
    document.querySelectorAll('.document [data-ai-accept-hunk]').length >= 1
    && !document.querySelector('#ai-send-btn.is-stop')
  ), null, { timeout: 20000 });
  const diagramCheck = await page.evaluate(() => {
    const groups = [...document.querySelectorAll('.document [data-word-object="wordGroup"]')];
    const flowDiag = groups.at(-2);
    const customDiag = groups.at(-1);
    const connectors = flowDiag ? flowDiag.querySelectorAll('svg.word-connector-svg').length : 0;
    const polygons = flowDiag ? flowDiag.querySelectorAll('svg.word-shape-svg-bg').length : 0;
    const imgs = [...document.querySelectorAll('.document [data-word-object="image"] img')];
    const archImg = imgs.at(-2);
    const svgImg = imgs.at(-1);
    return {
      hunkCount: document.querySelectorAll('.document [data-ai-accept-hunk]').length,
      groupCount: groups.length,
      hasCustomGroup: Boolean(customDiag && customDiag.getAttribute('data-object-name') === '自由画布双端闭环框图'),
      connectors,
      polygons,
      hasPngImage: Boolean(archImg && archImg.getAttribute('src')?.startsWith('data:image/png;base64,')),
      hasSvgImage: Boolean(svgImg && svgImg.getAttribute('src')?.startsWith('data:image/png;base64,') && svgImg.naturalWidth === 960),
      imgNaturalWidth: archImg?.naturalWidth || 0,
    };
  });
  assert.equal(diagramCheck.hunkCount, 1, '连续生成的原生流程图、自由画布与图片框架图应合并为 1 个整体变动块');
  assert.ok(diagramCheck.groupCount >= 2, '应生成自动排版 + custom 自由画布两个 Word 原生组合形状');
  assert.equal(diagramCheck.hasCustomGroup, true, '应成功渲染 custom 自由 2D 画布原生组合图形');
  assert.ok(diagramCheck.connectors >= 4, `原生流程图应包含带箭头的连接线 SVG，实际: ${diagramCheck.connectors}`);
  assert.ok(diagramCheck.polygons >= 1, `原生流程图应包含菱形判断框矢量多边形 SVG，实际: ${diagramCheck.polygons}`);
  assert.equal(diagramCheck.hasPngImage, true, '图片模式框架图应生成高清 PNG [data-word-object="image"]');
  assert.equal(diagramCheck.hasSvgImage, true, '自定义 SVG 源码应按 3× Retina (960px) 高清光栅化为 PNG 图片');
  assert.ok(diagramCheck.imgNaturalWidth >= 1500, `3× 高清图片框架图分辨率宽度应 >= 1500px，实际: ${diagramCheck.imgNaturalWidth}`);
  await page.locator('#ai-canvas-review-bar [data-ai-cmd="acceptAll"]').click();
  await page.waitForFunction(() => document.querySelectorAll('.document [data-ai-accept-hunk]').length === 0);

  /// 8.6 关键回归验证：用户要求把已有流程图「改小变得紧凑一些」时，原地立即缩小并收紧间距（绝不残留旧大图堆叠），且支持「对比原样」
  const diagBeforeResize = await page.evaluate(() => {
    const g = [...document.querySelectorAll('.document [data-word-object="wordGroup"]')].find(el => el.getAttribute('data-object-name') === 'WSL 自动化部署流程');
    return {
      count: document.querySelectorAll('.document [data-word-object="wordGroup"]').length,
      w: Number(g?.getAttribute('data-object-width')) || 0,
      h: Number(g?.getAttribute('data-object-height')) || 0,
    };
  });
  await page.locator('#ai-composer-input').fill('请把刚才的原生流程图改小变得紧凑一些');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => (
    document.querySelectorAll('.document [data-ai-accept-hunk]').length >= 1
    && !document.querySelector('#ai-send-btn.is-stop')
  ), null, { timeout: 20000 });
  const diagAfterResize = await page.evaluate(() => {
    const g = [...document.querySelectorAll('.document [data-word-object="wordGroup"]')].find(el => el.getAttribute('data-object-name') === 'WSL 自动化部署流程');
    return {
      count: document.querySelectorAll('.document [data-word-object="wordGroup"]').length,
      w: Number(g?.getAttribute('data-object-width')) || 0,
      h: Number(g?.getAttribute('data-object-height')) || 0,
      hasCompareBtn: Boolean(document.querySelector('.document [data-ai-compare-hunk]')),
    };
  });
  assert.equal(diagAfterResize.count, diagBeforeResize.count, '原地缩小流程图绝不可在文档中多出一份旧图堆叠');
  assert.ok(diagAfterResize.h < diagBeforeResize.h * 0.78, `缩小紧凑化后高度应显著降低 (${diagBeforeResize.h} -> ${diagAfterResize.h})`);
  assert.equal(diagAfterResize.hasCompareBtn, true, '原地缩小流程图应支持画布「⇄ 对比原样」按钮');
  await page.locator('#ai-canvas-review-bar [data-ai-cmd="acceptAll"]').click();
  await page.waitForFunction(() => document.querySelectorAll('.document [data-ai-accept-hunk]').length === 0);

  /// 8.7 关键验证：word_edit_table 原地增列/追加行/改单元格 + 原生可编辑公式 wordEquation + 上下标 + 28pt 固定行距 + 分页符 + 纯对话答复绝不误落盘
  await page.locator('#ai-composer-input').fill('请给表格新增一列并补充公式与分页符');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => (
    document.querySelectorAll('.document [data-ai-accept-hunk]').length >= 1
    && !document.querySelector('#ai-send-btn.is-stop')
  ), null, { timeout: 20000 });
  await page.locator('#ai-canvas-review-bar [data-ai-cmd="acceptAll"]').click();
  await page.waitForFunction(() => document.querySelectorAll('.document [data-ai-accept-hunk]').length === 0);

  const richPrimitivesCheck = await page.evaluate(() => {
    const tbl = document.querySelector('.document table');
    return {
      tblHasNewCol: tbl?.textContent?.includes('推荐指数') || false,
      tblHasNewRow: tbl?.textContent?.includes('Fedora WSL') || false,
      tblHasEditedCell: tbl?.textContent?.includes('Ubuntu LTS') || false,
      hasEquation: document.querySelectorAll('.document .word-equation').length >= 1,
      hasSup: document.querySelectorAll('.document sup').length >= 1,
      hasSub: document.querySelectorAll('.document sub').length >= 1,
      hasExact28: Boolean(document.querySelector('.document p[data-word-line-spacing="28"][data-word-line-rule="exact"]')),
      hasPageBreak: document.querySelectorAll('.document .page-break').length >= 1,
    };
  });
  assert.equal(richPrimitivesCheck.tblHasNewCol, true, 'word_edit_table 应原地为表格新增「推荐指数」列');
  assert.equal(richPrimitivesCheck.tblHasNewRow, true, 'word_edit_table 应原地追加「Fedora WSL」行');
  assert.equal(richPrimitivesCheck.tblHasEditedCell, true, 'word_edit_table 应原地修改单元格为「Ubuntu LTS」');
  assert.equal(richPrimitivesCheck.hasEquation, true, '应生成原生可编辑 Office Math 公式节点 .word-equation');
  assert.equal(richPrimitivesCheck.hasSup, true, '应支持上标 superscript');
  assert.equal(richPrimitivesCheck.hasSub, true, '应支持下标 subscript');
  assert.equal(richPrimitivesCheck.hasExact28, true, '应支持 28pt 固定磅值行距');
  assert.equal(richPrimitivesCheck.hasPageBreak, true, '应支持原生分页符 pageBreak');

  const docLenBeforeChat = await page.evaluate(() => document.querySelector('.document')?.textContent?.length || 0);
  await page.locator('#ai-composer-input').fill('请不要改文档，仅在对话中给出四条审阅建议');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => (
    document.querySelector('#ai-thread')?.textContent?.includes('附录可按需增加排障速查')
    && !document.querySelector('#ai-send-btn.is-stop')
  ), null, { timeout: 20000 });
  const chatOnlyCheck = await page.evaluate(() => ({
    docLenAfter: document.querySelector('.document')?.textContent?.length || 0,
    pendingHunks: document.querySelectorAll('.document [data-ai-accept-hunk]').length,
  }));
  assert.equal(chatOnlyCheck.pendingHunks, 0, 'AI 正常分点对话答复绝不可被误判为文档写入');
  assert.equal(chatOnlyCheck.docLenAfter, docLenBeforeChat, '纯对话答复前后文档内容长度必须完全不变');

  /// 9. 关键回归验证：切换到弃用 temperature 的 Claude API 中转（包括未知未来新模型名 claude-future-x），网关自动透明剔除 temperature 重试并完整跑通原生工具 + thinking signature！
  await page.locator('#ai-sidebar [data-ai-cmd="openSettings"]').first().click();
  await page.locator('#ai-settings-dialog[open]').waitFor();
  await page.locator('#ai-settings-dialog [data-ai-provider="claude"]').click();
  await page.locator('#ai-cfg-url').fill(mockBaseUrl);
  await page.locator('#ai-cfg-key').fill('sk-real-verify-key');
  await page.locator('#ai-settings-dialog [data-ai-modal="fetchModels"]').click();
  await page.locator('#ai-cfg-model-select').waitFor({ timeout: 10000 });
  const claudeOptions = await page.locator('#ai-cfg-model-select option').evaluateAll(opts => opts.map(o => o.value));
  assert.deepEqual(claudeOptions, ['claude-future-x', 'claude-opus-5.5'], `Claude 服务商下应只过滤显示 Claude 相关模型，实际: ${JSON.stringify(claudeOptions)}`);
  await page.locator('#ai-cfg-model-select').selectOption('claude-future-x');
  await page.locator('#ai-settings-dialog [data-ai-modal="save"]').click();
  await page.waitForFunction(() => !document.querySelector('#ai-settings-dialog')?.open);

  await page.locator('#ai-composer-input').fill('请通过 Claude 中转插入一条排版提示');
  await page.locator('#ai-composer-input').press('Enter');
  await page.waitForFunction(() => (
    document.querySelectorAll('.document ol[data-number-style="1-paren"]').length >= 4
    && !document.querySelector('#ai-send-btn.is-stop')
  ), null, { timeout: 20000 });
  const claudeUiCheck = await page.evaluate(() => ({
    hasError: Boolean(document.querySelector('#ai-thread .ai-msg-error')),
    hasWrongFallbackLabel: document.querySelector('#ai-thread')?.textContent?.includes('接口不支持原生工具') || false,
    docHasCallout: document.querySelector('.document')?.textContent?.includes('Claude 中转验证') || false,
    formattedLists: document.querySelectorAll('.document ol[data-number-style="1-paren"]').length,
  }));
  assert.equal(claudeUiCheck.hasError, false, 'Claude 中转不应再报 temperature deprecated 错误');
  assert.equal(claudeUiCheck.hasWrongFallbackLabel, false, '不应误判为「接口不支持原生工具」');
  assert.equal(claudeUiCheck.docHasCallout, true, 'Claude 原生 tool_use 应成功写入 Word 文档');
  assert.ok(claudeUiCheck.formattedLists >= 4, 'word_format_blocks 应直接支持原生列表（orderedList/bulletList）批量排版');

  assert.deepEqual(errors, [], `存在未捕获页面异常: ${errors.join('; ')}`);
  console.log('沉稳深黑标题、书籍目录、素雅表格、多页零重叠与空白表格删除全流程验证通过！');
} finally {
  mockServer.close();
  await application.close().catch(() => {});
}
