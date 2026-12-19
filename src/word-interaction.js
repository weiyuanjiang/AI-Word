/**
 * @file word-interaction.js
 * @brief Microsoft Word 标准鼠标交互（边缘平滑自动滚屏连续选区、左侧页边距选定栏、Ctrl+单击选句、三击选段、格式刷松手即刷、中键滚屏、右键上下文菜单）与全量标准键盘快捷键引擎。
 */
import { Fragment } from '@tiptap/pm/model';
import { NodeSelection, TextSelection } from '@tiptap/pm/state';
import { CellSelection, cellAround } from '@tiptap/pm/tables';
import { clamp } from './model.js';
import { objectTypes } from './object-layout.js';
import { menuItems } from './ui.js';

const EDGE_SCROLL_ZONE_Y = 48;
const EDGE_SCROLL_ZONE_X = 38;

function isSentenceTerminatorAt(text, i) {
  const ch = text[i];
  if ('。！？!?；;\n'.includes(ch)) return true;
  if (ch === '.') {
    const next = text[i + 1];
    return next === undefined || /\s/.test(next);
  }
  return false;
}

/**
 * @brief 将 ProseMirror TextSelection 同步到浏览器原生 DOM Selection，确保自动滚屏期间蓝色选区高亮实时连续跟手。
 */
function syncDomSelectionFromPm(view) {
  try {
    const { selection } = view.state;
    if (!(selection instanceof TextSelection)) return;
    const domSel = window.getSelection();
    if (!domSel) return;
    const anchorDom = view.domAtPos(selection.anchor);
    const headDom = view.domAtPos(selection.head);
    if (anchorDom?.node && headDom?.node) {
      domSel.setBaseAndExtent(anchorDom.node, anchorDom.offset, headDom.node, headDom.offset);
    }
  } catch {
    /// 跨原子节点边界时交由 ProseMirror 自身选区同步。
  }
}

/**
 * @brief 在屏幕坐标 (clientX, clientY) 处解析最近的文档文本位置；若恰好落在分页符间隙（.page-spacer）上，自动向相邻正文行探测，绝不卡死在跨页缝隙。
 */
function resolveNearestDocPos(view, clientX, clientY, preferDown = true) {
  if (!view || view.isDestroyed) return null;
  const domRect = view.dom.getBoundingClientRect();
  if (!domRect.width || !domRect.height) return null;

  const safeX = clamp(clientX, domRect.left + 4, domRect.right - 4);
  const safeY = clamp(clientY, domRect.top + 3, domRect.bottom - 3);

  const direct = view.posAtCoords({ left: safeX, top: safeY });
  if (direct && Number.isInteger(direct.pos)) return direct.pos;

  const offsets = [14, 28, 44, 64, 88, 116, 148];
  const dirs = preferDown ? [1, -1] : [-1, 1];
  for (const dist of offsets) {
    for (const dir of dirs) {
      const probeY = clamp(safeY + dist * dir, domRect.top + 3, domRect.bottom - 3);
      const hit = view.posAtCoords({ left: safeX, top: probeY });
      if (hit && Number.isInteger(hit.pos)) return hit.pos;
    }
  }
  return safeY >= (domRect.top + domRect.bottom) / 2 ? view.state.doc.content.size : 0;
}

/**
 * @brief 计算指定纵坐标 clientY 所在视觉行的精确起止文档位置（用于 Word 左侧页边距单击/拖拽按行选定）。
 */
function resolveVisualLineRange(view, clientY) {
  const domRect = view.dom.getBoundingClientRect();
  if (!domRect.width || !domRect.height) return null;
  const y = clamp(clientY, domRect.top + 4, domRect.bottom - 4);
  const startPos = resolveNearestDocPos(view, domRect.left + 6, y, true);
  const endPos = resolveNearestDocPos(view, domRect.right - 6, y, false);
  if (startPos == null || endPos == null) return null;
  const lo = Math.min(startPos, endPos);
  const hi = Math.max(startPos, endPos);
  if (hi > lo) return { from: lo, to: hi };
  const $p = view.state.doc.resolve(lo);
  return { from: $p.start(), to: $p.end() };
}

/**
 * @brief 解析包含 pos 的完整文本块（段落/标题）内部起止范围。
 */
function resolveParagraphRange(doc, pos) {
  const clamped = clamp(pos, 0, doc.content.size);
  const $p = doc.resolve(clamped);
  for (let d = $p.depth; d >= 1; d--) {
    if ($p.node(d).isTextblock) {
      return { from: $p.start(d), to: $p.end(d) };
    }
  }
  return { from: 0, to: doc.content.size };
}

/**
 * @brief 解析包含 pos 的当前词范围（用于 F8 扩展选定与格式刷单击刷词）。
 */
export function resolveWordRangeAt(doc, pos, locale = 'zh-CN') {
  const clamped = clamp(pos, 0, doc.content.size);
  const $p = doc.resolve(clamped);
  let depth = $p.depth;
  while (depth >= 1 && !$p.node(depth).isTextblock) depth--;
  if (depth < 1) return { from: clamped, to: clamped };
  const parent = $p.node(depth);
  const blockStart = $p.start(depth);
  const offset = clamped - blockStart;
  const text = parent.textBetween(0, parent.content.size, '\n', '\ufffc');
  if (!text) return { from: blockStart, to: blockStart };
  try {
    const seg = new Intl.Segmenter(locale, { granularity: 'word' }).segment(text);
    const hit = seg.containing(Math.min(offset, Math.max(0, text.length - 1)));
    if (hit) {
      return {
        from: blockStart + hit.index,
        to: blockStart + hit.index + hit.segment.length,
      };
    }
  } catch {
    /// 退回基础空白分词。
  }
  return { from: blockStart, to: blockStart + parent.content.size };
}

/**
 * @brief 解析包含 pos 的完整句子范围（用于 Word 标准 Ctrl+单击选句 与 F8 扩展选句）。
 */
export function resolveSentenceRangeAt(doc, pos) {
  const clamped = clamp(pos, 0, doc.content.size);
  const $p = doc.resolve(clamped);
  let depth = $p.depth;
  while (depth >= 1 && !$p.node(depth).isTextblock) depth--;
  if (depth < 1) return { from: clamped, to: clamped };

  const parent = $p.node(depth);
  const blockStart = $p.start(depth);
  const text = parent.textBetween(0, parent.content.size, '\n', '\ufffc');
  if (!text) return { from: blockStart, to: blockStart };

  const offset = clamp(clamped - blockStart, 0, text.length);
  let start = 0;
  for (let i = offset - 1; i >= 0; i--) {
    if (isSentenceTerminatorAt(text, i)) {
      start = i + 1;
      break;
    }
  }
  while (start < offset && /\s/.test(text[start])) start++;

  let end = text.length;
  for (let i = offset; i < text.length; i++) {
    if (isSentenceTerminatorAt(text, i)) {
      end = i + 1;
      break;
    }
  }
  return {
    from: blockStart + start,
    to: blockStart + Math.max(start, end),
  };
}

/**
 * @brief 根据鼠标距滚动容器边缘的距离计算平滑二次加速滚动速度（1:1 还原 Microsoft Word 拖拽边缘慢速微调 → 拉到底部快速翻页手感）。
 */
function computeEdgeVelocity(coord, minEdge, maxEdge, zoneSize) {
  const topOvershoot = (minEdge + zoneSize) - coord;
  if (topOvershoot > 0) {
    const norm = Math.min(topOvershoot / 105, 1.85);
    return -Math.max(2, Math.round(2 + 22 * norm * norm));
  }
  const bottomOvershoot = coord - (maxEdge - zoneSize);
  if (bottomOvershoot > 0) {
    const norm = Math.min(bottomOvershoot / 105, 1.85);
    return Math.max(2, Math.round(2 + 22 * norm * norm));
  }
  return 0;
}

/**
 * @brief 绑定文档画布的全套 Microsoft Word 标准鼠标交互：
 *  1. 鼠标拖拽至视口上/下/左/右边缘或屏幕底部时的 60/120fps 平滑自动滚屏与实时连续扩展选区；
 *  2. 页面左侧页边距「选定栏」（↗ 光标：单击选行、拖拽按行连续滚屏选定、双击选段、三击/Ctrl+单击全选）；
 *  3. 正文内 Ctrl+单击选整句、三击选整段、点击页底空白定位文末；
 *  4. 格式刷选中松开鼠标立即刷入格式（单击刷一次、双击锁定连续刷、Esc 退出）；
 *  5. 鼠标中键全向平滑滚屏、Shift+滚轮横向滚动、Ctrl+滚轮 10% 步进缩放；
 *  6. 文档标准右键上下文菜单 + 浮动格式工具栏联动。
 */
export function bindWordCanvasInteractions(app) {
  const { canvases, getEditor, getActiveCanvas, setActiveEditorForCanvas, isOpen, isEditable } = app;

  const drag = {
    active: false,
    mode: 'text', // 'text' | 'margin-line'
    region: null,
    editor: null,
    anchorPos: 0,
    marginAnchorRange: null,
    startX: 0,
    startY: 0,
    lastX: 0,
    lastY: 0,
    moved: false,
    autoScrolled: false,
    rafId: 0,
  };

  const pan = {
    active: false,
    region: null,
    originX: 0,
    originY: 0,
    curX: 0,
    curY: 0,
    rafId: 0,
    marker: null,
  };

  function stopMiddlePan() {
    if (!pan.active) return;
    pan.active = false;
    if (pan.rafId) {
      cancelAnimationFrame(pan.rafId);
      pan.rafId = 0;
    }
    pan.marker?.remove();
    pan.marker = null;
    pan.region = null;
    document.body.classList.remove('word-pan-scrolling');
  }

  function tickMiddlePan() {
    if (!pan.active || !pan.region) {
      pan.rafId = 0;
      return;
    }
    const dx = pan.curX - pan.originX;
    const dy = pan.curY - pan.originY;
    if (Math.abs(dy) > 10) {
      pan.region.scrollTop += Math.sign(dy) * Math.min(48, Math.pow((Math.abs(dy) - 10) / 14, 1.45) * 3);
    }
    if (Math.abs(dx) > 10 && pan.region.scrollWidth > pan.region.clientWidth) {
      pan.region.scrollLeft += Math.sign(dx) * Math.min(40, Math.pow((Math.abs(dx) - 10) / 14, 1.4) * 3);
    }
    pan.rafId = requestAnimationFrame(tickMiddlePan);
  }

  function startMiddlePan(region, clientX, clientY) {
    stopMiddlePan();
    pan.active = true;
    pan.region = region;
    pan.originX = clientX;
    pan.originY = clientY;
    pan.curX = clientX;
    pan.curY = clientY;
    const marker = document.createElement('div');
    marker.className = 'word-pan-anchor';
    marker.setAttribute('aria-hidden', 'true');
    marker.style.left = `${clientX}px`;
    marker.style.top = `${clientY}px`;
    marker.innerHTML = '<span>❖</span>';
    document.body.append(marker);
    pan.marker = marker;
    document.body.classList.add('word-pan-scrolling');
    pan.rafId = requestAnimationFrame(tickMiddlePan);
  }

  function applyDragSelectionAt(clientX, clientY) {
    const view = drag.editor?.view;
    const region = drag.region;
    if (!view || view.isDestroyed || !region) return;

    const regionRect = region.getBoundingClientRect();
    const docRect = view.dom.getBoundingClientRect();
    if (!regionRect.height || !docRect.height) return;

    const visY = clamp(clientY, regionRect.top + 5, Math.max(regionRect.top + 5, regionRect.bottom - 5));
    const visX = clamp(clientX, regionRect.left + 5, Math.max(regionRect.left + 5, regionRect.right - 5));
    const clampedY = clamp(visY, docRect.top + 2, Math.max(docRect.top + 2, docRect.bottom - 2));
    const clampedX = clamp(visX, docRect.left + 3, Math.max(docRect.left + 3, docRect.right - 3));

    const doc = view.state.doc;
    if (drag.mode === 'margin-line' && drag.marginAnchorRange) {
      const line = resolveVisualLineRange(view, clampedY);
      if (!line) return;
      const from = clamp(Math.min(drag.marginAnchorRange.from, line.from), 0, doc.content.size);
      const to = clamp(Math.max(drag.marginAnchorRange.to, line.to), 0, doc.content.size);
      const anchor = clampedY >= drag.startY ? from : to;
      const head = clampedY >= drag.startY ? to : from;
      if (view.state.selection.anchor !== anchor || view.state.selection.head !== head) {
        const sel = TextSelection.between(doc.resolve(anchor), doc.resolve(head));
        view.dispatch(view.state.tr.setSelection(sel).setMeta('addToHistory', false));
        syncDomSelectionFromPm(view);
      }
      return;
    }

    const preferDown = clientY >= drag.startY;
    const headPos = resolveNearestDocPos(view, clampedX, clampedY, preferDown);
    if (headPos == null) return;
    const safeAnchor = clamp(drag.anchorPos, 0, doc.content.size);
    const safeHead = clamp(headPos, 0, doc.content.size);
    const $anchor = doc.resolve(safeAnchor);
    const $head = doc.resolve(safeHead);

    // 同一表格内跨单元格拖拽自动滚屏时保持标准 Word 矩形单元格选区（CellSelection）
    const anchorCell = cellAround($anchor);
    const headCell = cellAround($head);
    if (anchorCell && headCell && anchorCell.pos !== headCell.pos && anchorCell.before(-1) === headCell.before(-1)) {
      try {
        const cellSel = CellSelection.create(doc, anchorCell.pos, headCell.pos);
        if (!view.state.selection.eq(cellSel)) {
          view.dispatch(view.state.tr.setSelection(cellSel).setMeta('addToHistory', false));
        }
        return;
      } catch {
        /// 回退到连续文本选区。
      }
    }

    if (!(view.state.selection instanceof TextSelection) || view.state.selection.anchor !== safeAnchor || view.state.selection.head !== safeHead) {
      const sel = TextSelection.between($anchor, $head);
      view.dispatch(view.state.tr.setSelection(sel).setMeta('addToHistory', false));
      syncDomSelectionFromPm(view);
    }
  }

  function tickEdgeAutoScroll() {
    if (!drag.active || !drag.region || !drag.editor?.view) {
      drag.rafId = 0;
      return;
    }
    const region = drag.region;
    const rect = region.getBoundingClientRect();
    const vy = computeEdgeVelocity(drag.lastY, rect.top, rect.bottom, EDGE_SCROLL_ZONE_Y);
    const canScrollX = region.scrollWidth > region.clientWidth + 2;
    const vx = canScrollX ? computeEdgeVelocity(drag.lastX, rect.left, rect.right, EDGE_SCROLL_ZONE_X) : 0;

    if (vy === 0 && vx === 0) {
      drag.rafId = 0;
      return;
    }

    const prevTop = region.scrollTop;
    const prevLeft = region.scrollLeft;
    if (vy !== 0) region.scrollTop += vy;
    if (vx !== 0) region.scrollLeft += vx;

    drag.autoScrolled = true;
    applyDragSelectionAt(drag.lastX, drag.lastY);

    const hitVerticalEnd = vy !== 0 && Math.abs(region.scrollTop - prevTop) < 0.5 && (
      (vy < 0 && region.scrollTop <= 0)
      || (vy > 0 && region.scrollTop + region.clientHeight >= region.scrollHeight - 1)
    );
    const hitHorizontalEnd = vx === 0 || (Math.abs(region.scrollLeft - prevLeft) < 0.5);

    if (hitVerticalEnd && hitHorizontalEnd) {
      drag.rafId = 0;
      return;
    }
    drag.rafId = requestAnimationFrame(tickEdgeAutoScroll);
  }

  function ensureAutoScrollLoop() {
    if (!drag.active || !drag.region) return;
    const rect = drag.region.getBoundingClientRect();
    const vy = computeEdgeVelocity(drag.lastY, rect.top, rect.bottom, EDGE_SCROLL_ZONE_Y);
    const canScrollX = drag.region.scrollWidth > drag.region.clientWidth + 2;
    const vx = canScrollX ? computeEdgeVelocity(drag.lastX, rect.left, rect.right, EDGE_SCROLL_ZONE_X) : 0;
    if ((vy !== 0 || vx !== 0) && !drag.rafId) {
      drag.rafId = requestAnimationFrame(tickEdgeAutoScroll);
    }
  }

  function stopDragSelection(event = null) {
    if (!drag.active) return;
    const wasMoved = drag.moved;
    const wasAutoScrolled = drag.autoScrolled;
    const wasMarginLine = drag.mode === 'margin-line';
    const ed = drag.editor;
    const region = drag.region;
    if (drag.rafId) {
      cancelAnimationFrame(drag.rafId);
      drag.rafId = 0;
    }
    drag.active = false;
    drag.region = null;
    drag.editor = null;
    drag.marginAnchorRange = null;

    if (ed && !ed.view.isDestroyed) {
      if (app.isFormatPainterActive?.() && isEditable()) {
        requestAnimationFrame(() => app.applyFormatPainterOnMouseUp?.());
        return;
      }
      if ((wasAutoScrolled || wasMarginLine) && wasMoved && event && region) {
        const rect = region.getBoundingClientRect();
        const synthetic = {
          button: 0,
          clientX: clamp(event.clientX, rect.left + 24, rect.right - 24),
          clientY: clamp(event.clientY, rect.top + 36, rect.bottom - 24),
          target: ed.view.dom,
        };
        requestAnimationFrame(() => app.showMiniToolbar?.(synthetic));
      }
    }
  }

  function isLeftMarginZone(pageEl, docEl, clientX, clientY) {
    if (!pageEl || !docEl) return false;
    const pageRect = pageEl.getBoundingClientRect();
    const docRect = docEl.getBoundingClientRect();
    return (
      clientX >= pageRect.left
      && clientX < docRect.left - 4
      && clientY >= docRect.top - 6
      && clientY <= docRect.bottom + 6
    );
  }

  for (const region of canvases) {
    region.addEventListener('mousemove', event => {
      if (drag.active || pan.active || !isOpen()) return;
      const pageEl = region.querySelector('.page');
      const docEl = region.querySelector('.document');
      const inLeftMargin = isLeftMarginZone(pageEl, docEl, event.clientX, event.clientY);
      pageEl?.classList.toggle('word-margin-select-hover', inLeftMargin);
    }, { passive: true });

    region.addEventListener('mouseleave', () => {
      region.querySelector('.page')?.classList.remove('word-margin-select-hover');
    }, { passive: true });

    // 拖拽已选文本移动位置（HTML5 drag & drop）时：释放选区拖拽接管，并在靠近上下边缘时自动滚屏
    region.addEventListener('dragstart', () => {
      if (drag.active) stopDragSelection();
    }, { passive: true });

    region.addEventListener('dragover', event => {
      const rect = region.getBoundingClientRect();
      const vy = computeEdgeVelocity(event.clientY, rect.top, rect.bottom, 40);
      if (vy !== 0) region.scrollTop += Math.round(vy * 0.65);
    }, { passive: true });

    region.addEventListener('mousedown', event => {
      if (!isOpen()) return;

      if (pan.active) {
        event.preventDefault();
        stopMiddlePan();
        return;
      }

      // 鼠标中键：开启 Word 标准全向平滑自动滚屏
      if (event.button === 1 && !event.target.closest('button, input, textarea, select, a[href]')) {
        event.preventDefault();
        startMiddlePan(region, event.clientX, event.clientY);
        return;
      }

      if (event.button !== 0) return;

      const regionRect = region.getBoundingClientRect();
      // 点击滚动条轨道/滑块本身时不介入，交由原生滚动条拖拽
      if (event.clientX >= regionRect.right - 14 || event.clientY >= regionRect.bottom - 14) return;
      if (event.target.closest('button, input, textarea, select, #story-edit, [data-word-resize], .column-resize-handle, .ai-block-bar')) {
        return;
      }
      if (app.getState().selectingObjects) return;
      const inkTool = app.getState().inkTool;
      if (inkTool && inkTool !== 'select' && isEditable()) return;

      setActiveEditorForCanvas?.(region);
      const ed = getEditor();
      const view = ed?.view;
      if (!view || view.isDestroyed) return;

      const pageEl = region.querySelector('.page');
      const docEl = view.dom;
      const doc = view.state.doc;

      // 1. Word 左侧页边距选定栏：单击选行、拖拽连续按行滚屏选定、双击选段、三击或 Ctrl+单击全选
      if (isLeftMarginZone(pageEl, docEl, event.clientX, event.clientY)) {
        event.preventDefault();
        view.focus({ preventScroll: true });
        if (event.ctrlKey || event.metaKey || event.detail >= 3) {
          ed.commands.selectAll();
          syncDomSelectionFromPm(view);
          return;
        }
        if (event.detail === 2) {
          const hitPos = resolveNearestDocPos(view, docEl.getBoundingClientRect().left + 6, event.clientY, true);
          if (hitPos != null) {
            const para = resolveParagraphRange(doc, hitPos);
            view.dispatch(view.state.tr.setSelection(TextSelection.between(doc.resolve(para.from), doc.resolve(para.to))));
            syncDomSelectionFromPm(view);
          }
          return;
        }
        const line = resolveVisualLineRange(view, event.clientY);
        if (!line) return;
        const anchorRange = event.shiftKey
          ? { from: view.state.selection.from, to: view.state.selection.to }
          : line;
        const from = Math.min(anchorRange.from, line.from);
        const to = Math.max(anchorRange.to, line.to);
        view.dispatch(view.state.tr.setSelection(TextSelection.between(doc.resolve(from), doc.resolve(to))));
        syncDomSelectionFromPm(view);

        drag.active = true;
        drag.mode = 'margin-line';
        drag.region = region;
        drag.editor = ed;
        drag.anchorPos = from;
        drag.marginAnchorRange = anchorRange;
        drag.startX = event.clientX;
        drag.startY = event.clientY;
        drag.lastX = event.clientX;
        drag.lastY = event.clientY;
        drag.moved = false;
        drag.autoScrolled = true;
        return;
      }

      const insideDoc = docEl.contains(event.target);
      const onGraphicObject = Boolean(event.target.closest('[data-word-object], .word-object-frame'));
      if (onGraphicObject) return;

      // 2. 正文内 Ctrl + 单击（非超链接）：Word 标准选中整句
      if (insideDoc && (event.ctrlKey || event.metaKey) && !event.shiftKey && !event.altKey && event.detail === 1 && !event.target.closest('a[href]')) {
        const hit = view.posAtCoords({ left: event.clientX, top: event.clientY });
        if (hit && Number.isInteger(hit.pos)) {
          const sent = resolveSentenceRangeAt(doc, hit.pos);
          if (sent.to > sent.from) {
            event.preventDefault();
            view.focus({ preventScroll: true });
            view.dispatch(view.state.tr.setSelection(TextSelection.between(doc.resolve(sent.from), doc.resolve(sent.to))));
            syncDomSelectionFromPm(view);
            return;
          }
        }
      }

      // 3. 正文内三击（detail === 3）：Word 标准精准选中整段（不溢出到下一段行首）
      if (insideDoc && !event.ctrlKey && !event.metaKey && !event.shiftKey && event.detail === 3) {
        const hit = view.posAtCoords({ left: event.clientX, top: event.clientY });
        if (hit && Number.isInteger(hit.pos)) {
          const para = resolveParagraphRange(doc, hit.pos);
          event.preventDefault();
          view.focus({ preventScroll: true });
          view.dispatch(view.state.tr.setSelection(TextSelection.between(doc.resolve(para.from), doc.resolve(para.to))));
          syncDomSelectionFromPm(view);
          return;
        }
      }

      // 4. F8 扩展选定模式下单击：直接将选区从当前锚点扩展到点击位置
      if (insideDoc && app.isExtendSelectionActive?.() && !event.shiftKey) {
        const hit = view.posAtCoords({ left: event.clientX, top: event.clientY });
        if (hit && Number.isInteger(hit.pos)) {
          event.preventDefault();
          const anchor = clamp(view.state.selection.anchor, 0, doc.content.size);
          view.dispatch(view.state.tr.setSelection(TextSelection.between(doc.resolve(anchor), doc.resolve(hit.pos))));
          syncDomSelectionFromPm(view);
          return;
        }
      }

      // 5. 点击在页面右侧或底部页边距空白处：自动将光标就近落入正文并支持直接拖拽选区
      let initialAnchor = null;
      if (!insideDoc && pageEl?.contains(event.target)) {
        const nearPos = resolveNearestDocPos(view, event.clientX, event.clientY, false);
        if (nearPos != null) {
          view.focus({ preventScroll: true });
          const anchor = event.shiftKey ? clamp(view.state.selection.anchor, 0, doc.content.size) : nearPos;
          view.dispatch(view.state.tr.setSelection(TextSelection.between(doc.resolve(anchor), doc.resolve(nearPos))));
          syncDomSelectionFromPm(view);
          initialAnchor = anchor;
        }
      } else if (insideDoc) {
        if (event.shiftKey) {
          initialAnchor = clamp(view.state.selection.anchor, 0, doc.content.size);
        } else {
          const hit = view.posAtCoords({ left: event.clientX, top: event.clientY });
          initialAnchor = hit && Number.isInteger(hit.pos) ? hit.pos : clamp(view.state.selection.anchor, 0, doc.content.size);
        }
      }

      if (initialAnchor == null) return;

      drag.active = true;
      drag.mode = 'text';
      drag.region = region;
      drag.editor = ed;
      drag.anchorPos = initialAnchor;
      drag.marginAnchorRange = null;
      drag.startX = event.clientX;
      drag.startY = event.clientY;
      drag.lastX = event.clientX;
      drag.lastY = event.clientY;
      drag.moved = false;
      drag.autoScrolled = !insideDoc;

      if (insideDoc && !event.shiftKey) {
        queueMicrotask(() => {
          if (drag.active && !drag.moved && drag.editor === ed && !view.isDestroyed) {
            drag.anchorPos = clamp(view.state.selection.anchor, 0, view.state.doc.content.size);
          }
        });
      }
    });

    // Shift + 鼠标滚轮横向平移画布；Ctrl + 鼠标滚轮在 main.js 中缩放页面
    region.addEventListener('wheel', event => {
      if (pan.active) stopMiddlePan();
      if (!event.ctrlKey && event.shiftKey && Math.abs(event.deltaY) > Math.abs(event.deltaX) && region.scrollWidth > region.clientWidth) {
        event.preventDefault();
        region.scrollLeft += event.deltaY * (event.deltaMode === 1 ? 18 : 1);
      }
    }, { passive: false });

    // 标准 Microsoft Word 画布右键上下文菜单 + 浮动迷你工具栏
    region.addEventListener('contextmenu', event => {
      if (!isOpen() || event.target.closest('#story-edit, [data-word-object="wordOle"], .ai-block-bar')) return;
      const pageEl = region.querySelector('.page');
      if (!pageEl?.contains(event.target) && event.target !== region) return;

      setActiveEditorForCanvas?.(region);
      const ed = getEditor();
      const view = ed?.view;
      if (!view || view.isDestroyed) return;

      event.preventDefault();
      stopMiddlePan();

      const { doc } = view.state;
      let { selection } = view.state;
      const objWrapper = event.target.closest('[data-word-object]');
      if (objWrapper?.dataset.objectId) {
        let objPos = null;
        doc.descendants((n, p) => {
          if (objPos != null) return false;
          if (n.attrs?.objectId === objWrapper.dataset.objectId) {
            objPos = p;
            return false;
          }
        });
        if (objPos != null) {
          view.dispatch(view.state.tr.setSelection(NodeSelection.create(doc, objPos)));
          selection = view.state.selection;
        }
      } else {
        const hit = view.posAtCoords({ left: event.clientX, top: event.clientY });
        if (hit && Number.isInteger(hit.pos)) {
          const insideExistingSelection = !selection.empty && hit.pos >= selection.from && hit.pos <= selection.to;
          if (!insideExistingSelection) {
            view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, hit.pos)));
            selection = view.state.selection;
          }
        }
      }
      view.focus({ preventScroll: true });

      const editable = isEditable();
      const hasTextSel = !selection.empty && selection instanceof TextSelection;
      const linkEl = event.target.closest('a[href]');
      const linkHref = linkEl?.getAttribute('href') || ed.getAttributes('link')?.href || '';
      const inTable = ed.isActive('table');
      const isObjSel = selection instanceof NodeSelection && objectTypes.has(selection.node.type.name);

      const items = [
        { label: '剪切(T)', action: 'clipboard', arg: 'cut', glyph: 'Scissors', disabled: !editable || selection.empty },
        { label: '复制(C)', action: 'clipboard', arg: 'copy', glyph: 'Copy', disabled: selection.empty },
        { label: '粘贴（保留源格式）', action: 'clipboard', arg: 'pasteSource', glyph: 'Clipboard', disabled: !editable },
        { label: '只保留文本粘贴', action: 'pasteText', glyph: 'ClipboardType', disabled: !editable },
      ];

      if (linkHref) {
        items.push(
          { label: '打开超链接', action: 'openContextLink', arg: linkHref, glyph: 'ExternalLink' },
          { label: '编辑超链接(E)…', action: 'link', glyph: 'Link', disabled: !editable },
          { label: '取消超链接(R)', action: 'unsetLink', glyph: 'Unlink', disabled: !editable },
        );
      }

      if (isObjSel) {
        items.push(
          { label: '文字环绕：嵌入型', action: 'objectWrap', arg: 'inline', glyph: 'AlignJustify', disabled: !editable },
          { label: '文字环绕：四周型', action: 'objectWrap', arg: 'square', glyph: 'Square', disabled: !editable },
          { label: '文字环绕：浮于文字上方', action: 'objectWrap', arg: 'inFront', glyph: 'Layers', disabled: !editable },
          { label: '编辑替换文字…', action: 'objectAlt', glyph: 'FileText', disabled: !editable },
        );
      } else {
        items.push(
          { label: '字体(F)…', action: 'fontDialog', glyph: 'Type', disabled: !editable },
          { label: '段落(P)…', action: 'paragraphDialog', glyph: 'AlignLeft', disabled: !editable },
          { label: '项目符号', action: 'bulletList', glyph: 'List', disabled: !editable },
          { label: '编号', action: 'orderedList', glyph: 'ListOrdered', disabled: !editable },
        );
      }

      if (inTable && editable) {
        items.push(
          { label: '在上方插入行', action: 'tableOp', arg: 'addRowBefore', glyph: 'Rows2' },
          { label: '在下方插入行', action: 'tableOp', arg: 'addRowAfter', glyph: 'Rows2' },
          { label: '在左侧插入列', action: 'tableOp', arg: 'addColumnBefore', glyph: 'Columns2' },
          { label: '在右侧插入列', action: 'tableOp', arg: 'addColumnAfter', glyph: 'Columns2' },
          { label: '删除当前行', action: 'tableOp', arg: 'deleteRow', glyph: 'Trash2' },
          { label: '删除当前列', action: 'tableOp', arg: 'deleteColumn', glyph: 'Trash2' },
          { label: '合并单元格', action: 'tableOp', arg: 'mergeCells', glyph: 'TableCellsMerge' },
          { label: '拆分单元格…', action: 'tableOp', arg: 'splitCell', glyph: 'TableCellsSplit' },
          { label: '表格属性…', action: 'tableProperties', glyph: 'Table', disabled: !editable },
        );
      }

      items.push(
        { label: '新建批注(M)', action: 'newComment', glyph: 'MessageSquarePlus', disabled: !editable },
        ...(hasTextSel ? [{ label: '同义词库(S)', action: 'thesaurus', glyph: 'BookOpen' }] : []),
        { label: 'AI 行内改写 (Alt+K)', action: 'aiInlineEdit', glyph: 'Sparkles', disabled: !editable },
      );

      if (editable && hasTextSel) {
        app.showMiniToolbar?.({
          button: 0,
          clientX: event.clientX,
          clientY: Math.max(52, event.clientY - 12),
          target: view.dom,
          forceForContext: true,
        });
      }

      app.showContextPopup?.(region, menuItems(items), event.clientX, event.clientY);
    });
  }

  window.addEventListener('mousemove', event => {
    if (pan.active) {
      pan.curX = event.clientX;
      pan.curY = event.clientY;
      return;
    }
    if (!drag.active) return;
    if ((event.buttons & 1) === 0) {
      stopDragSelection(event);
      return;
    }

    drag.lastX = event.clientX;
    drag.lastY = event.clientY;
    if (!drag.moved && (Math.abs(event.clientX - drag.startX) > 3 || Math.abs(event.clientY - drag.startY) > 3)) {
      drag.moved = true;
    }
    if (!drag.moved) return;

    const regionRect = drag.region?.getBoundingClientRect();
    const docEl = drag.editor?.view?.dom;
    const inEdgeZone = regionRect ? (
      event.clientY < regionRect.top + EDGE_SCROLL_ZONE_Y
      || event.clientY > regionRect.bottom - EDGE_SCROLL_ZONE_Y
      || (drag.region.scrollWidth > drag.region.clientWidth + 2 && (
        event.clientX < regionRect.left + EDGE_SCROLL_ZONE_X
        || event.clientX > regionRect.right - EDGE_SCROLL_ZONE_X
      ))
    ) : false;

    const outsideDoc = docEl && !docEl.contains(event.target);
    if (inEdgeZone) {
      drag.autoScrolled = true;
      applyDragSelectionAt(event.clientX, event.clientY);
      ensureAutoScrollLoop();
    } else if (drag.mode === 'margin-line' || drag.autoScrolled || outsideDoc) {
      // 当曾触发过边缘自动滚屏或移出过 .document 边界后移回页面中部时，持续由引擎精准驱动选区伸缩，杜绝锚点跳变或断选
      if (drag.rafId) {
        cancelAnimationFrame(drag.rafId);
        drag.rafId = 0;
      }
      applyDragSelectionAt(event.clientX, event.clientY);
    }
  }, { passive: true });

  window.addEventListener('mouseup', event => {
    if (pan.active && event.button === 1) {
      const dist = Math.hypot(event.clientX - pan.originX, event.clientY - pan.originY);
      if (dist > 14) stopMiddlePan();
      return;
    }
    if (drag.active) stopDragSelection(event);
  }, true);

  window.addEventListener('blur', () => {
    stopDragSelection();
    stopMiddlePan();
  });

  return {
    stopAll() {
      stopDragSelection();
      stopMiddlePan();
    },
    isPanActive: () => pan.active,
  };
}

/**
 * @brief 将当前所在顶层段落（或列表项）整体向上（dir = -1）或向下（dir = +1）移动（还原 Word 标准 Alt+Shift+Up / Alt+Shift+Down）。
 */
function moveSelectedBlocksVertically(editor, dir) {
  const { state, view } = editor;
  const { doc, selection } = state;
  const $from = doc.resolve(selection.from);
  const $to = doc.resolve(selection.to);

  // 若在列表中且同一父列表内含多个 listItem，优先在同级列表内上下交换条目
  for (let d = $from.depth; d >= 1; d--) {
    if ($from.node(d).type.name === 'listItem' && $to.depth >= d && $from.before(d - 1) === $to.before(d - 1)) {
      const listNode = $from.node(d - 1);
      const listStart = $from.start(d - 1);
      const firstIdx = $from.index(d - 1);
      const lastIdx = $to.index(d - 1);
      const swapIdx = dir < 0 ? firstIdx - 1 : lastIdx + 1;
      if (swapIdx >= 0 && swapIdx < listNode.childCount) {
        const items = [];
        listNode.forEach(c => items.push(c));
        const moving = items.splice(firstIdx, lastIdx - firstIdx + 1);
        const insertAt = dir < 0 ? firstIdx - 1 : firstIdx + 1;
        items.splice(insertAt, 0, ...moving);
        const tr = state.tr.replaceWith(listStart, listStart + listNode.content.size, Fragment.fromArray(items));
        let acc = listStart;
        for (let i = 0; i < insertAt; i++) acc += items[i].nodeSize;
        tr.setSelection(TextSelection.near(tr.doc.resolve(acc + 1)));
        view.dispatch(tr.scrollIntoView());
        return true;
      }
      break;
    }
  }

  if ($from.depth < 1) return false;
  const firstIdx = $from.index(0);
  const lastIdx = $to.depth >= 1 ? $to.index(0) : firstIdx;
  const targetIdx = dir < 0 ? firstIdx - 1 : lastIdx + 1;
  if (targetIdx < 0 || targetIdx >= doc.childCount) return false;

  const children = [];
  doc.forEach(c => children.push(c));
  const moving = children.splice(firstIdx, lastIdx - firstIdx + 1);
  const insertAt = dir < 0 ? firstIdx - 1 : firstIdx + 1;
  children.splice(insertAt, 0, ...moving);

  const tr = state.tr.replaceWith(0, doc.content.size, Fragment.fromArray(children));
  let newPos = 0;
  for (let i = 0; i < insertAt; i++) newPos += children[i].nodeSize;
  const relOffset = clamp(selection.from - $from.before(1), 1, Math.max(1, moving[0].nodeSize - 1));
  tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(tr.doc.content.size, newPos + relOffset))));
  view.dispatch(tr.scrollIntoView());
  return true;
}

/**
 * @brief 按视口高度精确执行 PageUp / PageDown（支持 Shift 扩展选区），解决嵌套 CSS zoom 下原生翻页步幅失准问题。
 */
function navigateByViewportPage(editor, region, direction, extendSelection) {
  const view = editor?.view;
  if (!view || !region) return false;
  const { doc, selection } = view.state;
  const rect = region.getBoundingClientRect();
  const stepPx = Math.max(120, Math.round(region.clientHeight * 0.86));

  let curCoords;
  try {
    curCoords = view.coordsAtPos(selection.head);
  } catch {
    curCoords = { left: rect.left + rect.width / 2, top: rect.top + rect.height / 2 };
  }

  region.scrollTop += direction * stepPx;
  const probeY = clamp(curCoords.top, rect.top + 18, rect.bottom - 18);
  const nextHead = resolveNearestDocPos(view, curCoords.left, probeY, direction > 0);
  if (nextHead == null) return true;

  const nextSel = extendSelection
    ? TextSelection.between(doc.resolve(selection.anchor), doc.resolve(nextHead))
    : TextSelection.near(doc.resolve(nextHead), direction);
  view.dispatch(view.state.tr.setSelection(nextSel));
  return true;
}

/**
 * @brief 创建标准 Microsoft Word 键盘快捷键与扩展选定状态机控制器。
 */
export function createWordKeyboardController(app) {
  let extendLevel = 0; // 0: 关闭, 1: 激活扩展锚点, 2: 词, 3: 句, 4: 段, 5: 全文
  const recentEditPositions = [];
  let recentEditIndex = -1;

  function recordEditPosition(pos) {
    if (!Number.isInteger(pos) || pos < 0) return;
    if (recentEditPositions.length && Math.abs(recentEditPositions[0] - pos) < 24) {
      recentEditPositions[0] = pos;
      return;
    }
    recentEditPositions.unshift(pos);
    if (recentEditPositions.length > 4) recentEditPositions.length = 4;
    recentEditIndex = -1;
  }

  function applyExtendLevel(editor, level) {
    const { doc, selection } = editor.state;
    const anchor = clamp(selection.anchor, 0, doc.content.size);
    let range = { from: anchor, to: selection.head };
    if (level === 2) {
      range = resolveWordRangeAt(doc, anchor, app.getState().prefs?.language || 'zh-CN');
    } else if (level === 3) {
      range = resolveSentenceRangeAt(doc, anchor);
    } else if (level === 4) {
      range = resolveParagraphRange(doc, anchor);
    } else if (level >= 5) {
      range = { from: 0, to: doc.content.size };
    }
    if (level >= 2) {
      const tr = editor.state.tr.setSelection(TextSelection.between(doc.resolve(range.from), doc.resolve(range.to)));
      editor.view.dispatch(tr.scrollIntoView());
    }
  }

  function clearExtendMode() {
    extendLevel = 0;
  }

  /**
   * @brief 在 capture 阶段处理 Microsoft Word 标准快捷键；返回 true 表示已完整执行该 Word 快捷键。
   */
  function handleKeydown(event) {
    const state = app.getState();
    const editor = app.getEditor();
    const region = app.getActiveCanvas();
    const mod = event.ctrlKey || event.metaKey;
    const alt = event.altKey;
    const shift = event.shiftKey;
    const key = event.key.toLowerCase();
    const code = event.code || '';
    const inText = Boolean(event.target?.closest?.('.tiptap'));
    const inInputControl = Boolean(event.target?.closest?.('input, textarea, select'));
    const editable = app.isEditable();

    if (event.key === 'Escape') {
      if (extendLevel > 0) {
        extendLevel = 0;
        return true;
      }
      if (app.isFormatPainterActive?.()) {
        app.cancelFormatPainter?.();
        return true;
      }
      return false;
    }

    if (!state.open || state.backstage || inInputControl) return false;

    // 1. F8 / Shift+F8：Word 经典扩展选定模式（激活 → 词 → 句 → 段 → 全文）
    if (!mod && !alt && key === 'f8' && editor) {
      if (!shift) {
        extendLevel = Math.min(5, extendLevel + 1);
        applyExtendLevel(editor, extendLevel);
      } else if (extendLevel > 1) {
        extendLevel--;
        applyExtendLevel(editor, extendLevel);
      } else {
        extendLevel = 0;
      }
      return true;
    }

    // F8 扩展模式下方向键无需按住 Shift 即可自动从锚点扩展选区
    if (extendLevel > 0 && !mod && !alt && !shift && inText && ['arrowleft', 'arrowright', 'arrowup', 'arrowdown', 'home', 'end'].includes(key)) {
      const { doc, selection } = editor.state;
      const anchor = selection.anchor;
      requestAnimationFrame(() => {
        if (!editor || editor.view.isDestroyed || extendLevel === 0) return;
        const head = editor.state.selection.head;
        editor.view.dispatch(editor.state.tr.setSelection(TextSelection.between(doc.resolve(anchor), doc.resolve(head))));
      });
      return false;
    }

    // 2. 文件、打印与窗口拆分（Shift+F12 保存、Alt+F2 另存为、Ctrl+F2 / Ctrl+Shift+F12 打印预览、Ctrl+Alt+S 拆分窗口）
    if (!mod && !alt && shift && key === 'f12') {
      void app.dispatch('saveFromShortcut');
      return true;
    }
    if (!mod && alt && !shift && key === 'f2') {
      void app.dispatch('saveAs');
      return true;
    }
    if (mod && !alt && ((!shift && key === 'f2') || (shift && key === 'f12'))) {
      app.openPrintBackstage();
      return true;
    }
    if (mod && alt && !shift && key === 's') {
      void app.dispatch('toggleSplit');
      return true;
    }

    // 3. 视图快速切换（Ctrl+Alt+P 页面视图 / Ctrl+Alt+O 大纲视图 / Ctrl+Alt+N 草稿视图 / Ctrl+Alt+Shift+S 样式窗格）
    if (mod && alt && !shift && key === 'p') { void app.dispatch('printMode'); return true; }
    if (mod && alt && !shift && key === 'o') { void app.dispatch('outline'); return true; }
    if (mod && alt && !shift && key === 'n') { void app.dispatch('draftMode'); return true; }
    if (mod && alt && shift && key === 's') { void app.dispatch('stylesPane'); return true; }

    // 4. 撤消、重做/重复（F4 / Alt+Backspace / Alt+Shift+Backspace）、全选（画布空白焦点下 Ctrl+A 同样全选正文）
    if (!mod && !alt && !shift && key === 'f4' && editable) {
      void app.dispatch('redo');
      return true;
    }
    if (!mod && alt && key === 'backspace' && editable) {
      void app.dispatch(shift ? 'redo' : 'undo');
      return true;
    }
    if (mod && !alt && !shift && key === 'a' && !inText && editor) {
      editor.chain().focus().selectAll().run();
      return true;
    }

    // 5. Shift+F5 返回最近编辑位置、Shift+F7 同义词库、Ctrl+Shift+G 字数统计、Ctrl+Shift+8 显示/隐藏段落标记 ¶
    if (!mod && !alt && shift && key === 'f5' && editor) {
      if (recentEditPositions.length) {
        recentEditIndex = (recentEditIndex + 1) % recentEditPositions.length;
        const pos = clamp(recentEditPositions[recentEditIndex], 1, Math.max(1, editor.state.doc.content.size));
        editor.chain().focus().setTextSelection(pos).scrollIntoView().run();
      }
      return true;
    }
    if (!mod && !alt && shift && key === 'f7') {
      void app.dispatch('thesaurus');
      return true;
    }
    if (mod && !alt && shift && key === 'g') {
      void app.dispatch('wordCount');
      return true;
    }
    if (mod && !alt && shift && (code === 'Digit8' || key === '*' || key === '8')) {
      void app.dispatch('marks');
      return true;
    }

    // 6. 选择性粘贴（Ctrl+Alt+V）、格式刷复制/粘贴（Ctrl+Shift+C / Ctrl+Shift+V）
    if (mod && alt && !shift && key === 'v' && editable) {
      void app.dispatch('pasteSpecial');
      return true;
    }
    if (mod && !alt && shift && key === 'c' && inText && editable) {
      void app.dispatch('copyFormat');
      return true;
    }
    if (mod && !alt && shift && key === 'v' && inText && editable) {
      void app.dispatch('pasteFormatOrPlain');
      return true;
    }

    // 7. 脚注与尾注（Ctrl+Alt+F 插入脚注 / Ctrl+Alt+D 插入尾注）及插入空域（Ctrl+F9）
    if (mod && alt && !shift && key === 'f' && editable) {
      void app.dispatch('footnote');
      return true;
    }
    if (mod && alt && !shift && key === 'd' && editable) {
      void app.dispatch('endnote');
      return true;
    }
    if (mod && !alt && !shift && key === 'f9' && inText && editable) {
      editor.chain().focus().insertContent({ type: 'wordField', attrs: { instruction: '', value: '«域»' } }).run();
      document.body.classList.add('show-field-codes');
      return true;
    }

    if (!editor) return false;

    // 8. 视口级翻页与文档首尾跳转（Ctrl+Home / Ctrl+End / Ctrl+PgUp / Ctrl+PgDn / PgUp / PgDn）
    if (inText || event.target === region || region?.contains(event.target)) {
      if (mod && !alt && (key === 'home' || key === 'end')) {
        const toStart = key === 'home';
        const doc = editor.state.doc;
        const targetPos = toStart ? 0 : doc.content.size;
        const nextSel = shift
          ? TextSelection.between(doc.resolve(editor.state.selection.anchor), doc.resolve(targetPos))
          : (toStart ? TextSelection.atStart(doc) : TextSelection.atEnd(doc));
        editor.view.focus({ preventScroll: true });
        editor.view.dispatch(editor.state.tr.setSelection(nextSel));
        if (region) {
          region.scrollTop = toStart ? 0 : region.scrollHeight;
          if (toStart) region.scrollLeft = 0;
        }
        return true;
      }
      if (mod && !alt && !shift && (key === 'pageup' || key === 'pagedown')) {
        const dir = key === 'pagedown' ? 1 : -1;
        app.jumpAdjacentPage?.(dir);
        return true;
      }
      if (!mod && !alt && (key === 'pageup' || key === 'pagedown')) {
        return navigateByViewportPage(editor, region, key === 'pagedown' ? 1 : -1, shift);
      }
    }

    if (!inText || !editable) return false;

    // 9. 字符与字体格式标准 Word 快捷键
    // Ctrl+Shift+B (加粗) / Ctrl+Shift+I (斜体) / Ctrl+Shift+D (双下划线) / Ctrl+Shift+W (仅字下划线)
    if (mod && !alt && shift && key === 'b') { void app.dispatch('mark', 'bold'); return true; }
    if (mod && !alt && shift && key === 'i') { void app.dispatch('mark', 'italic'); return true; }
    if (mod && !alt && shift && key === 'd') { void app.dispatch('toggleSpecialUnderline', 'double'); return true; }
    if (mod && !alt && shift && key === 'w') { void app.dispatch('toggleSpecialUnderline', 'words'); return true; }

    // Ctrl+= (下标) / Ctrl+Shift++ (上标)
    if (mod && !alt && !shift && (key === '=' || code === 'Equal')) {
      void app.dispatch('mark', 'subscript');
      return true;
    }
    if (mod && !alt && shift && (key === '+' || key === '=' || code === 'Equal')) {
      void app.dispatch('mark', 'superscript');
      return true;
    }

    // Ctrl+] / Ctrl+[ (精确 ±1 磅) 与 Ctrl+Shift+> / Ctrl+Shift+< (按 Word 字号梯级缩放)
    if (mod && !alt && !shift && (key === ']' || code === 'BracketRight')) {
      void app.dispatch('stepFontByPoint', 1);
      return true;
    }
    if (mod && !alt && !shift && (key === '[' || code === 'BracketLeft')) {
      void app.dispatch('stepFontByPoint', -1);
      return true;
    }
    if (mod && !alt && shift && (key === '>' || key === '.' || code === 'Period')) {
      void app.dispatch('growFont');
      return true;
    }
    if (mod && !alt && shift && (key === '<' || key === ',' || code === 'Comma')) {
      void app.dispatch('shrinkFont');
      return true;
    }

    // Ctrl+Shift+F / Ctrl+Shift+P (打开字体对话框)
    if (mod && !alt && shift && (key === 'f' || key === 'p')) {
      void app.dispatch('fontDialog');
      return true;
    }

    // Shift+F3 (循环切换大小写) / Ctrl+Shift+A (全部大写) / Ctrl+Shift+K (小型大写字母) / Ctrl+Space (清除字符格式)
    if (!mod && !alt && shift && key === 'f3') {
      void app.dispatch('cycleLetterCase');
      return true;
    }
    if (mod && !alt && shift && key === 'a') {
      void app.dispatch('toggleTextFlag', 'caps');
      return true;
    }
    if (mod && !alt && shift && key === 'k') {
      void app.dispatch('toggleTextFlag', 'smallCaps');
      return true;
    }
    if (mod && !alt && !shift && (key === ' ' || code === 'Space')) {
      void app.dispatch('clearCharacterFormat');
      return true;
    }

    // 10. 段落对齐、间距、缩进、样式与大纲调整标准快捷键
    // Ctrl+Shift+J (分散对齐) / Ctrl+0 (切换段前 12 磅) / Ctrl+Q (清除段落格式) / Ctrl+Shift+N (恢复正文样式)
    if (mod && !alt && shift && key === 'j') { void app.dispatch('align', 'distributed'); return true; }
    if (mod && !alt && !shift && (key === '0' || code === 'Digit0')) { void app.dispatch('paragraphSpacing', 'before'); return true; }
    if (mod && !alt && !shift && key === 'q') { void app.dispatch('clearParagraphFormat'); return true; }
    if (mod && !alt && shift && key === 'n') { void app.dispatch('style', 'normal'); return true; }

    // Ctrl+M / Ctrl+Shift+M (增加/减少左缩进) 与 Ctrl+T / Ctrl+Shift+T (增加/减少悬挂缩进)
    if (mod && !alt && key === 'm') {
      void app.dispatch('indent', shift ? -1 : 1);
      return true;
    }
    if (mod && !alt && key === 't') {
      void app.dispatch('hangingIndent', shift ? -1 : 1);
      return true;
    }

    // Alt+Shift+Up / Down (上下移动段落或列表项) 与 Alt+Shift+Left / Right (升降标题级别或列表层级)
    if (!mod && alt && shift && (key === 'arrowup' || key === 'arrowdown')) {
      return moveSelectedBlocksVertically(editor, key === 'arrowup' ? -1 : 1);
    }
    if (!mod && alt && shift && (key === 'arrowleft' || key === 'arrowright')) {
      const promote = key === 'arrowleft';
      if (editor.isActive('listItem')) {
        void app.dispatch('listDepth', promote ? 'lift' : 'sink');
        return true;
      }
      const curLevel = editor.isActive('heading') ? Number(editor.getAttributes('heading').level || 1) : 0;
      if (promote) {
        const nextLevel = curLevel <= 1 ? 1 : curLevel - 1;
        void app.dispatch('style', `h${nextLevel}`);
      } else {
        const nextLevel = curLevel === 0 ? 1 : Math.min(6, curLevel + 1);
        void app.dispatch('style', curLevel >= 6 ? 'normal' : `h${nextLevel}`);
      }
      return true;
    }

    // 11. 特殊排版符号（Ctrl+Shift+Space 不间断空格 / Ctrl+Shift+- 不间断连字符 / Ctrl+Alt+- 长破折号）
    if (mod && !alt && shift && (key === ' ' || code === 'Space')) {
      editor.chain().focus().insertContent('\u00A0').run();
      return true;
    }
    if (mod && !alt && shift && (key === '-' || key === '_' || code === 'Minus')) {
      editor.chain().focus().insertContent('\u2011').run();
      return true;
    }
    if (mod && alt && !shift && (key === '-' || code === 'Minus')) {
      editor.chain().focus().insertContent('—').run();
      return true;
    }

    // 12. Word 标准 Tab / Shift+Tab / Ctrl+Tab 与段首 Backspace 退缩进（绝不让 Tab 把焦点跳出文档画布！）
    if (mod && !alt && !shift && key === 'tab') {
      editor.chain().focus().insertContent('\t').run();
      return true;
    }
    if (!mod && !alt && key === 'tab') {
      // 表格单元格跳转与列表项升降级交由 TableKit / ListItem 原生命令处理
      if (editor.isActive('table') || editor.isActive('listItem')) return false;

      const { selection } = editor.state;
      const { $from, $to } = selection;
      // 跨段选区：Tab / Shift+Tab 整体增加或减少段落左缩进
      if (!selection.empty && $from.parent !== $to.parent) {
        void app.dispatch('indent', shift ? -1 : 1);
        return true;
      }
      // 非空段落段首按 Tab / Shift+Tab：按 Word 标准设置首行缩进 → 左缩进
      if (selection.empty && $from.parent.isTextblock && $from.parentOffset === 0 && $from.parent.content.size > 0) {
        const attrs = $from.parent.attrs || {};
        const curFirst = Number(attrs.firstLine) || 0;
        const curLeft = Number(attrs.indentLeft) || 0;
        if (!shift) {
          if (curFirst <= 0) {
            editor.chain().focus().updateAttributes($from.parent.type.name, { firstLine: 21 }).run();
          } else {
            void app.dispatch('indent', 1);
          }
        } else if (curFirst > 0) {
          editor.chain().focus().updateAttributes($from.parent.type.name, { firstLine: null }).run();
        } else if (curLeft > 0) {
          void app.dispatch('indent', -1);
        }
        return true;
      }
      // 段落中间或空白行按 Tab：插入真实制表符 \t；Shift+Tab 在段中若无缩进亦阻止焦点跳出编辑器
      if (!shift) {
        editor.chain().focus().insertContent('\t').run();
      } else if (($from.parent.attrs?.firstLine || 0) > 0) {
        editor.chain().focus().updateAttributes($from.parent.type.name, { firstLine: null }).run();
      } else if (($from.parent.attrs?.indentLeft || 0) > 0) {
        void app.dispatch('indent', -1);
      }
      return true;
    }

    // 段首按 Backspace：若当前段有首行缩进或左缩进，按 Word 标准优先消除缩进而不是直接合并到上一段
    if (!mod && !alt && !shift && key === 'backspace') {
      const { selection } = editor.state;
      const { $from } = selection;
      if (selection.empty && !editor.isActive('listItem') && $from.parent.isTextblock && $from.parentOffset === 0) {
        const attrs = $from.parent.attrs || {};
        const curFirst = Number(attrs.firstLine) || 0;
        const curLeft = Number(attrs.indentLeft) || 0;
        if (curFirst !== 0) {
          editor.chain().focus().updateAttributes($from.parent.type.name, { firstLine: null }).run();
          return true;
        }
        if (curLeft > 0) {
          void app.dispatch('indent', -1);
          return true;
        }
      }
    }

    return false;
  }

  return {
    handleKeydown,
    recordEditPosition,
    clearExtendMode,
    isExtendActive: () => extendLevel > 0,
  };
}
