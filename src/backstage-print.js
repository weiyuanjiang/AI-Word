import { clamp, dimensions, escapeHtml as h, marginPresets, paperSizes } from './model.js';
import { $, icon, option } from './ui.js';

const previewObservers = new WeakMap();
const printMarginNames = { normal: '正常边距', narrow: '窄边距', moderate: '适中边距', wide: '宽边距' };
const printRangeChoices = [
  ['all', '打印所有页', '整个文档'],
  ['current', '打印当前页面', '仅当前页'],
  ['custom', '自定义打印范围', '键入指定页码或范围'],
  ['odd', '仅打印奇数页', '按页码选择'],
  ['even', '仅打印偶数页', '按页码选择'],
];
const sides = ['top', 'bottom', 'left', 'right'];
const rangesHelp = '输入页码或范围，例如 1,3,5-8。';

const paperNames = { A4: 'A4', A3: 'A3', A5: 'A5', Letter: '信纸', Legal: '法律专用纸', B5: 'B5' };
const printKey = id => ({
  'print-copies': 'copies', 'print-device': 'device', 'print-range-mode': 'rangeMode', 'print-pages': 'pages',
  'print-duplex': 'duplex', 'print-collate': 'collate', 'print-pages-per-sheet': 'pagesPerSheet',
})[id];

function printChoice(id, label, glyph, choices, chosen, change = '') {
  const [value, text, description] = choices.find(([key]) => String(key) === String(chosen)) || choices[0];
  return `<label class="office-print-choice">${icon(glyph, 'print-glyph')}
    <span class="print-choice-summary"><span data-print-label>${h(text)}</span><small data-print-description ${description ? '' : 'hidden'}>${h(description || '')}</small></span>${icon('ChevronDown', 'print-chevron')}
    <select id="${id}" aria-label="${h(label)}" ${change ? `data-change="${change}"` : ''}>${choices.map(([key, title, details]) => `<option value="${h(key)}" data-description="${h(details || '')}" ${key === value ? 'selected' : ''}>${h(title)}</option>`).join('')}</select></label>`;
}

function marginChoice(layout) {
  const preset = Object.keys(marginPresets).find(key => sides.every(side => Math.abs(marginPresets[key][side] - layout.margins[side]) < 0.2)) || '';
  const describe = margins => `上 ${margins.top / 10} 厘米 下 ${margins.bottom / 10} 厘米`;
  const choices = Object.entries(marginPresets).map(([key, margins]) => [key, printMarginNames[key], describe(margins)]);
  if (!preset) choices.unshift(['', '自定义边距', describe(layout.margins)]);
  return printChoice('print-margin', '页边距', 'PanelsTopLeft', choices, preset, 'printMargin');
}

export function renderPrintPanel(state) {
  const layout = state.document.layout;
  const printing = state.printing || {};
  const printers = (printing.printers || []).filter(printer => printer?.name).map(printer => [
    printer.name, printer.displayName || printer.name, printer.status === 0 ? '就绪' : printer.description || '',
  ]);
  const defaultDevice = printing.device || (printing.printers || []).find(printer => printer.isDefault || ['1', 'true', true].includes(printer.options?.['printer-is-default']))?.name;
  if (!defaultDevice || !printers.length) printers.unshift(['', '系统默认打印机', '']);
  const canOpenProperties = printers.some(([name]) => name) && (printing.canOpenProperties ?? typeof window.desktop?.printerProperties === 'function');
  const currentPage = Number(printing.page) || 1;
  return `<h1>打印</h1>
    <div class="office-print-layout">
      <div class="office-print-settings">
        <div class="office-print-start">
          <button class="office-file-tile" type="button" data-action="print">${icon('Printer')}<strong>打印</strong></button>
          <label class="print-copies-label">份数:<input id="print-copies" type="number" min="1" max="999" value="${h(printing.copies || 1)}"></label>
        </div>
        <h2>打印机</h2>
        ${printChoice('print-device', '选择打印机', 'Printer', printers, defaultDevice)}
        ${canOpenProperties ? '<div class="print-properties"><button class="link-button" data-action="printerProperties">打印机属性</button></div>' : ''}
        <h2>设置</h2>
        ${printChoice('print-range-mode', '打印范围', 'Files', printRangeChoices, printing.rangeMode)}
        <label class="print-range-input">页数:<input type="text" id="print-pages" aria-label="要打印的页数" aria-describedby="print-range-help" value="${h(printing.pages || '')}" autocomplete="off"><abbr title="${rangesHelp}" id="print-range-help">${icon('Info')}</abbr></label>
        ${printChoice('print-duplex', '单双面打印', 'FileText', [['simplex', '单面打印', '仅在纸面的一侧上进行打印'], ['longEdge', '双面打印', '翻转长边上的页面'], ['shortEdge', '双面打印', '翻转短边上的页面']], printing.duplex)}
        ${printChoice('print-collate', '对照', 'Columns2', [['on', '对照', '1,2,3　1,2,3　1,2,3'], ['off', '不对照', '1,1,1　2,2,2　3,3,3']], printing.collate)}
        ${printChoice('print-orientation', '纸张方向', 'File', [['portrait', '纵向'], ['landscape', '横向']], layout.orientation, 'paperOrientation')}
        ${printChoice('print-paper', '纸张大小', 'RectangleVertical', Object.entries(paperSizes).map(([key, [width, height]]) => [key, paperNames[key] || key, `${width / 10} 厘米 × ${height / 10} 厘米`]), layout.size, 'paperSize')}
        ${marginChoice(layout)}
        ${printChoice('print-pages-per-sheet', '每版打印页数', 'PanelsTopLeft', [1, 2, 4, 6, 8, 9, 16].map(value => [String(value), `每版打印 ${value} 页`]), printing.pagesPerSheet)}
        <div class="print-properties"><button type="button" class="link-button" data-action="pageSetup">页面设置</button></div>
      </div>
      <div class="office-print-preview">
        <div class="preview-scroll" id="backstage-preview" aria-label="打印预览"><p class="message">正在生成打印预览…</p></div>
        <div class="office-print-footer">
          <div class="print-page-navigation">
            <button type="button" id="print-prev-page" aria-label="上一页">${icon('ChevronLeft')}</button>
            <input type="number" id="print-page-number" min="1" max="${h(Math.max(state.printPages || 1, currentPage))}" value="${h(currentPage)}" aria-label="打印预览页码"><span id="print-page-count">共 ${h(state.printPages || 1)} 页</span>
            <button type="button" id="print-next-page" aria-label="下一页">${icon('ChevronRight')}</button>
          </div>
          <div class="print-preview-zoom">
            <span id="print-zoom-label"></span><input type="range" id="print-zoom" min="10" max="200" step="1" value="${h(printing.zoom || 61)}" aria-label="打印预览缩放">
            <button type="button" id="print-fit" aria-label="整页预览" title="整页预览">${icon('Scan')}</button>
          </div>
        </div>
      </div>
    </div>`;
}

function refreshChoice(select) {
  const label = select.closest('.office-print-choice');
  const current = select.selectedOptions[0];
  if (!label || !current) return;
  $('[data-print-label]', label).textContent = current.textContent;
  const description = $('[data-print-description]', label);
  description.textContent = current.dataset.description || '';
  description.hidden = !description.textContent;
}

export function detachPrintPanel(root) {
  const panel = previewObservers.get(root);
  if (!panel) return;
  for (const observer of panel.observers) observer.disconnect();
  previewObservers.delete(root);
}

export function updatePrintPreview(root, pageCount) {
  previewObservers.get(root)?.update(pageCount);
}

export function bindPrintPanel(state, root) {
  const preview = $('#backstage-preview', root);
  if (!preview) return;
  const printing = state.printing ??= {};
  const pageInput = $('#print-page-number', root);
  const pageTotal = $('#print-page-count', root);
  const previous = $('#print-prev-page', root);
  const next = $('#print-next-page', root);
  const zoomInput = $('#print-zoom', root);
  const zoomLabel = $('#print-zoom-label', root);
  const customPages = $('#print-pages', root);
  const rangeMode = $('#print-range-mode', root);
  const [paperWidth] = dimensions(state.document.layout);
  const widthAtOneHundred = paperWidth * 96 / 25.4;
  let pageCount = 0;

  const updatePreview = () => {
    if (!preview.isConnected) return;
    const canvases = Array.from(preview.querySelectorAll('canvas'));
    const estimatedTotal = Math.max(1, pageCount || canvases.length);
    const requestedPage = Number(printing.page) || 1;
    const visiblePage = clamp(requestedPage, 1, estimatedTotal);
    pageInput.max = String(estimatedTotal);
    pageInput.value = String(visiblePage);
    pageTotal.textContent = `共 ${estimatedTotal} 页`;
    previous.disabled = visiblePage <= 1;
    next.disabled = visiblePage >= estimatedTotal;
    for (const [index, canvas] of canvases.entries()) {
      canvas.hidden = index !== Math.min(visiblePage, canvases.length) - 1;
      if (canvas.hidden) continue;
      const aspect = canvas.width / canvas.height;
      const availableWidth = Math.max(80, preview.clientWidth - 26);
      const availableHeight = Math.max(80, preview.clientHeight - 23);
      const computedZoom = Math.min(availableWidth, availableHeight * aspect) / widthAtOneHundred * 100;
      const zoom = clamp(Number(printing.zoom) || Math.floor(computedZoom), 10, 200);
      zoomInput.value = String(zoom);
      zoomLabel.textContent = `${zoom}%`;
      canvas.style.width = `${widthAtOneHundred * zoom / 100}px`;
    }
  };
  const showPage = value => {
    printing.page = clamp(Number(value) || 1, 1, Number(pageInput.max) || 1);
    preview.scrollTop = 0;
    preview.scrollLeft = 0;
    updatePreview();
  };
  previous.onclick = () => showPage(Number(pageInput.value) - 1);
  next.onclick = () => showPage(Number(pageInput.value) + 1);
  pageInput.onchange = () => showPage(pageInput.value);
  pageInput.onkeydown = event => { if (event.key === 'Enter') showPage(pageInput.value); };
  zoomInput.oninput = () => { printing.zoom = Number(zoomInput.value); updatePreview(); };
  $('#print-fit', root).onclick = () => { printing.zoom = null; preview.scrollTop = 0; preview.scrollLeft = 0; updatePreview(); };
  $('.office-print-settings', root).oninput = event => {
    const control = event.target;
    const key = printKey(control.id);
    if (key) printing[key] = control.value;
    if (control === customPages && control.value.trim()) {
      printing.rangeMode = 'custom';
      rangeMode.value = 'custom';
      refreshChoice(rangeMode);
    }
  };
  $('.office-print-settings', root).onchange = event => {
    const select = event.target;
    if (select.tagName === 'SELECT') refreshChoice(select);
    if (select === rangeMode && select.value === 'custom') customPages.focus();
  };
  const mutation = new MutationObserver(updatePreview);
  mutation.observe(preview, { childList: true });
  const resize = new ResizeObserver(updatePreview);
  resize.observe(preview);
  previewObservers.set(root, {
    observers: [mutation, resize],
    update(count) {
      pageCount = Number(count) || 0;
      updatePreview();
    },
  });
  updatePreview();
}

export function parsePrintRanges(value) {
  const source = value.trim();
  if (!source) throw new Error(rangesHelp);
  const ranges = source.split(/[,，、]/).map(piece => {
    const parsed = /^\s*(\d+)\s*(?:[-–—]\s*(\d+)\s*)?$/.exec(piece);
    if (!parsed) throw new Error(rangesHelp);
    const first = Number(parsed[1]);
    const last = Number(parsed[2] || parsed[1]);
    if (!Number.isSafeInteger(first) || !Number.isSafeInteger(last) || first < 1 || last < first) throw new Error(rangesHelp);
    return { from: first - 1, to: last - 1 };
  }).sort((first, second) => first.from - second.from);
  const merged = [];
  for (const range of ranges) {
    const previous = merged.at(-1);
    if (previous && range.from <= previous.to + 1) previous.to = Math.max(previous.to, range.to);
    else merged.push(range);
  }
  return merged;
}

export function readPrintOptions(root) {
  const choice = selector => $(selector, root)?.value || '';
  const deviceName = choice('#print-device');
  const options = {
    copies: clamp(Math.trunc(Number(choice('#print-copies'))) || 1, 1, 999),
    collate: choice('#print-collate') !== 'off',
    duplexMode: choice('#print-duplex') || 'simplex',
    pagesPerSheet: Number(choice('#print-pages-per-sheet')) || 1,
  };
  if (deviceName) options.deviceName = deviceName;
  const printType = choice('#print-range-mode');
  if (printType === 'custom') options.pageRanges = parsePrintRanges(choice('#print-pages'));
  if (printType === 'current') options.pageRanges = parsePrintRanges(choice('#print-page-number') || '1');
  if (printType === 'odd' || printType === 'even') {
    const count = Number($('#print-page-number', root)?.max) || 1;
    const firstPage = printType === 'odd' ? 0 : 1;
    if (count <= firstPage) throw new Error('所选范围内没有页面。');
    options.pageRanges = Array.from({ length: Math.ceil((count - firstPage) / 2) }, (_, index) => {
      const page = firstPage + index * 2;
      return { from: page, to: page };
    });
  }
  return options;
}
