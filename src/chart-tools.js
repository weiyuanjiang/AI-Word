/**
 * @file chart-tools.js
 * @brief 实现插入图表图库和图表数据、类型及显示命令。
 */
import { NodeSelection } from '@tiptap/pm/state';
/** @brief 图表数据窗口使用当前编辑器名称。 */
import { productName } from '../package.json';
import { chartCategories, chartLimits, chartPalettes, chartStyles, chartSubtypes, comboPlotTypes, defaultChartSubtype, normalizeChartModel, numericChartCategories, sampleChartModel } from './chart-model.js';
import { chartPreviewImage } from './chart-preview.js';
import { chartCategoryIcon, chartElementIcon, chartTypeIcon } from './chart-icons.js';
import { checkbox, dialog, field } from './dialogs.js';
import { escapeHtml as h } from './model.js';
import { icon, menuItems, option, paintIcons } from './ui.js';
import { mapAreas, mapChartRows, mapLabelContents, mapLabelModes, mapLegendPositions, mapProjections } from './chart-map-model.js';
import { loadWordMapBoundaries, wordMapMatches } from './chart-map-boundaries.js';
import { readWordChartTemplate, readWordChartWorkbook } from './chart-package.js';
import './chart-tools.css';

/** @brief 避免重复生成同一图表的样式预览。 */
const styledChartPreviews=new WeakMap();
/** @brief 图表图库按各自的显示尺寸生成预览。 */
const chartStylePreviewSize={width:79,height:46};
/** @brief 图表选择器的固定画布直接按显示器像素绘制轴线及文本。 */
const chartDialogPreviewSize={width:218,height:130,screenDensity:true};
/** @brief 当前文档正在编辑的地图数据窗口。 */
let mapDataWindow;
/** @brief 快速布局中包含的图表元素。 */
const chartLayouts={
  1:['布局 1',{showLegend:true,showGridlines:true,showDataLabels:false}],
  2:['布局 2',{showLegend:false,showGridlines:true,showDataLabels:true}],
  3:['布局 3',{showLegend:true,showGridlines:false,showDataLabels:false}],
  4:['布局 4',{showLegend:true,showGridlines:false,showDataLabels:true}],
  5:['布局 5',{showLegend:false,showGridlines:true,showDataLabels:false}],
  6:['布局 6',{showLegend:true,showGridlines:true,showDataLabels:true}],
};

/** @brief 着色地图的元素菜单沿用桌面 Word 的分组、顺序和访问键。 */
const mapElementMenus={
  title:{label:'图表标题(C)',more:'更多标题选项(M)…',choices:[['none','无(N)'],['above','图表上方(A)'],['overlay','居中覆盖(C)']]},
  labels:{label:'数据标签(D)',more:'其他数据标签选项(M)…',choices:[['none','无(N)'],['show','显示(S)']]},
  legend:{label:'图例(L)',more:'更多图例选项(M)…',choices:[['none','无(N)'],['r','右侧(R)'],['t','顶部(T)'],['l','左侧(L)'],['b','底部(B)']]},
};

/**
 * @brief 生成地图图表的父菜单、位置子菜单和格式命令。
 * @param {string} key 当前菜单标识。
 * @param {object} model 选中的地图图表。
 * @returns {string} 对应菜单的按钮列表。
 */
function mapElementsMenu(key,model) {
  /// 父菜单为小图标，子菜单以大示意图展示各元素的位置。
  if (key==='chartElements') return Object.entries(mapElementMenus).map(([element,{label}])=>
    `<button type="button" class="menu-item" data-menu="chartMapElement-${element}" aria-haspopup="true">${chartElementIcon(element)}<span>${label}</span>${icon('ChevronRight','menu-submenu-arrow')}</button>`).join('');
  const element=key.slice('chartMapElement-'.length),menu=mapElementMenus[element];
  if (!menu) return '';
  const active={title:model.title?(model.mapFormat.titleOverlay?'overlay':'above'):'none',
    labels:model.showDataLabels?'show':'none',legend:model.showLegend?model.mapFormat.legendPosition:'none'}[element];
  return menu.choices.map(([position,label])=>`<button type="button" class="menu-item word-map-element-choice"
    data-action="chartMapElement" data-arg="${element}:${position}" aria-pressed="${active===position}">${chartElementIcon(element,position)}<span>${label}</span></button>`).join('')+
    `<button type="button" class="menu-item word-map-element-more" data-action="chartMapElementOptions" data-arg="${element}">${menu.more}</button>`;
}

/**
 * @brief 生成图表样式库中的可操作缩略图。
 * @param {object} model 当前选择的数据模型。
 * @param {string} command 使用样式或快速布局。
 * @param {Array} entries 样式、名称和预览参数。
 * @param {boolean} [disabled=false] 当前图表不可编辑时禁用命令。
 * @returns {string} 缩略图 HTML。
 */
function chartFormatTiles(model,command,entries,disabled=false) {
  /// 每个模式根据当前数据绘制缩略图，选择状态由图表样式标识决定。
  if (!styledChartPreviews.has(model)) styledChartPreviews.set(model,new Map());
  const previews=styledChartPreviews.get(model);
  return entries.map(([key,label,appearance])=>{
    const id=`${command}:${key}:${window.devicePixelRatio}`;
    if (!previews.has(id)) previews.set(id,chartPreviewImage({...model,...appearance},chartStylePreviewSize));
    const active=command==='chartStyle'&&Number(key)===model.style;
    return `<button type="button" class="word-chart-format-tile" title="${label}" aria-label="${label}" aria-pressed="${active}"
      data-action="${command}" data-arg="${key}" ${disabled?'disabled':''}><img alt="" src="${previews.get(id)}"></button>`;
  }).join('');
}

/**
 * @brief 生成图表设计功能区的样式横条。
 * @param {object|null} model 图表模型。
 * @param {boolean} disabled 当前图表是否只读。
 * @returns {string} 样式横条及图库入口。
 */
export function chartRibbonStyles(model,disabled) {
  /// 普通图表采用当前文档数据，原始导入对象显示只读预览。
  if (!model?.series?.length) return '';
  const styles=Object.entries(chartStyles).map(([key,value])=>[key,`样式 ${key}`,value]);
  return `<div class="word-chart-styles-strip"><div>${chartFormatTiles(model,'chartStyle',styles,disabled)}</div>
    <button type="button" data-menu="chartStyles" aria-label="更多图表样式" title="更多图表样式" ${disabled?'disabled':''}>${icon('ChevronDown')}</button></div>`;
}

/**
 * @brief 显示图表设计选项卡的布局、色板、元素和数据菜单。
 * @param {string} key 菜单标识。
 * @param {object|null} model 当前可编辑图表。
 * @returns {string} 图表菜单 HTML。
 */
export function chartFormattingMenu(key,model) {
  /// 样式、快速布局和配色使用不同展示形式，更新同一个图表模型。
  if (!model) return '';
  if (model.type==='map'&&(key==='chartElements'||key.startsWith('chartMapElement-'))) return mapElementsMenu(key,model);
  if (key==='chartStyles'||key==='quickChartLayout') {
    const styles=key==='chartStyles';
    const entries=styles?Object.entries(chartStyles).map(([id,value])=>[id,`样式 ${id}`,value]):
      Object.entries(chartLayouts).map(([id,[label,value]])=>[id,label,value]);
    return `<div class="word-chart-format-gallery">${chartFormatTiles(model,styles?'chartStyle':'chartQuickLayout',entries)}</div>`;
  }
  if (key==='chartColors') return `<div class="popup-title">更改颜色</div>${Object.entries(chartPalettes).map(([name,[label,colors]])=>
    `<button type="button" class="menu-item word-chart-palette" data-action="chartPalette" data-arg="${name}" aria-pressed="${model.palette===name}">
    <span>${label}</span><span class="word-chart-palette-colors">${colors.map(color=>`<i style="background:${color}"></i>`).join('')}</span></button>`).join('')}`;
  if (key==='chartElements') {
    /// 普通图表沿用可就地切换的显示元素。
    const choices=[['图表标题','title',Boolean(model.title),'Type'],['数据标签','dataLabels',model.showDataLabels,'Tag'],
      ['网格线','gridlines',model.showGridlines,'Grid3X3'],['图例','legend',model.showLegend,'List']];
    return menuItems(choices.map(([label,arg,active,glyph])=>({label,arg,active,glyph,action:'chartElement'})));
  }
  if (key==='chartMapFormat'&&model.type==='map') return menuItems([
    {label:'系列选项…',action:'chartMapSettings',glyph:'Globe'},
    {label:'地图标签',action:'chartMapLabel',active:model.mapFormat.labels!=='none',glyph:'Tag'},
    null,{label:'设置数据系列格式…',action:'chartMapSettings',glyph:'Settings2'},
  ]);
  if (key==='editChartDataMenu') return menuItems([{label:'编辑数据',action:'chartEditData',glyph:'Table2'}]);
  return '';
}

/**
 * @brief 显示图表分类、子类型和 Word 示例图。
 * @param {object|null} current 已选择图表的数据模型。
 * @param {string[]} recent 最近插入的图表类型。
 * @returns {Promise<object|null>} 已确认的图表类型和数据配置。
 */
async function showChartTypes(current,recent,templates=[]) {
  /// 将有效的类型按 Word 分类顺序排列，最近使用入口提供类型回访。
  const mapReady=Boolean(await loadWordMapBoundaries().catch(()=>null));
  const previous=[...new Set(recent||[])].filter(id=>chartSubtypes.has(id));
  const families=[['recent','最近','History',previous.map(id=>chartSubtypes.get(id))],['templates','模板','FolderClosed',[]],...chartCategories];
  const initial=current?.id || defaultChartSubtype;
  const start=families.find(family=>family[3].some(type=>type.id===initial) && family[0]!=='recent') || chartCategories[0];
  const navigation=families.map(([key,label,glyph,types])=>`<button type="button" role="tab" aria-controls="word-chart-types" aria-selected="false" data-chart-family="${key}">
    ${key!=='recent'&&types[0]?chartCategoryIcon(types[0]):icon(glyph)}<span>${label}</span></button>`).join('');
  const body=`<input type="hidden" name="chartType" value="${initial}">
    <div class="word-chart-tab"><span>所有图表</span></div>
    <div class="word-chart-type-body">
      <div class="word-chart-categories" role="tablist" aria-label="图表分类" aria-orientation="vertical">${navigation}</div>
      <section id="word-chart-types" role="tabpanel" aria-label="图表子类型">
        <div class="word-chart-subtypes" role="listbox" aria-label="图表子类型"></div>
        <div class="word-chart-example"><strong></strong><img alt="图表预览"></div>
        <div class="word-combo-settings" hidden></div>
        <div data-chart-empty class="word-chart-empty" hidden></div>
        <div data-chart-templates class="word-chart-local-templates" hidden><label>浏览本地图表模板 (*.crtx)
        <input type="file" accept=".crtx" aria-label="浏览本地图表模板"></label></div>
      </section>
    </div>`;
  let chosen;
  const result=await dialog(current?'更改图表类型':'插入图表',body,{
    className:'office-native-dialog word-chart-dialog',
    setup(form) {
      const categories=form.querySelector('.word-chart-categories');
      const thumbnails=form.querySelector('.word-chart-subtypes');
      const example=form.querySelector('.word-chart-example');
      const combination=form.querySelector('.word-combo-settings');
      const empty=form.querySelector('[data-chart-empty]');
      const templateArea=form.querySelector('[data-chart-templates]');
      const templateFile=templateArea.querySelector('input');
      const accept=form.querySelector('button[type="submit"]');
      const select=(id,family)=>{
        /// 同步选中的子类型、较大例图和确认按钮的可用状态。
        const type=chartSubtypes.get(id);
        form.elements.chartType.value=type?.id || '';
        accept.disabled=!type||type.type==='map'&&!mapReady;
        example.hidden=!type;
        combination.hidden=type?.type!=='combo';
        empty.hidden=Boolean(type)&&!(type.type==='map'&&!mapReady);
        empty.textContent=type?.type==='map'?'离线地图资源读取失败。':family==='templates'?'图表模板将显示在这里。':'最近使用的图表将显示在这里。';
        for (const button of thumbnails.children) {
          const active=button.dataset.chartSubtype===id;
          button.setAttribute('aria-selected',String(active));
          button.tabIndex=active?0:-1;
        }
        if (!type) { chosen=null; return; }
        /// 更换类型时复用已有数值，组合预设以所选子类型重新分配系列。
        const source=current || sampleChartModel(id);
        const series=id!==current?.id?source.series.map(({name,values})=>({name,values})):source.series;
        chosen=normalizeChartModel({...source,id,series});
        example.querySelector('strong').textContent=type.label;
        example.querySelector('img').src=chartPreviewImage(chosen,chartDialogPreviewSize);
        if (!combination.hidden) combination.innerHTML=`<strong>为数据系列选择图表类型和坐标轴</strong>
          <table><thead><tr><th>系列名称</th><th>图表类型</th><th>次坐标轴</th></tr></thead><tbody>${chosen.series.map((entry,index)=>
          `<tr><td>${h(entry.name)}</td><td><select data-combo-plot="${index}" aria-label="${h(entry.name)}图表类型">${comboPlotTypes.map(([key,title])=>option(title,key,key===entry.chartType)).join('')}</select></td>
          <td><input type="checkbox" data-combo-axis="${index}" aria-label="${h(entry.name)}次坐标轴" ${entry.secondAxis?'checked':''}></td></tr>`).join('')}</tbody></table>`;
      };
      const open=(key,id)=>{
        /// 分类切换后显示该分类的图库，并保留仍在其中的选择。
        const family=families.find(entry=>entry[0]===key);
        const subtypes=family[3];
        for (const button of categories.children) {
          const active=button.dataset.chartFamily===key;
          button.setAttribute('aria-selected',String(active));
          button.tabIndex=active?0:-1;
        }
        thumbnails.innerHTML=subtypes.map(type=>`<button type="button" role="option" aria-selected="false" data-chart-subtype="${type.id}"
          title="${h(type.label)}" aria-label="${h(type.label)}">${chartTypeIcon(type)}</button>`).join('');
        select(subtypes.find(type=>type.id===id)?.id || subtypes[0]?.id,key);
      };
      categories.addEventListener('click',event=>{
        const key=event.target.closest('[data-chart-family]')?.dataset.chartFamily;
        if (!key) return;
        /// 模板按钮应用格式副本，图表内容仍可以逐项编辑。
        open(key,form.elements.chartType.value);
        templateArea.hidden=key!=='templates';
        templateArea.querySelectorAll('[data-chart-template]').forEach(button=>button.remove());
        if (key==='templates') for (const [index,template] of templates.entries()) {
          const button=document.createElement('button');
          button.type='button';
          button.dataset.chartTemplate=String(index);
          button.textContent=template.name;
          templateArea.append(button);
        }
      });
      /** @brief 以模板格式生成图表预览，保留更改类型时已有的数据。 */
      const chooseTemplate=template=>{
        if (!template) return;
        /// 类型、布局和配色来自模板；应用到现有图表时使用现有的源数据。
        const origin=current ? {categories:current.categories,series:current.series,title:current.title} : {};
        chosen=normalizeChartModel({...template,...origin});
        if (!chosen) return;
        form.elements.chartType.value=chosen.id;
        accept.disabled=chosen.type==='map'&&!mapReady;
        empty.hidden=true;
        combination.hidden=true;
        example.hidden=false;
        example.querySelector('strong').textContent=chartSubtypes.get(chosen.id).label;
        example.querySelector('img').src=chartPreviewImage(chosen,chartDialogPreviewSize);
      };
      templateArea.addEventListener('click',event=>{
        const button=event.target.closest('[data-chart-template]');
        if(button) chooseTemplate(templates[Number(button.dataset.chartTemplate)]?.model);
      });
      templateFile.addEventListener('change',async()=>{
        /// 仅读取经本机文件选择器明确选中的 CRTX 文件。
        const file=templateFile.files[0];
        if(!file) return;
        try {
          if(file.size>8*1024*1024) throw new Error('图表模板文件过大。');
          const model=readWordChartTemplate(new Uint8Array(await file.arrayBuffer()));
          if(!model) throw new Error('图表模板中没有可用的图表格式。');
          if(templateFile.isConnected) chooseTemplate(model);
        } catch(error) {
          if(!templateFile.isConnected) return;
          empty.hidden=false;
          empty.textContent=error.message;
        }
      });
      thumbnails.addEventListener('click',event=>{
        const id=event.target.closest('[data-chart-subtype]')?.dataset.chartSubtype;
        if (id) select(id);
      });
      thumbnails.addEventListener('dblclick',event=>{
        /// 在类型缩略图上双击等同于确认当前选择。
        if (event.target.closest('[data-chart-subtype]')) accept.click();
      });
      combination.addEventListener('change',event=>{
        /// 立即按所选轴重新绘制组合图预览，而后一次应用整个系列组。
        const select=event.target;
        const index=Number(select.dataset.comboPlot??select.dataset.comboAxis);
        if (!chosen?.series[index]) return;
        const spec=select.hasAttribute('data-combo-plot')?{chartType:select.value}:{secondAxis:select.checked};
        chosen=normalizeChartModel({...chosen,series:chosen.series.map((entry,i)=>i===index?{...entry,...spec}:entry)});
        example.querySelector('img').src=chartPreviewImage(chosen,chartDialogPreviewSize);
      });
      /** @brief 用方向键浏览分类和子类型，保持焦点与例图同步。 */
      const navigateGallery=(event)=>{
        /// 各列表独立接收方向键、首项和末项导航。
        const current=event.target.closest('button');
        const list=event.currentTarget;
        if (current?.parentElement!==list) return;
        const info=list===categories?['ArrowUp','ArrowDown']:['ArrowLeft','ArrowRight'];
        if (![...info,'Home','End'].includes(event.key)) return;
        const controls=Array.from(list.children);
        const first=controls.indexOf(current);
        const next=event.key==='Home'?0:event.key==='End'?controls.length-1:
          (first+(event.key===info[0]?-1:1)+controls.length)%controls.length;
        event.preventDefault();
        controls[next].click();
        controls[next].focus();
      };
      categories.addEventListener('keydown',navigateGallery);
      thumbnails.addEventListener('keydown',navigateGallery);
      paintIcons(categories);
      open(start[0],initial);
      thumbnails.querySelector('[aria-selected="true"]')?.focus();
    },
  });
  return result?.chartType && chosen || null;
}

/**
 * @brief 显示可直接编辑类别、系列和数值的工作表对话框。
 * @param {object} model 当前图表数据。
 * @param {Function} [onMapChange] 着色地图工作表中的实时数据回调。
 * @returns {Promise<object|null>} 经用户确认的数据。
 */
async function showChartData(model,onMapChange) {
  /// 用首行作为系列名称，首列作为类别标签或散点 X 值。
  const map=model.type==='map';
  const rowLimit=map?mapChartRows:chartLimits.rows,seriesLimit=map?1:chartLimits.series;
  const cells=[['',...model.series.map(entry=>entry.name)],...model.categories.map((label,index)=>[
    label,...model.series.map(entry=>entry.values[index]??''),
  ])];
  const controls=map?[['row','添加行','Plus'],['removeRow','删除所选行','Minus']]:
    [['row','添加行','Plus'],['column','添加系列','Plus'],['removeRow','删除所选行','Minus'],['removeColumn','删除所选系列','Minus']];
  /// 瀑布图把合计状态与数据行绑定，行删除和新增都保持顺序。
  const totals=[false,...model.categories.map((_,index)=>Boolean(model.totals?.includes(index)))];
  const hasTotals=model.type==='waterfall';
  const dataBody=`<div class="word-chart-data-toolbar" ${map?'hidden':''}>${controls.map(([key,label,glyph])=>`<button type="button" data-chart-edit="${key}">${icon(glyph)}${label}</button>`).join('')}</div>
    <div class="word-chart-data-preview"><table class="word-chart-sheet" aria-label="图表数据"></table></div>
    ${map?'<div class="word-map-status" role="status" data-map-status></div>':''}
    ${map?'':`<div class="word-chart-data-settings">${field('图表标题','title',model.title)}${checkbox('显示图例','showLegend',model.showLegend)}</div>`}`;
  /** @brief 将当前工作表转换为图表可读的类别和系列数组。 */
  const chartData=()=>({
    categories:cells.slice(1).map(entry=>entry[0]),
    totals:totals.slice(1).flatMap((total,index)=>total?[index]:[]),
    series:cells[0].slice(1).map((name,index)=>({...model.series[index],name,values:cells.slice(1).map(entry=>entry[index+1])})),
  });
  const options={
    className:'office-native-dialog word-chart-data-dialog',
    setup(form) {
      const sheet=form.querySelector('.word-chart-sheet');
      const toolbar=form.querySelector('.word-chart-data-toolbar');
      let row=1,column=1;
      const focusCell=()=>sheet.querySelector(`[data-chart-row="${row}"][data-chart-column="${column}"]`)?.focus();
      const render=()=>{
        /// 将当前容量及所选位置同步为可编辑单元格和工具按钮状态。
        const columnCount=map?9:cells[0].length;
        const letters=Array.from({length:columnCount},(_,index)=>`<th scope="col">${String.fromCharCode(65+index)}</th>`).join('');
        const rows=cells.map((entry,r)=>`<tr><th scope="row">${r+1}</th>${entry.map((value,c)=>{
          const address=String.fromCharCode(65+c)+(r+1);
          const numeric=!map&&r>0&&(c>0||numericChartCategories(model.type));
          return `<td class="${map&&c===1&&r>0?'word-map-value':''}"><input type="${numeric?'number':'text'}" step="any" ${numeric?'':'maxlength="'+chartLimits.label+'"'}
            aria-label="${address}" data-chart-row="${r}" data-chart-column="${c}" value="${h(value)}" ${r===0&&c===0?'readonly':''}></td>`;
        }).join('')}${map?'<td></td>'.repeat(columnCount-entry.length):''}${hasTotals?`<td class="word-chart-total">${r>0?`<input type="checkbox" data-chart-total="${r}" aria-label="第 ${r} 个数据项设为汇总" ${totals[r]?'checked':''}>`:''}</td>`:''}</tr>`).join('');
        sheet.innerHTML=`<thead><tr><th></th>${letters}${hasTotals?'<th>设为汇总</th>':''}</tr></thead><tbody>${rows}</tbody>`;
      };
      const buttonState=()=>{
        /// 地图只保留一个值系列，其他图表继续显示增减系列命令。
        const states={
          row:cells.length>rowLimit,column:cells[0].length>seriesLimit,
          removeRow:row===0||cells.length<=2,removeColumn:column===0||cells[0].length<=2,
        };
        for (const command of toolbar.querySelectorAll('[data-chart-edit]')) command.disabled=states[command.dataset.chartEdit];
      };
      /**
       * @brief 给出可着色的地区和需进一步限定的地名。
       */
      const updateMapStatus=()=>{
        /// 地区解析可在编辑当下复核，无须等到保存或连接服务。
        if (!map) return;
        const sample=normalizeChartModel({...model,...chartData()});
        const {matches,unknown,ambiguous}=wordMapMatches(sample);
        const note=(label,entries)=>entries.length?` · ${label} ${entries.slice(0,3).join('、')}${entries.length>3?'等':''}`:'';
        form.querySelector('[data-map-status]').textContent=`已匹配 ${matches.length} 个地区${note('待匹配',unknown)}${note('重名',ambiguous)}`;
      };
      sheet.addEventListener('focusin',event=>{
        /// 工具按钮使用当前单元格的行和列作为操作对象。
        const input=event.target.closest('[data-chart-row]');
        if (!input) return;
        row=Number(input.dataset.chartRow);
        column=Number(input.dataset.chartColumn);
        buttonState();
      });
      sheet.addEventListener('input',event=>{
        /// 地图工作表始终同步数据，普通图表等待确认按钮。
        const input=event.target.closest('[data-chart-row]');
        if (input) cells[Number(input.dataset.chartRow)][Number(input.dataset.chartColumn)]=input.value;
        if (event.target.hasAttribute('data-chart-total')) totals[Number(event.target.dataset.chartTotal)]=event.target.checked;
        updateMapStatus();
        if (map) onMapChange(chartData());
      });
      sheet.addEventListener('keydown',event=>{
        /// 使用 Enter 或方向键浏览单元格，文本编辑时保留行内的光标操作。
        if (!map||!event.target.matches('[data-chart-row]')) return;
        const deltas={Enter:[event.shiftKey?-1:1,0],ArrowUp:[-1,0],ArrowDown:[1,0]};
        const delta=deltas[event.key];
        if (!delta) return;
        event.preventDefault();
        if (event.key==='Enter'&&!event.shiftKey&&row===cells.length-1&&cells.length<=rowLimit) {
          cells.push(['','']);
          totals.push(false);
          render();
        }
        row=Math.max(0,Math.min(cells.length-1,row+delta[0]));
        column=Math.max(0,Math.min(cells[0].length-1,column+delta[1]));
        focusCell();
      });
      toolbar.addEventListener('click',event=>{
        /// 添加或删除后保留相邻单元格的键盘焦点。
        const key=event.target.closest('button:not(:disabled)')?.dataset.chartEdit;
        if (!key) return;
        if (key==='row') {
          row=cells.length;
          cells.push([map?'':numericChartCategories(model.type)?String(row):`类别 ${row}`,...cells[0].slice(1).map(()=>map?'':0)]);
          totals.push(false);
        } else if (key==='column') {
          column=cells[0].length;
          cells.forEach((entry,index)=>entry.push(index===0?`系列 ${column}`:0));
        } else if (key==='removeRow') { cells.splice(row,1); totals.splice(row,1); }
        else if (key==='removeColumn') cells.forEach(entry=>entry.splice(column,1));
        row=Math.min(row,cells.length-1);
        column=Math.min(column,cells[0].length-1);
        render();
        buttonState();
        updateMapStatus();
        if (map) { toolbar.hidden=true; onMapChange(chartData()); }
        focusCell();
      });
      if (map) sheet.addEventListener('contextmenu',event=>{
        /// 在工作表右键菜单中提供行插入和删除，保留上次选中的单元格。
        event.preventDefault();
        event.target.closest('[data-chart-row]')?.focus();
        const bounds=form.getBoundingClientRect();
        toolbar.style.left=Math.max(0,Math.min(bounds.width-136,event.clientX-bounds.left))+'px';
        toolbar.style.top=Math.max(0,Math.min(bounds.height-59,event.clientY-bounds.top))+'px';
        toolbar.hidden=false;
      });
      if (map) sheet.addEventListener('pointerdown',()=>{ toolbar.hidden=true; });
      sheet.addEventListener('paste',event=>{
        /// 接受从 Excel 复制的多行制表符分隔数据，单个值使用原生粘贴。
        const text=event.clipboardData?.getData('text/plain') || '';
        if (!/[\t\r\n]/.test(text)) return;
        event.preventDefault();
        const lines=text.replace(/\r\n|\r/g,'\n').replace(/\n$/,'').split('\n',rowLimit+1);
        const imported=lines.map(line=>{
          /// 地区和上一级地区可作为相邻列复制，最后一列始终是值。
          const values=line.split('\t',map&&column===0?4:seriesLimit+1);
          return map&&column===0&&values.length>=3?[values.slice(0,-1).join('/'),values.at(-1)]:values;
        });
        const width=Math.min(seriesLimit+1,Math.max(cells[0].length,column+Math.max(...imported.map(entry=>entry.length))));
        const height=Math.min(rowLimit+1,Math.max(cells.length,row+imported.length));
        for (let r=0;r<height;r++) {
          cells[r]??=[];
          for (let c=0;c<width;c++) {
            const pasted=imported[r-row]?.[c-column];
            cells[r][c]=(r||c) ? pasted?.slice(0,chartLimits.label) ?? cells[r][c] ?? '' : '';
          }
        }
        render();
        buttonState();
        updateMapStatus();
        if (map) onMapChange(chartData());
        focusCell();
      });
      render();
      buttonState();
      updateMapStatus();
      if (!map) focusCell();
    },
  };
  if (map) {
    showMapDataWindow(dataBody,options.setup);
    return null;
  }
  /// 在本应用的图表数据对话框中提交工作表修改。
  const result=await dialog(`${productName} 中的图表`,dataBody,options);
  if (!result) return null;
  /// 将确认的表格转换回统一图表模型，空白数值继续保持为空。
  return normalizeChartModel({...model,...chartData(),title:result.title,showLegend:Boolean(result.showLegend)});
}

/** @brief 关闭当前文档中的地图数据工作表，单元格更改已经应用。 */
export function dismissMapDataWindow() {
  /// 单独关闭工作表，保持正在使用的图表及文档选区。
  mapDataWindow?.remove();
  mapDataWindow=null;
}

/**
 * @brief 打开原生大小的非模态地图工作表，文档和图表功能区继续可用。
 * @param {string} body 工作表正文。
 * @param {Function} setup 设置表格的键盘和鼠标行为。
 */
function showMapDataWindow(body,setup) {
  /// 同一文档窗口一次显示一个浮动工作表，独立于其它对话框。
  dismissMapDataWindow();
  const sheet=document.createElement('section');
  sheet.className='word-map-data-window';
  sheet.setAttribute('role','dialog');
  /// 浮动工作表的可见标题与辅助技术名称描述同一个图表窗口。
  const windowTitle=`${productName} 中的图表`;
  sheet.setAttribute('aria-label',windowTitle);
  sheet.innerHTML=`<header><span>${h(windowTitle)} -</span><button type="button" aria-label="关闭"><svg viewBox="0 0 16 16" aria-hidden="true"><path d="m3.5 3.5 9 9m0-9-9 9" fill="none" stroke="currentColor"/></svg></button></header>
    <div class="word-map-workbook">${body}</div>`;
  document.body.appendChild(sheet);
  mapDataWindow=sheet;
  sheet.querySelector('header button').onclick=dismissMapDataWindow;
  sheet.addEventListener('keydown',event=>{
    /// Escape 首先收起工作表的右键操作，再关闭工作表本身。
    if (event.key==='Escape') {
      const menu=sheet.querySelector('.word-chart-data-toolbar');
      if (!menu.hidden) menu.hidden=true;
      else dismissMapDataWindow();
    }
    event.stopPropagation();
  });
  setup(sheet.querySelector('.word-map-workbook'));
  const title=sheet.querySelector('header');
  title.addEventListener('pointerdown',event=>{
    /// 标题栏支持拖动，限制范围使关闭按钮始终可触达。
    if (event.target.closest('button')||event.button!==0) return;
    title.setPointerCapture(event.pointerId);
    const origin=sheet.getBoundingClientRect(),x=event.clientX,y=event.clientY;
    title.onpointermove=move=>{
      sheet.style.margin='0';
      sheet.style.left=Math.max(0,Math.min(innerWidth-origin.width,origin.left+move.clientX-x))+'px';
      sheet.style.top=Math.max(0,Math.min(innerHeight-38,origin.top+move.clientY-y))+'px';
    };
    title.onlostpointercapture=()=>{ title.onpointermove=null; };
  });
}

/**
 * @brief 提供功能区图表命令，协调对象选区及数据事务。
 * @param {object} app 编辑器和界面上下文。
 * @returns {object} 图表命令集合。
 */
export function chartActions(app) {
  const selected=()=>{
    /// 仅修改当前文档中选定且可编辑的图表节点。
    const editor=app.editor;
    const {node,from}=editor.state.selection;
    return app.isEditable()&&node?.type.name==='wordChart'&&node.attrs.chartModel ? {editor,node,position:from} : null;
  };
  const apply=(selection,model,focus=true)=>{
    /// 对话框关闭时检查目标仍存在，然后原子更新显示数据及图表包。
    const {editor,node,position}=selection;
    if (!model || !app.isEditable() || app.editor!==editor || editor.state.doc.nodeAt(position)!==node) return;
    const next=editor.state.tr.setNodeMarkup(position,undefined,{...node.attrs,chartModel:model,chartPreview:model,nativeDrawing:null});
    if (focus||editor.state.selection.node===node) next.setSelection(NodeSelection.create(next.doc,position));
    editor.view.dispatch(next);
    if (focus) editor.view.focus();
  };
  const edit=async()=>{
    /// 应用数据之前保留图表选区，取消对话框时维持原来的图表。
    const target=selected();
    if (!target) return;
    const model=target.node.attrs.chartModel;
    if (model.type!=='map') { apply(target,await showChartData(model)); return; }
    const {editor,node}=target,objectId=node.attrs.objectId;
    await showChartData(model,values=>{
      /// 工作表和其它菜单可同时使用，以对象标识定位图表并保留最新外观。
      if (app.editor!==editor||!app.isEditable()) return;
      editor.state.doc.descendants((current,position)=>{
        if (current.attrs.objectId!==objectId||current.attrs.chartModel?.type!=='map') return;
        apply({editor,node:current,position},normalizeChartModel({...current.attrs.chartModel,...values}),false);
      });
    });
  };
  return {
    chart:async()=>{
      /// 选择图表类型后插入独立的图表对象，并立即显示其工作表。
      const editor=app.editor;
      if (!app.isEditable()) return;
      const model=await showChartTypes(null,app.state.prefs.recentChartTypes,app.state.prefs.chartTemplates);
      if (!model || !app.isEditable() || editor!==app.editor) return;
      const id=model.id;
      const objectId=crypto.randomUUID();
      if (!editor.chain().focus().insertContent({type:'wordChart',attrs:{
        objectId,objectName:'图表',width:552,height:324,chartModel:model,chartPreview:model,
      }}).run()) return;
      let position=null;
      editor.state.doc.descendants((node,pos)=>{
        if (node.attrs.objectId===objectId) position=pos;
      });
      if (position==null) return;
      editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc,position)).scrollIntoView());
      app.selectRibbonTab('chartDesign');
      app.state.prefs.recentChartTypes=[id,...(app.state.prefs.recentChartTypes||[]).filter(previous=>previous!==id)].slice(0,8);
      app.persistPreferences();
      await edit();
    },
    chartEditData:edit,
    /** @brief 在图表格式窗格中调节确实参与保存和预览的选项。 */
    chartFormatSettings:()=>{ if(selected()) app.openPane('chartFormat'); },
    /** @brief 切换正在设置格式的图表部分。 */
    chartFormatPart:key=>{
      if(!selected()||!Object.hasOwn(chartFormatParts,key)) return;
      /// 保留当前图表对象，仅切换右侧格式控件。
      app.state.chartFormatPart=key;
      app.updatePane();
    },
    /** @brief 提交格式窗格中的标题、底色或显示开关。 */
    chartFormatValue:value=>{
      const target=selected();
      if(!target) return;
      const separator=value.indexOf(',');
      const key=value.slice(0,separator),raw=value.slice(separator+1);
      const model=target.node.attrs.chartModel;
      /// 使用共享模型验证外观，让预览、打印和导出同步。
      if(!['background','title','showLegend','showGridlines','showDataLabels'].includes(key)) return;
      const next=['background','title'].includes(key)?raw:raw==='true';
      apply(target,normalizeChartModel({...model,[key]:next}),false);
      app.updatePane();
    },
    /** @brief 保留工作簿内容并恢复图表的默认样式。 */
    chartResetFormat:()=>{
      const target=selected();
      if(!target) return;
      /// 样式归位会重绘源数据，修改后的图表可以正常撤销。
      apply(target,normalizeChartModel({...target.node.attrs.chartModel,...chartStyles[1],style:1,palette:'office'}));
      app.updatePane();
    },
    /** @brief 按用户选中的本地 XLSX 刷新当前图表。 */
    refreshChartData:async()=>{
      const target=selected();
      if (!target) return;
      let updated=null;
      const result=await dialog('刷新数据','<label class="word-chart-workbook-choice">选择本地 Excel 工作簿 (XLSX)'+
        '<input type="file" accept=".xlsx" aria-label="选择本地 Excel 工作簿"></label><p data-workbook-status></p>',
        {className:'office-native-dialog',setup(form) {
          /// 读取第一张工作表的缓存值，链接和工作簿公式不会执行。
          const input=form.querySelector('input[type="file"]');
          const accept=form.querySelector('button[type="submit"]');
          const status=form.querySelector('[data-workbook-status]');
          accept.disabled=true;
          input.addEventListener('change',async()=>{
            updated=null;
            accept.disabled=true;
            const file=input.files[0];
            if(!file) return;
            try {
              if(file.size>12*1024*1024) throw new Error('工作簿文件过大。');
              const model=readWordChartWorkbook(new Uint8Array(await file.arrayBuffer()),target.node.attrs.chartModel);
              if(!model) throw new Error('工作簿需要有类别和数据系列。');
              if(!input.isConnected||input.files[0]!==file) return;
              updated=model;
              status.textContent=model.categories.length+' 个类别，'+model.series.length+' 个系列';
              accept.disabled=false;
            } catch(error) { if(input.isConnected) status.textContent=error.message; }
          });
        }});
      if(result&&updated) apply(target,updated);
    },
    /** @brief 将当前图表的格式加入本地模板库。 */
    saveChartTemplate:async()=>{
      const target=selected();
      if(!target) return;
      const model=target.node.attrs.chartModel;
      const result=await dialog('保存图表模板',field('模板名称(N)','templateName',model.title||'图表模板',{required:true}));
      if(!result||app.editor!==target.editor) return;
      const name=result.templateName.trim().slice(0,100);
      if(!name) return;
      /// 保存样式和类型，模板以默认示例值初始化，避免携带原文档数据。
      const sample=sampleChartModel(model.id);
      const template=normalizeChartModel({...model,categories:sample.categories,series:sample.series,totals:sample.totals});
      const saved=app.state.prefs.chartTemplates||[];
      app.state.prefs.chartTemplates=[{name,model:template},...saved.filter(item=>item.name!==name)].slice(0,20);
      app.persistPreferences();
      app.notify('已保存图表模板。');
    },
    /** @brief 打开当前图表的系列和数据区域。 */
    selectChartData:edit,
    /** @brief 从图表样式和配色图库应用当前选择。 */
    chartStyle:key=>{
      /// 样式预设只改变外观，数据和坐标轴绑定沿用当前序列。
      const target=selected();
      if (target&&Object.hasOwn(chartStyles,key)) apply(target,normalizeChartModel({...target.node.attrs.chartModel,...chartStyles[key],style:Number(key)}));
    },
    /** @brief 应用快速布局中标记的图表元素。 */
    chartQuickLayout:key=>{
      /// 快速布局的预览与应用共享同一组设置。
      const target=selected();
      if (target&&Object.hasOwn(chartLayouts,key)) apply(target,normalizeChartModel({...target.node.attrs.chartModel,...chartLayouts[key][1]}));
    },
    /** @brief 切换当前图表的系列色板。 */
    chartPalette:key=>{
      /// 颜色切换保留图表数据和其它格式。
      const target=selected();
      if (target&&Object.hasOwn(chartPalettes,key)) apply(target,normalizeChartModel({...target.node.attrs.chartModel,palette:key}));
    },
    chartChangeType:async()=>{
      /// 图表类型切换沿用现有数据区，并保留类型相关的格式选项。
      const target=selected();
      if (!target) return;
      const current=target.node.attrs.chartModel;
      const next=await showChartTypes(current,app.state.prefs.recentChartTypes,app.state.prefs.chartTemplates);
      if (next) apply(target,next);
    },
    /** @brief 打开地图数据系列的真实格式选项。 */
    chartMapSettings:async()=>{
      /// 在保留现有系列数据的情况下应用投影、范围、标签和色阶。
      const target=selected();
      const model=target?.node.attrs.chartModel;
      if (model?.type!=='map') return;
      const options=model.mapFormat;
      const result=await dialog('设置数据系列格式',`<fieldset class="office-fieldset"><legend>系列选项</legend>
        ${field('地图投影','projection',options.projection,{options:mapProjections})}
        ${field('地图区域','area',options.area,{options:mapAreas})}
        ${field('地图标签','labels',options.labels,{options:mapLabelModes})}
        </fieldset><fieldset class="office-fieldset"><legend>系列颜色</legend>
        ${field('填色方式','scale',options.scale,{options:[['sequential','连续（两种颜色）'],['diverging','相异（三种颜色）']]})}
        </fieldset>`,{className:'office-native-dialog word-map-format-dialog'});
      /// 配置系列时保留已设置的标题、图例和数据标签位置。
      if (result) apply(target,normalizeChartModel({...model,mapFormat:{...options,...result}}));
    },
    /** @brief 在地图的自动标签和隐藏标签状态之间切换。 */
    chartMapLabel:()=>{
      /// 图表系列格式与功能区菜单共用同一份地图标签状态。
      const target=selected();
      const model=target?.node.attrs.chartModel;
      if (model?.type==='map') apply(target,normalizeChartModel({...model,mapFormat:{...model.mapFormat,labels:model.mapFormat.labels==='none'?'auto':'none'}}));
    },
    /** @brief 从地图元素的级联菜单添加、移动或移除元素。 */
    chartMapElement:choice=>{
      /// 同时更新显示标志和对应位置，使保存、重开和绘制保持一致。
      const target=selected(),model=target?.node.attrs.chartModel;
      if (model?.type!=='map') return;
      const [element,position]=choice.split(':');
      if (!mapElementMenus[element]?.choices.some(([id])=>id===position)) return;
      const visible=position!=='none';
      const mapFormat={...model.mapFormat};
      const next={...model,mapFormat};
      if (element==='title') {
        next.title=visible?model.title||'图表标题':'';
        mapFormat.titleOverlay=position==='overlay';
      } else if (element==='labels') next.showDataLabels=visible;
      else if (element==='legend') {
        next.showLegend=visible;
        if (visible) mapFormat.legendPosition=position;
      }
      apply(target,normalizeChartModel(next));
    },
    /** @brief 打开着色地图单个图表元素的属性。 */
    chartMapElementOptions:async element=>{
      /// 属性窗口沿用当前图表的数值，确认时只写入所设置的元素。
      const target=selected(),model=target?.node.attrs.chartModel;
      if (model?.type!=='map'||!Object.hasOwn(mapElementMenus,element)) return;
      const format=model.mapFormat;
      const panels={
        title:['设置图表标题格式',field('图表标题','title',model.title||'图表标题')+checkbox('居中覆盖','titleOverlay',format.titleOverlay)],
        labels:['设置数据标签格式',checkbox('显示数据标签','showDataLabels',model.showDataLabels)+field('标签包含','labelContent',format.labelContent,{options:mapLabelContents})],
        legend:['设置图例格式',checkbox('显示图例','showLegend',model.showLegend)+field('图例位置','legendPosition',format.legendPosition,{options:mapLegendPositions})+checkbox('覆盖图表','legendOverlay',format.legendOverlay)],
      };
      const [title,body]=panels[element];
      const result=await dialog(title,body,{className:'office-native-dialog word-map-format-dialog'});
      if (!result) return;
      const next={...model,mapFormat:{...format}};
      if (element==='title') Object.assign(next,{title:result.title,mapFormat:{...format,titleOverlay:Boolean(result.titleOverlay)}});
      else if (element==='labels') Object.assign(next,{showDataLabels:Boolean(result.showDataLabels),mapFormat:{...format,labelContent:result.labelContent}});
      else Object.assign(next,{showLegend:Boolean(result.showLegend),mapFormat:{...format,legendPosition:result.legendPosition,legendOverlay:Boolean(result.legendOverlay)}});
      apply(target,normalizeChartModel(next));
    },
    chartSwitchRows:()=>{
      /// 调换横轴与系列，检查转置后的数据是否适合工作表编辑器。
      const target=selected();
      if (!target) return;
      const model=target.node.attrs.chartModel;
      if (model.type==='map') return;
      if (model.categories.length>chartLimits.series) { app.notify('当前类别数量超出可互换的系列数。'); return; }
      apply(target,normalizeChartModel({...model,categories:model.series.map(entry=>entry.name),series:model.categories.map((label,index)=>({
        name:label,values:model.series.map(entry=>entry.values[index]),
      }))}));
    },
    chartElement:key=>{
      /// 按图表元素切换标题、数据标签、网格线和图例。
      const target=selected();
      if (!target) return;
      const model=target.node.attrs.chartModel;
      if (key==='legend') apply(target,{...model,showLegend:!model.showLegend});
      if (key==='dataLabels') apply(target,{...model,showDataLabels:!model.showDataLabels});
      if (key==='gridlines') apply(target,{...model,showGridlines:!model.showGridlines});
      if (key==='title') apply(target,{...model,title:model.title?'':'图表标题'});
    },
  };
}

/** @brief 图表格式窗格可以独立选中的五类可编辑对象。 */
export const chartFormatParts={area:'图表区',title:'图表标题',legend:'图例',grid:'网格线',labels:'数据标签'};

/**
 * @brief 为当前原生图表绘制可直接应用的右侧格式窗格。
 * @param {object} app 当前窗格和选区状态。
 * @returns {string} 颜色、文字或显示切换控件。
 */
export function chartFormatPane(app) {
  const model=app.editor?.state.selection.node?.attrs.chartModel;
  if(!model) return '<p>请选择一个可编辑图表。</p>';
  const part=Object.hasOwn(chartFormatParts,app.state.chartFormatPart)?app.state.chartFormatPart:'area';
  const command=' data-change="chartFormatValue" data-chart-format-field="';
  /** @brief 将选中的图表属性直接绑定到预览和保存模型。 */
  const toggle=(key,label)=>'<label class="word-chart-format-line"><input type="checkbox"'+command+key+'"'+
    (model[key]?' checked':'')+'>'+label+'</label>';
  /// 格式目标采用与功能区相同的列表，保留当前对象选区。
  const parts='<label class="word-chart-format-line">当前所选内容<select data-change="chartFormatPart">'+
    Object.entries(chartFormatParts).map(([key,title])=>option(title,key,key===part)).join('')+'</select></label>';
  const controls={
    area:'<label class="word-chart-format-line">填充颜色<input type="color"'+command+'background" value="'+h(model.background)+'"></label>',
    title:'<label class="word-chart-format-line">标题<input type="text"'+command+'title" value="'+h(model.title)+'"></label>',
    legend:toggle('showLegend','显示图例'),
    grid:toggle('showGridlines','显示主要网格线'),
    labels:toggle('showDataLabels','显示数据标签'),
  };
  return '<div class="word-chart-format-pane">'+parts+'<details open><summary>'+chartFormatParts[part]+'</summary>'+controls[part]+'</details></div>';
}
