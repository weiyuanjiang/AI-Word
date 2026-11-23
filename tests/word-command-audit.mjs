/** @file word-command-audit.mjs
 *  @brief 审核功能区菜单、表设计、索引、引文及实际邮件合并打印流程。
 */
import {strict as assert} from 'node:assert';
import {mkdtemp,readFile,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {_electron as electron} from 'playwright-core';
import {mergeDocuments} from '../src/merge.js';

/** @brief 所有文档、图片和配置均放入本次测试独立目录。 */
const folder=await mkdtemp(join(tmpdir(),'word-command-audit-'));
const filename=join(folder,'表设计与引用.docx');
const pdf=join(folder,'导出验证.pdf');
const upload=join(folder,'样本.png');
/** @brief 用随应用发布的 PNG 验证本机图片导入。 */
await writeFile(upload,await readFile(new URL('../public/ai-word-icon-32.png',import.meta.url)));
const profile=join(folder,'profile');
const application=await electron.launch({args:['.',`--user-data-dir=${profile}`,'--force-device-scale-factor=1.5']});
const page=await application.firstWindow();
const menus=new Set(),tabs=new Set(),errors=[];
page.on('pageerror',error=>errors.push(error.message));
page.setDefaultTimeout(10000);
const body=page.locator('#editor .document');
const root=page.locator('#dialog[open]');

/**
 * @brief 根据实际上下文切换功能区选项卡。
 * @param {string} key 选项卡数据标识。
 */
async function tab(key) {
  /// 等到相应标签可见，再确认命令区域已切换到该选项卡。
  await page.locator(`#tabs [data-arg="${key}"]`).click();
  await page.locator(`#ribbon[data-ribbon-tab="${key}"]`).waitFor();
  tabs.add(key);
}

/** @brief 确认当前最上层应用对话框。 */
async function accept() {
  /// 使用界面中的真实提交按钮。
  await root.locator('button[type="submit"]').click();
}

/**
 * @brief 检查展开菜单的可达性，并递归检查展开的级联。
 * @param {import('playwright-core').Locator} popup 当前浮层。
 * @param {string} type 菜单标识。
 */
async function checkPopup(popup,type) {
  /// 验证浮层中存在可供后续操作的有意义控件和可见区域。
  await popup.waitFor();
  const controls=await popup.locator('button,input,select,[role="option"]').count();
  assert.ok(controls>0,`菜单 ${type} 缺少控件`);
  const rect=await popup.boundingBox();
  const viewport=await page.evaluate(()=>({width:innerWidth,height:innerHeight}));
  assert.ok(rect.x>=0&&rect.y>=0&&rect.x+rect.width<=viewport.width+1&&rect.y+rect.height<=viewport.height+1,`菜单 ${type} 超出窗口`);
  if (menus.has(type)) return;
  menus.add(type);
  const entries=await popup.locator('button[data-menu]:not(:disabled)').evaluateAll(items=>[...new Set(items.map(button=>button.dataset.menu))]);
  for (const entry of entries) {
    if (menus.has(entry)) continue;
    await popup.locator(`button[data-menu="${entry}"]`).first().click();
    await checkPopup(page.locator(`.popup-flyout[data-popup="${entry}"]:visible`),entry);
  }
}

/**
 * @brief 打开并检查当前功能区的所有可用下拉菜单。
 * @param {string} key 当前选项卡。
 */
async function auditMenus(key) {
  /// 克隆菜单标识以避开渲染更新，逐次验证浮层内容及桌面范围。
  await tab(key);
  const types=await page.locator('#ribbon button[data-menu]:not(:disabled)').evaluateAll(items=>
    [...new Set(items.map(button=>button.dataset.menu))]);
  for (const type of types) {
    const trigger=page.locator(`#ribbon button[data-menu="${type}"]:not(:disabled):visible`).first();
    if (!await trigger.count()) continue;
    await trigger.click();
    const popup=page.locator(`#popup[data-popup="${type}"]:visible`);
    await checkPopup(popup,type);
    /// 由主按钮接收 Escape，完整收起根菜单和它的级联分支。
    if (await page.locator('.popup-flyout:visible').count()) await trigger.focus();
    await page.keyboard.press('Escape');
    await popup.waitFor({state:'hidden'});
  }
}

/** @brief 关闭测试文档，随后在同一窗口新建其他用例。 */
async function closeDocument() {
  /// 系统消息框由测试配置确认丢弃临时内容。
  await page.locator('#tabs [data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="new"][data-arg="0"]').first().waitFor();
}

try {
  /// 测试入口仍经过应用主进程和渲染器，系统文件选择使用临时样本。
  await application.evaluate(({dialog},files)=>{
    dialog.showSaveDialog=async(_window,options)=>({canceled:false,filePath:options.title==='发布为 PDF'?files.pdf:files.filename});
    dialog.showOpenDialog=async(_window,options)=>({canceled:false,filePaths:[
      options.title==='插入图片'?files.upload:files.filename,
    ]});
    dialog.showMessageBox=async()=>({response:1});
  },{filename,upload,pdf});
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await body.fill('质量控制是索引条目。质量控制需要复核。');
  /// 验证高密度屏幕上的图标，以及查找主按钮与箭头各自的操作。
  await application.evaluate(({BrowserWindow})=>BrowserWindow.getAllWindows()[0].setSize(1180,660));
  await page.locator('.style-collapsed').waitFor();
  for (const [command,image] of [
    ['[data-menu="styles"]:visible','QuickStylesGallery'],
    ['[data-menu="editing"]','NavigationPaneFind'],
    ['[data-action="proof"]','Editor'],
  ]) {
    const glyph=page.locator(`#ribbon ${command} svg[data-office-image="${image}"]`);
    assert.equal(await glyph.getAttribute('viewBox'),'0 0 32 32');
    assert.equal(await glyph.evaluate(element=>getComputedStyle(element).width),'32px');
  }
  /// 离线发行版只提供本地编辑器，不在开始选项卡显示联机听写。
  assert.equal(await page.locator('#ribbon [data-action="dictate"]').count(),0);
  await page.locator('#ribbon [data-menu="editing"]').click();
  await page.locator('#popup [data-menu="search"]').click();
  await page.locator('.popup-flyout [data-action="findDialog"]').click();
  await root.waitFor();
  await page.keyboard.press('Escape');
  await root.waitFor({state:'hidden'});
  await page.locator('#ribbon [data-menu="editing"]').click();
  await page.locator('#popup [data-action="find"]').click();
  await page.locator('#navigation-search').waitFor();

  /// 应用原生字符样式并建立本地自定义样式。
  await page.locator('#navigation [data-action="closeNav"]').click();
  await body.press('Control+A');
  await page.locator('#ribbon [data-menu="styles"]:visible').click();
  assert.equal(await page.locator('#popup .word-quick-style-grid .style-card').count(),16);
  await page.locator('#popup [data-arg="bookTitle"]').click();
  await body.locator('[data-word-run-style="BookTitle"]').waitFor();
  await page.locator('#ribbon [data-menu="styles"]:visible').click();
  await page.locator('#popup [data-action="newQuickStyle"]').click();
  await root.locator('[name="value"]').fill('核验样式');
  await accept();
  const own=body.locator('[data-word-style^="WordStyle"]');
  await own.waitFor();
  assert.match(await own.textContent(),/质量控制是索引条目/);
  await body.press('Control+End');
  await body.press('Enter');
  await page.locator('#ribbon [data-menu="styles"]:visible').click();
  await page.locator('#popup [data-arg="normal"]').click();
  for (const key of ['home','insert','design','layout','references','mailings','review','view','help']) await auditMenus(key);

  /// 表格样式改变实际的单元格，独立保存标题行、镶边和直接底纹。
  await tab('insert');
  await page.locator('#ribbon [data-menu="insertTable"]').click();
  await page.locator('#popup [data-action="insertGrid"][data-arg="3,3"]').click();
  await auditMenus('table');
  await auditMenus('tableDesign');
  await page.locator('#ribbon [data-menu="tableStyles"]').click();
  assert.equal(await page.locator('#popup .word-table-style-tile svg').count(),105);
  await page.locator('#popup .word-table-style-tile').first().focus();
  await page.keyboard.press('ArrowDown');
  assert.equal(await page.locator('#popup .word-table-style-tile:focus').getAttribute('data-arg'),'GridTable1Light');
  await page.locator('#popup [data-action="tableStyle"][data-arg="GridTable4-Accent1"]').click();
  const table=body.locator('table').first();
  const header=table.locator('tr').first().locator('td').first();
  const headerFill=await header.evaluate(cell=>getComputedStyle(cell).backgroundColor);
  assert.notEqual(headerFill,'rgba(0, 0, 0, 0)',await table.evaluate(element=>JSON.stringify({
    attrs:Array.from(element.attributes,item=>[item.name,item.value]),
    header:getComputedStyle(element.rows[0].cells[0]).getPropertyValue('--word-styled-cell-fill').trim(),
  })));
  await page.locator('[data-action="tableLook"][data-arg="firstRow"]').uncheck();
  assert.notEqual(await header.evaluate(cell=>getComputedStyle(cell).backgroundColor),headerFill);
  await page.locator('[data-action="tableLook"][data-arg="firstRow"]').check();
  assert.equal(await header.evaluate(cell=>getComputedStyle(cell).backgroundColor),headerFill);
  assert.equal(await table.locator('[data-word-repeat-header="true"]').count(),0);

  /// 生成真正的 XE 和 TA 域，生成后的目录引用这些标记而非书签。
  await body.press('Control+End');
  await body.press('Enter');
  await page.keyboard.insertText('质量控制');
  await body.press('Shift+Home');
  await tab('references');
  await page.locator('#ribbon [data-action="markIndexEntry"]').click();
  await root.locator('[name="sub"]').fill('验收');
  await root.locator('[data-reference-all]').click();
  await body.locator('[data-word-reference-mark="true"]').first().waitFor({state:'attached'});
  assert.ok(await body.locator('[data-word-field^="XE "]').count()>=1);
  await body.press('Control+End');
  await body.press('Enter');
  await page.locator('#ribbon [data-action="insertIndex"]:not([data-arg])').click();
  await body.locator('[data-word-field="INDEX"]').waitFor();
  assert.match(await body.locator('[data-word-field="INDEX"]').textContent(),/质量控制.*验收/);
  await body.press('Control+End');
  await body.press('Enter');
  await page.keyboard.insertText('本地条例第十二条');
  await body.press('Shift+Home');
  await page.locator('#ribbon [data-action="markCitation"]').click();
  await root.locator('[name="category"]').selectOption('2');
  await accept();
  await body.locator('[data-word-field^="TA "]').waitFor({state:'attached'});
  await body.press('Control+End');
  await body.press('Enter');
  await page.locator('#ribbon [data-action="insertAuthorities"]:not([data-arg])').click();
  await root.locator('[name="category"]').selectOption('2');
  await accept();
  await body.locator('[data-word-field^="TOA "]').waitFor();
  assert.match(await body.locator('[data-word-field^="TOA "]').textContent(),/本地条例第十二条/);
  await body.press('F12');
  await page.waitForFunction(()=>document.title.includes('表设计与引用'));
  const parts=unzipSync(await readFile(filename));
  const document=strFromU8(parts['word/document.xml']),styles=strFromU8(parts['word/styles.xml']);
  /// 同时核对样式部件以及正文引用，保证在其它 Word 客户端可读。
  assert.match(styles,/<w:name w:val="核验样式"/);
  assert.match(document,/<w:rStyle w:val="BookTitle"/);
  assert.match(document,/<w:tblStyle w:val="GridTable4-Accent1"\/>/);
  assert.match(document,/<w:tblLook[^>]+w:firstRow="1"/);
  assert.match(styles,/<w:tblStylePr w:type="band1Horz">/);
  assert.match(document,/<w:fldChar w:fldCharType="begin"\/><\/w:r><w:r><w:instrText xml:space="preserve"> XE /);
  assert.match(document,/\bXE /);
  assert.match(document,/\bTA /);
  assert.match(document,/<w:fldSimple w:instr=" INDEX "/);
  assert.match(document,/<w:fldSimple w:instr=" TOA /);
  await closeDocument();
  await page.keyboard.press('Control+F12');
  await table.waitFor();
  assert.equal(await header.evaluate(cell=>getComputedStyle(cell).backgroundColor),headerFill);
  assert.match(await body.locator('[data-word-field="INDEX"]').textContent(),/验收/);
  await tab('references');
  await page.locator('#ribbon [data-action="insertIndex"][data-arg="update"]').click();
  assert.equal(await body.locator('[data-word-field="INDEX"]').count(),1);
  assert.equal(await body.locator('[data-word-field^="TA "]').count(),1);
  assert.match(await body.locator('[data-word-field^="TOA "]').textContent(),/本地条例第十二条/);

  /// 当前记录打印的窗口使用数据源中的原编号，且打印命令仍由用户触发。
  await closeDocument();
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await tab('mailings');
  await page.locator('[data-menu="mergeRecipients"]').click();
  await page.locator('#popup [data-action="newRecipients"]').click();
  /// 原生地址网格保留字段和记录，也是打印测试的正式输入入口。
  await root.locator('[data-address-row="0"][data-address-column="1"]').fill('甲');
  await root.locator('[data-address-row="0"][data-address-column="4"]').fill('北京');
  await root.locator('[data-address-action="add"]').click();
  await root.locator('[data-address-row="1"][data-address-column="1"]').fill('乙');
  await root.locator('[data-address-row="1"][data-address-column="4"]').fill('上海');
  await accept();
  await auditMenus('mailings');
  await page.locator('#ribbon [data-menu="mergeRules"]').click();
  await page.locator('#popup [data-action="recordNumber"]').click();
  await page.locator('#ribbon [data-action="mergeNavigate"][data-arg="last"]').click();
  await page.locator('#ribbon [data-menu="mergeFinish"]').click();
  await page.locator('#popup [data-action="printMerge"]').click();
  await root.locator('[name="selection"][value="current"]').check();
  const [output]=await Promise.all([application.waitForEvent('window'),accept()]);
  output.on('pageerror',error=>errors.push(error.message));
  await output.locator('[data-action="print"]:visible').first().waitFor();
  await output.locator('#backstage-preview canvas').first().waitFor({timeout:20000});
  assert.equal((await output.locator('#editor .document').textContent()).trim(),'2');
  await output.close();

  /// 用实际插入对象覆盖图片、形状、图表、SmartArt 和页眉页脚选项卡。
  await closeDocument();
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await tab('insert');
  await page.locator('#ribbon [data-menu="pictures"]').click();
  await page.locator('#popup [data-action="picture"]').click();
  await body.locator('img[data-word-object="image"], [data-word-object="image"]').first().click();
  await auditMenus('picture');
  await tab('insert');
  await page.locator('#ribbon [data-menu="textBox"]').click();
  await page.locator('#popup [data-action="textBox"]').first().click();
  await root.locator('.word-text-box-editor .tiptap').fill('文本框测试');
  await accept();
  await body.locator('[data-word-object="wordTextBox"] .word-object-frame').first().waitFor();
  await auditMenus('shapeFormat');
  await body.press('Control+End');
  await body.press('Enter');
  await tab('insert');
  await page.locator('#ribbon [data-action="chart"]').click();
  await accept();
  await root.locator('.word-chart-sheet').waitFor();
  await accept();
  await body.locator('[data-word-object="wordChart"]').first().click();
  await auditMenus('chartDesign');
  await auditMenus('chartFormat');

  /// 验证 SmartArt 的选择对话框和两个包含对象命令的选项卡。
  await body.press('Control+End');
  await body.press('Enter');
  await tab('insert');
  await page.locator('#ribbon [data-action="diagram"]').click();
  await accept();
  await body.locator('[data-word-object="wordSmartArt"]').first().waitFor();
  await auditMenus('smartArtDesign');
  await auditMenus('smartArtFormat');
  await tab('insert');
  await page.locator('#ribbon [data-menu="headers"]').click();
  await page.locator('#popup [data-action="header"]').click();
  await auditMenus('headerFooter');
  await page.locator('#story-text').fill('页眉测试');
  await page.locator('#ribbon [data-action="endStory"]').click();

  /// 通过正式选项开启开发工具，验证本地宏录制及菜单中的运行状态。
  await page.locator('#tabs [data-arg="file"]').click();
  await page.locator('[data-action="options"]:visible').click();
  await root.locator('.option-list').getByRole('button',{name:'自定义功能区',exact:true}).click();
  await root.locator('[name="developer"]').check();
  await accept();
  await auditMenus('developer');
  await body.press('Control+End');
  await body.press('Enter');
  await page.locator('#ribbon [data-action="macroRecord"]').click();
  await root.locator('[name="name"]').fill('录制验证');
  await accept();
  await page.waitForFunction(()=>document.activeElement===document.querySelector('#editor .document'));
  await page.keyboard.insertText('可重放内容');
  await page.locator('#ribbon [data-action="macroStop"]').click();
  await page.locator('#ribbon [data-action="macroList"]').click();
  await root.locator('[name="macro"] option').filter({hasText:'录制验证'}).waitFor({state:'attached'});
  await root.locator('[data-macro-operation="run"]').click();
  await page.waitForFunction(()=>document.querySelector('#editor .document')?.textContent.includes('可重放内容可重放内容'));

  /// 检查文件页、自定义选项、实际 PDF 导出和打印预览的入口。
  await page.locator('#tabs [data-arg="file"]').click();
  /// 文件页面提供本地存取、打印和导出。
  const filePages=['home','new','open','info','saveAs','print','export','account'];
  for (const key of filePages) {
    await page.locator(`#backstage .backstage-nav [data-arg="${key}"]`).click();
    await page.locator(`#backstage .office-${key}-panel`).waitFor();
  }
  await page.locator('#backstage .backstage-nav [data-arg="export"]').click();
  await page.locator('#backstage [data-action="exportPdf"]').click();
  await page.getByText('已发布为 PDF。',{exact:true}).waitFor({timeout:20000});
  assert.equal((await readFile(pdf)).subarray(0,5).toString(),'%PDF-');
  await page.locator('#backstage [data-action="options"]').click();
  const optionPages=await root.locator('.option-list button').allTextContents();
  const editingPages=optionPages.filter(label=>label!=='信任中心');
  for (const label of editingPages) {
    await root.locator('.option-list').getByRole('button',{name:label,exact:true}).click();
    assert.ok(await root.locator('.option-body .options-section,.option-body input').count(),label);
  }
  await accept();

  /// 保持合并域的直接文字格式，包括前导零等原文。
  const merged=mergeDocuments({title:'格式',notes:[],content:{type:'doc',content:[{type:'paragraph',content:[
    {type:'mergeField',attrs:{name:'编号'},marks:[{type:'bold'}]},
  ]}]}},[{编号:'001'}],1);
  assert.deepEqual(merged.content.content[0].content[0],{type:'text',text:'001',marks:[{type:'bold'}]});
  assert.deepEqual(errors,[]);
  console.log('功能区审核通过',`选项卡 ${tabs.size}，下拉菜单 ${menus.size}，文件页 ${filePages.length}，选项页 ${editingPages.length}`,filename);
} finally {
  /// 关闭独立测试实例，测试文件可供下一轮检查。
  await application.close();
}
