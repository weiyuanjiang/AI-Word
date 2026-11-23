/**
 * @file word-design-layout-ui.mjs
 * @brief 验证标题栏命令、主题及页面设置能实际修改本机文件并在重新打开时恢复。
 */
import { strict as assert } from 'node:assert';
import { access, mkdtemp, readFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { _electron as electron } from 'playwright-core';

/** @brief 文档改名和设计文件导出使用本次运行独有的本机目录。 */
const folder=await mkdtemp(join(tmpdir(),'word-design-layout-ui-'));
const paths={
  first:join(folder,'本地主题.docx'),renamed:join(folder,'本地版式.docx'),theme:join(folder,'本地主题.thmx'),
  template:join(folder,'本地样式集.dotx'),original:process.argv[2]||'',
};
const application=await electron.launch({args:['.',`--user-data-dir=${join(folder,'profile')}`,'--force-device-scale-factor=1.5']});
const page=await application.firstWindow();
const body=page.locator('#editor .document');
const popup=page.locator('#popup:visible');
const modal=page.locator('#dialog[open]');
const errors=[];
page.on('pageerror',error=>errors.push(error.message));
page.setDefaultTimeout(9000);

/**
 * @brief 切换实际功能区并等待对应控件可用。
 * @param {string} name 功能区标识。
 */
async function tab(name) {
  /// 通过选项卡按钮进入匹配的面板。
  await page.locator(`#tabs [data-arg="${name}"]`).click();
  await page.locator(`#ribbon[data-ribbon-tab="${name}"]`).waitFor();
}

/**
 * @brief 展开定位到指定功能的菜单。
 * @param {string} name 菜单标识。
 * @param {string} [scope] 菜单按钮所在区域。
 */
async function openMenu(name,scope='#ribbon') {
  /// 双重检查触发按钮和显示的菜单，防止操作落入前次浮层。
  await page.locator(`${scope} button[data-menu="${name}"]:visible`).first().click();
  await page.locator(`#popup[data-popup="${name}"]:visible`).waitFor();
}

/**
 * @brief 点击已打开菜单中的真实操作按钮。
 * @param {string} action 菜单命令。
 * @param {string} [arg] 命令参数。
 */
async function pick(action,arg) {
  /// 同一命令有多个预设时按数据属性定位选中项。
  const value=arg===undefined?'':`[data-arg="${arg}"]`;
  await popup.locator(`button[data-action="${action}"]${value}`).click();
}

/** @brief 提交 Word 样式的对话框并等待关闭。 */
async function accept() {
  /// 点击可见按钮以运行约束校验、保存与关闭监听器。
  await modal.locator('button[type="submit"]').click();
  await modal.waitFor({state:'hidden'});
}

/**
 * @brief 等待应用以原子方式落盘指定文件。
 * @param {string} filename 本机文件路径。
 * @returns {Promise<object>} 解开的 Office 部件。
 */
async function readOfficePackage(filename) {
  /// 等待主进程处理系统文件选择结果，读不到文件时保持原始错误。
  let lastError;
  for (let attempt=0;attempt<25;attempt++) {
    try { return unzipSync(new Uint8Array(await readFile(filename))); }
    catch (error) { lastError=error; await new Promise(resolve=>setTimeout(resolve,80)); }
  }
  throw lastError;
}

try {
  /// 仅替换系统文件选择与所在文件夹定位，保留项目的全部 IPC、编辑及保存逻辑。
  await application.evaluate(({BrowserWindow,dialog,shell},files)=>{
    BrowserWindow.getAllWindows()[0].setSize(1540,880);
    dialog.showSaveDialog=async(_window,options)=>({canceled:false,filePath:
      options.title==='保存当前主题'?files.theme:options.title==='另存为新样式集'?files.template:files.first});
    dialog.showOpenDialog=async(_window,options)=>({canceled:false,filePaths:[
      options.title==='浏览主题'?(files.original||files.theme):files.renamed,
    ]});
    /// 测试失败时仅清理独立窗口中的临时文档。
    dialog.showMessageBox=async()=>({response:1});
    shell.showItemInFolder=name=>{globalThis.observedDesignFile=name;};
  },paths);
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await page.locator('#doc-title').waitFor();
  assert.equal(await page.locator('[data-menu="share"],[data-action="dictate"]').count(),0);
  assert.match(await page.locator('#tabs').innerText(),/设计.*布局/s);

  /// 快速访问命令的选择、移动和撤消都通过功能区界面触发。
  await openMenu('quick','#quick-access');
  await pick('quickSetting','quickNew');
  await page.locator('#quick-new:visible').waitFor();
  await openMenu('quick','#quick-access');
  await pick('quickPlacement');
  await page.locator('#quick-access-below #quick-access').waitFor();
  await body.fill('临时撤消文字');
  await openMenu('undoHistory','#quick-access');
  await pick('undoSteps','1');
  assert.equal(await body.textContent(),'');
  await openMenu('quick','#quick-access');
  await pick('quickPlacement');
  await page.locator('.titlebar #quick-access').waitFor();

  /// 文件名输入更新系统文件，位置按钮使用改名后的实际路径。
  await body.fill('internationalization DOCUMENT 示例');
  await page.locator('#quick-save').click();
  await readOfficePackage(paths.first);
  await page.locator('#doc-title-state:visible').waitFor();
  await page.locator('#doc-title').click();
  await page.locator('#word-title-name').fill('本地版式');
  await page.locator('#word-title-name').press('Enter');
  await page.waitForFunction(()=>document.title.includes('本地版式'));
  await readOfficePackage(paths.renamed);
  await assert.rejects(access(paths.first),{code:'ENOENT'});
  await page.locator('#doc-title').click();
  await popup.locator('#word-title-location').click();
  assert.equal(await application.evaluate(()=>globalThis.observedDesignFile),paths.renamed);

  /// 选取样式集、自定义颜色与字体，并查看实际编辑器的主题。
  await tab('design');
  /// 应用内置主题创建独立撤消记录，并在重做时恢复图库选中状态。
  await openMenu('themes');
  const themeChoice=popup.locator('.word-theme-tile[aria-pressed="false"]').first();
  const chosenTheme=await themeChoice.getAttribute('data-arg');
  await themeChoice.click();
  await page.locator('#quick-undo [data-action="undo"]').click();
  await openMenu('themes');
  assert.equal(await popup.locator(`[data-arg="${chosenTheme}"]`).getAttribute('aria-pressed'),'false');
  await page.keyboard.press('Escape');
  await page.locator('#quick-access [data-action="redo"]').click();
  await openMenu('themes');
  assert.equal(await popup.locator(`[data-arg="${chosenTheme}"]`).getAttribute('aria-pressed'),'true');
  await page.keyboard.press('Escape');
  await page.locator('#quick-undo [data-action="undo"]').click();
  await openMenu('wordStyleSets');
  assert.ok(await popup.locator('.word-style-set-tile').count()>=18);
  await popup.locator('button[data-arg^="wordStyleSet,"]:not([data-arg$=",document"])').first().click();
  await openMenu('themeColors');
  await pick('customThemeColors');
  await modal.locator('[name="name"]').fill('核验配色');
  await modal.locator('[name="color4"]').fill('#1a7db1');
  assert.equal(await modal.locator('.word-color-preview').evaluate(element=>element.style.getPropertyValue('--word-color-4')),'#1a7db1');
  await accept();
  await openMenu('themeColors');
  assert.equal(await popup.locator('[data-arg="themeColors,custom:0"]').getAttribute('aria-pressed'),'true');
  await page.keyboard.press('Escape');
  await openMenu('themeFonts');
  await pick('customThemeFonts');
  await modal.locator('[name="name"]').fill('核验字体');
  await modal.locator('[name="majorLatin"]').fill('Cambria');
  await modal.locator('[name="minorLatin"]').fill('Arial');
  await modal.locator('[name="majorChinese"]').fill('宋体');
  await modal.locator('[name="minorChinese"]').fill('微软雅黑');
  await accept();
  await page.waitForFunction(()=>getComputedStyle(document.querySelector('#editor .document')).fontFamily.includes('Arial'));
  await openMenu('themeEffects');
  assert.equal(await popup.locator('.word-theme-effect-tile').count(),15);
  await pick('designPreset','themeEffects,Reflection');
  await openMenu('documentSpacing');
  await pick('customDocumentSpacing');
  await modal.locator('[name="before"]').fill('4');
  await modal.locator('[name="after"]').fill('14');
  await modal.locator('[name="line"]').fill('1.5');
  /// 默认字号同步到正文和开始功能区，西文字体以文档为范围保存。
  await modal.locator('[name="latin"]').fill('Arial');
  await modal.locator('[name="size"]').fill('12');
  await accept();
  await page.waitForFunction(()=>Math.abs(parseFloat(getComputedStyle(document.querySelector('#editor .document p')).marginBottom)-14*4/3)<.1);
  await page.waitForFunction(()=>getComputedStyle(document.querySelector('#editor .document p')).fontSize==='16px');

  /// 主题文件和样式模板由应用写出，读取原生部件并检查格式。
  await openMenu('themes');
  /// 纵向滚动时四列继续贴合可见宽度，保持主题图库的布局。
  const gallery=await popup.locator('.word-theme-menu-scroll').evaluate(element=>{
    /// 比较最后一列和可见区域，分组标题的边框可以贴齐滚动区外框。
    const tiles=element.querySelector('.word-theme-menu');
    const last=tiles.querySelector('button:nth-child(4)').getBoundingClientRect();
    return {visible:element.getBoundingClientRect().left+element.clientWidth,right:last.right,
      spill:getComputedStyle(element).overflowX,columns:getComputedStyle(tiles).gridTemplateColumns.split(' ').length};
  });
  assert.equal(gallery.columns,4);
  assert.equal(gallery.spill,'hidden');
  assert.ok(gallery.right<=gallery.visible+0.5);
  await pick('saveTheme');
  const theme=await readOfficePackage(paths.theme);
  const themeXml=strFromU8(theme['theme/theme/theme1.xml']);
  assert.match(themeXml,/name="核验配色"/);
  assert.match(themeXml,/<a:srgbClr val="1A7DB1"/);
  assert.match(themeXml,/name="核验字体"/);
  assert.match(themeXml,/<a:latin typeface="Arial"/);
  assert.match(themeXml,/name="Reflection"/i);
  await openMenu('wordStyleSets');
  await pick('saveStyleSet');
  const template=await readOfficePackage(paths.template);
  assert.match(strFromU8(template['[Content_Types].xml']),/wordprocessingml.template.main/);
  assert.match(strFromU8(template['word/styles.xml']),/<w:spacing[^>]*w:after="280"/);
  assert.doesNotMatch(strFromU8(template['word/document.xml']),/internationalization/);
  await openMenu('themes');
  await pick('browseTheme');
  await page.waitForFunction(()=>getComputedStyle(document.querySelector('#editor .document')).fontFamily.includes('Arial')||
    document.querySelector('#toast')?.textContent.includes('已'));

  /// 页边距会即时应用并成为下次可调用的自定义预设。
  await tab('layout');
  /// 验证空白文档的行网格、原生间距步进以及排列菜单的网格显示入口。
  await page.locator('.r-layout-page [data-action="pageSetup"]').click();
  await modal.locator('[data-office-tab="documentGrid"]').click();
  assert.equal(await modal.locator('[name="documentGrid"]:checked').inputValue(),'lines');
  assert.equal(await modal.locator('[name="gridLinePitch"]').inputValue(),'15.6');
  await page.keyboard.press('Escape');
  await page.locator('.r-layout-paragraph [aria-label="增大段前"]').click();
  assert.equal(await page.locator('.r-layout-paragraph [aria-label="段前"]').inputValue(),'0.5');
  await page.locator('.r-layout-paragraph [aria-label="增大段后"]').click();
  assert.equal(await page.locator('.r-layout-paragraph [aria-label="段后"]').inputValue(),'12');
  await openMenu('objectAlign');
  assert.equal(await popup.locator('[data-action="objectAlign"]').first().isDisabled(),true);
  await pick('drawingGrid');
  await modal.locator('[name="showGrid"]').check();
  await modal.locator('[name="displayVertical"]').check();
  await accept();
  await page.locator('.canvas.grid .show-grid-vertical').first().waitFor();
  await openMenu('margins');
  await pick('marginPreset','narrow');
  await page.waitForFunction(()=>document.querySelector('#sheet-wrap').style.getPropertyValue('--margin-left')==='12.7mm');
  await openMenu('margins');
  await pick('pageSetup');
  await modal.locator('[name="left"]').fill('2.15');
  await accept();
  await openMenu('margins');
  assert.equal(await popup.locator('[data-arg="custom"]').getAttribute('aria-pressed'),'true');
  await pick('marginPreset','normal');
  await openMenu('margins');
  await pick('marginPreset','custom');
  await page.waitForFunction(()=>document.querySelector('#sheet-wrap').style.getPropertyValue('--margin-left')==='21.5mm');
  await openMenu('columns');
  await pick('layoutValue','columns,left');
  await openMenu('columns');
  assert.equal(await popup.locator('[data-arg="columns,left"]').getAttribute('aria-pressed'),'true');
  await pick('columnsDialog');
  await modal.locator('[data-column-preset="2"]').click();
  await modal.locator('[name="separator"]').check();
  await accept();
  await openMenu('lineNumbers');
  await pick('lineNumberMode','newPage');
  await openMenu('lineNumbers');
  assert.equal(await popup.locator('[data-arg="newPage"]').getAttribute('aria-pressed'),'true');
  await pick('suppressLineNumbers');
  await body.locator('[data-suppress-line-numbers="true"]').waitFor();
  await openMenu('lineNumbers');
  await pick('pageSetup','pageLayout');
  await modal.locator('[data-office-tab="pageLayout"][aria-selected="true"]').waitFor();
  await page.keyboard.press('Escape');

  /// 自动断字和手动软连字符分别更新文档设置与正文。
  await body.press('Control+Home');
  await openMenu('hyphenation');
  await pick('hyphenationDialog');
  await modal.locator('[name="hyphens"]').check();
  await modal.locator('[name="hyphenateCaps"]').uncheck();
  await modal.locator('[name="hyphenLimit"]').fill('2');
  await accept();
  await body.locator('.word-hyphenate-manual').waitFor();
  /// 将插入点放回正文首词，再执行菜单中的手动断字。
  await body.press('Control+Home');
  await openMenu('hyphenation');
  await pick('manualHyphenation');
  await modal.locator('[name="hyphenOffset"]').selectOption('5');
  await accept();
  /// 对话框关闭事件提交断字，等待正文收到对应的编辑事务。
  await page.waitForFunction(()=>document.querySelector('#editor .document').textContent.includes('inter\u00adnationalization'));
  assert.match(await body.textContent(),/inter\u00adnationalization/);

  /// 文字方向、分页和分节在渲染器及 Word XML 中保留各自的类型。
  await openMenu('writingDirection');
  assert.equal(await popup.locator('[data-arg="tbRlV"]').isDisabled(),true);
  await pick('textDirection','tbRl');
  await page.waitForFunction(()=>getComputedStyle(document.querySelector('#editor .document')).writingMode==='vertical-rl');
  await openMenu('writingDirection');
  await pick('textDirectionDialog');
  await modal.locator('[name="textDirection"][value="lrTbV"]').check();
  await accept();
  /// 方向提交后等待当前正文完成分页以及逐字旋转。
  await body.locator('.word-cjk-rotated').first().waitFor();
  assert.equal(await body.locator('.word-cjk-rotated').count(),2);
  await body.press('Control+End');
  await openMenu('breaks');
  await pick('wrappingBreak','clear');
  /// 换行节点的浏览器边界可能宽度为零，以原生清除属性验证插入。
  await body.locator('br[data-word-break-clear="all"]').waitFor({state:'attached'});
  await openMenu('breaks');
  await pick('sectionBreak','evenPage');
  await body.press('End');
  await page.keyboard.insertText('新节');
  await page.locator('#quick-save').click();
  await page.waitForFunction(()=>document.querySelector('#doc-title-state')?.textContent==='已保存');
  const exported=await readOfficePackage(paths.renamed);
  const content=strFromU8(exported['word/document.xml']);
  assert.match(content,/<w:textDirection w:val="lrTbV"/);
  assert.match(content,/<w:type w:val="evenPage"/);
  assert.match(content,/<w:cols[^>]*w:num="2"[^>]*w:sep="1"/);
  assert.match(content,/<w:lnNumType[^>]*w:restart="newPage"/);
  assert.match(content,/<w:br w:type="textWrapping" w:clear="all"\/>/);
  assert.match(content,/<w:softHyphen\/>/);
  /// 段距的行值和磅值分别写入标准 OOXML 属性。
  assert.match(content,/<w:spacing[^>]*w:beforeLines="50"[^>]*w:after="240"/);
  const settings=strFromU8(exported['word/settings.xml']);
  const stylesXml=strFromU8(exported['word/styles.xml']);
  assert.match(stylesXml,/<w:style[^>]+w:styleId="Normal">(?:(?!<\/w:style>).)*<w:sz w:val="24"/s);
  assert.match(settings,/<w:autoHyphenation\/>/);
  assert.match(settings,/<w:doNotHyphenateCaps\/>/);
  assert.match(settings,/<w:consecutiveHyphenLimit w:val="2"/);

  /// 关闭后由文件选择器重新打开，核验方向、断字和主题属性的往返。
  await page.locator('#tabs [data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.keyboard.press('Control+O');
  /// 快捷键首先进入文件页，再由浏览按钮打开本地文件选择器。
  await page.locator('.office-open-panel').getByRole('button',{name:'浏览',exact:true}).click();
  await page.locator('#doc-title-state:visible').waitFor();
  await body.locator('.word-cjk-rotated').first().waitFor();
  assert.match(await body.textContent(),/inter\u00adnationalization/);
  assert.deepEqual(errors,[]);
  console.log('标题栏、主题自定义、THMX、DOTX、分栏、分节、方向和断字往返验证通过',folder);
} catch (error) {
  /// 输出本机提示和渲染错误，以便分辨菜单、窗口与文件写入问题。
  console.error('测试提示',await page.locator('#toast').textContent().catch(()=>''),errors);
  throw error;
} finally {
  /// 测试结束后释放本次启动的 Electron 实例和文档句柄。
  await application.close();
}
