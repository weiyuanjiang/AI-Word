/**
 * @file word-grid-styles-ui.mjs
 * @brief 通过功能区和本地 DOCX 往返验证文档网格字体、样式推荐和样式限制。
 */
import { strict as assert } from 'node:assert';
import { mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { _electron as electron } from 'playwright-core';

/** @brief 本轮文档、模板和应用配置位于相互隔离的本机测试目录。 */
const workspace=await mkdtemp(join(tmpdir(),'word-grid-styles-'));
const saved=join(workspace,'网格和样式.docx');
const exported=join(workspace,'验收样式集.dotx');
const application=await electron.launch({args:['.',`--user-data-dir=${join(workspace,'profile')}`,'--force-device-scale-factor=1.5']});
const page=await application.firstWindow();
const editor=page.locator('#editor .document');
const modal=page.locator('#dialog[open]');
const font=page.locator('.word-grid-font-dialog[open]');
const edit=page.locator('.word-managed-style-edit-dialog[open]');
const popup=page.locator('#popup:visible');
const errors=[];
page.on('pageerror',error=>errors.push(error.message));
page.setDefaultTimeout(9000);

/**
 * @brief 截取与本机 Word 截图相同缩放倍率的原始画面。
 * @param {string} name 待核验的对话框名称。
 * @param {object} dialog 当前打开的对话框定位器。
 */
async function capture(name,dialog) {
  /// 从页面获取物理缩放比例，并记录用于后续图像对齐的对话框边界。
  const directory=process.env.WORD_TEST_CAPTURES;
  if (!directory) return;
  await mkdir(directory,{recursive:true});
  const box=await dialog.boundingBox();
  const scale=await page.evaluate(()=>devicePixelRatio);
  await page.screenshot({path:join(directory,`electron-${name}.png`),scale:'device'});
  await writeFile(join(directory,`electron-${name}.json`),JSON.stringify({box,scale}));
}

/**
 * @brief 切换功能区或展开特定下拉菜单。
 * @param {string} tab 功能区标识。
 * @param {string} [menu] 同一功能区的菜单标识。
 */
async function ribbon(tab,menu) {
  /// 通过用户可见按钮触发命令，等待功能区与菜单实际完成渲染。
  await page.locator(`#tabs [data-arg="${tab}"]`).click();
  await page.locator(`#ribbon[data-ribbon-tab="${tab}"]`).waitFor();
  if (!menu) return;
  await page.locator(`#ribbon button[data-menu="${menu}"]:visible`).first().click();
  await page.locator(`#popup[data-popup="${menu}"]:visible`).waitFor();
}

/**
 * @brief 使用页面设置入口打开文档网格字体。
 */
async function gridFont() {
  /// 子窗口在页面设置事务内打开，确认后仍需提交父窗口。
  await ribbon('layout');
  await page.locator('.r-layout-page [data-action="pageSetup"]').click();
  await modal.locator('[data-office-tab="documentGrid"]').click();
  await modal.locator('[data-page-grid-font]').click();
  await font.waitFor();
}

/**
 * @brief 通过文档格式菜单进入管理样式窗口。
 * @param {string} [section] 首次检查的样式页签。
 */
async function manager(section) {
  /// 管理默认值与推荐设置共用一份对话框。
  await ribbon('design','documentSpacing');
  await popup.locator('[data-action="customDocumentSpacing"]').click();
  if (section) await modal.locator(`[data-office-tab="${section}"]`).click();
}

/**
 * @brief 提交给定的主窗口或子窗口。
 * @param {object} dialog 当前打开的对话框定位器。
 */
async function accept(dialog) {
  /// 使用确定按钮完成浏览器校验和文档事务。
  await dialog.locator('.dialog-actions [type="submit"]').click();
  await dialog.waitFor({state:'hidden'});
}

/**
 * @brief 等待文档或模板写入本机文件。
 * @param {string} file 应用保存的目标路径。
 * @returns {Promise<object>} 已解包的 Office 文件部件。
 */
async function parts(file) {
  /// 主进程写入文件完成之后读取 ZIP 内容。
  let lastError;
  for (let attempt=0;attempt<35;attempt++) {
    try { return unzipSync(new Uint8Array(await readFile(file))); }
    catch (error) { lastError=error; await new Promise(resolve=>setTimeout(resolve,70)); }
  }
  throw lastError;
}

/**
 * @brief 在样式编辑页创建一个实际应用于正文的样式。
 * @param {string} label 当前测试样式的名称。
 * @param {string} type 字符或段落类型。
 * @param {number} size 以磅记录的样式字号。
 */
async function createStyle(label,type,size) {
  /// 通过子窗口提交格式，待样式列表更新后可以应用到正文。
  await modal.locator('[data-style-manager-action="create"]:visible').click();
  await edit.locator('[name="styleLabel"]').fill(label);
  await edit.locator('[name="styleType"]').selectOption(type);
  await edit.locator('[name="size"]').fill(String(size));
  if (type==='paragraph') await edit.locator('[name="align"]').selectOption('center');
  else await edit.locator('[name="bold"]').check();
  await accept(edit);
  await modal.locator(`[data-style-manager-page="styleEdit"] option`).filter({hasText:label}).first().waitFor({state:'attached'});
}

try {
  /// 模拟本机文件选择，实际页面命令、应用状态和文件写入都由程序完成。
  await application.evaluate(({BrowserWindow,dialog},paths)=>{
    BrowserWindow.getAllWindows()[0].maximize();
    dialog.showSaveDialog=async(_window,options)=>({canceled:false,filePath:options.title==='另存为新样式集'?paths.exported:paths.saved});
    dialog.showOpenDialog=async()=>({canceled:false,filePaths:[paths.saved]});
    dialog.showMessageBox=async()=>({response:1});
  },{saved,exported});
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await editor.waitFor();

  /// 记录字体对话框实况，检查关闭父窗口会放弃已确认的字体草稿。
  await gridFont();
  await capture('grid-font',font);
  await font.locator('[data-office-tab="fontAdvanced"]').click();
  await capture('grid-font-advanced',font);
  await font.locator('[data-office-tab="font"]').click();
  await font.locator('[name="size"]').fill('24');
  await accept(font);
  await modal.locator('.dialog-actions [data-action="dismissDialog"]').click();
  await modal.waitFor({state:'hidden'});
  await gridFont();
  assert.equal(await font.locator('[name="size"]').inputValue(),'11');
  await font.locator('[name="chinese"]').fill('宋体');
  await font.locator('[name="latin"]').fill('Arial');
  await font.locator('[name="size"]').fill('14');
  await font.locator('[data-office-tab="fontAdvanced"]').click();
  assert.equal(await font.locator('[name="scale"]').inputValue(),'100%');
  await font.locator('[data-grid-font-scales]').selectOption('125');
  assert.equal(await font.locator('[name="scale"]').inputValue(),'125%');
  assert.equal(await font.locator('[name="spacingPoints"]').isDisabled(),true);
  await font.locator('[name="spacingMode"]').selectOption('positive');
  await font.locator('[name="spacingPoints"]').fill('1.5');
  await font.locator('[name="stylisticSet"]').selectOption('2');
  await font.locator('[name="numberSpacing"]').selectOption('tabular');
  await font.locator('[name="contextualAlternates"]').check();
  await accept(font);
  await modal.locator('[name="documentGrid"][value="linesAndChars"]').check();
  await modal.locator('[name="gridDefaultSpacing"]').check();
  assert.equal(await modal.locator('[name="gridCharacterPitch"]').inputValue(),'14');
  assert.equal(await modal.locator('[name="gridCharacterPitch"]').isDisabled(),true);
  await accept(modal);
  await editor.fill('文档网格 Arial 0123');
  await page.waitForFunction(()=>{
    /// 确认字符排版已经应用到编辑画布。
    const style=getComputedStyle(document.querySelector('#editor .document p'));
    return style.fontFamily.includes('Arial')&&Math.abs(parseFloat(style.fontSize)-14*4/3)<.05&&style.letterSpacing==='2px';
  });

  /// 在独立文档记录里设置推荐、限制与实际可应用的两类样式。
  await manager('styleEdit');
  /// 页面设置应用的字号在文档保存前就应出现在管理样式预览中。
  assert.equal(await modal.locator('[data-style-manager-point]').textContent(),'14磅');
  await capture('style-edit',modal);
  await modal.locator('[data-office-tab="styleRestrict"]').click();
  await capture('style-restrict',modal);
  await modal.locator('[data-office-tab="styleRecommend"]').click();
  await capture('style-recommend',modal);
  const recommend=modal.locator('[data-style-manager-page="styleRecommend"]');
  await recommend.locator('select[data-style-manager-list]').selectOption('Title');
  await recommend.locator('[data-style-manager-action="priority"]').click();
  const priority=page.getByRole('dialog',{name:'设置优先级'});
  await priority.locator('[name="priority"]').fill('3');
  await accept(priority);
  await recommend.locator('[data-style-manager-action="show"]').click();
  await recommend.locator('select[data-style-manager-list]').selectOption('Subtitle');
  await recommend.locator('[data-style-manager-action="hide"]').click();
  await modal.locator('[data-office-tab="styleEdit"]').click();
  await createStyle('验收样式','paragraph',16);
  await createStyle('验收字符','character',18);
  await modal.locator('[data-office-tab="styleRestrict"]').click();
  const restrict=modal.locator('[data-style-manager-page="styleRestrict"]');
  await restrict.locator('select[data-style-manager-list]').selectOption('Normal');
  assert.equal(await restrict.locator('[data-style-manager-action="restrict"]').isDisabled(),true);
  await restrict.locator('select[data-style-manager-list]').selectOption('Title');
  await restrict.locator('[data-style-manager-action="restrict"]').click();
  await restrict.locator('[name="stylesOnly"]').check();
  await restrict.locator('[name="lockTheme"]').check();
  await restrict.locator('[name="lockStyleSet"]').check();
  await modal.locator('[data-managed-style-export]').click();
  const template=await parts(exported);
  assert.match(strFromU8(template['word/styles.xml']),/验收样式/);
  assert.doesNotMatch(strFromU8(template['word/document.xml']),/文档网格 Arial/);
  await accept(modal);

  /// 通过真实样式库应用允许的样式，并验证选区不会响应直接格式快捷键。
  await ribbon('home','styles');
  const wordStyle=popup.locator('[aria-label="验收样式"]');
  const paragraphId=await wordStyle.getAttribute('data-arg');
  assert.equal(await popup.locator('[aria-label="标题"]').isDisabled(),true);
  assert.equal(await popup.locator('[aria-label="副标题"]').count(),0);
  await wordStyle.click();
  const formatted=editor.locator(`p[data-word-style="${paragraphId}"]`);
  assert.equal(await formatted.evaluate(element=>getComputedStyle(element).textAlign),'center');
  assert.ok(Math.abs(await formatted.evaluate(element=>parseFloat(getComputedStyle(element).fontSize))-16*4/3)<.05);
  await editor.press('Control+a');
  await editor.press('Control+b');
  assert.equal(await editor.locator('strong').count(),0);
  await ribbon('home','styles');
  const char=popup.locator('[aria-label="验收字符"]');
  const characterId=await char.getAttribute('data-arg');
  await char.click();
  const styled=editor.locator(`[data-word-run-style="${characterId}"]`);
  assert.equal(await styled.evaluate(element=>getComputedStyle(element).fontSize),'24px');
  assert.equal(await styled.evaluate(element=>getComputedStyle(element).fontWeight),'700');
  await ribbon('design','themes');
  await popup.locator('.word-theme-tile[aria-pressed="false"]').first().click();
  await page.locator('#toast:visible').waitFor();
  assert.match(await page.locator('#toast').textContent(),/样式限制/);

  /// 保存后读取原生样式和网格部件，并用应用本身重新打开文档。
  await page.locator('#quick-save').click();
  const document=await parts(saved);
  const stylesXml=strFromU8(document['word/styles.xml']);
  const settingsXml=strFromU8(document['word/settings.xml']);
  assert.match(stylesXml,/<w14:styleSet w14:id="2"/);
  assert.match(stylesXml,/<w14:numSpacing w14:val="tabular"/);
  assert.match(stylesXml,/<w:spacing w:val="30"/);
  assert.match(stylesXml,/<w:w w:val="125"/);
  assert.match(stylesXml,/<w:style[^>]*w:styleId="Title"[\s\S]*?<w:uiPriority w:val="3"/);
  assert.match(stylesXml,/<w:locked w:val="1"/);
  assert.match(settingsXml,/<w:documentProtection[^>]*w:formatting="1"/);
  assert.match(settingsXml,/<w:styleLockTheme\/>/);
  assert.match(settingsXml,/<w:styleLockQFSet\/>/);
  assert.match(strFromU8(document['word/document.xml']),/<w:docGrid[^>]*w:type="linesAndChars"/);
  await page.keyboard.press('F12');
  await page.waitForFunction(()=>document.title.includes('网格和样式'));
  await styled.waitFor();
  assert.equal(await styled.evaluate(element=>getComputedStyle(element).fontSize),'24px');
  await gridFont();
  assert.equal(await font.locator('[name="size"]').inputValue(),'14');
  await font.locator('[data-office-tab="fontAdvanced"]').click();
  assert.equal(await font.locator('[name="stylisticSet"]').inputValue(),'2');
  assert.equal(await font.locator('[name="scale"]').inputValue(),'125%');
  await page.keyboard.press('Escape');
  await font.waitFor({state:'hidden'});
  assert.equal(await modal.locator('[name="gridCharacterPitch"]').isDisabled(),true);
  await page.keyboard.press('Escape');
  assert.deepEqual(errors,[]);
  console.log('网格字体、样式编辑和推荐、文档限制、样式模板导出及 DOCX 往返验证通过。');
} catch (error) {
  console.error('测试提示',await page.locator('#toast').textContent().catch(()=>''),errors);
  throw error;
} finally {
  /// 本轮 Electron 实例使用独立配置，关闭后交还工作区。
  await application.close();
}
