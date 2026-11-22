/** @file word-map-trust-ui.mjs
 *  @brief 在独立配置中验证着色地图、信任中心和 Windows 文档来源流程。
 */
import {strict as assert} from 'node:assert';
import {mkdir,mkdtemp,readFile,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {_electron as electron} from 'playwright-core';

/** @brief 测试数据、应用配置和 DOCX 结果保留在同一个临时目录。 */
const folder=await mkdtemp(join(tmpdir(),'word-map-trust-'));
const profile=join(folder,'profile'),saved=join(folder,'着色地图.docx');
const downloaded=join(folder,'下载来源.txt'),trustedFolder=join(folder,'受信任的目录');
const nested=join(trustedFolder,'子目录'),trustedFile=join(nested,'测试文档.txt');
await mkdir(nested,{recursive:true});
for (const filename of [downloaded,trustedFile]) {
  /// 构造只有测试内容的带来源标记文档。
  await writeFile(filename,'信任中心测试','utf8');
  await writeFile(filename+':Zone.Identifier','[ZoneTransfer]\r\nZoneId=3\r\n','utf8');
}
const application=await electron.launch({args:['.',`--user-data-dir=${profile}`,'--force-device-scale-factor=1.5']});
const page=await application.firstWindow();
page.setDefaultTimeout(12000);
const errors=[];
page.on('pageerror',error=>errors.push(error.message));
const trust=page.locator('.trust-dialog-large[open]');

/**
 * @brief 设置系统文件选择器将要返回的测试文档。
 * @param {string} filename 测试文档路径。
 */
async function selectFile(filename) {
  /// 只替换系统的路径选择步骤，打开、读取和判定均使用生产 IPC。
  await application.evaluate(({dialog},file)=>{
    dialog.showOpenDialog=async()=>({canceled:false,filePaths:[file]});
  },filename);
}

/** @brief 打开系统文件选择入口并读取预先选好的测试文件。 */
async function openFile() {
  /// 使用与菜单共用入口的系统打开快捷键。
  await page.keyboard.press('Control+F12');
}

/** @brief 关闭当前文档，后续文件复用同一测试窗口。 */
async function closeFile() {
  /// 在正常的文件页中调用关闭命令，等待应用返回起始屏幕。
  await page.locator('.tab[data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="new"][data-arg="0"]').first().waitFor();
}

/** @brief 从文件页进入 Word 选项并打开信任中心。 */
async function openTrust() {
  /// 在已打开文档和起始页中使用一致的实际入口。
  if (await page.locator('.tab[data-arg="file"]').isVisible()) await page.locator('.tab[data-arg="file"]').click();
  await page.locator('[data-action="options"]:visible').click();
  await page.locator('#dialog[open] .option-list').getByRole('button',{name:'信任中心',exact:true}).click();
  await page.locator('[data-trust-center]').click();
  await trust.waitFor();
}

/**
 * @brief 在信任中心选择页面。
 * @param {string} key 分类标识。
 */
async function trustPage(key) {
  /// 使用分类按钮切换内容，改变后的值保留在草稿上。
  await trust.locator(`[data-trust-page="${key}"]`).click();
}

/**
 * @brief 确认或取消信任中心以及外层选项。
 * @param {boolean} [accept=true] 提交信任中心修改的标记。
 */
async function closeTrust(accept=true) {
  /// 两层独立关闭，验证嵌套对话框的按钮和焦点处理。
  await trust.getByRole('button',{name:accept?'确定':'取消',exact:true}).click();
  await trust.waitFor({state:'hidden'});
  await page.locator('#dialog[open]').getByRole('button',{name:'确定',exact:true}).click();
  await page.locator('#dialog').waitFor({state:'hidden'});
}

/**
 * @brief 选择地图图表中的指定元素位置。
 * @param {string} element 图表元素。
 * @param {string} position 目标位置或可见性。
 */
async function mapElement(element,position) {
  /// 逐级展开实际功能区菜单，并验证选项使用矢量图标。
  await page.locator('[data-menu="chartElements"]').click();
  await page.locator(`.popup [data-menu="chartMapElement-${element}"]`).click();
  const choice=page.locator(`.popup [data-arg="${element}:${position}"]`);
  assert.equal(await choice.locator('svg').count(),1);
  await choice.click();
}

try {
  /// 将保存对话框定向到可复查的真实 DOCX，并为测试运行处理关闭确认。
  await application.evaluate(({dialog},filename)=>{
    dialog.showSaveDialog=async()=>({canceled:false,filePath:filename});
    dialog.showMessageBox=async()=>({response:1});
  },saved);
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await page.locator('.tab[data-arg="insert"]').click();
  await page.locator('[data-action="chart"]:visible').click();
  await page.locator('[data-chart-family="map"]').click();
  const subtype=page.locator('[data-chart-subtype="regionMap"]');
  assert.equal(await subtype.locator('svg').count(),1);
  await subtype.click();
  await page.locator('#dialog[open] button[type="submit"]').click();
  const worksheet=page.locator('.word-map-data-window');
  const object=page.locator('#editor [data-word-object="wordChart"]');
  await worksheet.waitFor();
  assert.equal(await page.locator('#dialog').evaluate(dialog=>dialog.open),false);
  assert.match(await worksheet.locator('[data-map-status]').textContent(),/已匹配 12 个地区/);
  const original=await object.locator('.word-chart-preview').getAttribute('src');
  await worksheet.getByRole('textbox',{name:'A2',exact:true}).fill('中国/北京市');
  await worksheet.getByRole('textbox',{name:'B2',exact:true}).fill('重点地区');
  assert.match(await worksheet.locator('[data-map-status]').textContent(),/已匹配 12 个地区/);
  assert.notEqual(await object.locator('.word-chart-preview').getAttribute('src'),original);
  await worksheet.getByRole('button',{name:'关闭',exact:true}).click();
  await mapElement('title','overlay');
  await mapElement('labels','show');
  await mapElement('legend','b');
  await page.locator('.tab[data-arg="chartFormat"]').click();
  await page.locator('[data-action="chartMapSettings"]').click();
  await page.locator('[name="projection"]').selectOption('miller');
  await page.locator('[name="area"]').selectOption('dataOnly');
  await page.locator('#dialog[open] button[type="submit"]').click();
  await page.keyboard.press('F12');
  await page.waitForFunction(()=>document.title.includes('着色地图'));

  /// 核查实际写入的 ChartEx、兼容分支、预览图与嵌入工作簿。
  const parts=unzipSync(await readFile(saved));
  const chart=Object.values(parts).map(bytes=>strFromU8(bytes)).find(xml=>xml.includes('layoutId="regionMap"'));
  assert.match(chart,/<cx:strDim type="colorStr">/);
  assert.match(chart,/<cx:legend pos="b"/);
  assert.match(chart,/<cx:title pos="t" align="ctr" overlay="1"/);
  assert.match(chart,/projectionType="miller" viewedRegionType="dataOnly"/);
  assert.match(strFromU8(parts['word/document.xml']),/<mc:Choice Requires="cx4">/);
  const workbook=unzipSync(Object.entries(parts).find(([name])=>name.endsWith('.xlsx'))[1]);
  assert.match(strFromU8(workbook['xl/worksheets/sheet1.xml']),/中国\/北京市/);
  assert.ok(Object.keys(parts).some(name=>name.endsWith('-preview.png')));
  await selectFile(saved);
  await closeFile();
  await openFile();
  await object.click();
  await page.locator('.tab[data-arg="chartDesign"]').click();
  await page.locator('.ribbon [data-action="chartEditData"][aria-label="编辑数据"]').click();
  assert.equal(await worksheet.getByRole('textbox',{name:'B2',exact:true}).inputValue(),'重点地区');
  await worksheet.getByRole('button',{name:'关闭',exact:true}).click();

  /// 在独立的应用策略中检查分类、放弃更改和目录的逐层保存。
  await openTrust();
  assert.equal(await trust.locator('[data-trust-page]').count(),11);
  assert.doesNotMatch(await trust.textContent(),/加载项|OfficePLUS/);
  await trustPage('protected');
  await trust.locator('[data-trust-key="protectInternet"]').uncheck();
  await closeTrust(false);
  assert.equal(await page.evaluate(async()=>(await window.desktop.trustSettings()).policy.protectInternet),true);
  await openTrust();
  await trustPage('locations');
  await trust.getByRole('button',{name:/添加新位置/}).click();
  const location=page.getByRole('dialog',{name:'Microsoft Office 受信任位置'});
  await location.locator('[name="path"]').fill(trustedFolder);
  await location.locator('[name="subfolders"]').check();
  await location.locator('[name="description"]').fill('实际子文件夹验证');
  await location.getByRole('button',{name:'确定',exact:true}).click();
  await trust.locator('[data-location-index]').first().waitFor();
  await trustPage('message');
  await trust.locator('[data-trust-key="logging"]').check();
  await closeTrust();

  /// 受信任目录中的带来源标记文档可编辑，目录外的相同类型按只读打开。
  await selectFile(trustedFile);
  await closeFile();
  await openFile();
  await page.waitForFunction(()=>document.title.includes('测试文档'));
  assert.ok(await page.locator('#protected-view').isHidden());
  await closeFile();
  await selectFile(downloaded);
  await openFile();
  await page.locator('#protected-view').waitFor();
  await page.locator('[data-action="enableEditing"]').click();
  await page.locator('#protected-view').waitFor({state:'hidden'});
  const trustRecord=await page.evaluate(()=>window.desktop.trustSettings());
  assert.equal(trustRecord.trustedCount,1);
  assert.ok(trustRecord.events.some(entry=>entry.action==='已启用编辑'));

  /// 文件阻止对已受信任的文件依旧有效，且禁止保存被选定的格式。
  await openTrust();
  await trustPage('documents');
  await trust.getByRole('button',{name:/^清除/}).click();
  await page.getByRole('dialog',{name:'Microsoft Word',exact:true}).getByRole('button',{name:'确定',exact:true}).click();
  await trustPage('fileBlock');
  await trust.locator('[data-trust-key="fileBlocks.text.open"]').check();
  await trust.locator('[data-trust-key="fileBlocks.modern.save"]').check();
  await closeTrust();
  assert.equal(await page.evaluate(async()=>(await window.desktop.trustSettings()).trustedCount),0);
  await closeFile();
  await selectFile(trustedFile);
  await openFile();
  await page.locator('#protected-view').waitFor();
  assert.match(await page.locator('#protected-view').textContent(),/文件阻止/);
  assert.ok(await page.locator('[data-action="enableEditing"]').isHidden());
  await openTrust();
  await trustPage('fileBlock');
  await trust.locator('[name="fileMode"][value="block"]').check();
  await closeTrust();
  await selectFile(downloaded);
  await openFile();
  await page.getByText('信任中心的文件阻止设置禁止打开此文件类型。',{exact:true}).waitFor();
  await page.locator('.tab[data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await page.keyboard.press('F12');
  await page.getByText('信任中心的文件阻止设置禁止以此格式保存。',{exact:true}).waitFor();

  /// 在便携版中加载本机 Word 生成的地图部件，验证无需应用私有标记即可编辑。
  if (process.argv[2]) {
    await closeFile();
    await selectFile(process.argv[2]);
    await openFile();
    await object.click();
    await page.locator('.tab[data-arg="chartDesign"]').click();
    await page.locator('.ribbon [data-action="chartEditData"][aria-label="编辑数据"]').click();
    assert.equal(await worksheet.getByRole('textbox',{name:'A2',exact:true}).inputValue(),'美国');
  }
  assert.deepEqual(errors,[]);
  console.log('着色地图、图表元素菜单、信任中心、文件阻止和来源规则通过',saved);
} finally {
  /// 测试关闭窗口后，文件可供本机 Word 复查。
  await application.close();
}
