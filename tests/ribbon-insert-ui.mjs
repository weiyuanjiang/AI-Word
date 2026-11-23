/**
 * @file ribbon-insert-ui.mjs
 * @brief 验证字体级联菜单和图表、内置表格的编辑及 DOCX 往返。
 */
import { strict as assert } from 'node:assert';
import { mkdtemp, readFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { _electron as electron } from 'playwright-core';

const testDirectory=await mkdtemp(join(tmpdir(),'word-ribbon-insert-'));
const target=join(testDirectory,'图表和快速表格.docx');
const application=await electron.launch({args:['.',`--user-data-dir=${testDirectory}`]});
const page=await application.firstWindow();
const errors=[];
page.on('pageerror',error=>errors.push(error.message));

/**
 * @brief 切换到指定功能区选项卡。
 * @param {string} key 选项卡标识。
 */
async function tab(key) {
  /// 通过可见功能区入口触发切换，适用上下文选项卡。
  await page.locator(`.tab[data-arg="${key}"]`).click();
}

/**
 * @brief 确认当前由功能区打开的对话框。
 */
async function accept() {
  /// 按原生对话框的确认按钮提交数据，并等待窗口关闭。
  await page.locator('#dialog[open] button[type="submit"]').click();
}

try {
  /// 使用独立目录接收真实 DOCX 写入。
  await application.evaluate(({dialog,BrowserWindow},path)=>{
    dialog.showSaveDialog=async()=>({canceled:false,filePath:path});
    /// 用独立测试文档验证保存，失败退出时释放未保存的测试窗口。
    dialog.showMessageBox=async()=>({response:1});
    BrowserWindow.getAllWindows()[0].setSize(1268,659);
  },target);
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  const editor=page.locator('#canvas .document');
  await editor.fill('Alpha beta');
  await editor.press('Control+A');

  /// 校验三行布局、字号录入和中文字号列表。
  assert.equal(await page.locator('.r-font .r-row').count(),3);
  assert.equal(await page.locator('.r-paragraph .r-row').count(),3);
  const size=page.locator('[data-change="fontSize"]');
  await size.fill('12.5');
  await size.press('Enter');
  await page.locator('.document [style*="12.5pt"]').waitFor();
  await page.locator('[data-menu="fontSizes"]').click();
  await page.locator('[data-popup="fontSizes"] .word-size-option').first().waitFor();
  assert.equal(await page.locator('[data-popup="fontSizes"] .word-size-option').first().innerText(),'初号');
  /// 实时预览只影响显示，正式选择后应用新的字号。
  await page.locator('[data-popup="fontSizes"] [data-arg="42"]').first().hover();
  await editor.locator('.word-format-preview').waitFor();
  await page.locator('[data-popup="fontSizes"] .word-size-option').getByText('小四',{exact:true}).click();
  await page.locator('.document [style*="12pt"]').waitFor();
  assert.equal(await editor.locator('.word-format-preview').count(),0);
  await page.locator('[data-menu="fontFamilies"]').click();
  assert.equal(await page.locator('[data-popup="fontFamilies"]').getByText('所有字体',{exact:true}).count(),1);
  await page.keyboard.press('Escape');

  /// 从下划线图库打开级联颜色，父菜单仍应保持展开。
  await page.locator('[data-menu="underlineStyles"]').click();
  await page.locator('[data-action="underlineStyle"][data-arg="dotDash"]').click();
  await page.locator('[data-menu="underlineStyles"]').click();
  await page.locator('.popup [data-menu="underlineColor"]').click();
  await page.locator('.popup-flyout [data-action="underlineColor"][data-arg="#ff0000"]').click();
  await editor.locator('[data-word-underline="dotDash"][data-word-underline-color="#ff0000"]').waitFor();
  /// 确认文字效果图库使用独立格式，并能与下划线叠加。
  await page.locator('[data-menu="textEffects"]').click();
  assert.equal(await page.locator('[data-popup="textEffects"] .word-text-effect-tile').count(),15);
  await page.locator('[data-popup="textEffects"] [data-action="textEffect"][data-arg="preset,2"]').click();
  await editor.locator('[data-word-text-effect]').waitFor();

  /// 核对插入表格的网格、固定列宽以及尺寸记忆。
  await editor.press('End');
  await editor.press('Enter');
  await tab('insert');
  await page.locator('[data-menu="insertTable"]').click();
  assert.equal(await page.locator('.table-grid button').count(),42);
  assert.equal(await page.locator('[data-action="textConvertTable"]').isDisabled(),true);
  await page.locator('[data-action="tableDialog"]').click();
  assert.equal(await page.locator('#dialog [name="columns"]').inputValue(),'5');
  await page.locator('#dialog [name="columns"]').fill('3');
  await page.locator('#dialog [name="width"]').fill('2 cm');
  await page.locator('#dialog [name="remember"]').check();
  await accept();
  const fixed=editor.locator('table').first();
  await fixed.waitFor();
  assert.equal(await fixed.locator('tr').count(),2);
  assert.equal(await fixed.locator('tr').first().locator('td').count(),3);
  assert.equal(await fixed.getAttribute('data-word-layout'),'fixed');
  await page.locator('[data-menu="insertTable"]').click();
  await page.locator('[data-action="tableDialog"]').click();
  assert.equal(await page.locator('#dialog [name="columns"]').inputValue(),'3');
  await page.locator('#dialog [data-action="dismissDialog"]').last().click();

  /// 在正文末尾插入真正的内置模板，并检查示例文本与表格结构。
  await page.locator('[data-menu="insertTable"]').click();
  await page.locator('[data-menu="quickTables"]').click();
  await page.locator('[data-popup="quickTables"] [data-action="quickTable"]').last().waitFor();
  assert.equal(await page.locator('[data-popup="quickTables"] [data-action="quickTable"]').count(),9);
  await editor.press('Control+End');
  await editor.press('Escape');
  await page.locator('[data-menu="insertTable"]').click();
  await page.locator('[data-menu="quickTables"]').click();
  await page.locator('[data-action="quickTable"][data-arg="表格式列表"]').click();
  await editor.getByText('所需数目',{exact:true}).first().waitFor();

  /// 创建原生散点图并编辑其工作表数据和标题。
  await editor.press('Control+End');
  await editor.press('Enter');
  await page.locator('[data-action="chart"]:visible').click();
  /// 覆盖所有图表分类，验证子类型辨识度及预览分辨率。
  const chartCategories=page.locator('.word-chart-categories [data-chart-family]');
  assert.equal(await chartCategories.count(),19);
  for (const family of await chartCategories.evaluateAll(items=>items.slice(2).map(item=>item.dataset.chartFamily))) {
    await page.locator(`[data-chart-family="${family}"]`).click();
    const drawings=await page.locator('.word-chart-subtypes svg').evaluateAll(items=>items.map(item=>item.innerHTML));
    assert.ok(drawings.length>0,family);
    assert.equal(new Set(drawings).size,drawings.length,family);
  }
  const preview=page.locator('.word-chart-example img');
  assert.ok(await preview.evaluate(async image=>{await image.decode();return image.naturalWidth>=image.clientWidth*1.8;}));
  await page.locator('[data-chart-family="combo"]').press('Home');
  assert.equal(await page.locator('[data-chart-family="recent"]').getAttribute('aria-selected'),'true');
  await page.locator('[data-chart-family="scatter"]').click();
  await page.locator('[data-chart-subtype="scatter-smoothMarker"]').click();
  await accept();
  /// 等待当前应用的图表数据窗口打开。
  await page.getByRole('dialog',{name:'AI-Word 中的图表'}).waitFor();
  await page.locator('.word-chart-sheet input[aria-label="B2"]').fill('12.5');
  await page.locator('#dialog [name="title"]').fill('月度变化');
  await accept();
  const chart=editor.locator('[data-word-object="wordChart"]');
  await chart.locator('.word-chart-preview').waitFor();
  assert.equal(await page.locator('.tab[data-arg="chartDesign"]').getAttribute('aria-selected'),'true');

  /// 通过布局功能区设置自定义纸型，验证底部入口打开正确的纸张页。
  await tab('layout');
  await page.locator('[data-menu="margins"]').click();
  /// 初始边距图库包含五个预设，确认自定义边距后才展示最近使用的预设。
  assert.equal(await page.locator('[data-popup="margins"] .word-margin-option').count(),5);
  await page.locator('[data-popup="margins"] [data-arg="mirror"]').click();
  await page.locator('[data-menu="size"]').click();
  assert.equal(await page.locator('[data-popup="size"] .word-paper-option').count(),47);
  await page.locator('[data-popup="size"] [data-arg="paper"]').click();
  assert.equal(await page.locator('[data-office-tab="paper"]').getAttribute('aria-selected'),'true');
  await page.locator('#dialog [name="paperWidth"]').fill('24');
  await page.locator('#dialog [name="paperHeight"]').fill('31');
  assert.equal(await page.locator('#dialog [name="size"]').inputValue(),'custom');
  await accept();

  /// 常规选项改变标题栏搜索框和功能区预览的显示状态。
  await tab('file');
  await page.locator('[data-action="options"]').click();
  await page.locator('#dialog [name="collapseSearch"]').check();
  await page.locator('#dialog [name="livePreview"]').uncheck();
  await page.locator('#dialog [name="showMiniToolbar"]').uncheck();
  await page.locator('#dialog [name="screenTips"]').selectOption('none');
  await accept();
  await page.locator('.title-search.collapsed-search').waitFor();

  /// 保存并从图表 XML、公式和表格文件检查可编辑的数据来源。
  await tab('file');
  await page.locator('[data-action="openBackstage"][data-arg="saveAs"]').first().click();
  await page.locator('.office-save-row [data-action="saveFromBackstage"]').click();
  await page.waitForFunction(()=>document.title.includes('图表和快速表格'));
  const document=unzipSync(new Uint8Array(await readFile(target)));
  const picture=Object.entries(document).find(([name,bytes])=>name.startsWith('word/nativeObjects/')&&name.endsWith('.xml')&&strFromU8(bytes).includes('<c:chartSpace'));
  assert.ok(picture,'文档中包含原生图表部件');
  const xml=strFromU8(picture[1]);
  assert.match(xml,/<c:scatterStyle val="smoothMarker"\/>/);
  assert.match(xml,/Sheet1!\$B\$2:\$B\$5/);
  assert.match(xml,/月度变化/);
  const textXml=strFromU8(document['word/document.xml']);
  assert.match(textXml,/<w:u w:val="dotDash" w:color="ff0000"\/>/);
  assert.match(textXml,/<w14:textOutline/);
  assert.match(textXml,/<w:pgSz w:w="13606" w:h="17575"\/>/);
  assert.match(strFromU8(document['word/settings.xml']),/<w:mirrorMargins\/>/);
  assert.doesNotMatch(textXml,/<w:sz w:val="3276"\/>/);
  const workbook=Object.entries(document).find(([name])=>name.endsWith('.xlsx'));
  assert.ok(workbook,'图表包含嵌入工作簿');
  const workbookParts=unzipSync(workbook[1]);
  assert.match(strFromU8(workbookParts['xl/worksheets/sheet1.xml']),/<c r="B2"><v>12\.5<\/v><\/c>/);

  /// 再次打开保存的 DOCX，确认图表仍可编辑且工作表的值一致。
  await tab('file');
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="openRecent"]').first().click();
  await chart.click();
  await tab('chartDesign');
  await page.locator('[data-action="chartEditData"][aria-label="编辑数据"]').click();
  assert.equal(await page.locator('.word-chart-sheet input[aria-label="B2"]').inputValue(),'12.5');
  assert.equal(await page.locator('#dialog [name="title"]').inputValue(),'月度变化');
  await page.locator('#dialog [data-action="dismissDialog"]').last().click();
  assert.deepEqual(errors,[]);
  console.log('字体级联菜单、快速表格、原生图表及编辑往返检查通过 '+target);
} finally {
  await application.close();
}
