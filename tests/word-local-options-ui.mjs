/**
 * @file word-local-options-ui.mjs
 * @brief 验证本机设置效果、图表工作簿刷新和模板的端到端流程。
 */
import {strict as assert} from 'node:assert';
import {mkdtemp,readFile,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {_electron as electron} from 'playwright-core';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

/** @brief 与用户安装应用及文档独立的测试路径。 */
const folder=await mkdtemp(join(tmpdir(),'word-local-options-'));
const xlsx=join(folder,'图表数据.xlsx');
const crtx=join(folder,'本地模板.crtx');
const report=join(folder,'本地图表.docx');
const preferences=join(folder,'功能区.json');
const application=await electron.launch({args:['.','--user-data-dir='+join(folder,'profile')]});
const page=await application.firstWindow();
const body=page.locator('#editor .document');
const dialog=page.locator('#dialog[open]');
const errors=[];
page.on('pageerror',error=>errors.push(error.message));

/** @brief 制作含真实工作表缓存和图表格式的本地测试文件。 */
async function prepareFixtures() {
  const worksheet='<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+
    '<row r="1"><c r="A1" t="inlineStr"><is><t>地区</t></is></c><c r="B1" t="inlineStr"><is><t>数量</t></is></c></row>'+
    '<row r="2"><c r="A2" t="inlineStr"><is><t>甲</t></is></c><c r="B2"><v>78</v></c></row>'+
    '<row r="3"><c r="A3" t="inlineStr"><is><t>乙</t></is></c><c r="B3"><v>52</v></c></row></sheetData></worksheet>';
  const template='<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'+
    '<c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/></c:barChart></c:plotArea></c:chart>'+
    '<c:spPr><a:solidFill><a:srgbClr val="DEEBF7"/></a:solidFill></c:spPr></c:chartSpace>';
  /// 测试数据不依赖 Office 帐户、云端资源或真实文档。
  await Promise.all([writeFile(xlsx,zipSync({'xl/worksheets/sheet1.xml':strToU8(worksheet)})),
    writeFile(crtx,zipSync({'chart/chart.xml':strToU8(template)}))]);
}

/**
 * @brief 在 Word 选项对话框中切换到指定设置页。
 * @param {string} name 中文分类名称。
 */
async function options(name) {
  /// 模拟从文件导航进入设置，不直接修改主进程偏好。
  await page.locator('#tabs [data-arg="file"]').click();
  await page.locator('#backstage [data-action="options"]').click();
  await dialog.locator('.option-list').getByRole('button',{name,exact:true}).click();
}

/**
 * @brief 通过正常功能区入口改变上下文选项卡。
 * @param {string} key 功能区数据标识。
 */
async function tab(key) {
  /// 一次切换只要求对应的功能区内容可用。
  await page.locator('#tabs [data-arg="'+key+'"]').click();
  await page.locator('#ribbon[data-ribbon-tab="'+key+'"]').waitFor();
}

try {
  await prepareFixtures();
  await application.evaluate(({dialog},paths)=>{
    /// 出现保存对话框时仍让主进程执行格式验证及原子写入。
    dialog.showSaveDialog=async(_window,options)=>({canceled:false,filePath:options.title==='导出功能区配置'?paths.preferences:paths.report});
    /// 回归失败时关闭隔离文档窗口，保留已保存的测试输出。
    dialog.showMessageBox=async()=>({response:1});
  },{preferences,report});
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await options('高级');
  await dialog.locator('[name="overtype"]').check();
  await dialog.locator('[name="showCropMarks"]').uncheck();
  await dialog.locator('button[type="submit"]').click();
  await body.locator('p').first().click();
  await page.keyboard.insertText('ABC');
  await page.keyboard.press('Home');
  await page.keyboard.type('Z');
  assert.equal(await body.locator('p').first().textContent(),'ZBC');
  assert.ok(await page.locator('body').evaluate(element=>element.classList.contains('hide-crop-marks')));

  /// 录入组合键，检查导出的键位真实作用于正文选择。
  await options('自定义功能区');
  await dialog.locator('[data-option-shortcuts]').click();
  await dialog.locator('[data-shortcut-command]').selectOption('bold');
  await dialog.locator('[data-shortcut-key]').press('Control+Shift+Y');
  await dialog.locator('[data-shortcut-bind]').click();
  await dialog.locator('[data-option-export]').click();
  await dialog.getByText('已导出功能区配置。').waitFor();
  const local=JSON.parse(await readFile(preferences,'utf8'));
  assert.equal(local.preferences.shortcutBindings['Ctrl+Shift+Y'],'bold');
  await dialog.locator('[data-ui-import]').setInputFiles(preferences);
  await dialog.getByText('配置已载入。').waitFor();
  await dialog.locator('button[type="submit"]').click();
  await body.locator('p').first().click();
  await page.keyboard.press('Home');
  await page.keyboard.press('Shift+End');
  await page.keyboard.press('Control+Shift+Y');
  assert.equal(await body.locator('strong').first().textContent(),'ZBC');

  /// 将本地模板载入图表图库，再使用独立 XLSX 文件更新真实数据。
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');
  await tab('insert');
  await page.locator('#ribbon [data-action="chart"]').click();
  await dialog.locator('[data-chart-family="templates"]').click();
  await dialog.locator('input[type="file"]').setInputFiles(crtx);
  await dialog.locator('.word-chart-example img').waitFor();
  await dialog.locator('button[type="submit"]').click();
  await dialog.locator('.word-chart-sheet').waitFor();
  await dialog.locator('button[type="submit"]').click();
  await page.locator('#ribbon [data-action="refreshChartData"]').click();
  await dialog.locator('input[type="file"]').setInputFiles(xlsx);
  await dialog.getByText('2 个类别，1 个系列').waitFor();
  await dialog.locator('button[type="submit"]').click();
  const chart=body.locator('[data-word-object="wordChart"]');
  /// 等待确认事件将工作簿的新类别同步到实际图表对象。
  await page.waitForFunction(()=>JSON.parse(document.querySelector('[data-word-object="wordChart"]')?.dataset.chartModel||'{}').categories?.[0]==='甲');
  const model=JSON.parse(await chart.getAttribute('data-chart-model'));
  assert.deepEqual(model.categories,['甲','乙']);
  assert.equal(model.series[0].values[0],78);
  assert.equal(model.background.toLowerCase(),'#deebf7');
  await tab('chartFormat');
  await page.locator('#ribbon [data-action="chartFormatSettings"]').click();
  await page.locator('#side-pane [data-change="chartFormatPart"]').selectOption('legend');
  await page.locator('#side-pane [data-chart-format-field="showLegend"]').uncheck();
  assert.equal(JSON.parse(await chart.getAttribute('data-chart-model')).showLegend,false);
  await tab('chartDesign');
  await page.locator('#ribbon [data-action="saveChartTemplate"]').click();
  await dialog.locator('[name="templateName"]').fill('本机柱形图');
  await dialog.locator('button[type="submit"]').click();
  await page.getByText('已保存图表模板。',{exact:true}).waitFor();

  /// 实际写出的图表部件应带有工作簿刷新后的值和格式颜色。
  await page.keyboard.press('Control+s');
  await page.locator('#backstage .office-save-row [data-action="saveFromBackstage"]').click();
  await page.getByText('文档已保存。',{exact:true}).waitFor();
  const files=unzipSync(await readFile(report));
  const chartXml=strFromU8(Object.entries(files).find(([key])=>/word\/nativeObjects\/.*\.xml$/i.test(key)&&
    strFromU8(files[key]).includes('<c:chartSpace'))[1]);
  assert.match(chartXml,/DEEBF7/);
  assert.match(chartXml,/>78</);
  assert.deepEqual(errors,[]);
  console.log('高级设置、快捷键备份、CRTX 模板、XLSX 刷新及图表格式验证通过 '+report);
} finally {
  /// 关闭隔离测试实例并保留截图或文档复核路径。
  await application.close();
}
