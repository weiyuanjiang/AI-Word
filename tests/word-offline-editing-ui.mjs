/**
 * @file word-offline-editing-ui.mjs
 * @brief 从功能区验证编辑公式、表格计算、笔迹与原生文件往返。
 */
import {strict as assert} from 'node:assert';
import {mkdtemp,readFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {_electron as electron} from 'playwright-core';
import {strFromU8,unzipSync} from 'fflate';

/** @brief 独立的文档与设置路径，测试允许反复运行。 */
const folder=await mkdtemp(join(tmpdir(),'word-offline-editing-'));
const filename=join(folder,'本地公式与墨迹.docx');
const native=process.argv[2]||'';
const application=await electron.launch({args:['.','--user-data-dir='+join(folder,'profile')]});
const page=await application.firstWindow();
const errors=[];
page.on('pageerror',error=>errors.push(error.message));
const editor=page.locator('#editor .document');
const modal=page.locator('#dialog[open]');

/**
 * @brief 切换到预期功能区并确认相应控件已加载。
 * @param {string} key 功能区标识。
 */
async function tab(key) {
  /// 测试沿应用正常的功能区操作路径查找目标状态。
  await page.locator('#tabs [data-arg="'+key+'"]').click();
  await page.locator('#ribbon[data-ribbon-tab="'+key+'"]').waitFor();
}

/** @brief 使用主窗口的独立打开对话框选择保存的测试文档。 */
async function reopen() {
  /// 文件名由主进程的测试替身提供，实际载入仍经过文件读取和文档解析。
  await page.locator('#tabs [data-arg="file"]').click();
  await page.locator('#backstage [data-action="closeDocument"]').click();
  await page.locator('[data-action="new"][data-arg="0"]').first().waitFor();
  await page.locator('#backstage .backstage-nav [data-arg="open"]').click();
  await page.locator('#backstage .office-open-panel [data-action="open"]').first().click();
}

try {
  /// 将文件对话框限定到临时路径，正文、交互和 OOXML 保存使用真实实现。
  await application.evaluate(({dialog},file)=>{
    dialog.showSaveDialog=async()=>({canceled:false,filePath:file});
    dialog.showOpenDialog=async()=>({canceled:false,filePaths:[globalThis.wordAuditOpen||file]});
    dialog.showMessageBox=async()=>({response:1});
  },filename);
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await editor.locator('p').first().click();
  await page.keyboard.press('Alt+=');
  await modal.locator('[name="expression"]').fill('frac(1,2)+sqrt(x_i^2)+matrix(1,0;0,1)');
  await modal.locator('button[type="submit"]').click();
  const equation=editor.locator('[data-word-equation]');
  await equation.locator('mfrac').waitFor();
  assert.equal(await equation.locator('msqrt msubsup').count(),1);
  assert.equal(await equation.locator('mtable mtr').count(),2);
  await page.locator('#ribbon [data-action="equationDisplay"][data-arg="linear"]').click();
  assert.match(await equation.textContent(),/frac\(1,2\)/);
  await page.locator('#ribbon [data-action="equationDisplay"][data-arg="professional"]').click();
  await equation.locator('mfrac').waitFor();

  /// 插入测试表格并计算引用了真实单元格的 SUM 域。
  await editor.locator('p').first().click();
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');
  await tab('insert');
  await page.locator('#ribbon [data-menu="insertTable"]').click();
  await page.locator('#popup [data-action="insertGrid"][data-arg="3,1"]').click();
  const cells=editor.locator('td');
  await cells.nth(0).click();
  await page.keyboard.insertText('12');
  await cells.nth(1).click();
  await page.keyboard.insertText('18');
  await cells.nth(2).click();
  await tab('table');
  await page.locator('#ribbon [data-action="tableFormula"]').click();
  assert.equal(await modal.locator('[name="expression"]').inputValue(),'=SUM(ABOVE)');
  await modal.locator('[name="numberFormat"]').fill('0.00');
  await modal.locator('button[type="submit"]').click();
  const calculation=cells.nth(2).locator('[data-word-field]');
  /// 确认表格公式对话框提交成功，计算结果可在正文访问。
  await modal.waitFor({state:'hidden'});
  assert.equal(await calculation.textContent(),'30.00');
  await cells.nth(1).click();
  await page.keyboard.press('End');
  await page.keyboard.press('Backspace');
  await page.keyboard.press('Backspace');
  await page.keyboard.insertText('24');
  await calculation.click();
  await page.keyboard.press('F9');
  await page.waitForFunction(()=>document.querySelector('[data-word-field^="=SUM"]')?.textContent==='36.00');

  /// 用鼠标真实形成折线，再切换工具重播和删除。
  await tab('draw');
  await page.locator('#ribbon [data-action="inkTool"][data-arg="black"]').click();
  const bounds=await page.locator('#canvas .page').first().boundingBox();
  const surface=await editor.boundingBox();
  assert.ok(bounds&&surface);
  const x=Math.max(bounds.x+130,surface.x+45);
  const y=Math.min(bounds.y+280,(await page.viewportSize())?.height-100||430);
  await page.mouse.move(x,y);
  await page.mouse.down();
  await page.mouse.move(x+70,y+22,{steps:10});
  await page.mouse.move(x+120,y-15,{steps:10});
  await page.mouse.up();
  const ink=editor.locator('[data-word-object="wordInk"]');
  await ink.locator('polyline').waitFor();
  assert.ok((await ink.locator('polyline').getAttribute('points')).split(' ').length>4);
  await page.locator('#ribbon [data-action="inkReplay"]').click();
  assert.ok(await ink.locator('polyline').evaluate(path=>path.getAnimations().length>0));

  /// 通过保存生成 Word 原生结构，并将相同文件重新载入便携版。
  await page.keyboard.press('Control+s');
  await page.locator('#backstage .office-save-row [data-action="saveFromBackstage"]').click();
  await page.getByText('文档已保存。',{exact:true}).waitFor({timeout:15000});
  const parts=unzipSync(await readFile(filename));
  const body=strFromU8(parts['word/document.xml']);
  assert.match(body,/<m:f><m:num>/);
  assert.match(body,/<m:rad>/);
  assert.match(body,/<m:m><m:mr>/);
  assert.match(body,/=SUM\(ABOVE\)/);
  assert.match(body,/<w14:contentPart/);
  assert.ok(Object.keys(parts).some(name=>/^word\/ink\/ink\d+\.xml$/.test(name)));
  await reopen();
  await editor.locator('[data-word-equation] mfrac').waitFor();
  await editor.locator('[data-word-object="wordInk"] polyline').waitFor();
  assert.equal(await editor.locator('[data-word-field^="=SUM"]').textContent(),'36.00');
  await tab('draw');
  await page.locator('#ribbon [data-action="inkTool"][data-arg="eraser"]').click();
  const point=await editor.locator('[data-word-object="wordInk"] polyline').evaluate(path=>{
    const view=path.getScreenCTM();
    /// 将轨迹内的中间样本转换到鼠标采集的屏幕坐标。
    const at=path.getPointAtLength(path.getTotalLength()/2).matrixTransform(view);
    return {x:at.x,y:at.y};
  });
  await page.mouse.click(point.x,point.y);
  await editor.locator('[data-word-object="wordInk"]').waitFor({state:'detached'});
  if(native) {
    /// 本机 Word 写出的差分轨迹应当载入为相同的可编辑结构。
    await application.evaluate((_electron,path)=>{globalThis.wordAuditOpen=path;},native);
    await reopen();
    await editor.locator('[data-word-object="wordInk"] polyline').waitFor();
    assert.ok((await editor.locator('[data-word-object="wordInk"] polyline').first().getAttribute('points')).split(' ').length>=3);
  }
  assert.deepEqual(errors,[]);
  console.log('原生公式、表格公式、绘图、重播、橡皮擦与 Word 往返验证通过 '+filename);
} finally {
  /// 结束隔离的 Electron 实例，保留样本供本机 Word 核对。
  await application.close();
}
