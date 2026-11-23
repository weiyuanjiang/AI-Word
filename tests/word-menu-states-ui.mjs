/**
 * @file word-menu-states-ui.mjs
 * @brief 验证菜单文字、按键、指针状态、级联和图形菜单的实际编辑操作。
 */
import assert from 'node:assert/strict';
import {mkdtemp} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {_electron as electron} from 'playwright-core';

/** @brief 所有测试窗口和文档均使用独立的临时配置。 */
const profile=await mkdtemp(join(tmpdir(),'word-menu-states-ui-'));
const application=await electron.launch({args:['.',`--user-data-dir=${profile}`,'--force-device-scale-factor=1.5']});
const page=await application.firstWindow();
const popup=page.locator('#popup');
const documentBody=page.locator('#editor .document');
const errors=[];
page.on('pageerror',error=>errors.push(error.message));
page.setDefaultTimeout(9000);

/**
 * @brief 进入实际功能区选项卡。
 * @param {string} name 选项卡标识。
 */
async function tab(name) {
  /// 确认正常的选项卡动作已经更新可见功能区。
  await page.locator(`#tabs [data-arg="${name}"]`).click();
  await page.locator(`#ribbon[data-ribbon-tab="${name}"]`).waitFor();
}

/**
 * @brief 找到当前功能区中可见的指定下拉按钮。
 * @param {string} name 菜单标识。
 * @returns {import('playwright-core').Locator} 当前菜单入口。
 */
function trigger(name) {
  /// 多处提供同一命令时使用当前显示的真实入口。
  return page.locator(`#ribbon button[data-menu="${name}"]:visible`).first();
}

/**
 * @brief 使用鼠标展开菜单并验证触发控件指向实际浮层。
 * @param {string} name 菜单标识。
 */
async function openMenu(name) {
  /// 状态通过用户点击产生，菜单打开后关联可见面板。
  const button=trigger(name);
  await button.click();
  await page.locator(`#popup[data-popup="${name}"]`).waitFor();
  assert.equal(await button.getAttribute('aria-expanded'),'true');
  assert.equal(await button.getAttribute('aria-controls'),'popup');
}

try {
  /// 保留完整编辑和菜单处理，仅为隔离测试文档设置退出响应。
  await application.evaluate(({BrowserWindow,dialog})=>{
    BrowserWindow.getAllWindows()[0].maximize();
    dialog.showMessageBox=async()=>({response:1});
  });
  await page.locator('[data-action=new][data-arg="0"]').first().click();
  await documentBody.fill('菜单校验');

  /// 鼠标展开后首个下键进入第一项，助记键实际应用行号，重开显示勾选。
  await tab('layout');
  await openMenu('lineNumbers');
  const firstLine=popup.locator('[data-action=lineNumberMode][data-arg=none]');
  const pageLine=popup.locator('[data-action=lineNumberMode][data-arg=newPage]');
  assert.equal(await pageLine.innerText(),'每页重编行号(R)');
  assert.equal(await pageLine.locator('u').innerText(),'R');
  await page.keyboard.press('ArrowDown');
  assert.equal(await firstLine.evaluate(node=>node===document.activeElement&&node.matches(':focus-visible')),true);
  assert.equal(await firstLine.evaluate(node=>getComputedStyle(node).outlineColor),'rgb(8, 8, 8)');
  assert.equal(await firstLine.evaluate(node=>getComputedStyle(node).backgroundColor),'rgba(0, 0, 0, 0)');
  await page.keyboard.press('r');
  await popup.waitFor({state:'hidden'});
  await openMenu('lineNumbers');
  assert.equal(await pageLine.getAttribute('aria-pressed'),'true');
  assert.equal(await pageLine.locator('.menu-glyph .menu-check').count(),1);
  await page.keyboard.press('Escape');
  assert.equal(await trigger('lineNumbers').getAttribute('aria-expanded'),'false');
  assert.equal(await trigger('lineNumbers').evaluate(node=>node===document.activeElement),true);

  /// 悬停和按下提供不同反馈，释放按钮后才应用新的断字设置。
  await openMenu('hyphenation');
  const automatic=popup.locator('[data-action=hyphenationMode][data-arg=auto]');
  await automatic.hover();
  assert.equal(await automatic.evaluate(node=>getComputedStyle(node).backgroundColor),'rgb(235, 235, 235)');
  await page.mouse.down();
  assert.equal(await automatic.evaluate(node=>getComputedStyle(node).backgroundColor),'rgb(220, 220, 220)');
  assert.equal(await automatic.getAttribute('aria-pressed'),'false');
  await page.mouse.up();
  await popup.waitFor({state:'hidden'});
  await openMenu('hyphenation');
  assert.equal(await automatic.getAttribute('aria-pressed'),'true');
  await documentBody.click();
  await popup.waitFor({state:'hidden'});

  /// 本机栏目文字和快捷字母可以进入实际高级分栏对话框。
  await openMenu('columns');
  assert.equal(await popup.locator('[data-action=columnsDialog]').innerText(),'更多栏(C)...');
  await page.keyboard.press('c');
  await page.locator('#dialog[open]').waitFor();
  assert.equal(await page.locator('#dialog-title-text').innerText(),'栏');
  await page.keyboard.press('Escape');
  await openMenu('columns');
  await page.keyboard.press('Alt');
  await popup.waitFor({state:'hidden'});
  assert.equal(await page.locator('body.keytips-tabs').count(),0);

  /// 键盘格式预览使用编辑器临时装饰，退出后即时清除且保留原文。
  await tab('home');
  await documentBody.press('Control+a');
  await openMenu('fontSizes');
  await page.keyboard.press('ArrowDown');
  const focusedSize=popup.locator('[role=option]:focus-visible');
  assert.equal(await focusedSize.count(),1);
  assert.equal(await focusedSize.evaluate(node=>getComputedStyle(node).outlineColor),'rgb(8, 8, 8)');
  await page.keyboard.press('Escape');
  await openMenu('underlineStyles');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('ArrowDown');
  await documentBody.locator('.word-format-preview').waitFor();
  assert.equal(await documentBody.locator('[data-word-underline]').count(),0);
  await page.keyboard.press('Escape');
  await documentBody.locator('.word-format-preview').waitFor({state:'hidden'});

  /// 表格图库方向键按行列定位，回车经由普通插表命令实际创建对应的表格。
  await documentBody.fill('');
  await tab('insert');
  await openMenu('insertTable');
  for (const key of ['ArrowDown','ArrowRight','ArrowRight','ArrowDown']) await page.keyboard.press(key);
  assert.equal(await popup.locator('#table-grid-label').innerText(),'3 × 2 表格');
  assert.equal(await popup.locator('.table-grid .grid-selected').count(),6);
  await page.keyboard.press('Enter');
  const table=documentBody.locator('table').first();
  await table.waitFor();
  assert.equal(await table.locator('tr').count(),2);
  assert.equal(await table.locator('tr').first().locator('td').count(),3);

  /// 比较菜单跳过禁用的来源项，选中的主命令仍进入本地比较窗口。
  await tab('review');
  await trigger('compareMenu').press('ArrowDown');
  assert.equal(await popup.locator('[data-action=compare]').evaluate(node=>node===document.activeElement),true);
  await page.keyboard.press('End');
  const merge=popup.locator('[data-action=combineComparison]');
  const sources=popup.locator('[data-menu=compareSources]');
  assert.equal(await merge.evaluate(node=>node===document.activeElement),true);
  assert.equal(await sources.isDisabled(),true);
  assert.equal(await popup.locator('[data-action=compare] small').innerText(),'比较文档的两个版本\n(精确比较)。');
  await page.keyboard.press('c');
  await page.locator('#dialog[open]').waitFor();
  assert.equal(await page.locator('#dialog-title-text').innerText(),'比较文档');
  await page.keyboard.press('Escape');

  /// 子菜单接受助记键和左右键，退出一级后把焦点交还原来的行。
  await openMenu('reviewMarkup');
  const balloons=popup.locator('[data-menu=reviewBalloons]');
  const branch=page.locator('.popup-flyout[data-popup=reviewBalloons]');
  await page.keyboard.press('b');
  await branch.waitFor();
  assert.equal(await balloons.getAttribute('aria-expanded'),'true');
  assert.equal(await balloons.getAttribute('aria-controls'),await branch.getAttribute('id'));
  await page.keyboard.press('ArrowLeft');
  await branch.waitFor({state:'hidden'});
  assert.equal(await balloons.evaluate(node=>node===document.activeElement),true);
  await page.keyboard.press('ArrowRight');
  await branch.waitFor();
  await page.keyboard.press('i');
  await popup.waitFor({state:'hidden'});
  await openMenu('reviewMarkup');
  await balloons.hover();
  await branch.waitFor();
  assert.equal(await branch.locator('[data-arg=inline]').getAttribute('aria-pressed'),'true');
  await page.keyboard.press('Escape');
  await branch.waitFor({state:'hidden'});
  assert.equal(await popup.isVisible(),true);
  await page.keyboard.press('Escape');
  await popup.waitFor({state:'hidden'});
  assert.deepEqual(errors,[]);
} finally {
  await application.close();
}
console.log('菜单文字、选中与禁用状态、级联和键盘编辑验证通过。');
