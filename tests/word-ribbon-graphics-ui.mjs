/**
 * @file word-ribbon-graphics-ui.mjs
 * @brief 验证功能区的图标来源和相关命令在不同 Windows 缩放比例下保持一致。
 */
import assert from 'node:assert/strict';
import { mkdtemp } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { _electron as electron } from 'playwright-core';

/** @brief 以键名核验本机的四种常用显示比例。 */
const displayScales=[1,1.25,1.5,2];
/** @brief 每个选项卡至少检查一个既有命令使用的图集。 */
const sheets={
  home:'main',insert:'main',design:'main',view:'main',layout:'layout',
  references:'document',mailings:'document',review:'document',
};

/**
 * @brief 切换到目标选项卡并等待指定功能区显示。
 * @param {import('playwright-core').Page} page 当前窗口。
 * @param {string} name 功能区标识。
 */
async function openTab(page,name) {
  /// 点击现场选项卡，等待同一窗口完成按钮和工具组更新。
  await page.locator(`#tabs [data-arg="${name}"]`).click();
  await page.locator(`#ribbon[data-ribbon-tab="${name}"]`).waitFor();
}

/**
 * @brief 从已显示的功能区打开下拉菜单。
 * @param {import('playwright-core').Page} page 当前窗口。
 * @param {string} name 菜单标识。
 * @returns {Promise<import('playwright-core').Locator>} 展开的菜单。
 */
async function openMenu(page,name) {
  /// 点击按钮后等待实际浮层，菜单操作通过正常的事件派发执行。
  await page.locator(`#ribbon button[data-menu="${name}"]`).click();
  const popup=page.locator(`#popup[data-popup="${name}"]:visible`);
  await popup.waitFor();
  return popup;
}

/**
 * @brief 在指定环绕位置放置一个带编号的形状。
 * @param {import('playwright-core').Page} page 当前窗口。
 * @param {string} shape 形状类型在图库中的索引。
 * @param {string} position 页面内的位置。
 * @returns {Promise<string>} 对象标识。
 */
async function addFloatingShape(page,shape,position) {
  /// 从图库插入对象并实际应用页面位置，使对象可以参与调整层级。
  const editor=page.locator('#editor .document');
  await editor.press('Control+End');
  await openTab(page,'insert');
  await (await openMenu(page,'shapes')).locator(`[data-action=shape][data-arg="${shape}"]`).click();
  const object=editor.locator('[data-word-object=image][data-word-wrap=inline]').last();
  const id=await object.getAttribute('data-object-id');
  await object.locator('.word-object-content').click();
  await openTab(page,'layout');
  await (await openMenu(page,'objectPosition')).locator(`[data-action=objectPosition][data-arg="${position}"]`).click();
  await editor.locator(`[data-object-id="${id}"][data-object-floating]`).waitFor({state:'attached'});
  return id;
}

/**
 * @brief 读取图形已应用的堆叠层级。
 * @param {import('playwright-core').Page} page 当前窗口。
 * @param {string} id 对象标识。
 * @returns {Promise<number>} 相对堆叠高度。
 */
async function layer(page,id) {
  /// 使用文档中真正持久化的浮动对象属性进行比较。
  const object=page.locator(`#editor .document [data-object-id="${id}"]`);
  return JSON.parse(await object.getAttribute('data-object-floating')).relativeHeight;
}

for (const ratio of displayScales) {
  /// 分离各比例的用户数据，保留实际 Chromium 图像采样和系统窗口绘制。
  const profile=await mkdtemp(join(tmpdir(),'word-ribbon-graphics-ui-'));
  const application=await electron.launch({args:['.',`--user-data-dir=${profile}`,`--force-device-scale-factor=${ratio}`]});
  const page=await application.firstWindow();
  page.setDefaultTimeout(9000);
  const errors=[];
  page.on('pageerror',error=>errors.push(error.message));
  try {
    /// 测试退出时关闭本轮独有的文档，避免触发系统保存询问。
    await application.evaluate(({BrowserWindow,dialog})=>{
      BrowserWindow.getAllWindows()[0].maximize();
      dialog.showMessageBox=async()=>({response:1});
    });
    await page.locator('[data-action=new][data-arg="0"]').first().click();
    assert.equal(await page.evaluate(()=>devicePixelRatio),ratio);

    /// 核对每个选项卡的真实 CSS 图片及图标尺寸，覆盖曾回退为通用图标的比例。
    for (const [tab,sheet] of Object.entries(sheets)) {
      await openTab(page,tab);
      const glyph=page.locator(`#ribbon [data-word-ribbon-atlas="${sheet}"]:visible`);
      assert.ok(await glyph.count()>0,tab);
      const artwork=await glyph.evaluateAll(items=>items.map(item=>({
        size:item.dataset.wordRibbonGlyph,
        width:item.getBoundingClientRect().width,
        source:getComputedStyle(item).backgroundImage,
      })));
      for (const art of artwork) {
        assert.equal(art.width,art.size==='large'?32:16,tab);
        const prefix=sheet==='main'?'main-ribbon':sheet;
        assert.ok(art.source.includes(`word-${prefix}-controls.png`),`${tab} ${ratio} ${art.source}`);
      }
    }

    /// 使用选中、禁用和确认状态执行布局菜单，再验证正文样式已应用。
    await openTab(page,'layout');
    const direction=await openMenu(page,'writingDirection');
    assert.equal(await direction.locator('[data-action=textDirection]').count(),5);
    assert.equal(await direction.locator('[data-action=textDirection]:disabled').count(),2);
    assert.equal(await direction.locator('[data-arg=lrTb]').getAttribute('aria-pressed'),'true');
    await direction.locator('[data-arg=tbRl]').click();
    await page.waitForFunction(()=>getComputedStyle(document.querySelector('#editor .document')).writingMode!=='horizontal-tb' ||
      Boolean(document.querySelector('[data-text-direction="tbRl"]')));
    await (await openMenu(page,'writingDirection')).locator('[data-arg=lrTb]').click();

    if (ratio===1.5) {
      /// 保存实际自定义页边距后检查近期预设缩略图和完整菜单高度。
      const pageSetup=page.locator('#dialog[open]');
      await (await openMenu(page,'margins')).locator('[data-action=pageSetup]').click();
      await pageSetup.locator('[name=left]').fill('3.17');
      await pageSetup.locator('button[type=submit]').click();
      await pageSetup.waitFor({state:'hidden'});
      const margins=await openMenu(page,'margins');
      assert.equal(await margins.locator('.word-margin-preview').count(),6);
      assert.match(await margins.locator('.word-margin-custom').innerText(),/3\.17 厘米/);
      assert.ok((await margins.boundingBox()).height>570);
      await page.keyboard.press('Escape');

      /// 从新版编号按钮插入真实文字，并切换到另一种原生编号类型。
      await openTab(page,'insert');
      const number=page.locator('#ribbon [data-action=insertNumber]');
      const editor=page.locator('#editor .document');
      const modal=page.locator('#dialog.word-insert-number-dialog[open]');
      await number.click();
      assert.equal((await modal.boundingBox()).width,236);
      assert.equal(await modal.locator('select option').count(),14);
      await modal.locator('[name=number]').fill('28');
      await modal.locator('[name=format]').selectOption('ALPHABETIC');
      await modal.locator('button[type=submit]').click();
      await modal.waitFor({state:'hidden'});
      assert.equal(await editor.textContent(),'BB');
      await number.click();
      await modal.locator('[name=number]').fill('12');
      await modal.locator('[name=format]').selectOption('chinese');
      await modal.locator('button[type=submit]').click();
      await modal.waitFor({state:'hidden'});
      assert.equal(await editor.textContent(),'BB十二');

      /// 带圈编号在本机 Word 的上界是 10，错误输入后可以继续修改和确认。
      await number.click();
      const value=modal.locator('[name=number]');
      await value.fill('11');
      await modal.locator('[name=format]').selectOption('circled');
      await modal.locator('button[type=submit]').click();
      assert.equal(await value.evaluate(input=>input.validationMessage),'数字必须介于 1 和 10 之间。');
      await value.fill('10');
      await modal.locator('button[type=submit]').click();
      await modal.waitFor({state:'hidden'});
      assert.equal(await editor.textContent(),'BB十二⑩');

      /// 实际调整两个对象的顺序，确认主按钮和下拉菜单分别执行对应命令。
      const first=await addFloatingShape(page,'0','top-left');
      const second=await addFloatingShape(page,'2','top-right');
      await openTab(page,'layout');
      await page.locator('#ribbon [data-action=objects]').click();
      await page.locator(`[data-object-select="${first}"]`).click();
      assert.equal(await page.locator('#ribbon [data-menu=writingDirection]').isDisabled(),true);
      assert.equal(await page.locator('#ribbon input[data-change=indentLeft]').isDisabled(),true);
      assert.equal(await page.locator('#ribbon [data-menu=margins]').isEnabled(),true);
      const forward=page.locator('#ribbon [data-action=objectLayer][data-arg=forward]');
      assert.equal(await forward.locator('[data-word-ribbon-slot]').getAttribute('data-word-ribbon-slot'),'13');
      await forward.click();
      assert.ok(await layer(page,first)>await layer(page,second));
      await (await openMenu(page,'objectBackward')).locator('[data-action=objectLayer][data-arg=back]').click();
      assert.ok(await layer(page,first)<await layer(page,second));
    }
    assert.deepEqual(errors,[]);
  } finally {
    await application.close();
  }
}

console.log('word ribbon graphics UI ok at 100%, 125%, 150% and 200%');
