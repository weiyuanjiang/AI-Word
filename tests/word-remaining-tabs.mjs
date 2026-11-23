/** @file word-remaining-tabs.mjs
 *  @brief 验证本机设置、设计图库、审阅和高级图表生产构建。
 */
import { strict as assert } from 'node:assert';
import { mkdtemp,readFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname,join } from 'node:path';
import { strFromU8,unzipSync } from 'fflate';
import { _electron as electron } from 'playwright-core';

/** @brief 在独立配置目录中运行，保留可在本机 Word 打开的测试文件。 */
const folder=await mkdtemp(join(tmpdir(),'word-remaining-tabs-'));
const saved=join(folder,'高级图表和功能区.docx');
const profile=join(folder,'profile');
const application=await electron.launch({args:['.',`--user-data-dir=${profile}`,'--force-device-scale-factor=1.5']});
const page=await application.firstWindow();
const errors=[];
page.on('pageerror',error=>errors.push(error.message));
page.setDefaultTimeout(9000);

/**
 * @brief 根据功能区标识切换主选项卡。
 * @param {string} key 选项卡标识。
 */
async function tab(key) {
  /// 等待对应的按钮可用后切换，移动焦点不影响正文选区。
  await page.locator(`.tab[data-arg="${key}"]`).click();
}

/**
 * @brief 打开选项窗口并选择指定类别。
 * @param {string} title 选项类别的本地化名称。
 */
async function settings(title) {
  /// 从文件页进入真实的选项窗口。
  await tab('file');
  await page.locator('[data-action="options"]').click();
  await page.locator('#dialog[open] .option-list').getByRole('button',{name:title,exact:true}).click();
}

/** @brief 在当前模态窗口确认选项。 */
async function accept() {
  /// 固定在当前打开的对话框提交表单。
  await page.locator('#dialog[open] button[type="submit"]').click();
}

/**
 * @brief 插入指定的高级图表，检查图库缩略图和图表设计功能区。
 * @param {string} family 图表类别。
 * @param {string} subtype 图表子类型。
 * @param {Function} [before] 在图库确认前配置组合图系列。
 * @param {Function} [data] 在数据表确认前填入测试值。
 */
async function chart(family,subtype,before,data) {
  /// 将选区放在文末，依次操作图表图库与其嵌入数据窗口。
  await tab('insert');
  await page.locator('[data-action="chart"]:visible').click();
  assert.equal(await page.locator('[data-chart-family]').count(),19);
  await page.locator(`[data-chart-family="${family}"]`).click();
  await page.locator(`[data-chart-subtype="${subtype}"]`).click();
  assert.equal(await page.locator(`[data-chart-subtype="${subtype}"] svg`).count(),1);
  if (before) await before();
  await accept();
  await page.locator('.word-chart-sheet').waitFor();
  if (data) await data();
  await accept();
  await page.locator('[data-menu="quickChartLayout"] svg[data-office-art="vector"]').waitFor();
}

try {
  /// 重定向系统保存对话框，验证选项页提供的目录确实到达主进程。
  await application.evaluate(({dialog},filename)=>{
    dialog.showSaveDialog=async (_owner,options)=>{
      globalThis.wordSelectedPath=options.defaultPath;
      return {canceled:false,filePath:filename};
    };
  },saved);
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  const body=page.locator('#editor .document');
  assert.ok(await page.evaluate(()=>devicePixelRatio>=1.5));
  await settings('显示');
  await page.locator('[name="pageWhiteSpace"]').uncheck();
  await accept();
  assert.equal(await page.locator('#canvas.hide-page-space').count(),1);

  /// 检查跨类别保存、快速访问位置和高级选项的落地状态。
  await settings('保存');
  await page.locator('[name="defaultSaveDirectory"]').fill(folder);
  await page.locator('[name="autoRecoverMinutes"]').fill('4');
  await page.getByRole('button',{name:'高级',exact:true}).click();
  await page.locator('[name="pasteMode"]').selectOption('text');
  await page.getByRole('button',{name:'快速访问工具栏',exact:true}).click();
  await page.locator('[name="quickNew"]').check();
  await page.locator('[name="quickBelowRibbon"]').check();
  await accept();
  assert.ok(await page.locator('#quick-access-below #quick-new').isVisible());
  await settings('保存');
  assert.equal(await page.locator('[name="autoRecoverMinutes"]').inputValue(),'4');
  await accept();

  /// 验证设计元素使用矢量图标并真正改变持久化的文档主题。
  await tab('design');
  assert.equal(await page.locator('[data-menu="themes"] [data-office-art="vector"]').count(),1);
  await page.locator('[data-menu="themes"]').click();
  await page.locator('.popup [data-arg="theme,Office Theme"]').click();
  await page.locator('[data-menu="themeColors"]').click();
  await page.locator('.popup [data-arg="themeColors,Blue"]').click();
  await page.locator('[data-word-style-strip] [data-arg="wordStyleSet,word2023"]').click();

  /// 简繁转换与审阅标记分别在实际正文上生效。
  await body.fill('汉语文档');
  await tab('review');
  await page.locator('#ribbon [data-action="convertChinese"][data-arg="traditional"]').click();
  await body.getByText('漢語文檔').waitFor();
  await page.locator('[data-action="tracking"]').first().click();
  await body.press('End');
  await page.keyboard.insertText('修订内容');
  await body.locator('[data-kind="insert"]').waitFor();
  await page.locator('[data-menu="reviewDisplay"]').click();
  await page.locator('.popup [data-arg="simple"]').click();
  assert.equal(await page.locator('body.review-simple').count(),1);
  await page.locator('[data-action="tracking"]').first().click();

  /// 脚注起始值和编号样式同时更新编辑器和 DOCX 配置。
  await tab('references');
  await page.locator('[data-action="footnoteSettings"]').click();
  await page.locator('[name="footnote-format"]').selectOption('lowerRoman');
  await page.locator('[name="footnote-start"]').fill('5');
  await accept();
  await page.locator('[data-action="footnote"]').first().click();
  await page.locator('#dialog textarea[name="value"]').fill('测试脚注');
  await accept();
  await body.getByText('v',{exact:true}).waitFor();
  await page.locator('[data-action="closePane"]').click();

  /// 邮件收件人查找会把实际显示记录移动到匹配条目。
  await tab('mailings');
  await page.locator('[data-menu="mergeRecipients"]').click();
  await page.locator('.popup [data-action="newRecipients"]').click();
  /// 在本机地址表中直接输入两条数据，保持实际输入格和列名。
  await page.locator('[data-address-row="0"][data-address-column="1"]').fill('张三');
  await page.locator('[data-address-row="0"][data-address-column="6"]').fill('北京');
  await page.locator('[data-address-action="add"]').click();
  await page.locator('[data-address-row="1"][data-address-column="1"]').fill('李四');
  await page.locator('[data-address-row="1"][data-address-column="6"]').fill('苏州');
  await accept();
  await page.locator('[data-action="findRecipient"]').click();
  await page.locator('#dialog [name="query"]').fill('苏州');
  await accept();
  assert.equal(await page.locator('[data-change="recipient"]').inputValue(),'2');
  await page.locator('[data-action="mergePreview"]').click();

  /// 缩放为 75% 后使用横页检查跨页内容及可编辑状态。
  await tab('view');
  await page.locator('.ribbon [data-action="zoomDialog"]').click();
  await page.locator('[name="zoomMode"][value="75"]').check();
  await accept();
  assert.equal(await page.locator('#zoom').inputValue(),'75');
  await body.press('Control+End');
  await body.press('Control+Enter');
  await page.keyboard.insertText('横页验证');
  await page.locator('[data-action="sidePages"]').click();
  await page.locator('#canvas.side-mode').waitFor();
  assert.equal(await body.getAttribute('contenteditable'),'true');
  await page.waitForFunction(()=>Number(document.querySelector('#page').style.getPropertyValue('--side-page-count'))>=2);
  await page.locator('[data-action="vertical"]').click();

  /// 核对瀑布图的数据、内嵌工作簿和可保存配色。
  await body.press('Control+End');
  await chart('waterfall','waterfall',null,async()=>{
    await page.locator('.word-chart-sheet input[aria-label="B2"]').fill('140');
  });
  await page.locator('[data-menu="chartColors"]').click();
  await page.locator('.popup [data-arg="cool"]').click();
  await page.locator('.ribbon [data-action="chartStyle"][data-arg="4"]').click();
  await page.locator('[data-menu="chartElements"]').click();
  await page.locator('.popup [data-arg="legend"]').click();
  await body.press('Control+End');
  await body.press('End');
  await body.press('Enter');

  /// 自定义组合图需要保存每个系列的图形和次坐标轴。
  await chart('combo','combo-custom',async()=>{
    await page.locator('[data-combo-plot="2"]').selectOption('line');
    await page.locator('[data-combo-axis="2"]').check();
  });
  await body.press('F12');
  await page.waitForFunction(()=>document.title.includes('高级图表和功能区'));
  assert.equal(dirname(await application.evaluate(()=>globalThis.wordSelectedPath)),folder);
  const parts=unzipSync(await readFile(saved));
  const xml=Object.entries(parts).filter(([name])=>name.endsWith('.xml')).map(([,bytes])=>strFromU8(bytes));
  const waterfall=xml.find(part=>part.includes('layoutId="waterfall"'));
  assert.ok(waterfall?.includes('>140</cx:pt>')&&waterfall.includes('<cx:subtotals>')&&!waterfall.includes('we:editor'));
  assert.ok(xml.some(part=>part.includes('<c:lineChart>')&&part.includes('<c:barChart>')&&part.includes('91491005')));
  assert.ok(xml.some(part=>part.includes('chartex+xml'))&&xml.some(part=>part.includes('w:numStart w:val="5"')));
  assert.ok(parts['word/theme/theme1.xml']);
  assert.equal(Object.keys(parts).filter(name=>name.endsWith('.xlsx')).length,2);
  /// 原生图表保存到标准部件路径，自定义属性存放在 Excel 数据包中。
  const workbook=unzipSync(Object.entries(parts).find(([name])=>name.startsWith('word/embeddings/chartEx')&&name.endsWith('.xlsx'))[1]);
  assert.ok(strFromU8(workbook['docProps/custom.xml']).includes('WordElectronChart'));
  assert.ok(Object.keys(parts).some(name=>name.endsWith('-preview.png')));
  /// 重新打开后，工作簿中的编辑标记继续支持实际数据修改。
  await tab('file');
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="openRecent"]').first().click();
  const reopened=body.locator('[data-word-object="wordChart"]').first();
  await reopened.click();
  await tab('chartDesign');
  await page.locator('.ribbon [data-action="chartEditData"][aria-label="编辑数据"]').click();
  assert.equal(await page.locator('.word-chart-sheet [aria-label="B2"]').inputValue(),'140');
  /// 只读检查完成后取消，避免产生一项新的未保存事务。
  await page.locator('#dialog[open]').getByRole('button',{name:'取消',exact:true}).click();
  assert.deepEqual(errors,[]);
  console.log('设计、引用、邮件、审阅、横页、设置及高级图表通过',saved);
} finally {
  /// 收尾时关闭测试窗口，各测试文件继续供本机 Word 对照。
  await application.close();
}
