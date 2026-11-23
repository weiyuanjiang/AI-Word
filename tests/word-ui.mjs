/** @file word-ui.mjs
 *  @brief 验证 Word 界面设置、常用格式按钮和文档格式往返。
 */
import { _electron as electron } from 'playwright-core';
import { strict as assert } from 'node:assert';
import { mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

/** @brief 使用独立用户数据目录，避免测试覆盖现有配置。 */
const dataDirectory = await mkdtemp(join(tmpdir(), 'word-ui-check-'));
/** @brief 测试保存的文档放在同一独立目录中。 */
const documentPath = join(dataDirectory, 'format-check.docx');
/** @brief 启动生产构建，覆盖真实的 Electron 主进程和渲染进程。 */
const application = await electron.launch({ args: ['.', `--user-data-dir=${dataDirectory}`] });
/** @brief 获取测试窗口并记录未捕获的页面异常。 */
const page = await application.firstWindow();
const errors = [];
page.on('pageerror', error => errors.push(error.message));

/**
 * @brief 打开当前文档的 Word 选项窗口。
 * @returns {Promise<void>} 等待选项窗口显示。
 */
async function openOptions() {
  /// 从功能区进入文件页，再打开选项。
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="options"]').click();
  await page.locator('#dialog[open]').waitFor();
}

/**
 * @brief 读取测试文档中的一个 XML 部件。
 * @param {string} name DOCX 包内的部件路径。
 * @returns {Promise<string>} UTF-8 XML 内容。
 */
async function documentPart(name) {
  /// 每次重新读取文件，确保断言对应最新一次保存。
  const parts = unzipSync(new Uint8Array(await readFile(documentPath)));
  assert.ok(parts[name], `文档缺少部件 ${name}`);
  return strFromU8(parts[name]);
}

try {
  /// 让保存对话框返回测试目录中的文件，其他应用行为保持真实。
  await application.evaluate(({ dialog }, filename) => {
    dialog.showSaveDialog = async () => ({ canceled: false, filePath: filename });
  }, documentPath);

  /// 检查启动页导航图标和空白文档的默认外观。
  await page.locator('[data-action="new"][data-arg="0"]').first().waitFor();
  assert.equal(await page.locator('.backstage-nav [data-arg="home"] svg').count(), 1);
  /// 检查两个进程使用相同的产品名称，并确保测试目录与会话隔离。
  assert.equal(await page.title(), 'AI-Word');
  assert.equal(await application.evaluate(({app})=>app.getName()), 'AI-Word');
  assert.equal(await application.evaluate(({app})=>app.getPath('userData')), dataDirectory);
  /// 从帐户页打开关于窗口并等待实际加载的产品 Logo。
  await page.locator('.backstage-nav [data-arg="account"]').click();
  await page.getByRole('button',{name:'关于 AI-Word',exact:true}).click();
  const about = page.getByRole('dialog',{name:'关于 AI-Word',exact:true});
  await about.waitFor();
  await page.waitForFunction(()=>document.querySelector('#dialog img[src="./ai-word-logo.png"]')?.naturalWidth>0);
  await about.getByRole('button',{name:'关闭',exact:true}).last().click();
  /// 返回启动页并验证新文档的任务栏标题带有产品名。
  await page.locator('.backstage-nav [data-arg="home"]').click();
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await page.locator('.document').waitFor();
  assert.match(await page.title(), / - AI-Word$/);
  assert.equal(await page.locator('#navigation').isHidden(), true);
  assert.equal(await page.locator('#zoom').inputValue(), '100');
  assert.equal(await page.locator('[data-change="fontSize"]').inputValue(), '11');
  /// 首次使用 Ctrl+S 时显示另存为页面，并可返回文档继续编辑。
  await page.locator('.document').press('Control+S');
  assert.equal(await page.locator('#save-format').inputValue(), 'docx');
  await page.locator('[data-action="returnEditor"]').first().click();
  /// 空文档中的批注导航保持禁用，并使用审阅功能区图标。
  await page.locator('[data-action="tab"][data-arg="review"]').click();
  assert.equal(await page.locator('[data-action="deleteComment"]').isDisabled(), true);
  assert.equal(await page.locator('[data-action="commentNavigate"][data-arg="-1"]').isDisabled(), true);
  assert.equal(await page.locator('[data-action="deleteComment"] [data-office-image="ReviewDeleteComment"]').count(), 1);
  await page.locator('[data-action="tab"][data-arg="home"]').click();

  /// 设置空格和制表符标记，并验证跨分类切换会保留尚未确认的值。
  await page.locator('.document').fill('甲 乙\t丙');
  const original = await page.locator('.document').innerText();
  await openOptions();
  await page.locator('[data-option]').getByText('显示', { exact: true }).click();
  assert.equal(await page.locator('[name="paragraphMarks"]').isChecked(), true);
  assert.equal(await page.locator('[name="marks"]').isChecked(), false);
  await page.locator('[name="spaceMarks"]').check();
  await page.locator('[name="tabMarks"]').check();
  await page.locator('[name="showHighlights"]').uncheck();
  await page.locator('[data-option]').getByText('校对', { exact: true }).click();
  await page.locator('[name="repeatedWords"]').uncheck();
  await page.locator('[data-option]').getByText('保存', { exact: true }).click();
  await page.locator('[name="defaultSaveFormat"]').selectOption('docm');
  await page.locator('[data-option]').getByText('显示', { exact: true }).click();
  assert.equal(await page.locator('[name="spaceMarks"]').isChecked(), true);
  await page.locator('#dialog-form button[type="submit"]').click();
  await page.waitForTimeout(400);
  assert.ok(await page.locator('.word-space-mark').count() >= 1);
  assert.ok(await page.locator('.word-tab-mark').count() >= 1);
  assert.equal(await page.locator('.document').innerText(), original);
  /// 突出显示和重复单词检查按各自选项生效。
  await page.locator('.document').fill('repeat repeat');
  await page.locator('.document').press('Control+A');
  await page.locator('#ribbon [data-action="highlight"][data-arg="recent"]').click();
  assert.equal(await page.locator('.document mark').evaluate(element => getComputedStyle(element).backgroundColor), 'rgba(0, 0, 0, 0)');
  await page.locator('[data-action="tab"][data-arg="review"]').click();
  await page.locator('#ribbon [data-action="proof"]').click();
  assert.equal(await page.locator('#side-pane').getByText('检查重复的单词').count(), 0);
  /// 添加和删除批注时，审阅按钮随文档状态启用和禁用。
  await page.locator('#ribbon [data-action="newComment"]').click();
  await page.locator('#dialog [name="value"]').fill('测试批注');
  await page.locator('#dialog-form button[type="submit"]').click();
  await page.waitForFunction(() => !document.querySelector('#ribbon [data-action="deleteComment"]')?.disabled);
  assert.equal(await page.locator('#ribbon [data-action="commentNavigate"][data-arg="1"]').isDisabled(), false);
  await page.locator('#ribbon [data-action="deleteComment"]').click();
  await page.waitForFunction(() => document.querySelector('#ribbon [data-action="deleteComment"]')?.disabled);

  /// 确认首选项持久化，且新文档的另存为界面采用指定格式。
  const settings = JSON.parse(await readFile(join(dataDirectory, 'settings.json'), 'utf8'));
  assert.equal(settings.preferences.defaultSaveFormat, 'docm');
  assert.equal(settings.preferences.spaceMarks, true);
  assert.equal(settings.preferences.repeatedWords, false);
  assert.equal(settings.preferences.showHighlights, false);
  /// 取消选项更改后，已生效的设置和显示保持原样。
  await openOptions();
  await page.locator('[data-option]').getByText('显示', { exact: true }).click();
  await page.locator('[name="spaceMarks"]').uncheck();
  await page.locator('#dialog [data-action="dismissDialog"]').last().click();
  assert.ok(await page.locator('.word-space-mark').count() >= 1);
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="openBackstage"][data-arg="saveAs"]').first().click();
  assert.equal(await page.locator('#save-format').inputValue(), 'docm');
  await page.locator('[data-action="returnEditor"]').first().click();

  /// 通过下划线和项目符号分割按钮设置实际文档格式。
  await page.locator('[data-action="tab"][data-arg="home"]').click();
  await page.locator('.document').fill('Alpha beta');
  await page.locator('.document').press('Control+A');
  /// 常规 Ctrl+U 快捷键继续切换单线下划线。
  await page.locator('.document').press('Control+U');
  assert.equal(await page.locator('.document u[data-word-underline="single"]').count(), 1);
  await page.locator('.document').press('Control+U');
  assert.equal(await page.locator('.document u').count(), 0);
  await page.locator('[data-menu="underlineStyles"]').click();
  await page.locator('[data-action="underlineStyle"][data-arg="double"]').click();
  assert.equal(await page.locator('.document u[data-word-underline="double"]').count(), 1,
    `${await page.locator('.document').innerHTML()}；${await page.locator('#toast').textContent()}`);
  await page.locator('[data-menu="bulletStyles"]').click();
  await page.locator('[data-action="bulletStyle"][data-arg="square"]').click();
  assert.equal(await page.locator('.document ul[data-bullet-style="square"]').count(), 1);

  /// 保存 DOCX 并检查文字线型、列表符号及正文默认字号。
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="openBackstage"][data-arg="saveAs"]').first().click();
  await page.locator('#save-format').selectOption('docx');
  await page.locator('.office-save-row [data-action="saveFromBackstage"]').click();
  await page.waitForFunction(() => document.querySelector('#toast')?.textContent.includes('已保存'));
  assert.match(await documentPart('word/document.xml'), /<w:u w:val="double"\/>/);
  assert.match(await documentPart('word/numbering.xml'), /<w:lvlText w:val="■"\/>/);
  assert.match(await documentPart('word/styles.xml'), /<w:sz w:val="22"\/>/);
  /// 对外保存的文档包以当前产品名称标记其生成器。
  assert.match(await documentPart('docProps/app.xml'), /<Application>AI-Word<\/Application>/);

  /// 切换为大写字母编号并验证再次保存的编号格式。
  await page.locator('[data-menu="numberingStyles"]').click();
  await page.locator('[data-action="numberingStyle"][data-arg="A"]').click();
  assert.equal(await page.locator('.document ol[type="A"]').count(), 1);
  await page.locator('#quick-access [data-action="save"]').click();
  await page.waitForTimeout(500);
  assert.match(await documentPart('word/numbering.xml'), /<w:numFmt w:val="upperLetter"\/>/);
  /// 关闭并重新打开刚保存的文档，确认导入过程恢复下划线和编号。
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="openRecent"]').first().click();
  await page.locator('.document ol[type="A"]').waitFor();
  assert.equal(await page.locator('.document u[data-word-underline="double"]').count(), 1);
  /// 当前名称生成的文档重新打开后继续绑定原保存路径。
  assert.equal(await page.locator('#doc-title-text').textContent(), 'format-check.docx');
  /// 用旧生成器名称构造同格式样本，验证升级后也可直接保存到原文件。
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  const legacyParts = unzipSync(new Uint8Array(await readFile(documentPath)));
  legacyParts['docProps/app.xml'] = strToU8(strFromU8(legacyParts['docProps/app.xml']).replace('<Application>AI-Word</Application>', '<Application>Word Electron</Application>'));
  await writeFile(documentPath,zipSync(legacyParts));
  await page.locator('[data-action="openRecent"]').first().click();
  await page.locator('.document ol[type="A"]').waitFor();
  assert.equal(await page.locator('#doc-title-text').textContent(), 'format-check.docx');
  /// 为新文档启用跳过 Backstage 后，Ctrl+S 直接打开默认格式的保存对话框。
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await openOptions();
  await page.locator('[data-option]').getByText('保存', { exact: true }).click();
  await page.locator('[name="skipBackstage"]').check();
  await page.locator('#dialog-form button[type="submit"]').click();
  const shortcutPath = join(dataDirectory,'shortcut-save.docm');
  await application.evaluate(({ dialog }, filename) => {
    globalThis.wordTestSaveOptions = null;
    dialog.showSaveDialog = async (_window,options) => {
      globalThis.wordTestSaveOptions = options;
      return { canceled:false, filePath:filename };
    };
  },shortcutPath);
  await page.locator('.document').press('Control+S');
  await page.waitForFunction(() => document.title.includes('shortcut-save'));
  const saveOptions = await application.evaluate(() => globalThis.wordTestSaveOptions);
  assert.equal(saveOptions.filters[0].extensions[0], 'docm');
  assert.ok((await readFile(shortcutPath)).byteLength > 0);
  /// 提供本机 Word 生成的样本时，验证图表及嵌入工作簿的完整保留。
  const chartFixture = process.env.WORD_CHART_FIXTURE;
  if (chartFixture) {
    /// 在样本文档的副本中加入扩展关系，检查版本新增的附属图表部件。
    const originalParts = unzipSync(new Uint8Array(await readFile(chartFixture)));
    const chartRelationships = 'word/charts/_rels/chart1.xml.rels';
    const extraRelationship = 'http://example.com/relationships/chart-resource';
    const extraResource = '<chartResource>附属资源</chartResource>';
    const originalRelationships = strFromU8(originalParts[chartRelationships]);
    assert.ok(originalRelationships.includes('</Relationships>'));
    originalParts[chartRelationships] = strToU8(originalRelationships.replace('</Relationships>',
      `<Relationship Id="rId99" Type="${extraRelationship}" Target="custom-resource.xml"/></Relationships>`));
    originalParts['word/charts/custom-resource.xml'] = strToU8(extraResource);
    const extendedFixture = join(dataDirectory,'chart-fixture-extended.docx');
    await writeFile(extendedFixture,zipSync(originalParts));
    /// 关闭上一个文档，并将打开和保存对话框指向独立测试文件。
    await page.locator('[data-action="tab"][data-arg="file"]').click();
    await page.locator('[data-action="closeDocument"]').click();
    const chartCopy = join(dataDirectory,'chart-copy.docx');
    await application.evaluate(({ dialog }, paths) => {
      dialog.showOpenDialog = async () => ({ canceled:false, filePaths:[paths.source] });
      dialog.showSaveDialog = async () => ({ canceled:false, filePath:paths.copy });
    }, { source:extendedFixture, copy:chartCopy });
    await page.locator('[data-action="openBackstage"][data-arg="open"]').first().click();
    await page.locator('[data-action="open"]').first().click();
    await page.locator('.document [data-word-object="wordChart"] .word-chart-preview').waitFor();
    /// 选中图表后显示适用的格式选项卡和布局命令。
    await page.locator('.document [data-word-object="wordChart"]').click();
    await page.locator('[data-action="tab"][data-arg="chartFormat"]').click();
    assert.equal(await page.locator('#ribbon [data-action="objectLayout"]').count(), 1);
    /// 另存为测试副本，再逐字节比较图表、样式和数据工作簿。
    await page.locator('[data-action="tab"][data-arg="file"]').click();
    await page.locator('[data-action="openBackstage"][data-arg="saveAs"]').first().click();
    await page.locator('#save-format').selectOption('docx');
    await page.locator('.office-save-row [data-action="saveFromBackstage"]').click();
    await page.waitForTimeout(800);
    const copiedParts = unzipSync(new Uint8Array(await readFile(chartCopy)));
    const preserved = Object.entries(copiedParts).filter(([name]) => name.startsWith('word/nativeObjects/')).map(([,value]) => Buffer.from(value));
    for (const name of ['word/charts/chart1.xml','word/charts/style1.xml','word/charts/colors1.xml','word/embeddings/Microsoft_Excel_Worksheet.xlsx']) {
      assert.ok(preserved.some(value => value.equals(Buffer.from(originalParts[name]))), `图表部件未保留：${name}`);
    }
    /// 扩展关系及其目标部件也应出现在保存后的文档包中。
    assert.ok(preserved.some(value => value.equals(Buffer.from(originalParts['word/charts/custom-resource.xml']))));
    assert.ok(Object.entries(copiedParts).some(([name,value]) => name.endsWith('.rels') && strFromU8(value).includes(extraRelationship)));
    /// 再次打开和保存项目生成的副本，检查原生关系在重复往返时仍然有效。
    await page.locator('[data-action="tab"][data-arg="file"]').click();
    await page.locator('[data-action="closeDocument"]').click();
    const secondCopy = join(dataDirectory,'chart-copy-2.docx');
    await application.evaluate(({ dialog }, paths) => {
      dialog.showOpenDialog = async () => ({ canceled:false, filePaths:[paths.source] });
      dialog.showSaveDialog = async () => ({ canceled:false, filePath:paths.copy });
    }, { source:chartCopy, copy:secondCopy });
    await page.locator('[data-action="openBackstage"][data-arg="open"]').first().click();
    await page.locator('[data-action="open"]').first().click();
    await page.locator('.document [data-word-object="wordChart"] .word-chart-preview').waitFor();
    await page.locator('[data-action="tab"][data-arg="file"]').click();
    await page.locator('[data-action="openBackstage"][data-arg="saveAs"]').first().click();
    await page.locator('#save-format').selectOption('docx');
    await page.locator('.office-save-row [data-action="saveFromBackstage"]').click();
    await page.waitForTimeout(800);
    const secondParts = unzipSync(new Uint8Array(await readFile(secondCopy)));
    const preservedAgain = Object.entries(secondParts).filter(([name]) => name.startsWith('word/nativeObjects/')).map(([,value]) => Buffer.from(value));
    assert.ok(preservedAgain.some(value => value.equals(Buffer.from(originalParts['word/embeddings/Microsoft_Excel_Worksheet.xlsx']))));
    assert.ok(preservedAgain.some(value => value.equals(Buffer.from(originalParts['word/charts/custom-resource.xml']))));
    assert.ok(Object.entries(secondParts).some(([name,value]) => name.endsWith('.rels') && strFromU8(value).includes(extraRelationship)));
    console.log(`原生图表及工作簿保留检查通过：${chartCopy}`);
  }
  assert.deepEqual(errors, []);
  console.log('界面默认值、选项持久化、格式标记、下划线及列表保存检查通过。');
} finally {
  /// 退出测试应用；测试目录保留用于检查测试结果。
  await application.evaluate(({ app }) => app.exit(0)).catch(() => {});
}
