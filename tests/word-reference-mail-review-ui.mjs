/**
 * @file word-reference-mail-review-ui.mjs
 * @brief 验证本机引用、邮件和审阅窗口与实际文档数据之间的连接。
 */
import assert from 'node:assert/strict';
import {mkdtemp,readFile,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {_electron as electron} from 'playwright-core';

const directory=await mkdtemp(join(tmpdir(),'word-document-tab-tests-'));
const workbookPath=join(directory,'合成收件人.xlsx');
const output=join(directory,'引用与邮件.docx');
const spreadsheet='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const relationships='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRelationships='http://schemas.openxmlformats.org/package/2006/relationships';

/** @brief 生成带工作表关系、共享字符串和空白单元格的本地测试工作簿。 */
const workbookFiles={
  'xl/workbook.xml':`<workbook xmlns="${spreadsheet}" xmlns:r="${relationships}"><sheets>
    <sheet name="说明" sheetId="1" r:id="rId1"/><sheet name="收件人" sheetId="2" r:id="rId2"/></sheets></workbook>`,
  'xl/_rels/workbook.xml.rels':`<Relationships xmlns="${packageRelationships}">
    <Relationship Id="rId1" Type="${relationships}/worksheet" Target="worksheets/sheet1.xml"/>
    <Relationship Id="rId2" Type="${relationships}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`,
  'xl/sharedStrings.xml':`<sst xmlns="${spreadsheet}"><si><t>名字</t></si><si><t>姓氏</t></si><si><t>市/县</t></si><si><t>邮政编码</t></si>
    <si><t>明</t></si><si><t>周</t></si><si><t>苏州</t></si><si><t>青</t></si><si><t>郑</t></si><si><t>北京</t></si></sst>`,
  'xl/worksheets/sheet1.xml':`<worksheet xmlns="${spreadsheet}"><sheetData/></worksheet>`,
  'xl/worksheets/sheet2.xml':`<worksheet xmlns="${spreadsheet}"><sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c></row>
    <row r="2"><c r="A2" t="s"><v>4</v></c><c r="B2" t="s"><v>5</v></c><c r="C2" t="s"><v>6</v></c><c r="D2"><v>215000</v></c></row>
    <row r="4"><c r="A4" t="s"><v>7</v></c><c r="B4" t="s"><v>8</v></c><c r="C4" t="s"><v>9</v></c></row></sheetData></worksheet>`,
};
await writeFile(workbookPath,zipSync(Object.fromEntries(Object.entries(workbookFiles).map(([name,value])=>[name,strToU8(value)]))));
const app=await electron.launch({args:['.',`--user-data-dir=${join(directory,'profile')}`,'--force-device-scale-factor=1.5']});
const page=await app.firstWindow();
const errors=[];
page.on('pageerror',error=>errors.push(error.message));
page.setDefaultTimeout(8500);

/** @brief 当前正文和可能叠加的本机窗口定位器。 */
const body=page.locator('#editor .document');
const mainDialog=page.locator('#dialog[open]');
const nested=page.locator('dialog.office-page-subdialog[open]:not(#dialog)').last();

/** @brief 通过功能区切换到给定选项卡。 */
async function tab(key) {
  /// 使用正式的选项卡入口，包含命令重绘及自动状态刷新。
  await page.locator(`.tab[data-arg="${key}"]`).click();
}

/** @brief 从功能区菜单选择实际命令。 */
async function menu(key,action,arg) {
  /// 按需使用参数区分同一命令的多个入口。
  await page.locator(`#ribbon [data-menu="${key}"]`).click();
  await page.locator(`.popup [data-action="${action}"]${arg==null?'':`[data-arg="${arg}"]`}`).first().click();
}

/** @brief 提交当前主对话框或指定子窗口。 */
async function accept(window=mainDialog) {
  /// 真正触发窗口的必填检查和确认处理。
  await window.locator('button[type=submit][value=accept]').click();
}

try {
  /// 把系统文件选择限制在测试文件，后续解析、显示、保存全部由实际应用执行。
  await app.evaluate(({dialog},{workbookPath,output})=>{
    dialog.showOpenDialog=async (_owner,options)=>({canceled:false,filePaths:[options.title==='选取数据源'?workbookPath:output]});
    dialog.showSaveDialog=async ()=>({canceled:false,filePath:output});
    dialog.showMessageBox=async ()=>({response:1});
  },{workbookPath,output});
  await page.locator('[data-action=new][data-arg="0"]').first().click();
  await tab('references');
  assert.equal(await page.locator('#ribbon [data-word-document-glyph]').count(),21);

  /// 插入真实的书目域，修改源后更新正文并保存选中的书目样式。
  await menu('citation','citation');
  await mainDialog.locator('[name=author]').fill('王宁');
  await mainDialog.locator('[name=title]').fill('排版实验');
  await mainDialog.locator('[name=year]').fill('2025');
  await mainDialog.locator('[name=publisher]').fill('测试出版社');
  await mainDialog.locator('[name=tag]').fill('BookFixture');
  await accept();
  const citation=body.locator('[data-word-field="CITATION BookFixture"]');
  await citation.getByText('(王宁, 2025)').waitFor();
  await page.locator('#ribbon [data-action=sources]').click();
  await mainDialog.locator('[data-source-list=current]').selectOption('BookFixture');
  assert.equal(await mainDialog.locator('[data-source-command=delete]').isEnabled(),false);
  await mainDialog.locator('[data-source-command=edit]').click();
  await nested.locator('[name=year]').fill('2026');
  await accept(nested);
  await accept();
  await citation.getByText('(王宁, 2026)').waitFor();
  await page.locator('#ribbon [data-change=citationStyle]').selectOption('GB7714');
  await citation.getByText('[1]').waitFor();
  await menu('bibliographyMenu','bibliography','entries');
  await body.locator('[data-word-field=BIBLIOGRAPHY]').getByText(/排版实验/).waitFor();

  /// 目录页码与链接选项保留在节点和原生文档域中。
  await body.press('Control+End');
  await body.press('Enter');
  await body.press('Control+Alt+1');
  await body.press('End');
  await page.keyboard.insertText('试验标题');
  await body.locator('h1').getByText('试验标题').waitFor();
  await menu('toc','customToc');
  await mainDialog.locator('[name=levels]').fill('1');
  await mainDialog.locator('[name=hyperlinks]').uncheck();
  await mainDialog.locator('[name=leader]').selectOption('hyphen');
  await accept();
  await body.locator('.word-toc [data-leader=hyphen]').first().waitFor();
  assert.equal(await body.locator('.word-toc button').count(),0);

  /// 本机脚注设置必须决定实际标签和原生设置部件。
  await body.press('Control+End');
  await page.locator('#ribbon [data-action=footnoteSettings]').click();
  await mainDialog.locator('[name=footnote-format]').selectOption('upperRoman');
  await mainDialog.locator('[name=footnote-start]').fill('4');
  await mainDialog.locator('[name=footnote-restart]').selectOption('eachSect');
  await accept();
  await page.locator('#ribbon [data-action=footnote]').click();
  await mainDialog.locator('textarea[name=value]').fill('使用本地脚注');
  await accept();
  await body.locator('[data-footnote]').getByText('IV').waitFor();
  await page.locator('[data-action=closePane]:visible').first().click();

  /// 以真实的工作表选择、字段映射和条件域预览两条不同的收件人。
  await tab('mailings');
  await menu('mergeRecipients','loadRecipients');
  await mainDialog.locator('[name=sheet]').selectOption('1');
  await accept();
  assert.equal(await page.locator('#ribbon [data-change=recipient]').inputValue(),'1');
  await page.locator('#ribbon [data-action=matchMergeFields]').click();
  assert.equal(await mainDialog.locator('[name=first]').inputValue(),'名字');
  assert.equal(await mainDialog.locator('[data-address-example=city]').textContent(),'苏州');
  await accept();
  await page.locator('#ribbon [data-action=greeting]').click();
  await mainDialog.locator('[data-address-insert-preview]').getByText('您好，周明！').waitFor();
  await accept();
  await menu('mergeRules','mergeCondition','IF');
  await mainDialog.locator('[name=column]').selectOption('市/县');
  await mainDialog.locator('[name=value]').fill('苏州');
  await mainDialog.locator('[name=yes]').fill('苏州结果');
  await mainDialog.locator('[name=no]').fill('北京结果');
  await accept();
  await page.locator('#ribbon [data-action=mergePreview]').click();
  await body.getByText(/您好，周明！苏州结果/).waitFor();
  await page.locator('#ribbon [data-action=mergeNavigate][data-arg="1"]').click();
  await body.getByText(/您好，郑青！北京结果/).waitFor();
  await page.locator('#ribbon [data-action=mergePreview]').click();

  /// 选择记录后，预览只能访问实际参加合并的收件人。
  await page.locator('#ribbon [data-action=recipients]').click();
  await mainDialog.locator('[data-recipient-check="0"]').uncheck();
  await accept();
  await page.locator('#ribbon [data-action=mergePreview]').click();
  await body.getByText(/您好，郑青！北京结果/).waitFor();
  assert.ok(await page.locator('#ribbon [data-action=mergeNavigate][data-arg="1"]').isDisabled());
  await page.locator('#ribbon [data-action=mergePreview]').click();

  /// 修订选项改变编辑视图和后续格式记录，接受后保留新格式。
  await tab('review');
  await page.locator('#ribbon [data-action=reviewOptions]').click();
  await mainDialog.locator('[data-review-advanced]').click();
  await nested.locator('[name=insertColor]').selectOption('#008000');
  await nested.locator('[name=trackFormat]').check();
  await accept(nested);
  await mainDialog.locator('[name=pane]').selectOption('horizontal');
  await accept();
  await page.locator('.work-area.horizontal-review-pane').waitFor();
  await page.locator('[data-action=closePane]:visible').first().click();
  await body.press('Control+End');
  await body.press('Enter');
  await page.keyboard.insertText('格式变化测试');
  await body.press('Shift+Home');
  await page.locator('#ribbon [data-action=tracking]').first().click();
  await tab('home');
  await page.locator('#ribbon [data-action=mark][data-arg=bold]').click();
  await body.locator('[data-kind=insert][data-revision-category=format]').getByText('格式变化测试').waitFor();
  await body.locator('[data-kind=delete][data-revision-category=format]').getByText('格式变化测试').waitFor();
  await tab('review');
  await menu('accept','applyRevisions','keep');
  assert.equal(await body.locator('[data-revision-category=format]').count(),0);
  await body.locator('strong').getByText('格式变化测试').waitFor();

  /// 解包实际保存结果，核验其他 Word 进程也能识别的标准部件。
  await page.locator('#quick-save').click();
  let parts;
  for (let attempt=0;attempt<30&&!parts;attempt++) {
    try { parts=unzipSync(await readFile(output)); }
    catch { await new Promise(resolve=>setTimeout(resolve,100)); }
  }
  assert.ok(parts,'应用应生成可以打开的 DOCX');
  const text=part=>strFromU8(parts[part]);
  assert.match(text('word/document.xml'),/CITATION BookFixture/);
  assert.match(text('word/document.xml'),/BIBLIOGRAPHY/);
  assert.match(text('word/document.xml'),/TOC \\o &quot;1-1&quot;/);
  assert.match(text('word/document.xml'),/MERGEFIELD/);
  assert.match(text('word/settings.xml'),/<w:numRestart w:val="eachSect"/);
  assert.match(text('customXml/item1.xml'),/<b:Year>2026<\/b:Year>/);
  assert.match(text('word/_rels/document.xml.rels'),/customXml.*\.\.\/customXml\/item1\.xml/);
  assert.deepEqual(errors,[]);
  console.log('引用、邮件、审阅操作及 DOCX 部件验收通过。');
} finally {
  await app.close();
}
