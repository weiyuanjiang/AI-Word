/** @file word-review-references-ui.mjs
 *  @brief 用真实 DOCX 测试多作者修订合并和正文之外的变化。
 */
import {strict as assert} from 'node:assert';
import {mkdtemp,readFile,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {_electron as electron} from 'playwright-core';

const folder=await mkdtemp(join(tmpdir(),'word-review-refs-'));
const input=Object.fromEntries(['original','revised','left','right','third','replaceLeft','conflicting','commentLeft','commentRight'].map(value=>[value,join(folder,`${value}.docx`)]));
const referenceOutput=join(folder,'引用比较.docx'),acceptedOutput=join(folder,'确定引用.docx'),combinedOutput=join(folder,'合并结果验证.docx');
const ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const office='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rel='http://schemas.openxmlformats.org/package/2006/relationships';
const types='http://schemas.openxmlformats.org/package/2006/content-types';
const dated='2026-11-23T08:01:02Z';

/** @brief 生成保留空格的 Word 文字片段。 */
const run=value=>`<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
/** @brief 生成独立的 Word 段落。 */
const para=value=>`<w:p>${run(value)}</w:p>`;
/** @brief 将少量 XML 部件组装成可由本机 Word 打开的文件。 */
function wordFixture(content,parts={}) {
  /// 以真实部件、关系和 Word 命名空间驱动导入及本机验证。
  const filenames=Object.keys(parts);
  const packageParts={
    '[Content_Types].xml':`<Types xmlns="${types}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${filenames.map(name=>`<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${name.replace(/\d+$/,'')}+xml"/>`).join('')}</Types>`,
    '_rels/.rels':`<Relationships xmlns="${rel}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels':`<Relationships xmlns="${rel}">${filenames.map(name=>`<Relationship Id="rId-${name}" Type="${office}/${name.replace(/\d+$/,'')}" Target="${name}.xml"/>`).join('')}</Relationships>`,
    'word/document.xml':`<w:document xmlns:w="${ns}" xmlns:r="${office}"><w:body>${content}</w:body></w:document>`,
  };
  for (const [name,xml] of Object.entries(parts)) packageParts[`word/${name}.xml`]=xml;
  return zipSync(Object.fromEntries(Object.entries(packageParts).map(([name,value])=>[name,strToU8(value)])));
}

/**
 * @brief 创建批注、脚注、尾注和两节页眉页脚与实际引用的版本。
 * @param {boolean} modified 是否生成有差异的修订稿。
 * @returns {Uint8Array} 当前版本的 DOCX。
 */
function referencesFixture(modified) {
  const suffix=modified?'更新':'旧版';
  const story=(kind,text)=>`<w:${kind} xmlns:w="${ns}">${para(text)}</w:${kind}>`;
  const foot=modified?'':'<w:r><w:footnoteReference w:id="2"/></w:r>';
  const later=modified?'<w:r><w:endnoteReference w:id="2"/></w:r>':'';
  const first='<w:sectPr><w:headerReference w:type="first" r:id="rId-header1"/><w:titlePg/></w:sectPr>';
  const last='<w:sectPr><w:headerReference w:type="default" r:id="rId-header2"/><w:footerReference w:type="default" r:id="rId-footer1"/></w:sectPr>';
  const body=`<w:p><w:commentRangeStart w:id="0"/>${run('待审阅一')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:footnoteReference w:id="1"/></w:r>${foot}</w:p>`+
    `<w:p><w:pPr>${first}</w:pPr>${run('第一节')}</w:p><w:p>${run('第二节')}<w:r><w:endnoteReference w:id="1"/></w:r>${later}</w:p>${last}`;
  return wordFixture(body,{
    comments:`<w:comments xmlns:w="${ns}"><w:comment w:id="0" w:author="复核者" w:date="${dated}">${para('批注'+suffix)}</w:comment></w:comments>`,
    footnotes:`<w:footnotes xmlns:w="${ns}"><w:footnote w:id="1">${para('脚注'+suffix)}</w:footnote>${modified?'':`<w:footnote w:id="2">${para('删除的脚注')}</w:footnote>`}</w:footnotes>`,
    endnotes:`<w:endnotes xmlns:w="${ns}"><w:endnote w:id="1">${para('尾注'+suffix)}</w:endnote>${modified?`<w:endnote w:id="2">${para('新增的尾注')}</w:endnote>`:''}</w:endnotes>`,
    header1:story('hdr','第一页抬头'+suffix),header2:story('hdr','主抬头'+suffix),footer1:story('ftr','主落款'+suffix),
  });
}

/** @brief 以原生 Word 元素写入有作者和日期的插入修订。 */
const insert=(id,author,value)=>`<w:ins w:id="${id}" w:author="${author}" w:date="${dated}">${run(value)}</w:ins>`;

await Promise.all([
  writeFile(input.original,referencesFixture(false)),writeFile(input.revised,referencesFixture(true)),
  writeFile(input.left,wordFixture(`<w:p>${run('Alpha')}${insert(15,'甲审阅',' first')}${run(' and Beta.')}</w:p>`)),
  writeFile(input.right,wordFixture(`<w:p>${run('Alpha and Beta')}${insert(19,'乙审阅',' second')}${run('.')}</w:p>`)),
  writeFile(input.third,wordFixture(`<w:p>${insert(20,'丙审阅','Third ')}${run('Alpha and Beta.')}</w:p>`)),
  writeFile(input.replaceLeft,wordFixture(`<w:p><w:del w:id="12" w:author="甲审阅" w:date="${dated}"><w:r><w:delText>Alpha</w:delText></w:r></w:del>${insert(13,'甲审阅','Rho')}${run(' and Beta.')}</w:p>`)),
  writeFile(input.conflicting,wordFixture(`<w:p><w:del w:id="20" w:author="乙审阅" w:date="${dated}"><w:r><w:delText>Alpha</w:delText></w:r></w:del>${insert(21,'乙审阅','Gamma')}${run(' and Beta.')}</w:p>`)),
  writeFile(input.commentLeft,wordFixture(`<w:p><w:commentRangeStart w:id="0"/>${run('Review')}${'<w:commentRangeEnd w:id="0"/>'}</w:p>`,{
    comments:`<w:comments xmlns:w="${ns}"><w:comment w:id="0" w:author="甲批注">${para('甲意见')}</w:comment></w:comments>`,
  })),
  writeFile(input.commentRight,wordFixture(`<w:p><w:commentRangeStart w:id="0"/>${run('Review')}${'<w:commentRangeEnd w:id="0"/>'}</w:p>`,{
    comments:`<w:comments xmlns:w="${ns}"><w:comment w:id="0" w:author="乙批注">${para('乙意见')}</w:comment></w:comments>`,
  })),
]);

const application=await electron.launch({args:['.',`--user-data-dir=${join(folder,'profile')}`,'--force-device-scale-factor=1']});
const first=await application.firstWindow();
const errors=[];

/** @brief 记录脚本异常并限定控件等待时间。 */
function observe(page) {
  page.setDefaultTimeout(12000);
  page.on('pageerror',error=>errors.push(error.message));
}

/** @brief 仅设置系统选择器的输入路径，实际打开和保存经过应用的 IPC。 */
async function routes(original,revised,save,open) {
  await application.evaluate(({dialog},paths)=>{
    /// 同一条测试路径分别覆盖普通打开、两份来源和另存为。
    dialog.showOpenDialog=async(_window,options)=>{
      const file=options.title==='打开原文档'?paths.original:options.title==='打开修订的文档'?paths.revised:paths.open;
      return {canceled:!file,filePaths:file?[file]:[]};
    };
    dialog.showSaveDialog=async()=>({canceled:!paths.save,filePath:paths.save});
    dialog.showMessageBox=async()=>({response:1});
  },{original,revised,save,open});
}

/** @brief 打开功能区审阅选项卡。 */
async function review(page) {
  await page.locator('.tab[data-arg="review"]').click();
}

/** @brief 由比较下拉菜单打开所需命令并选择两份输入文档。 */
async function chooseDocuments(page,action) {
  /// 浏览后保持原生式对话框的来源、作者和更多选项可编辑。
  await review(page);
  await page.locator('.ribbon [data-menu="compareMenu"]').click();
  await page.locator(`.popup [data-action="${action}"]`).click();
  const dialog=page.locator('.word-compare-dialog[open]');
  await dialog.locator('[data-compare-file="original"]').click();
  await dialog.locator('[data-compare-file="revised"]').click();
  await dialog.locator('[data-compare-more]').click();
  return dialog;
}

/** @brief 确认对话框并等待真实的新文档窗口。 */
async function confirmResult(dialog) {
  const [page]=await Promise.all([application.waitForEvent('window'),dialog.locator('[value="accept"]').click()]);
  observe(page);
  return page;
}

/** @brief 打开一个已有结果文件并显示审阅窗格。 */
async function reopen(filename) {
  await routes(null,null,null,filename);
  const [page]=await Promise.all([application.waitForEvent('window'),first.keyboard.press('Control+F12')]);
  observe(page);
  await review(page);
  await page.locator('.ribbon [data-action="revisions"]').click();
  return page;
}

/** @brief 读取指定类别的已生成卡片。 */
const items=(page,category)=>page.locator(`#side-pane [data-comparison-category="${category}"]`);

observe(first);
try {
  await first.locator('[data-action="new"][data-arg="0"]').first().click();
  await routes(input.original,input.revised,referenceOutput,null);
  const dialog=await chooseDocuments(first,'compare');
  for (const key of ['comments','stories','notes']) assert.equal(await dialog.locator(`[name="${key}"]`).isChecked(),true);
  const compared=await confirmResult(dialog);
  await items(compared,'comment').waitFor();
  assert.match(await items(compared,'comment').textContent(),/批注旧版[\s\S]*批注更新/);
  assert.equal(await items(compared,'header').count(),2);
  assert.equal(await items(compared,'footer').count(),1);
  assert.equal(await items(compared,'footnote').count(),2);
  assert.equal(await items(compared,'endnote').count(),2);
  assert.match(await items(compared,'header').first().textContent(),/首页[\s\S]*第一页抬头旧版[\s\S]*第一页抬头更新/);
  await items(compared,'footer').getByRole('button',{name:'查看',exact:true}).click();
  const preview=compared.locator('.word-reference-dialog[open]');
  assert.match(await preview.textContent(),/主落款旧版[\s\S]*主落款更新/);
  await preview.getByRole('button',{name:'关闭',exact:true}).last().click();
  await compared.screenshot({path:join(folder,'引用比较.png')});
  await compared.keyboard.press('F12');
  await compared.waitForFunction(()=>document.title.includes('引用比较'));
  const pending=unzipSync(await readFile(referenceOutput));
  assert.match(strFromU8(pending['docProps/custom.xml']),/wordReferenceChanges/);
  assert.match(strFromU8(pending['word/header1.xml']),/第一页抬头更新/);

  /// 重开后分别接受或拒绝，检查批注部件、脚注引用和两节页码故事。
  await compared.close();
  const opened=await reopen(referenceOutput);
  await items(opened,'comment').getByRole('button',{name:'拒绝',exact:true}).click();
  /// 拒绝后的批注和正文锚点随撤消恢复，可再次作出决定。
  await opened.locator('#quick-access [data-action="undo"]').click();
  await items(opened,'comment').waitFor();
  await items(opened,'comment').getByRole('button',{name:'拒绝',exact:true}).click();
  await items(opened,'header').first().getByRole('button',{name:'拒绝',exact:true}).click();
  await items(opened,'header').getByRole('button',{name:'接受',exact:true}).click();
  await items(opened,'footer').getByRole('button',{name:'拒绝',exact:true}).click();
  await items(opened,'footnote').filter({hasText:'删除的脚注'}).getByRole('button',{name:'接受',exact:true}).click();
  await items(opened,'footnote').getByRole('button',{name:'拒绝',exact:true}).click();
  await items(opened,'endnote').filter({hasText:'新增的尾注'}).getByRole('button',{name:'拒绝',exact:true}).click();
  await items(opened,'endnote').getByRole('button',{name:'接受',exact:true}).click();
  assert.equal(await opened.locator('#side-pane [data-comparison-category]').count(),0);
  await routes(null,null,acceptedOutput,null);
  await opened.keyboard.press('F12');
  await opened.waitForFunction(()=>document.title.includes('确定引用'));
  const resolved=unzipSync(await readFile(acceptedOutput));
  assert.match(strFromU8(resolved['word/comments.xml']),/批注旧版/);
  assert.doesNotMatch(strFromU8(resolved['word/footnotes.xml']),/删除的脚注/);
  assert.match(strFromU8(resolved['word/footnotes.xml']),/脚注旧版/);
  assert.match(strFromU8(resolved['word/endnotes.xml']),/尾注更新/);
  assert.doesNotMatch(strFromU8(resolved['word/endnotes.xml']),/新增的尾注/);
  assert.match(strFromU8(resolved['word/header1.xml']),/第一页抬头旧版/);
  assert.match(strFromU8(resolved['word/header2.xml']),/主抬头更新/);
  assert.match(strFromU8(resolved['word/footer1.xml']),/主落款旧版/);

  /// 两位审阅者在同一段落编辑不同位置，已有作者和日期分别保留。
  await routes(input.left,input.right,combinedOutput,null);
  const combine=await chooseDocuments(first,'combineComparison');
  assert.equal(Math.round((await combine.boundingBox()).width),623);
  await combine.locator('[name="originalAuthor"]').fill('未标记原稿');
  await combine.locator('[name="revisedAuthor"]').fill('未标记修订');
  await combine.screenshot({path:join(folder,'合并文档.png')});
  const merged=await confirmResult(combine);
  await items(merged,'text').first().waitFor();
  assert.equal(await merged.locator('#comparison-sources .word-compare-source').count(),2);
  assert.equal(await items(merged,'text').count(),2);
  assert.match(await merged.locator('#editor').textContent(),/Alpha first and Beta second\./);
  assert.match(await items(merged,'text').allTextContents().then(values=>values.join('\n')),/甲审阅[\s\S]*乙审阅/);
  await merged.keyboard.press('F12');
  await merged.waitForFunction(()=>document.title.includes('合并结果验证'));
  const exported=strFromU8(unzipSync(await readFile(combinedOutput))['word/document.xml']);
  assert.match(exported,/w:author="甲审阅" w:date="2026-11-23T08:01:02Z"/);
  assert.match(exported,/w:author="乙审阅" w:date="2026-11-23T08:01:02Z"/);

  /// 已保存的结果继续加入第三位审阅者，并可独立拒绝其中一个人。
  await routes(combinedOutput,input.third,null,null);
  const third=await confirmResult(await chooseDocuments(first,'combineComparison'));
  await items(third,'text').first().waitFor();
  assert.equal(await items(third,'text').count(),3);
  assert.match(await third.locator('#editor').textContent(),/Third Alpha first and Beta second\./);
  await items(third,'text').filter({hasText:'甲审阅'}).getByRole('button',{name:'拒绝',exact:true}).click();
  assert.match(await third.locator('#editor').textContent(),/Third Alpha and Beta second\./);

  /// 对同一词的并行替换须明确选择来源，采用一侧时仅保留其作者。
  await routes(input.replaceLeft,input.conflicting,null,null);
  const overlapping=await chooseDocuments(first,'combineComparison');
  await overlapping.locator('[value="accept"]').click();
  const preference=first.locator('#dialog[open]').filter({hasText:'发现 1 处相互冲突的修订'});
  await preference.locator('[name="source"][value="original"]').check();
  const conflictResult=await confirmResult(preference);
  await items(conflictResult,'text').first().waitFor();
  assert.match(await conflictResult.locator('#editor').textContent(),/Rho/);
  assert.doesNotMatch(await conflictResult.locator('#editor').textContent(),/Gamma/);

  /// 两个同编号的批注仍关联各自作者，拒绝新增意见保留原稿意见。
  await routes(input.commentLeft,input.commentRight,null,null);
  const commentResult=await confirmResult(await chooseDocuments(first,'combineComparison'));
  await items(commentResult,'comment').getByRole('button',{name:'拒绝',exact:true}).click();
  await review(commentResult);
  await commentResult.locator('.ribbon [data-action="comments"]').click();
  assert.match(await commentResult.locator('#side-pane').textContent(),/甲意见/);
  assert.doesNotMatch(await commentResult.locator('#side-pane').textContent(),/乙意见/);

  /// 三类比较均可取消，正文相同的样例不再生成附属差异。
  await routes(input.original,input.revised,null,null);
  const filtered=await chooseDocuments(first,'compare');
  for (const key of ['comments','stories','notes']) await filtered.locator(`[name="${key}"]`).uncheck();
  await filtered.locator('[value="accept"]').click();
  await first.locator('#toast').filter({hasText:'所选比较项目没有发现差异'}).waitFor();
  assert.deepEqual(errors,[]);
  console.log(JSON.stringify({folder,referenceOutput,acceptedOutput,combinedOutput}));
} catch (error) {
  /// 捕获失败时当前窗口供定位界面交互和文件封装差异。
  await application.windows().at(-1)?.screenshot({path:join(folder,'失败.png')}).catch(()=>{});
  console.error(JSON.stringify({folder,errors}));
  throw error;
} finally {
  await application.close();
}
