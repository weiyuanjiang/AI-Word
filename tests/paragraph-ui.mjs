/**
 * @file paragraph-ui.mjs
 * @brief 验证段落工具组的菜单、编辑行为以及 DOCX 往返。
 */
import { _electron as electron } from 'playwright-core';
import { strict as assert } from 'node:assert';
import { mkdtemp, readFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

/** @brief 在隔离目录中保存设置和测试文档。 */
const directory=await mkdtemp(join(tmpdir(),'word-paragraph-check-'));
/** @brief 使用独立的 Electron 用户数据，避免影响正在使用的应用。 */
const application=await electron.launch({args:['.',`--user-data-dir=${directory}`]});
const page=await application.firstWindow();
const errors=[];
page.on('pageerror',error=>errors.push(error.message));

/**
 * @brief 设置测试用文件对话框的读写位置。
 * @param {string} filename 测试 DOCX 路径。
 * @returns {Promise<void>} 完成主进程对话框替换。
 */
async function useDocument(filename) {
  /// 文件对话框只指向测试目录，不操作用户文档。
  await application.evaluate(({dialog},path)=>{
    dialog.showSaveDialog=async()=>({canceled:false,filePath:path});
    dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});
  },filename);
}

/**
 * @brief 读取 DOCX 包中的 XML 文件。
 * @param {string} filename 测试文档路径。
 * @param {string} part 文档包内的部件名称。
 * @returns {Promise<string>} XML 字符串。
 */
async function readPart(filename,part) {
  /// 每次从磁盘重新读取，确保断言针对最新保存结果。
  const parts=unzipSync(new Uint8Array(await readFile(filename)));
  assert.ok(parts[part],`文档缺少 ${part}`);
  return strFromU8(parts[part]);
}

/**
 * @brief 保存当前文档并等待写入完成。
 * @returns {Promise<void>} 保存提示出现后返回。
 */
async function saveDocument() {
  /// 工具栏保存命令经过真实的 Electron 文档写入流程。
  await page.locator('#quick-access [data-action="save"]').click();
  await page.waitForTimeout(450);
}

try {
  /// 新建文档并验证空白段落的默认对齐状态。
  const first=join(directory,'paragraph-formats.docx');
  await useDocument(first);
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await page.locator('.document').waitFor();
  assert.equal(await page.locator('#ribbon [data-action="align"][data-arg="left"]').getAttribute('aria-pressed'),'true');
  await page.locator('.document').fill('甲');

  /// 对照 Word 验证项目符号库顺序和菱形符号的文档保存。
  await page.locator('[data-menu="bulletStyles"]').click();
  if (process.env.WORD_UI_SCREENSHOTS) await page.screenshot({path:join(directory,'bullet-menu.png')});
  assert.equal(await page.locator('.word-bullet-gallery button').count(),8);
  assert.equal(await page.locator('.popup').getByText('定义新项目符号…').count(),1);
  await page.locator('[data-action="bulletStyle"][data-arg="diamond"]').click();
  assert.equal(await page.locator('.document ul[data-bullet-style="diamond"]').count(),1);
  await saveDocument();
  assert.match(await readPart(first,'word/numbering.xml'),/<w:lvlText w:val="◆"\/>/);

  /// 自定义项目符号的字符、字体和对齐方式可应用并写入文档。
  await page.locator('[data-menu="bulletStyles"]').click();
  await page.locator('[data-action="defineBullet"]').click();
  await page.locator('[data-bullet-pick="symbol"]').click();
  await page.locator('[data-bullet-symbol="✓"]').click();
  await page.locator('#dialog [name="align"]').selectOption('right');
  await page.locator('#dialog-form button[type="submit"]').click();
  assert.equal(await page.locator('.document ul[data-bullet-style="custom"][data-bullet-symbol="✓"]').count(),1);
  await saveDocument();
  const customNumbering=await readPart(first,'word/numbering.xml');
  assert.match(customNumbering,/<w:lvlText w:val="✓"\/>/);
  assert.match(customNumbering,/<w:lvlJc w:val="right"\/>/);
  assert.match(customNumbering,/w:ascii="Segoe UI Symbol"/);

  /// 自定义图片可从文件选择并作为图片项目符号写入 DOCX。
  await application.evaluate(({dialog},path)=>{
    dialog.showOpenDialog=async()=>({canceled:false,filePaths:[path]});
  },join(process.cwd(),'src','office-picture-bullet.gif'));
  await page.locator('[data-menu="bulletStyles"]').click();
  await page.locator('[data-action="defineBullet"]').click();
  await page.locator('[data-bullet-pick="picture"]').click();
  await page.waitForFunction(()=>document.querySelector('#dialog [name="bulletImage"]')?.value.startsWith('data:image/png;base64,'));
  await page.locator('#dialog-form button[type="submit"]').click();
  await saveDocument();
  assert.match(await readPart(first,'word/_rels/numbering.xml.rels'),/numbering-bullet1\.png/);

  /// 图片项目符号以独立图片部件保存，并在重新打开后继续显示。
  await page.locator('[data-menu="bulletStyles"]').click();
  await page.locator('[data-action="bulletStyle"][data-arg="picture"]').click();
  assert.equal(await page.locator('.document ul[data-bullet-style="picture"]').count(),1);
  await saveDocument();
  assert.match(await readPart(first,'word/numbering.xml'),/<w:numPicBullet w:numPicBulletId="0">/);
  assert.match(await readPart(first,'word/numbering.xml'),/<v:imagedata r:id="rId1" o:title="msoC8C4"\/>/);
  assert.match(await readPart(first,'word/_rels/numbering.xml.rels'),/numbering-bullet1\.gif/);
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="openRecent"]').first().click();
  await page.locator('.document ul[data-bullet-style="picture"]').waitFor();

  /// 切换为中文括号编号，检查图库预览、Word 类型和编号文本。
  await page.locator('[data-menu="numberingStyles"]').click();
  if (process.env.WORD_UI_SCREENSHOTS) await page.screenshot({path:join(directory,'numbering-menu.png')});
  assert.equal(await page.locator('.word-number-gallery button').count(),8);
  await page.locator('[data-action="numberingStyle"][data-arg="chinese-paren"]').click();
  assert.equal(await page.locator('.document ol[data-number-style="chinese-paren"]').count(),1);
  await saveDocument();
  assert.match(await readPart(first,'word/numbering.xml'),/<w:numFmt w:val="chineseCounting"\/>/);
  assert.match(await readPart(first,'word/numbering.xml'),/<w:lvlText w:val="\(%1\)"\/>/);

  /// 从编号图库移除列表，并设置分散对齐、段落边框与底纹。
  await page.locator('.document').press('Control+A');
  await page.locator('[data-menu="numberingStyles"]').click();
  await page.locator('[data-action="numberingStyle"][data-arg="none"]').click();
  assert.equal(await page.locator('.document ol').count(),0,`移除编号后的内容：${await page.locator('.document').innerHTML()}；${await page.locator('#toast').textContent()}；${await page.locator('.document').evaluate(el=>JSON.stringify({selection:el.editor.state.selection.toJSON(),active:el.editor.isActive('orderedList')}))}`);
  await page.locator('.document p').first().click();
  await page.locator('[data-action="align"][data-arg="distributed"]').click();
  assert.equal(await page.locator('[data-action="align"][data-arg="distributed"]').getAttribute('aria-pressed'),'true');
  await page.locator('[data-menu="borders"]').click();
  await page.locator('[data-action="paragraphBorder"][data-arg="bottom"]').click();
  assert.equal(await page.locator('.document p[data-paragraph-borders]').count(),1,
    `${await page.locator('.document').innerHTML()}；${await page.locator('#toast').textContent()}；${errors.join(';')}`);
  await page.locator('[data-menu="shade"]').click();
  assert.equal(await page.locator('.popup .color-cell').count(),70);
  await page.locator('.popup [data-action="shade"][data-arg="#ffff00"]').click();
  await page.locator('[data-menu="spacing"]').click();
  await page.locator('[data-action="paragraphSpacing"][data-arg="before"]').click();
  await saveDocument();
  const documentXml=await readPart(first,'word/document.xml');
  assert.match(documentXml,/<w:jc w:val="distribute"\/>/);
  assert.match(documentXml,/<w:bottom w:val="single"/);
  assert.match(documentXml,/w:fill="FFFF00"/i);
  assert.match(documentXml,/w:before="240"/);

  /// 关闭并重开文档，验证边框与分散对齐能重新显示。
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="openRecent"]').first().click();
  await page.locator('.document p[data-paragraph-borders]').waitFor();
  assert.equal(await page.locator('.document p[data-word-distributed="true"]').count(),1);

  /// 用新文档验证多级列表增加层级后的保存和重开。
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  const second=join(directory,'multilevel.docx');
  await useDocument(second);
  await page.locator('.document').fill('一级');
  await page.locator('[data-menu="lists"]').click();
  if (process.env.WORD_UI_SCREENSHOTS) await page.screenshot({path:join(directory,'multilevel-menu.png')});
  await page.locator('[data-action="multilevelStyle"][data-arg="decimal"]').click();
  await page.locator('.document').press('End');
  await page.locator('.document').press('Enter');
  await page.keyboard.insertText('二级');
  await page.locator('#ribbon [data-action="indent"][data-arg="18"]').click();
  assert.equal(await page.locator('.document ol[data-multilevel-style="decimal"] ol').count(),1);
  await saveDocument();
  const numbering=await readPart(second,'word/numbering.xml');
  const multiDocument=await readPart(second,'word/document.xml');
  assert.match(numbering,/<w:lvlText w:val="%1\.%2"\/>/);
  assert.match(multiDocument,/<w:ilvl w:val="1"\/>/);
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="openRecent"]').first().click();
  await page.locator('.document ol[data-multilevel-style="decimal"] ol').waitFor();

  /// 对正文段落进行降序排序，确认原有粗体格式随段落保留。
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await page.locator('.document').fill('甲');
  await page.locator('.document').press('End');
  await page.locator('.document').press('Enter');
  await page.keyboard.insertText('乙');
  await page.locator('.document').press('Control+A');
  await page.locator('[data-action="mark"][data-arg="bold"]').click();
  await page.locator('[data-action="sort"]').click();
  await page.locator('#dialog [name="direction"][value="desc"]').check();
  await page.locator('#dialog-form button[type="submit"]').click();
  /// 对话框确认通过关闭事件提交排序，等待段落事务改变正文顺序。
  await page.waitForFunction(()=>document.querySelector('.document > p')?.textContent==='乙');
  assert.deepEqual(await page.locator('.document > p').allTextContents(),['乙','甲']);
  assert.equal(await page.locator('.document strong').count(),2);

  /// 对所选文字设置双行合一，并检查括号和 Word 文字版式标记。
  await page.locator('.document > p').first().click();
  await page.keyboard.press('End');
  await page.keyboard.press('Shift+Home');
  await page.locator('[data-menu="asianLayout"]').click();
  await page.locator('[data-action="twoLines"]').click();
  await page.locator('#dialog [name="withBrackets"]').check();
  await page.locator('#dialog [name="brackets"]').selectOption('square');
  await page.locator('#dialog-form button[type="submit"]').click();
  await page.locator('.document [data-east-asian-brackets="square"]').waitFor();
  assert.equal(await page.locator('.document [data-east-asian-brackets="square"]').count(),1);
  /// 调整另一段文字的宽度，并检查其 Word 宽度标记。
  await page.locator('.document > p').nth(1).click();
  await page.keyboard.press('End');
  await page.keyboard.press('Shift+Home');
  await page.waitForFunction(()=>!document.querySelector('.document').editor.state.selection.empty);
  await page.locator('[data-menu="asianLayout"]').click();
  await page.locator('[data-action="fitText"]').click();
  await page.locator('#dialog [name="width"]').fill('3');
  await page.locator('#dialog-form button[type="submit"]').click();
  await page.locator('.document [data-word-fit-text]').waitFor();
  assert.equal(await page.locator('.document [data-word-fit-text]').count(),1,`${await page.locator('.document').innerHTML()}；${await page.locator('#toast').textContent()}；${errors.join(';')}`);
  const sorted=join(directory,'sorted.docx');
  await useDocument(sorted);
  await saveDocument();
  assert.match(await readPart(sorted,'word/document.xml'),/<w:eastAsianLayout [^>]*w:combine="1" w:combineBrackets="square"\/>/);
  assert.match(await readPart(sorted,'word/document.xml'),/<w:fitText w:val="660" w:id="\d+"\/>/);

  /// 合并字符使用 Word EQ 域保存，重新打开后继续显示原文。
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  const mergedFile=join(directory,'merged-characters.docx');
  await useDocument(mergedFile);
  await page.locator('.document').fill('合并文字');
  await page.locator('.document').press('Control+A');
  await page.locator('[data-menu="asianLayout"]').click();
  await page.locator('[data-action="mergeCharacters"]').click();
  await page.locator('#dialog-form button[type="submit"]').click();
  assert.equal(await page.locator('.document .word-merged-characters').textContent(),'合并文字');
  await saveDocument();
  assert.match(await readPart(mergedFile,'word/document.xml'),/EQ \\o\(\\s\\up 6\(/);
  await page.locator('[data-action="tab"][data-arg="file"]').click();
  await page.locator('[data-action="closeDocument"]').click();
  await page.locator('[data-action="openRecent"]').first().click();
  await page.locator('.document .word-merged-characters').waitFor();
  assert.equal(await page.locator('.document .word-merged-characters').textContent(),'合并文字');

  /// 设置纵横混排，检查方向和适应行宽标记。
  await page.locator('.document').click();
  await page.keyboard.press('Control+End');
  await page.keyboard.press('Enter');
  await page.keyboard.insertText('2026');
  await page.keyboard.press('Shift+Home');
  await page.waitForFunction(()=>!document.querySelector('.document').editor.state.selection.empty);
  await page.locator('[data-menu="asianLayout"]').click();
  await page.locator('[data-action="verticalMix"]').click();
  await page.locator('#dialog-form button[type="submit"]').click();
  await page.locator('.document [data-east-asian-vertical]').waitFor();
  assert.equal(await page.locator('.document [data-east-asian-vertical]').count(),1);
  await saveDocument();
  assert.match(await readPart(mergedFile,'word/document.xml'),/<w:eastAsianLayout [^>]*w:vert="1" w:vertCompress="1"\/>/);

  /// 提供本机 Word 的样例时，验证原有图片项目符号及图片数据的往返。
  const pictureFixture=process.env.WORD_PICTURE_FIXTURE;
  if (pictureFixture) {
    await page.locator('[data-action="tab"][data-arg="file"]').click();
    await page.locator('[data-action="closeDocument"]').click();
    const pictureCopy=join(directory,'word-picture-copy.docx');
    await application.evaluate(({dialog},paths)=>{
      dialog.showOpenDialog=async()=>({canceled:false,filePaths:[paths.source]});
      dialog.showSaveDialog=async()=>({canceled:false,filePath:paths.copy});
    },{source:pictureFixture,copy:pictureCopy});
    await page.locator('[data-action="openBackstage"][data-arg="open"]').first().click();
    await page.locator('[data-action="open"]').first().click();
    await page.locator('.document ul[data-bullet-style="picture"]').waitFor();
    await page.locator('[data-action="tab"][data-arg="file"]').click();
    await page.locator('[data-action="openBackstage"][data-arg="saveAs"]').first().click();
    await page.locator('.office-save-row [data-action="saveFromBackstage"]').click();
    await page.waitForTimeout(450);
    const source=unzipSync(new Uint8Array(await readFile(pictureFixture)));
    const output=unzipSync(new Uint8Array(await readFile(pictureCopy)));
    assert.deepEqual(Buffer.from(output['word/media/numbering-bullet1.gif']),Buffer.from(source['word/media/image1.gif']));
    assert.match(strFromU8(output['word/numbering.xml']),/<w:lvlPicBulletId w:val="0"\/>/);
    console.log(`本机 Word 图片项目符号往返通过：${pictureCopy}`);
  }
  /// 导入本机 Word 的双行合一样例并验证原始版式可重新保存。
  const combinedFixture=process.env.WORD_TWO_LINES_FIXTURE;
  if (combinedFixture) {
    await page.locator('[data-action="tab"][data-arg="file"]').click();
    await page.locator('[data-action="closeDocument"]').click();
    const combinedCopy=join(directory,'word-two-lines-copy.docx');
    await application.evaluate(({dialog},paths)=>{
      dialog.showOpenDialog=async()=>({canceled:false,filePaths:[paths.source]});
      dialog.showSaveDialog=async()=>({canceled:false,filePath:paths.copy});
    },{source:combinedFixture,copy:combinedCopy});
    await page.locator('[data-action="openBackstage"][data-arg="open"]').first().click();
    await page.locator('[data-action="open"]').first().click();
    await page.locator('.document [data-east-asian-combine]').waitFor();
    await page.locator('[data-action="tab"][data-arg="file"]').click();
    await page.locator('[data-action="openBackstage"][data-arg="saveAs"]').first().click();
    await page.locator('.office-save-row [data-action="saveFromBackstage"]').click();
    await page.waitForTimeout(450);
    assert.match(await readPart(combinedCopy,'word/document.xml'),/<w:eastAsianLayout [^>]*w:combine="1"/);
    console.log(`本机 Word 双行合一往返通过：${combinedCopy}`);
  }
  /// 读取 Word 原生的合并字符域，避免没有缓存结果的文字消失。
  const mergedFixture=process.env.WORD_MERGED_FIXTURE;
  if (mergedFixture) {
    await page.locator('[data-action="tab"][data-arg="file"]').click();
    await page.locator('[data-action="closeDocument"]').click();
    const mergedCopy=join(directory,'word-merged-copy.docx');
    await application.evaluate(({dialog},paths)=>{
      dialog.showOpenDialog=async()=>({canceled:false,filePaths:[paths.source]});
      dialog.showSaveDialog=async()=>({canceled:false,filePath:paths.copy});
    },{source:mergedFixture,copy:mergedCopy});
    await page.locator('[data-action="openBackstage"][data-arg="open"]').first().click();
    await page.locator('[data-action="open"]').first().click();
    await page.locator('.document .word-merged-characters').waitFor();
    assert.equal(await page.locator('.document .word-merged-characters').textContent(),'示例文字');
    await page.locator('[data-action="tab"][data-arg="file"]').click();
    await page.locator('[data-action="openBackstage"][data-arg="saveAs"]').first().click();
    await page.locator('.office-save-row [data-action="saveFromBackstage"]').click();
    await page.waitForTimeout(450);
    assert.match(await readPart(mergedCopy,'word/document.xml'),/EQ \\o\(\\s\\up 6\(/);
    console.log(`本机 Word 合并字符域往返通过：${mergedCopy}`);
  }
  /// 原生文字宽度和纵横混排样例在导入、保存后保留各自的 Word 属性。
  for (const fixture of [
    {source:process.env.WORD_FIT_FIXTURE,name:'word-fit-copy.docx',selector:'[data-word-fit-text]',pattern:/<w:fitText w:val="1320"/},
    {source:process.env.WORD_VERTICAL_FIXTURE,name:'word-vertical-copy.docx',selector:'[data-east-asian-vertical]',pattern:/<w:eastAsianLayout [^>]*w:vert="1"/},
  ]) {
    if (!fixture.source) continue;
    await page.locator('[data-action="tab"][data-arg="file"]').click();
    await page.locator('[data-action="closeDocument"]').click();
    const copy=join(directory,fixture.name);
    await application.evaluate(({dialog},paths)=>{
      dialog.showOpenDialog=async()=>({canceled:false,filePaths:[paths.source]});
      dialog.showSaveDialog=async()=>({canceled:false,filePath:paths.copy});
    },{source:fixture.source,copy});
    await page.locator('[data-action="openBackstage"][data-arg="open"]').first().click();
    await page.locator('[data-action="open"]').first().click();
    await page.locator(`.document ${fixture.selector}`).first().waitFor();
    await page.locator('[data-action="tab"][data-arg="file"]').click();
    await page.locator('[data-action="openBackstage"][data-arg="saveAs"]').first().click();
    await page.locator('.office-save-row [data-action="saveFromBackstage"]').click();
    await page.waitForTimeout(450);
    assert.match(await readPart(copy,'word/document.xml'),fixture.pattern);
  }
  assert.deepEqual(errors,[]);
  console.log(`段落图库、排序、边框、底纹及多级列表往返检查通过：${directory}`);
} finally {
  /// 关闭测试实例，保留测试文档以便检查。
  await application.evaluate(({app})=>app.exit(0)).catch(()=>{});
}
