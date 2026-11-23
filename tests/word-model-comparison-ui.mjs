/** @file word-model-comparison-ui.mjs
 *  @brief 经由功能区和文件对话框验证三维对象与结构化文档比较。
 */
import {strict as assert} from 'node:assert';
import {mkdtemp,readFile,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {_electron as electron} from 'playwright-core';
import {BoxGeometry} from 'three';

const workspace=await mkdtemp(join(tmpdir(),'word-model-comparison-'));
const profile=join(workspace,'profile');
const modelDoc=join(workspace,'3D 模型验证.docx');
const comparisonDoc=join(workspace,'比较结果验证.docx');
const original=join(workspace,'原文档.docx'),revised=join(workspace,'修订的文档.docx');
const modelFormats=['glb','obj','3mf','ply','stl'];
const modelFiles=Object.fromEntries(modelFormats.map(format=>[format,join(workspace,`演示.${format}`)]));
const word='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const relationships='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRels='http://schemas.openxmlformats.org/package/2006/relationships';
const contentType='http://schemas.openxmlformats.org/package/2006/content-types';

/**
 * @brief 生成具有不同颜色、非对称外形与表面法线的 GLB 测试模型。
 * @returns {Buffer} glTF 2.0 二进制模型。
 */
function makeGlb() {
  /// 使用三组相交长方体，旋转、俯视时轮廓和颜色都明显可区分。
  const views=[],accessors=[],meshes=[],buffers=[];
  let cursor=0;
  for (const size of [[2.8,.18,.65],[.25,1.3,.58],[.85,.42,.31]]) {
    const geometry=new BoxGeometry(...size).toNonIndexed();
    const attributes={};
    for (const [key,name] of [['POSITION','position'],['NORMAL','normal']]) {
      const values=geometry.getAttribute(name);
      const data=Buffer.from(values.array.buffer);
      const bufferView=views.length;
      views.push({buffer:0,byteOffset:cursor,byteLength:data.length});
      buffers.push(data);
      cursor+=data.length;
      attributes[key]=accessors.length;
      accessors.push({bufferView,componentType:5126,count:values.count,type:'VEC3',...(name==='position'?{
        min:size.map(value=>-value/2),max:size.map(value=>value/2),
      }:{})});
    }
    meshes.push({primitives:[{attributes,material:meshes.length===0?0:1}]});
    geometry.dispose();
  }
  const scenes=[{nodes:[0,1,2]}],nodes=[{mesh:0},{mesh:1,translation:[-1,.56,.05]},{mesh:2,translation:[.9,.24,.31]}];
  const materials=[[.02,.23,.84,1],[.96,.27,.03,1]].map(color=>({pbrMetallicRoughness:{baseColorFactor:color,roughnessFactor:.68,metallicFactor:0}}));
  const description=Buffer.from(JSON.stringify({asset:{version:'2.0'},scenes,scene:0,nodes,meshes,materials,
    buffers:[{byteLength:cursor}],bufferViews:views,accessors}));
  const json=Buffer.concat([description,Buffer.alloc((4-description.length%4)%4,32)]),bin=Buffer.concat(buffers);
  const header=Buffer.alloc(20),binary=Buffer.alloc(8);
  header.write('glTF');
  header.writeUInt32LE(2,4);
  header.writeUInt32LE(28+json.length+bin.length,8);
  header.writeUInt32LE(json.length,12);
  header.write('JSON',16);
  binary.writeUInt32LE(bin.length,0);
  binary.writeUInt32LE(0x004e4942,4);
  return Buffer.concat([header,json,binary,bin]);
}

/**
 * @brief 构造文本相同但格式、表格与嵌入图片不同的比较文件。
 * @param {boolean} next 是否生成修订文档。
 * @returns {Promise<Uint8Array>} Word 文件包。
 */
async function comparisonFixture(next) {
  /// 测试覆盖文字格式、段落对齐、增列、重复相同图片位置和字词变化。
  const text=(value,style='')=>`<w:r>${style}<w:t xml:space="preserve">${value}</w:t></w:r>`;
  const paragraph=(value,format='')=>`<w:p>${format}${text(value)}</w:p>`;
  const cells=next?['名称','更新数据','新增列']:['名称','原始数据'];
  const table=`<w:tbl><w:tblPr/><w:tblGrid>${cells.map(()=>'<w:gridCol w:w="1550"/>').join('')}</w:tblGrid><w:tr>${cells.map(cell=>`<w:tc><w:tcPr/>${paragraph(cell)}</w:tc>`).join('')}</w:tr></w:tbl>`;
  const wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const a='http://schemas.openxmlformats.org/drawingml/2006/main';
  const pic='http://schemas.openxmlformats.org/drawingml/2006/picture';
  const image=`<w:p><w:r><w:drawing><wp:inline><wp:extent cx="508000" cy="508000"/><wp:docPr id="1" name="测试图片" descr="测试图片"/>
    <a:graphic><a:graphicData uri="${pic}"><pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="测试图片"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill>
    <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="508000" cy="508000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
  const body=`<w:p>${text('格式测试保留文字',next?'<w:rPr><w:i/></w:rPr>':'<w:rPr><w:b/></w:rPr>')}</w:p>`+
    paragraph('段落对齐测试',`<w:pPr><w:jc w:val="${next?'center':'left'}"/></w:pPr>`)+table+image+paragraph(next?'Report ABZ.':'Report ABC.');
  return zipSync({
    '[Content_Types].xml':strToU8(`<Types xmlns="${contentType}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`),
    '_rels/.rels':strToU8(`<Relationships xmlns="${packageRels}"><Relationship Id="rId1" Type="${relationships}/officeDocument" Target="word/document.xml"/></Relationships>`),
    'word/document.xml':strToU8(`<w:document xmlns:w="${word}" xmlns:r="${relationships}" xmlns:wp="${wp}" xmlns:a="${a}" xmlns:pic="${pic}"><w:body>${body}<w:sectPr/></w:body></w:document>`),
    'word/_rels/document.xml.rels':strToU8(`<Relationships xmlns="${packageRels}"><Relationship Id="rId1" Type="${relationships}/image" Target="media/photo.png"/></Relationships>`),
    /// 使用不同像素尺寸的产品图标构造可比较的两张图片。
    'word/media/photo.png':await readFile(next?'public/ai-word-icon-32.png':'public/ai-word-icon-16.png'),
  });
}

/// 为普通网格加载器使用同一组四面体的不同文件表示。
const points=[[0,0,0],[2,0,0],[0,1,0],[0,0,.4]];
const faces=[[0,2,1],[0,1,3],[0,3,2],[1,2,3]];
const mesh3MF=`<model unit="millimeter" xml:lang="en-US" xmlns="http://schemas.microsoft.com/3dmanufacturing/core/2015/02"><resources><object id="1" type="model"><mesh><vertices>${points.map(([x,y,z])=>`<vertex x="${x}" y="${y}" z="${z}"/>`).join('')}</vertices><triangles>${faces.map(([a,b,c])=>`<triangle v1="${a}" v2="${b}" v3="${c}"/>`).join('')}</triangles></mesh></object></resources><build><item objectid="1"/></build></model>`;
await Promise.all([
  writeFile(modelFiles.glb,makeGlb()),
  writeFile(modelFiles.obj,points.map(point=>`v ${point.join(' ')}`).concat(faces.map(face=>`f ${face.map(index=>index+1).join(' ')}`)).join('\n')),
  writeFile(modelFiles.ply,`ply\nformat ascii 1.0\nelement vertex 4\nproperty float x\nproperty float y\nproperty float z\nelement face 4\nproperty list uchar int vertex_indices\nend_header\n${points.map(point=>point.join(' ')).join('\n')}\n${faces.map(face=>`3 ${face.join(' ')}`).join('\n')}\n`),
  writeFile(modelFiles.stl,`solid example\n${faces.map(face=>`facet normal 0 0 1\nouter loop\n${face.map(index=>`vertex ${points[index].join(' ')}`).join('\n')}\nendloop\nendfacet`).join('\n')}\nendsolid example\n`),
  writeFile(modelFiles['3mf'],zipSync({'3D/3dmodel.model':strToU8(mesh3MF),
    '_rels/.rels':strToU8(`<Relationships xmlns="${packageRels}"><Relationship Target="/3D/3dmodel.model" Id="rel0" Type="http://schemas.microsoft.com/3dmanufacturing/2013/01/3dmodel"/></Relationships>`),
    '[Content_Types].xml':strToU8(`<Types xmlns="${contentType}"><Default Extension="model" ContentType="application/vnd.ms-package.3dmanufacturing-3dmodel+xml"/></Types>`),
  })),
  comparisonFixture(false).then(bytes=>writeFile(original,bytes)),comparisonFixture(true).then(bytes=>writeFile(revised,bytes)),
]);

const application=await electron.launch({args:['.',`--user-data-dir=${profile}`,'--force-device-scale-factor=1']});
const page=await application.firstWindow();
const errors=[];

/**
 * @brief 记录窗口错误并设置有界等待时间。
 * @param {object} window Playwright 的应用窗口。
 */
function observe(window) {
  /// 只保留应用异常，显卡软件渲染提示与测试失败分开。
  window.setDefaultTimeout(12500);
  window.on('pageerror',error=>errors.push(error.message));
}

/**
 * @brief 打开功能区的实际选项卡。
 * @param {object} window 当前应用窗口。
 * @param {string} name 选项卡标识。
 */
async function tab(window,name) {
  /// 功能区根据上下文创建按钮，等待它实际出现。
  await window.locator(`.tab[data-arg="${name}"]`).click();
}

/**
 * @brief 只替换系统选择器的路径，仍通过生产 IPC 读取和保存文件。
 * @param {string} open 文档或模型的读取路径。
 * @param {string} save DOCX 保存位置。
 */
async function fileRoutes(open,save) {
  await application.evaluate(({dialog},paths)=>{
    /// 文件选择来源可由正常打开、两个比较来源或模型导入提供。
    dialog.showOpenDialog=async(_window,options)=>{
      if (options.title==='插入 3D 模型') globalThis.testModelExtensions=options.filters[0].extensions;
      const file=options.title==='打开原文档'?paths.original:options.title==='打开修订的文档'?paths.revised:paths.open;
      return {canceled:!file,filePaths:file?[file]:[]};
    };
    dialog.showSaveDialog=async()=>({canceled:!paths.save,filePath:paths.save});
    dialog.showMessageBox=async()=>({response:1});
  },{open,save,original,revised});
}

/**
 * @brief 用程序菜单关闭文档并等待回到起始页。
 * @param {object} window 当前文档窗口。
 */
async function closeDocument(window) {
  /// 新文档的全部操作均从可见的文件页执行。
  await tab(window,'file');
  await window.locator('[data-action="closeDocument"]').click();
}

observe(page);
try {
  await fileRoutes(modelFiles.glb,modelDoc);
  await page.locator('[data-action="new"][data-arg="0"]').first().click();
  await tab(page,'insert');
  await page.locator('.ribbon [data-menu="modelSources"]').click();
  const sourceMenu=page.locator('.popup[data-popup="modelSources"]');
  /// 离线来源菜单只提供当前设备，同一个入口直接打开真实模型选择器。
  assert.equal(await sourceMenu.locator('button[data-action]').count(),1);
  await sourceMenu.locator('[data-action="insertModel3D"]').click();
  const object=page.locator('#editor [data-word-object="wordModel3D"]').first();
  const frame=object.locator('.word-object-frame');
  await frame.waitFor();
  assert.deepEqual(new Set(await application.evaluate(()=>globalThis.testModelExtensions)),new Set(modelFormats));
  assert.equal(await page.locator('.tab[data-arg="model3D"]').getAttribute('aria-selected'),'true');
  const readPose=async()=>JSON.parse(await object.getAttribute('data-model-view'));
  const poster=object.locator('.word-model-poster');
  const start=await readPose();
  const posterBefore=await poster.getAttribute('src');
  assert.match(posterBefore,/^data:image\/png;base64,/);
  const grip=object.locator('[data-model-orbit]');
  await grip.waitFor();
  const rect=await grip.boundingBox(),cx=rect.x+rect.width/2,cy=rect.y+rect.height/2;
  await page.mouse.move(cx,cy);
  await page.mouse.down();
  await page.mouse.move(cx+63,cy-24,{steps:8});
  await page.mouse.up();
  await page.waitForFunction(y=>JSON.parse(document.querySelector('[data-model-view]').dataset.modelView).y!==y,start.y);
  assert.notEqual((await readPose()).x,start.x);
  assert.notEqual(await poster.getAttribute('src'),posterBefore);

  /// 由功能区选择实际角度并在格式窗格中修改数值。
  await page.locator('.word-model-views-strip [data-menu="modelViews"]').click();
  const gallery=page.locator('.popup[data-popup="modelViews"]');
  assert.equal(await gallery.locator('[data-action="modelView"]').count(),18);
  const galleryBox=await gallery.boundingBox(),stripBox=await page.locator('.word-model-views-strip').boundingBox();
  assert.equal(Math.round(galleryBox.width),460);
  assert.equal(Math.round(galleryBox.y),Math.round(stripBox.y));
  assert.equal(Math.round((await gallery.locator('[data-arg="default"]').boundingBox()).width),72);
  await gallery.locator('[data-arg="top"]').click();
  await page.waitForFunction(()=>JSON.parse(document.querySelector('[data-model-view]').dataset.modelView).x===90);
  await page.locator('.word-model-ribbon-views [data-action="modelFormat"]').click();
  /// 四枚矢量图标与页签状态匹配，切换后空文本框控件和填充选项均正确。
  const modelTabs=page.locator('#side-pane .word-model-format-tools');
  assert.equal(await modelTabs.locator('button[role="tab"] svg').count(),4);
  await modelTabs.locator('[data-arg="size"]').click();
  assert.equal(await page.locator('.word-model-textbox select:disabled').count(),2);
  await modelTabs.locator('[data-arg="fill"]').click();
  await page.locator('[data-model-detail="fill"] summary').click();
  const fill=page.locator('[data-model-appearance="fill"]');
  await fill.fill('#abcdee');
  await page.waitForFunction(()=>JSON.parse(document.querySelector('[data-model-appearance]').dataset.modelAppearance).fill==='#abcdee');
  await modelTabs.locator('[data-arg="model"]').click();
  const angle=page.locator('#side-pane [data-model-field="y"]');
  await angle.fill('42');
  await angle.press('Tab');
  await page.waitForFunction(()=>JSON.parse(document.querySelector('[data-model-view]').dataset.modelView).y===42);
  const camera=page.locator('[data-model-camera]');
  await camera.locator('summary').click();
  const zoom=camera.locator('[data-model-field="zoom"]');
  await zoom.fill('130');
  await zoom.press('Tab');
  await page.waitForFunction(()=>JSON.parse(document.querySelector('[data-model-view]').dataset.modelView).zoom===130);
  const fov=camera.locator('[data-model-field="fov"]');
  await fov.fill('52');
  await fov.press('Tab');
  await page.waitForFunction(()=>JSON.parse(document.querySelector('[data-model-view]').dataset.modelView).fov===52);
  await page.locator('#side-pane [data-toggle="modelFit"]').uncheck();
  await page.waitForFunction(()=>JSON.parse(document.querySelector('[data-model-view]').dataset.modelView).fit===false);
  const savedPose=await readPose();
  await page.keyboard.press('F12');
  await page.waitForFunction(()=>document.title.includes('3D 模型验证'));
  const parts=unzipSync(await readFile(modelDoc));
  const modelPart=Object.keys(parts).find(name=>name.endsWith('.glb'));
  assert.deepEqual(Buffer.from(parts[modelPart]),await readFile(modelFiles.glb));
  const modelXml=strFromU8(parts['word/document.xml']);
  assert.match(modelXml,/<am3d:model3d r:embed=/);
  assert.match(modelXml,/ax="5400000" ay="2520000"/);
  assert.match(modelXml,/<am3d:perspective fov="3120000"\/>/);
  assert.match(modelXml,/<a:solidFill><a:srgbClr val="ABCDEE"\/>/);
  assert.match(strFromU8(parts['word/_rels/document.xml.rels']),/relationships\/model3d/);
  assert.ok(Object.keys(parts).some(name=>name.endsWith('-preview.png')));

  /// 在关闭、重新打开和修改视角后，模型仍使用刚才保存的完整网格。
  await closeDocument(page);
  await fileRoutes(modelDoc,modelDoc);
  await page.keyboard.press('Control+F12');
  await frame.waitFor();
  assert.deepEqual(await readPose(),savedPose);
  await frame.click();
  await tab(page,'model3D');
  await page.locator('.word-model-views-strip [data-arg="left"]').click();
  await page.waitForFunction(()=>JSON.parse(document.querySelector('[data-model-view]').dataset.modelView).y===90);

  /// 扫描四种其他原生格式，确认每个对象都产生可旋转的 GLB 网格。
  for (const format of modelFormats.slice(1)) {
    await fileRoutes(modelFiles[format],modelDoc);
    await tab(page,'insert');
    const count=await page.locator('#editor [data-model-glb]').count();
    await page.locator('.ribbon [data-action="insertModel3D"]').click();
    await page.waitForFunction(value=>document.querySelectorAll('#editor [data-model-glb]').length===value,count+1);
    const selected=page.locator('#editor .ProseMirror-selectednode[data-model-glb]');
    assert.equal((await selected.getAttribute('data-model-glb')).slice(0,8),'Z2xURgIA');
  }

  /// 出现由本机 Word 生成的模型文件时，验证反向导入与实际旋转。
  if (process.argv[2]) {
    await closeDocument(page);
    await fileRoutes(process.argv[2],modelDoc);
    await page.keyboard.press('Control+F12');
    await frame.waitFor();
    await frame.click();
    await tab(page,'model3D');
    await page.locator('.word-model-views-strip [data-arg="bottom"]').click();
    await page.waitForFunction(()=>JSON.parse(document.querySelector('[data-model-view]').dataset.modelView).x===-90);
  }

  /// 通过原文档、修订文档及更多选项生成结构化比较结果。
  await fileRoutes(null,comparisonDoc);
  await tab(page,'review');
  await page.locator('.ribbon [data-menu="compareMenu"]').click();
  await page.locator('.popup [data-action="compare"]').click();
  const compare=page.locator('.word-compare-dialog[open]');
  assert.equal(await compare.locator('[value="accept"]').isDisabled(),true);
  await compare.locator('[data-compare-file="original"]').click();
  await compare.locator('[data-compare-file="revised"]').click();
  const collapsed=await compare.boundingBox();
  assert.equal(Math.round(collapsed.width),522);
  assert.ok(Math.abs(collapsed.height-188)<=4);
  await compare.locator('[data-compare-more]').click();
  await compare.locator('[name="unit"][value="character"]').check();
  await compare.locator('[name="originalAuthor"]').fill('原稿审阅者');
  await compare.locator('[name="revisedAuthor"]').fill('修订审阅者');
  await compare.screenshot({path:join(workspace,'便携版扩展比较窗口.png')});
  const opened=application.waitForEvent('window');
  const [result]=await Promise.all([opened,compare.locator('[value="accept"]').click()]);
  observe(result);
  const pane=result.locator('#side-pane');
  const category=key=>pane.locator(`[data-comparison-category="${key}"]`);
  await category('table').waitFor();
  assert.equal(await category('format').count(),2);
  assert.equal(await category('image').count(),1);
  assert.equal(await category('text').count(),1);
  assert.match(await category('table').textContent(),/1 行 × 2 列 → 1 行 × 3 列/);
  assert.match(await category('format').first().textContent(),/原稿审阅者、修订审阅者/);
  assert.equal(await result.locator('#editor [data-revision-category="image"] .word-object-content > img').count(),2);
  await result.screenshot({path:join(workspace,'便携版比较结果.png')});
  await result.keyboard.press('F12');
  await result.waitForFunction(()=>document.title.includes('比较结果验证'));
  const compared=unzipSync(await readFile(comparisonDoc)),documentXml=strFromU8(compared['word/document.xml']);
  assert.match(documentXml,/<w:trPr><w:del\b/);
  assert.match(documentXml,/<w:trPr><w:ins\b/);
  assert.match(documentXml,/<w:delText xml:space="preserve">C<\/w:delText>/);
  assert.match(documentXml,/<w:ins\b[^>]*><w:r><w:t xml:space="preserve">Z<\/w:t>/);
  assert.equal(Object.keys(compared).filter(name=>name.startsWith('word/media/')).length,2);

  /// 源文档菜单显示两份真实正文，回到审阅后可分别接受或拒绝差异。
  await tab(result,'review');
  await result.locator('.ribbon [data-menu="compareMenu"]').click();
  await result.locator('.popup [data-menu="compareSources"]').click();
  await result.locator('[data-action="compareSources"][data-arg="both"]').click();
  assert.equal(await pane.locator('.word-compare-source').count(),2);
  assert.match(await pane.textContent(),/原始数据[\s\S]*更新数据/);
  await result.locator('.ribbon [data-menu="compareMenu"]').click();
  await result.locator('.popup [data-menu="compareSources"]').click();
  await result.locator('[data-action="compareSources"][data-arg="hide"]').click();
  await category('table').getByRole('button',{name:'接受',exact:true}).click();
  await category('image').getByRole('button',{name:'拒绝',exact:true}).click();
  await category('format').first().getByRole('button',{name:'接受',exact:true}).click();
  assert.equal(await result.locator('#editor table').count(),1);
  assert.match(await result.locator('#editor table').textContent(),/新增列/);
  /// 恢复后的图片保持原始版本的字节内容。
  assert.equal(await result.locator('#editor [data-word-object="image"] .word-object-content > img').getAttribute('src'),`data:image/png;base64,${(await readFile('public/ai-word-icon-16.png')).toString('base64')}`);
  assert.equal(await result.locator('#editor em').first().textContent(),'格式测试保留文字');

  /// 重开比较文档后，各类修订、原始样式和成对结构仍可独立审阅。
  await closeDocument(result);
  await fileRoutes(comparisonDoc,null);
  const reopening=application.waitForEvent('window');
  const [reopened]=await Promise.all([reopening,page.keyboard.press('Control+F12')]);
  observe(reopened);
  await tab(reopened,'review');
  await reopened.locator('.ribbon [data-action="revisions"]').click();
  const restored=reopened.locator('#side-pane [data-comparison-category]');
  await restored.first().waitFor();
  assert.equal(await restored.count(),5);
  assert.equal(await reopened.locator('#editor table').count(),2);
  assert.deepEqual(errors,[]);
  console.log(JSON.stringify({workspace,modelDoc,comparisonDoc,formats:modelFormats,groups:await restored.count()}));
} catch (error) {
  /// 将失败时的界面和运行路径留下，便于复查守护状态或控件位置。
  await application.windows().at(-1)?.screenshot({path:join(workspace,'失败时界面.png')}).catch(()=>{});
  console.error(JSON.stringify({workspace,errors}));
  throw error;
} finally {
  await application.close();
}
