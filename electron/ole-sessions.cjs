const fs = require('node:fs/promises');
const path = require('node:path');
const { createHash, randomUUID } = require('node:crypto');
const { editWordPackage, maxWorkbookBytes, readOfficeArchive, sourceXml, validateWorkbook } = require('./ole-workbooks.cjs');
const { openInstalledWord, readWordZone, strongestWordZone, wordZoneId, wordZoneFromId, writeWordZone } = require('./word-vba.cjs');

const spreadsheetType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const packageType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package';
const maxEncodedWorkbook = Math.ceil(maxWorkbookBytes/3)*4;
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');

function findDrawing(document, id) {
  if (typeof id !== 'string' || !id || id.length > 120) return null;
  const queue = [document?.content];
  while (queue.length) {
    const node = queue.pop();
    if (node?.type === 'wordOle' && node.attrs?.objectId === id) return node.attrs;
    for (const child of node?.content || []) queue.push(child);
  }
  return null;
}

function oleDocumentZone(document) {
  const valid=value=>Number.isInteger(value)&&value>=0&&value<=4;
  let zone=valid(document?.sourceZone)?document.sourceZone:-1;
  const queue=[document?.content];
  while (queue.length) {
    const node=queue.pop();
    if (node?.type==='wordOle' && valid(node.attrs?.oleZone)) zone=Math.max(zone,node.attrs.oleZone);
    for (const child of node?.content||[]) queue.push(child);
  }
  return zone;
}

function worksheet(attrs) {
  const record = attrs?.nativeDrawing;
  if (!attrs || attrs.linked || attrs.programId?.toLowerCase() !== 'excel.sheet.12' || !Array.isArray(record?.references)) {
    throw new Error('仅嵌入的 Excel 工作表可进行此项编辑');
  }
  const ref = record.references.find(item => item.type === packageType && !item.external && Number.isInteger(item.asset));
  const part = record.assets?.[ref?.asset];
  if (part?.type !== spreadsheetType || part.extension !== 'xlsx' || typeof part.data !== 'string' ||
      part.data.length > maxEncodedWorkbook || !/^(?:[A-Za-z0-9+/]+={0,2})$/.test(part.data)) {
    throw new Error('此对象缺少可编辑的 Excel 工作簿部件');
  }
  return Buffer.from(part.data,'base64');
}

async function localFile(filename) {
  const stat = await fs.stat(filename);
  if (!stat.isFile() || stat.size > maxWorkbookBytes) throw new Error('嵌入编辑文件超过可处理的大小');
  if ((await fs.realpath(filename)).toLowerCase() !== path.resolve(filename).toLowerCase()) throw new Error('嵌入编辑文件的位置已更改');
  return fs.readFile(filename);
}

function editedWorksheet(input) {
  const items = readOfficeArchive(input);
  const body = sourceXml(items.get('word/document.xml'));
  const containsWorksheet = /<(?:[\w.-]+:)?OLEObject\b(?=[^<>]*\bProgID=["']Excel\.Sheet\.12["'])(?=[^<>]*\bType=["']Embed["'])/i;
  const workbookParts = [...items].filter(([part])=>/^word\/embeddings\/[^/]+\.xlsx$/i.test(part));
  const macroOrActiveContent = [...items.keys()].some(part=>/vbaProject|activeX/.test(part));
  if (!containsWorksheet.test(body) || workbookParts.length !== 1 || macroOrActiveContent) {
    throw new Error('临时文档需要保留一个嵌入的 Excel 工作表');
  }
  return validateWorkbook(workbookParts[0][1].read());
}

async function removeScratch({ filename, directory }) {
  await fs.unlink(filename).catch(()=>{});
  await fs.rmdir(directory).catch(()=>{});
}

function createOleSessions({ dialog, tempRoot, canUsePath }) {
  const active = new Map();

  async function pickWorksheet(context) {
    const selected=await dialog.showOpenDialog(context.window,{title:'插入 Microsoft Excel 工作表',properties:['openFile'],
      filters:[{name:'Excel 工作簿',extensions:['xlsx']}]});
    if (selected.canceled) return null;
    const filename=selected.filePaths[0];
    if (!/\.xlsx$/i.test(filename)) throw new Error('请选择 Excel 工作簿 (*.xlsx)');
    const bytes=validateWorkbook(await localFile(filename));
    return { bytes:editWordPackage(bytes), zone:wordZoneId(await readWordZone(filename)) };
  }

  async function begin(context,id) {
    const group=context.group;
    if (!group || active.has(context.id)) throw new Error('请先结束当前的嵌入对象编辑');
    const attrs=findDrawing(group.document,id);
    const raw=validateWorkbook(worksheet(attrs));
    const pending={token:randomUUID(),groupId:group.id,objectId:id,workbookHash:sha256(raw)};
    active.set(context.id,pending);
    try {
      const directory=await fs.mkdtemp(path.join(tempRoot(),'word-ole-'));
      const filename=path.join(directory,'工作表对象编辑.docx');
      Object.assign(pending,{directory,filename});
      const scratch=editWordPackage(raw,attrs,true);
      pending.original=sha256(scratch);
      await fs.writeFile(filename,scratch,{flag:'wx'});
      const source=group.document.path||group.document.source;
      const zone=strongestWordZone(canUsePath(source)?await readWordZone(source):null,
        wordZoneFromId(group.document.sourceZone),wordZoneFromId(attrs.oleZone));
      await writeWordZone(filename,zone);
      if (context.group!==group || active.get(context.id)!==pending || context.window.isDestroyed()) throw new Error('文档已切换');
      await openInstalledWord(filename);
      return pending.token;
    } catch (error) {
      if (active.get(context.id)===pending) active.delete(context.id);
      if (pending.filename) await removeScratch(pending);
      throw error;
    }
  }

  async function clear(context,token) {
    const session=active.get(context.id);
    if (!session || (token && session.token!==token)) return;
    active.delete(context.id);
    if (session.filename) await removeScratch(session);
  }

  async function finish(context,token) {
    const session=active.get(context.id);
    if (!session || session.token!==token || session.groupId!==context.group?.id || !session.filename) throw new Error('嵌入编辑会话已结束');
    if ((await fs.readdir(session.directory)).some(name=>name.startsWith('~$'))) {
      throw new Error('请先在 Microsoft Word 中保存并关闭临时文档');
    }
    const saved=await localFile(session.filename);
    if (active.get(context.id)!==session || context.group?.id!==session.groupId) throw new Error('嵌入编辑会话已结束');
    const attrs=findDrawing(context.group.document,session.objectId);
    if (sha256(worksheet(attrs))!==session.workbookHash) throw new Error('此嵌入对象已被修改，请重新打开编辑');
    if (sha256(saved)===session.original || sha256(editedWorksheet(saved))===session.workbookHash) {
      await clear(context,token);
      return null;
    }
    await clear(context,token);
    return saved;
  }

  return {begin,finish,clear,pickWorksheet};
}

module.exports={createOleSessions,oleDocumentZone};
