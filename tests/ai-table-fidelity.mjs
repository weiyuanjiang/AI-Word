// Headless regression: exercise the real MCP tool with ProseMirror nodes and transactions.
// No desktop process, provider key, network, or real document needed. Node 22.15+.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { registerHooks } from 'node:module';
import { test } from 'node:test';
import { Schema } from '@tiptap/pm/model';
import { EditorState } from '@tiptap/pm/state';
import { TableMap } from '@tiptap/pm/tables';

// Vite handles CSS / JSON imports in the application. Adapt only those imports for Node.
registerHooks({ load(url, context, next) {
  if (url.endsWith('.css')) return { format: 'module', source: 'export default {}', shortCircuit: true };
  if (url.endsWith('.json')) return { format: 'module', source: 'export default ' + readFileSync(new URL(url), 'utf8'), shortCircuit: true };
  return next(url, context);
} });
const { findWordTool } = await import('../src/ai-word-tools.js');
const tool = findWordTool('word_edit_table');
const cellAttrs = {
  colspan: { default: 1 }, rowspan: { default: 1 }, colwidth: { default: null },
  verticalAlign: { default: 'center' }, backgroundColor: { default: null },
  textDirection: { default: null }, wordBorders: { default: null }, evidenceId: { default: null },
};
const schema = new Schema({
  nodes: {
    doc: { content: 'block+' },
    paragraph: { group: 'block', content: 'inline*', attrs: {
      textAlign: { default: null }, wordDistributed: { default: false }, lineHeight: { default: 1.2 },
      spaceBefore: { default: 0 }, spaceAfter: { default: 0 }, wordStyleId: { default: null },
    } },
    text: { group: 'inline' },
    image: { group: 'inline', inline: true, atom: true, attrs: { src: {}, alt: { default: null }, width: { default: 100 } } },
    hardBreak: { group: 'inline', inline: true },
    wordField: { group: 'inline', inline: true, atom: true, attrs: { instruction: {}, value: { default: '' } } },
    table: { group: 'block', content: 'tableRow+', tableRole: 'table', attrs: { wordTableStyleId: { default: 'Grid' } } },
    tableRow: { content: '(tableCell|tableHeader)*', tableRole: 'row', attrs: { repeatHeader: { default: false } } },
    tableCell: { content: 'block+', tableRole: 'cell', attrs: cellAttrs },
    tableHeader: { content: 'block+', tableRole: 'header_cell', attrs: cellAttrs },
  },
  marks: { bold: {}, italic: {}, textStyle: { attrs: { color: { default: null }, fontSize: { default: null }, fontFamily: { default: null } } } },
});
const n = (type, attrs, children) => schema.nodes[type].create(attrs, children);
const t = (text, marks) => schema.text(text, marks);
const p = (text, attrs = {}) => n('paragraph', attrs, typeof text === 'string' ? (text ? t(text) : []) : text);
const cell = (text, attrs = {}, type = 'tableCell') => n(type, { colwidth: [150], ...attrs }, p(text, { wordStyleId: 'Body', spaceAfter: 8 }));
const rich = id => n('tableCell', { colwidth: [230], evidenceId: id, backgroundColor: '#eeeeee' }, [
  p([n('image', { src: 'data:image/png;base64,AA==', alt: 'A' }), t('截屏 A', [schema.marks.italic.create()])], { spaceAfter: 12 }),
  p([n('image', { src: 'data:image/png;base64,BB==', alt: 'B' }), t('截屏 B')], { wordStyleId: 'Caption' }),
]);
const table = id => n('table', null, [
  n('tableRow', { repeatHeader: true }, ['编号', '证据', '结果'].map(x => cell(x, {}, 'tableHeader'))),
  n('tableRow', null, [cell(id), rich(id), cell('待确认')]),
]);
function fixture(doc = n('doc', null, [table('T01'), p('说明'), table('T02')])) {
  let count = 0, stages = [];
  const editor = { schema, state: EditorState.create({ schema, doc }), view: { dispatch(tr) {
    count++; editor.state = editor.state.apply(tr);
  } } };
  const ctx = { host: { getEditor: () => editor }, stage: { stageFormatUnit(unit) {
    stages.push(unit); return { id: 'test' };
  } } };
  const execute = args => tool.execute(args, ctx);
  return { editor, execute, stages, get count() { return count; }, doc };
}
const evidence = (doc, tableIndex = 0) => doc.child(tableIndex).child(1).child(1);
const result = (doc, tableIndex = 0) => doc.child(tableIndex).child(1).child(2);
function assertNoChange(f) {
  assert.equal(f.count, 0); assert.equal(f.stages.length, 0); assert.ok(f.editor.state.doc.eq(f.doc));
}

test('adjacent text edit preserves both images, captions, marks, attrs, and other table', async () => {
  const f = fixture();
  assert.equal((await f.execute({ blockIndex: 0, setCells: [{ row: 1, col: 2, text: '通过' }] })).ok, true);
  assert.equal(result(f.editor.state.doc).textContent, '通过');
  assert.ok(evidence(f.editor.state.doc).eq(evidence(f.doc)));
  assert.deepEqual(result(f.editor.state.doc).attrs, result(f.doc).attrs);
  assert.deepEqual(result(f.editor.state.doc).firstChild.attrs, result(f.doc).firstChild.attrs);
  assert.ok(f.editor.state.doc.child(2).eq(f.doc.child(2)));
  assert.equal(f.count, 1); assert.equal(f.stages.length, 1);
  assert.deepEqual(f.stages[0].blocks[0].beforeNodeJSON, f.doc.child(0).toJSON());
  assert.deepEqual(f.stages[0].blocks[0].afterNodeJSON, f.editor.state.doc.child(0).toJSON());
});
test('same value and empty operation do not dispatch or stage', async () => {
  for (const args of [{ setCells: [{ row: 1, col: 2, text: '待确认' }] }, {}]) {
    const f = fixture();
    assert.equal((await f.execute({ blockIndex: 0, ...args })).data.unchanged, true);
    assertNoChange(f);
  }
});
test('invalid row or a mixed valid/invalid request leaves document unchanged', async () => {
  for (const setCells of [
    [{ row: 99, col: 2, text: '通过' }],
    [{ row: 1, col: 2, text: '通过' }, { row: 1, col: 99, text: '无效' }],
  ]) {
    const f = fixture(); assert.equal((await f.execute({ blockIndex: 0, setCells })).ok, false); assertNoChange(f);
  }
});
test('explicit wrong block is rejected; explicit second table is respected', async () => {
  const f = fixture();
  assert.equal((await f.execute({ blockIndex: 1, setCells: [{ row: 1, col: 2, text: '通过' }] })).ok, false);
  assertNoChange(f);
  assert.equal((await f.execute({ blockIndex: 2, setCells: [{ row: 1, col: 2, text: '通过' }] })).ok, true);
  assert.ok(f.editor.state.doc.child(0).eq(f.doc.child(0)));
  assert.ok(evidence(f.editor.state.doc, 2).eq(evidence(f.doc, 2)));
  assert.equal(result(f.editor.state.doc, 2).textContent, '通过');
});
test('style-only edit of evidence cell preserves inline images and paragraphs', async () => {
  const f = fixture();
  assert.equal((await f.execute({ blockIndex: 0, setCells: [{ row: 1, col: 1, bold: true, align: 'center' }] })).ok, true);
  const changed = evidence(f.editor.state.doc), original = evidence(f.doc);
  assert.equal(changed.childCount, 2);
  for (let i = 0; i < 2; i++) {
    assert.ok(changed.child(i).firstChild.eq(original.child(i).firstChild));
    assert.equal(changed.child(i).textContent, original.child(i).textContent);
    assert.equal(changed.child(i).attrs.textAlign, 'center');
    assert.ok(changed.child(i).lastChild.marks.some(m => m.type.name === 'bold'));
  }
  assert.ok(changed.firstChild.lastChild.marks.some(m => m.type.name === 'italic'));
  assert.ok(result(f.editor.state.doc).eq(result(f.doc)));
});
test('rich text replacement and rich merge fail before modifying the editor', async () => {
  for (const args of [
    { setCells: [{ row: 1, col: 1, text: '删除证据?' }] },
    { mergeCells: [{ startRow: 1, startCol: 1, endRow: 1, endCol: 2 }] },
  ]) {
    const f = fixture(); assert.equal((await f.execute({ blockIndex: 0, ...args })).ok, false); assertNoChange(f);
  }
});
test('insert/append/delete retain existing evidence; new cells do not clone pictures', async () => {
  const f = fixture();
  assert.equal((await f.execute({ blockIndex: 0, insertColumns: [{ atCol: 2, header: '备注', values: ['新'] }], appendRows: [['T03','无','待确认','']] })).ok, true);
  let tbl = f.editor.state.doc.child(0);
  assert.equal(tbl.childCount, 3); assert.equal(tbl.child(0).childCount, 4);
  assert.ok(tbl.child(1).child(1).eq(evidence(f.doc)));
  let images = 0; tbl.descendants(node => { if (node.type.name === 'image') images++; }); assert.equal(images, 2);
  assert.equal(TableMap.get(tbl).width, 4);
  assert.equal((await f.execute({ blockIndex: 0, deleteColumns: [2], deleteRows: [2] })).ok, true);
  tbl = f.editor.state.doc.child(0);
  assert.equal(tbl.childCount, 2); assert.equal(TableMap.get(tbl).width, 3);
  assert.ok(tbl.child(1).child(1).eq(evidence(f.doc)));
});
test('plain merge and split remain usable', async () => {
  const f = fixture();
  assert.equal((await f.execute({ blockIndex: 0, mergeCells: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }] })).ok, true);
  assert.equal(f.editor.state.doc.child(0).child(0).firstChild.attrs.colspan, 2);
  assert.ok(evidence(f.editor.state.doc).eq(evidence(f.doc)));
  assert.equal((await f.execute({ blockIndex: 0, splitCells: [{ row: 0, col: 0 }] })).ok, true);
  assert.equal(f.editor.state.doc.child(0).child(0).childCount, 3);
  assert.ok(evidence(f.editor.state.doc).eq(evidence(f.doc)));
});
test('formula recalculation remains native and scoped to the edited table', async () => {
  const formula = (value) => n('tableCell', { colwidth: [150] }, p([n('wordField', { instruction: ' =A1*2 ', value })]));
  const numeric = (value, cached) => n('table', null, [n('tableRow', null, [cell(value), formula(cached)])]);
  const f = fixture(n('doc', null, [numeric('2', '4'), p('说明'), numeric('3', '999')]));
  assert.equal((await f.execute({ blockIndex: 0, setCells: [{ row: 0, col: 0, text: '5' }] })).ok, true);
  assert.equal(f.editor.state.doc.child(0).firstChild.child(1).firstChild.firstChild.attrs.value, '10');
  assert.ok(f.editor.state.doc.child(2).eq(f.doc.child(2)));
  assert.equal(f.stages.length, 1);
  assert.deepEqual(f.stages[0].blocks[0].afterNodeJSON, f.editor.state.doc.child(0).toJSON());
});
test('style no-op and invalid structural index do not create a review item', async () => {
  for (const args of [
    { setCells: [{ row: 1, col: 2, bold: false }] },
    { deleteRows: [99] },
    { deleteColumns: [99] },
    { mergeCells: [{ startRow: 0, startCol: 0, endRow: 99, endCol: 0 }] },
  ]) {
    const f = fixture();
    const reply = await f.execute({ blockIndex: 0, ...args });
    assert.ok(reply.ok === false || reply.data.unchanged);
    assertNoChange(f);
  }
});
