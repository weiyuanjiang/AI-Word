import { Fragment, Slice } from '@tiptap/pm/model';
import { NodeSelection, Selection } from '@tiptap/pm/state';
import { colorIsValid } from './model.js';

const appearanceMarks=['bold','italic','underline','strike'];

function replaceText(transaction,from,to,text) {
  if (!text) { transaction.delete(from,to); return; }
  const {schema}=transaction.doc.type;
  const start=transaction.doc.resolve(from);
  const marks=start.nodeAfter?.marks || start.marks();
  const inline=value=>value.split('\n').flatMap((line,index)=>[
    ...(index ? [schema.nodes.hardBreak.create()] : []),...(line ? [schema.text(line,marks)] : []),
  ]);
  if (!/[\r\f\u000e]/.test(text)) { transaction.replaceWith(from,to,Fragment.fromArray(inline(text))); return; }
  const original=start.parent;
  const paragraph=original.isTextblock&&['paragraph','heading'].includes(original.type.name)?original.type:schema.nodes.paragraph;
  const blocks=[];
  for (const piece of text.split(/([\r\f\u000e])/)) {
    if (piece==='\f'||piece==='\u000e') blocks.push(schema.nodes.pageBreak.create({kind:piece==='\u000e'?'column':'page'}));
    else if (piece!=='\r') blocks.push(paragraph.create(paragraph===original.type?original.attrs:null,inline(piece)));
  }
  if (blocks.length) transaction.replace(from,to,new Slice(Fragment.fromArray(blocks),1,1));
}

function formatRange(transaction,from,to,format) {
  const {schema}=transaction.doc.type;
  for (const name of appearanceMarks) {
    if (typeof format[name]!=='boolean' || !schema.marks[name]) continue;
    const mark=schema.marks[name];
    if (format[name]) transaction.addMark(from,to,mark.create());
    else transaction.removeMark(from,to,mark);
  }
  const character = {};
  if (typeof format.fontFamily==='string' && format.fontFamily.trim()) character.fontFamily=format.fontFamily.trim();
  if (colorIsValid(format.color)) character.color=format.color;
  const align=['left','center','right','justify'].includes(format.textAlign)?format.textAlign:null;
  if (!Object.keys(character).length && !align) return;
  const ranges=[];
  const blocks=[];
  transaction.doc.nodesBetween(from,to,(node,position)=>{
    if (node.isText && Object.keys(character).length) ranges.push({from:Math.max(from,position),to:Math.min(to,position+node.nodeSize),style:node.marks.find(mark=>mark.type.name==='textStyle')?.attrs||{}});
    if (align && ['paragraph','heading'].includes(node.type.name)) blocks.push({position,attrs:{...node.attrs,textAlign:align}});
  });
  for (const range of ranges) {
    transaction.removeMark(range.from,range.to,schema.marks.textStyle);
    transaction.addMark(range.from,range.to,schema.marks.textStyle.create({...range.style,...character}));
  }
  for (const block of blocks) transaction.setNodeMarkup(block.position,undefined,block.attrs);
}

export function replaceFormattedMatches(editor, matches, expand, format) {
  const transaction=editor.state.tr;
  const hasFormat=Object.keys(format||{}).length>0;
  for (const match of [...matches].reverse()) {
    const text=expand(match);
    let {from,to}=match;
    if (text || !hasFormat) {
      const mappingStart=transaction.mapping.maps.length;
      replaceText(transaction,from,to,text);
      const mapping=transaction.mapping.slice(mappingStart);
      from=mapping.map(from,-1);
      to=mapping.map(to,1);
    }
    if (hasFormat && from<to) formatRange(transaction,from,to,format);
  }
  if (transaction.docChanged) editor.view.dispatch(transaction.scrollIntoView());
}

function lineStarts(editor,node,position,out) {
  const start=position+1;
  const end=start+node.content.size;
  out.push({position:start});
  let cursor=start;
  while (cursor<end && out.length<10000) {
    const baseline=editor.view.coordsAtPos(cursor,1).top;
    if (editor.view.coordsAtPos(end,1).top<=baseline+4) break;
    let left=cursor+1,right=end;
    while (left<right) {
      const middle=(left+right)>>1;
      if (editor.view.coordsAtPos(middle,1).top<=baseline+4) left=middle+1;
      else right=middle;
    }
    cursor=left;
    out.push({position:cursor});
  }
}

export function collectLocations(editor,notes,kind,author='') {
  const locations=[];
  const seen=new Set();
  const byId=new Map(notes.map(note=>[note.id,note]));
  if (kind==='section') locations.push({position:0});
  editor.state.doc.descendants((node,position)=>{
    const name=node.type.name;
    const attrs=node.attrs;
    if (kind==='line' && node.isTextblock) { lineStarts(editor,node,position,locations); return false; }
    if (kind==='section' && name==='pageBreak' && attrs.section) locations.push({position:position+node.nodeSize});
    if (kind==='bookmark'&&name==='bookmark'&&attrs.edge!=='end') locations.push({position,name:attrs.name});
    if (kind==='comment' && node.isInline) {
      for (const mark of node.marks.filter(item=>item.type.name==='commentAnchor')) {
        const note=byId.get(mark.attrs.id);
        if (!note||seen.has(note.id)||(author&&note.author!==author)) continue;
        seen.add(note.id);
        locations.push({position,id:note.id});
      }
    }
    if ((kind==='footnote'||kind==='endnote')&&name==='footnote'&&byId.get(attrs.id)?.kind===kind) locations.push({position,id:attrs.id});
    if (kind==='heading'&&name==='heading') locations.push({position:position+1});
    if (kind==='table'&&name==='table') locations.push({position,selectNode:true});
    if (kind==='picture'&&['image','wordTextBox'].includes(name)) locations.push({position,selectNode:true});
    if (kind==='field'&&['wordField','mergeField'].includes(name)) locations.push({position,selectNode:true});
  });
  return locations;
}

export function chooseLocation(locations,position,input,movement) {
  if (!locations.length) return null;
  if (movement==='previous' || movement==='prev') return locations.findLast(item=>item.position<position) || null;
  if (movement==='next' || !input) return locations.find(item=>item.position>position) || null;
  if (!/^[+-]?\d+$/.test(input)) return null;
  const index=/^[+-]/.test(input) ? Math.max(0,locations.findLastIndex(item=>item.position<=position))+Number(input) : Number(input)-1;
  return locations[index] || null;
}

export function goToLocation(editor,location) {
  const {doc}=editor.state;
  const position=doc.resolve(Math.min(doc.content.size,location.position));
  const selection=location.selectNode&&position.nodeAfter&&NodeSelection.isSelectable(position.nodeAfter) ? NodeSelection.create(doc,position.pos) : Selection.near(position);
  editor.view.dispatch(editor.state.tr.setSelection(selection).scrollIntoView());
}
