import { textNode } from './model.js';

const supported = new Set([
  'AUTHOR', 'AUTONUM', 'AUTONUMLGL', 'AUTONUMOUT', 'CHARACTERS', 'COMMENTS', 'CREATEDATE', 'DATE',
  'DOCPROPERTY', 'DOCVARIABLE', 'FILENAME', 'FILESIZE', 'KEYWORDS', 'LASTSAVEDBY', 'LISTNUM', 'NUMCHARS',
  'NUMPAGES', 'NUMWORDS', 'PAGE', 'PAGEREF', 'PRINTDATE', 'REF', 'REVNUM', 'SAVEDATE', 'SECTION',
  'SECTIONPAGES', 'SEQ', 'STYLEREF', 'SUBJECT', 'TEMPLATE', 'TIME', 'TITLE',
]);

export const fieldName = code => String(code || '').trim().match(/^([A-Z]+)(?:\s|$)/i)?.[1].toUpperCase() || '';
export const isSupportedField = code => typeof code === 'string' && code.length <= 8192 && supported.has(fieldName(code));
export const mergeFieldName = code => String(code ?? '').trim().match(/^MERGEFIELD\s+(?:"([^"]+)"|([^\s\\]+))/i)?.slice(1).find(Boolean);
export const inlineText = node => node.type === 'text' ? node.text : node.type === 'wordField' ? node.attrs.value :
  node.type === 'wordTocTab' ? '\t' :
  node.type === 'mergeField' ? `«${node.attrs.name}»` : node.type === 'hardBreak' ? '\n' : '';

export function decodedField(instruction, cached, markFallback, warnings) {
  const code = String(instruction || '').trim();
  const field = fieldName(code);
  const name = mergeFieldName(code);
  const marks = cached.find(node => node.marks?.length)?.marks || markFallback;
  if (name && code.length <= 8192) return [{ type: 'mergeField', attrs: { name, instruction: code }, ...(marks?.length ? { marks } : {}) }];
  if (isSupportedField(code)) {
    return [{ type: 'wordField', attrs: { instruction: code, value: cached.map(inlineText).join('') }, ...(marks?.length ? { marks } : {}) }];
  }
  if (field === 'HYPERLINK') {
    const local = code.match(/\\l\s+"([^"]+)"/i)?.[1];
    const url = local ? `#${local}` : code.match(/^HYPERLINK\s+"([^"]+)"/i)?.[1];
    if (/^(?:https?:\/\/|mailto:|#[\w\p{L}-])/iu.test(url || '')) {
      return (cached.length ? cached : [textNode(url)]).map(node => ({ ...node, marks: [...(node.marks || []), { type: 'link', attrs: { href: url } }] }));
    }
  }
  if (code) warnings.add('部分域保留为显示文字');
  return cached;
}

export function foldFields(entries, warnings) {
  const result = [];
  const stack = [];
  for (const entry of entries) {
    const frame = stack.at(-1);
    if (entry.type === 'fieldToken') {
      if (entry.kind === 'begin') stack.push({ code: '', cached: [], separated: false, marks: entry.marks });
      else if (frame && entry.kind === 'instruction' && !frame.separated) frame.code += entry.value;
      else if (frame && entry.kind === 'separate') frame.separated = true;
      else if (frame && entry.kind === 'end') {
        stack.pop();
        const nodes = decodedField(frame.code, frame.cached, frame.marks, warnings);
        const parent = stack.at(-1);
        if (!parent) result.push(...nodes);
        else if (parent.separated) parent.cached.push(...nodes);
      }
      continue;
    }
    if (frame) {
      if (frame.separated) frame.cached.push(entry);
    } else result.push(entry);
  }
  for (const frame of stack) {
    if (frame.code) warnings.add('部分域保留为显示文字');
    result.push(...frame.cached);
  }
  return result;
}
