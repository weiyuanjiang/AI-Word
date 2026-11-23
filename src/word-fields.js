import { textNode } from './model.js';
import { isWordTableFormula } from './word-table-formulas.js';

const supported = new Set([
  'AUTHOR', 'AUTONUM', 'AUTONUMLGL', 'AUTONUMOUT', 'CHARACTERS', 'COMMENTS', 'CREATEDATE', 'DATE',
  'DOCPROPERTY', 'DOCVARIABLE', 'FILENAME', 'FILESIZE', 'KEYWORDS', 'LASTSAVEDBY', 'LISTNUM', 'NUMCHARS',
  'NUMPAGES', 'NUMWORDS', 'PAGE', 'PAGEREF', 'PRINTDATE', 'REF', 'REVNUM', 'SAVEDATE', 'SECTION',
  'SECTIONPAGES', 'SEQ', 'STYLEREF', 'SUBJECT', 'TEMPLATE', 'TIME', 'TITLE', 'XE', 'TA', 'INDEX', 'TOA',
  'IF','NEXT','NEXTIF','SKIPIF','MERGEREC','MERGESEQ','ASK','FILLIN','SET','CITATION','BIBLIOGRAPHY',
]);

export const fieldName = code => String(code || '').trim().match(/^([A-Z]+)(?:\s|$)/i)?.[1].toUpperCase() || '';
/** @brief 保留已识别的文字域及可重新计算的表格公式。 */
export const isSupportedField = code => typeof code === 'string' && code.length <= 8192 &&
  (supported.has(fieldName(code)) || isWordTableFormula(code));

/**
 * @brief 判断域是否用作正文中的隐藏索引或引文标记。
 * @param {string} instruction Word 域指令。
 * @returns {boolean} 匹配标记域时为真。
 */
export function isWordReferenceMark(instruction) {
  /// 标记使用 XE 和 TA，INDEX 和 TOA 则是可见的结果域。
  return ['XE','TA'].includes(fieldName(instruction));
}

/**
 * @brief 识别 Word 使用 EQ 域保存的两行合并字符。
 * @param {string} instruction Word 域指令。
 * @returns {{upper:string,lower:string,up:number,down:number}|null} 两行字符及偏移量。
 */
export function mergedCharacterText(instruction) {
  /// 仅识别合并字符使用的简单双行叠排格式，其他 EQ 域继续按原有规则处理。
  const match=String(instruction || '').match(/^\s*eq\s+\\o\s*\(\s*\\s\\up\s*(-?\d+)\s*\(([^()]*)\)\s*,\s*\\s\\do\s*(-?\d+)\s*\(([^()]*)\)\s*\)\s*$/i);
  if (!match || [...match[2]+match[4]].length>6) return null;
  return {upper:match[2],lower:match[4],up:Number(match[1]),down:Number(match[3])};
}
export const mergeFieldName = code => String(code ?? '').trim().match(/^MERGEFIELD\s+(?:"([^"]+)"|([^\s\\]+))/i)?.slice(1).find(Boolean);
export const inlineText = node => node.type === 'text' ? node.text : node.type === 'wordField' ? node.attrs.value :
  node.type === 'wordTocTab' ? '\t' :
  node.type === 'mergeField' ? `«${node.attrs.name}»` : node.type === 'hardBreak' ? '\n' : '';

export function decodedField(instruction, cached, markFallback, warnings, instructionStyle = {}) {
  const code = String(instruction || '').trim();
  const field = fieldName(code);
  const name = mergeFieldName(code);
  const marks = cached.find(node => node.marks?.length)?.marks || markFallback;
  /// 合并字符的 EQ 域通常没有缓存结果，需要从两行指令中恢复文字。
  const merged=mergedCharacterText(code);
  if (merged) return [{type:'wordField',attrs:{instruction:code,value:merged.upper+merged.lower,mergedFont:instructionStyle.fontFamily || '等线',
    mergedSize:parseFloat(instructionStyle.fontSize) || 5.5},...(marks?.length?{marks}:{})}];
  if (name && code.length <= 8192) return [{ type: 'mergeField', attrs: { name, instruction: code }, ...(marks?.length ? { marks } : {}) }];
  if (isSupportedField(code)) {
    /// 隐藏标记本身没有显示结果，普通域保留文件中的缓存文字。
    return [{ type: 'wordField', attrs: { instruction: code, value: isWordReferenceMark(code)?'':cached.map(inlineText).join('') }, ...(marks?.length ? { marks } : {}) }];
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
      else if (frame && entry.kind === 'instruction' && !frame.separated) {
        /// 合并字符的字形信息位于域指令片段中，记录有字号的文字格式。
        frame.code += entry.value;
        const style=entry.marks?.find(mark=>mark.type==='textStyle')?.attrs;
        if (style?.fontSize) frame.instructionStyle=style;
      }
      else if (frame && entry.kind === 'separate') frame.separated = true;
      else if (frame && entry.kind === 'end') {
        stack.pop();
        const nodes = decodedField(frame.code, frame.cached, frame.marks, warnings,frame.instructionStyle);
        const parent = stack.at(-1);
        if (!parent) result.push(...nodes);
        else if (parent.separated) parent.cached.push(...nodes);
        else if (['IF','NEXTIF','SKIPIF'].includes(fieldName(parent.code))&&fieldName(frame.code)==='MERGEFIELD') {
          /// 嵌入比较域的真实列名用于本地预览及重新保存。
          parent.code+=` { ${frame.code.trim()} } `;
        }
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
