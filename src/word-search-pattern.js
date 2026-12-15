import { wasmFoldSearchWidth } from './rust-wasm.js';

const wordCharacter = /[\p{L}\p{N}\p{M}_]/u;
const punctuation = /\p{P}/u;
const whiteSpace = /[^\S\r\n\f\v\u000e\u001e]/u;
const digit = /^\p{Nd}$/u;
const letter = /^\p{L}$/u;

export const paragraphMark = '\r';
export const manualLineBreak = '\n';
export const manualPageBreak = '\f';
export const columnBreak = '\u000e';
export const sectionBreak = '\u001e';
export const embeddedObject = '\ufffc';
const structural = new Set([paragraphMark,manualLineBreak,manualPageBreak,columnBreak,sectionBreak,embeddedObject]);
const breaks = new Set([paragraphMark,manualPageBreak,columnBreak,sectionBreak]);
const foldWidth = char => wasmFoldSearchWidth(char) ?? (char==='\u3000' ? ' ' : /[\uff01-\uff5e]/u.test(char) ? String.fromCharCode(char.charCodeAt(0)-0xfee0) : char);
const quoteRegex = value => value.replace(/[\\^$.*+?()[\]{}|]/g,'\\$&');
const codes = Object.freeze({
  '^':'^', p:paragraphMark, t:'\t', l:manualLineBreak, m:manualPageBreak, n:columnBreak, b:sectionBreak,
  s:'\u00a0', '~':'\u2011', '-':'\u00ad', '+':'\u2014', '=':'\u2013', r:'\u00ae', o:'\u200b', w:' ',
});
const anyCharacter = token => !structural.has(token.value);
const wordAt = (tokens,index) => wordCharacter.test(tokens[index]?.value || '');
const wordStart = (tokens,index) => !wordAt(tokens,index-1) && wordAt(tokens,index);
const wordEnd = (tokens,index) => wordAt(tokens,index-1) && !wordAt(tokens,index);

function numberCode(chars,index) {
  const unicode = chars[index]?.toLowerCase()==='u';
  const start = unicode ? index+1 : index;
  let end = start;
  while (/[0-9]/.test(chars[end] || '')) end++;
  if (end===start) return null;
  const code = Number(chars.slice(start,end).join(''));
  if (!Number.isInteger(code) || code>0x10ffff) throw new Error('特殊字符编号无效。');
  return { value:code===11&&!unicode ? manualLineBreak : String.fromCodePoint(code),end };
}

function parsePattern(query,options) {
  const wildcard = Boolean(options.wildcards);
  const exactCase = wildcard || options.matchCase;
  const exactWidth = wildcard || options.matchWidth!==false;
  const chars = Array.from(query);
  let position=0, captures=0, includesBreak=false, depth=0;
  const fold = value => exactWidth ? value : foldWidth(value);
  const ignored = value => (options.ignoreSpace&&whiteSpace.test(value)) || (options.ignorePunctuation&&punctuation.test(value));
  const repeat = (item,min,max) => ({kind:'repeat',item,min,max});
  const consume = test => ({kind:'consume',test});
  const check = test => ({kind:'assert',test});
  const literal = value => {
    if (breaks.has(value)) includesBreak=true;
    const expected=fold(value);
    if (exactCase) return consume(token=>token.value===expected);
    const matcher=new RegExp('^'+quoteRegex(expected)+'$','iu');
    return consume(token=>matcher.test(token.value));
  };

  function special() {
    const name=chars[position]?.toLowerCase();
    if (!name) return literal('^');
    const code=numberCode(chars,position);
    if (code) {
      position=code.end;
      return literal(code.value);
    }
    position++;
    if (name==='?') return consume(anyCharacter);
    if (name==='#') return consume(token=>digit.test(token.value));
    if (name==='$') return consume(token=>letter.test(token.value));
    if (name==='w') return repeat(consume(token=>whiteSpace.test(token.value)),1,Infinity);
    if (name==='g') return consume(token=>token.nodeType==='image');
    if (name==='d') return consume(token=>['wordField','mergeField'].includes(token.nodeType));
    if (name==='m'&&wildcard) {
      includesBreak=true;
      return consume(token=>[manualPageBreak,sectionBreak].includes(token.value));
    }
    if (Object.hasOwn(codes,name)) return literal(codes[name]);
    throw new Error('查找内容中包含未识别的特殊字符 ^'+name+'。');
  }

  function bracketCharacter() {
    const value=chars[position++];
    if (value!=='\\') return {value,escaped:false};
    if (position>=chars.length) throw new Error('通配符转义缺少字符。');
    return {value:chars[position++],escaped:true};
  }

  function bracketSet() {
    const inverted=chars[position]==='!';
    if (inverted) position++;
    const members=[];
    while (position<chars.length&&chars[position]!==']') members.push(bracketCharacter());
    if (!members.length||chars[position++]!==']') throw new Error('请在方括号中输入要查找的字符。');
    const predicates=[];
    for (let index=0;index<members.length;index++) {
      const first=fold(members[index].value);
      if (members[index+1]?.value==='-'&&!members[index+1].escaped&&members[index+2]) {
        const from=first.codePointAt(0), to=fold(members[index+2].value).codePointAt(0);
        if (from>to) throw new Error('通配符中的字符范围必须按升序排列。');
        predicates.push(char=>char.codePointAt(0)>=from&&char.codePointAt(0)<=to);
        index+=2;
      } else predicates.push(char=>char===first);
    }
    return consume(token=>anyCharacter(token)&&predicates.some(test=>test(token.value))!==inverted);
  }

  function quantify(item) {
    if (!wildcard) return item;
    if (chars[position]==='@') {
      position++;
      return repeat(item,1,Infinity);
    }
    if (chars[position]!=='{') return item;
    const end=chars.indexOf('}',position+1);
    const count=end<0 ? null : /^\s*(\d+)\s*(?:[,;]\s*(\d*)\s*)?$/.exec(chars.slice(position+1,end).join(''));
    if (!count) throw new Error('请输入有效的通配符重复次数，例如 {2,4}。');
    const min=Number(count[1]);
    const max=count[2]===undefined ? min : count[2] ? Number(count[2]) : Infinity;
    if (min>max||min>32767||(max!==Infinity&&max>32767)) throw new Error('通配符重复次数范围无效。');
    position=end+1;
    return repeat(item,min,max);
  }

  function sequence(inGroup=false) {
    const items=[];
    while (position<chars.length&&(!wildcard||chars[position]!==')')) {
      const part=chars[position++];
      let item;
      if (part==='^') item=special();
      else if (wildcard&&part==='\\') {
        if (position>=chars.length) throw new Error('通配符转义缺少字符。');
        item=literal(chars[position++]);
      } else if (wildcard&&part==='(') {
        if (++depth>64) throw new Error('通配符表达式嵌套过深。');
        const index=++captures;
        item={kind:'group',index,body:sequence(true)};
        depth--;
      } else if (wildcard&&part==='[') item=bracketSet();
      else if (wildcard&&part==='*') item=repeat(consume(anyCharacter),0,Infinity);
      else if (wildcard&&part==='?') item=consume(anyCharacter);
      else if (wildcard&&part==='<') item=check(wordStart);
      else if (wildcard&&part==='>') item=check(wordEnd);
      else if (wildcard&&['{','}','@',']'].includes(part)) throw new Error('通配符 '+part+' 的位置无效。');
      else if (!ignored(fold(part))) item=literal(part);
      if (item) items.push(quantify(item));
    }
    if (inGroup&&chars[position++]!==')') throw new Error('通配符表达式缺少右括号。');
    return items;
  }

  const pattern=sequence();
  if (position<chars.length) throw new Error('通配符表达式中的括号不匹配。');
  if (!wildcard&&(options.wholeWord||options.prefix)) pattern.unshift(check(wordStart));
  if (!wildcard&&(options.wholeWord||options.suffix)) pattern.push(check(wordEnd));
  return {pattern,fold,ignored,includesBreak,captures};
}

function compilePattern(items) {
  let states=0;
  const step=value=>{
    if (++states>32768) throw new Error('通配符表达式过长。');
    return value;
  };
  const sequence=(nodes,next)=>nodes.reduceRight((target,item)=>compile(item,target),next);

  function compile(item,next) {
    if (item.kind==='group') {
      const end=step({kind:'save',slot:item.index*2-1,next});
      return step({kind:'save',slot:item.index*2-2,next:sequence(item.body,end)});
    }
    if (item.kind==='repeat') {
      let target=next;
      if (item.max===Infinity) {
        target=step({kind:'split',first:next,second:null});
        target.second=compile(item.item,target);
      } else {
        for (let count=item.max-item.min;count>0;count--) target=step({kind:'split',first:next,second:compile(item.item,target)});
      }
      for (let count=item.min;count>0;count--) target=compile(item.item,target);
      return target;
    }
    return step({...item,next});
  }
  return sequence(items,{kind:'match'});
}

// Prioritized NFA states preserve shortest-match wildcard behavior without
// backtracking through equivalent search paths.
function addThread(threads,seen,thread,index,tokens) {
  const pending=[thread];
  while (pending.length) {
    const {state,start,slots}=pending.pop();
    if (seen.has(state)) continue;
    seen.add(state);
    if (state.kind==='consume'||state.kind==='match') threads.push({state,start,slots});
    else if (state.kind==='split') pending.push({state:state.second,start,slots},{state:state.first,start,slots});
    else if (state.kind==='assert') {
      if (state.test(tokens,index)) pending.push({state:state.next,start,slots});
    } else {
      const updated=slots.slice();
      updated[state.slot]=index;
      pending.push({state:state.next,start,slots:updated});
    }
  }
}

export function nextPatternMatch(program,tokens,offset) {
  let threads=[], seen=new Set(), best=null;
  for (let index=offset;index<=tokens.length;index++) {
    if (!best) addThread(threads,seen,{state:program,start:index,slots:[]},index,tokens);
    const pending=[], visited=new Set();
    for (const {state,start,slots} of threads) {
      if (state.kind==='match') {
        if (index===start) continue;
        best={start,end:index,slots};
        break;
      }
      if (index<tokens.length&&state.test(tokens[index])) addThread(pending,visited,{state:state.next,start,slots},index+1,tokens);
    }
    if (best&&!pending.length) return best;
    threads=pending;
    seen=visited;
  }
  return best;
}

export function wordSearchPattern(query,options) {
  const {pattern,fold,ignored,includesBreak,captures}=parsePattern(query,options);
  return {
    program:compilePattern(pattern),
    value:fold, includesBreak,captures,
    include:value=>structural.has(value)||!ignored(value),
  };
}

export function expandWordReplacement(template,match,options = {}) {
  const chars=Array.from(String(template||''));
  let result='';
  for (let index=0;index<chars.length;index++) {
    const char=chars[index], next=chars[index+1];
    if (options.wildcards&&char==='\\'&&/^[1-9]$/.test(next||'')) {
      const group=match.groups?.[Number(next)-1];
      if (group==null) throw new Error('替换内容引用了查找表达式中不存在的分组。');
      result+=group;
      index++;
    } else if (options.wildcards&&char==='\\'&&next==='\\') {
      result+='\\';
      index++;
    } else if (char==='^'&&next) {
      const name=next.toLowerCase();
      const code=numberCode(chars,index+1);
      if (code) {
        result+=code.value;
        index=code.end-1;
      } else if (name==='&') {
        result+=match.text||'';
        index++;
      } else if (Object.hasOwn(codes,name)) {
        result+=codes[name];
        index++;
      } else if (name==='c'&&options.clipboardText!=null) {
        result+=options.clipboardText;
        index++;
      } else throw new Error('替换内容中包含未识别的特殊字符 ^'+next+'。');
    } else result+=char;
  }
  return result;
}
