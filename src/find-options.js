import { columnBreak, embeddedObject, manualLineBreak, manualPageBreak, nextPatternMatch, paragraphMark, sectionBreak, wordSearchPattern } from './word-search-pattern.js';
import { englishMatcher, englishMatches } from './english-find.js';

export { expandWordReplacement } from './word-search-pattern.js';
export { englishReplacement, prepareEnglishFind } from './english-find.js';

const searchLimit=5000;

function textTokens(node,position) {
  const tokens=[];
  let context='';
  node.forEach((child,offset)=>{
    const start=position+1+offset;
    if (child.isText) {
      let from=start;
      for (const char of child.text) {
        tokens.push({char,from,to:from+char.length,marks:child.marks,block:node.attrs});
        from+=char.length;
      }
      context+=child.text;
    } else if (child.type.name!=='bookmark') {
      const char=child.type.name==='hardBreak' ? manualLineBreak : embeddedObject;
      tokens.push({char,from:start,to:start+child.nodeSize,marks:child.marks,block:node.attrs,nodeType:child.type.name});
      context+=char;
    }
  });
  for (const token of tokens) token.context=context;
  return {tokens,context};
}

function* searchRuns(container,position,includesBreak) {
  let buffered=[];
  let previousEnd=null;
  let offset=position;
  for (let index=0;index<container.childCount;index++) {
    const node=container.child(index);
    if (node.isTextblock) {
      const {tokens,context}=textTokens(node,offset);
      if (includesBreak) {
        if (previousEnd!=null) buffered.push({char:paragraphMark,from:previousEnd,to:offset+1,context,marks:[],block:node.attrs});
        for (const token of tokens) buffered.push(token);
      } else if (tokens.length) yield tokens;
      previousEnd=offset+node.nodeSize-1;
    } else if (node.type.name==='pageBreak'&&includesBreak) {
      const kind=node.attrs.kind;
      const char=kind==='column' ? columnBreak : ['section','continuousSection'].includes(kind) ? sectionBreak : manualPageBreak;
      buffered.push({char,from:offset,to:offset+node.nodeSize,context:'',marks:[],block:node.attrs,nodeType:'pageBreak'});
      previousEnd=null;
    } else {
      if (buffered.length) yield buffered;
      buffered=[];
      previousEnd=null;
      if (node.childCount) yield* searchRuns(node,offset+1,includesBreak);
    }
    offset+=node.nodeSize;
  }
  if (buffered.length) yield buffered;
}

const normalizeFont=value=>String(value||'').split(',')[0].replace(/['"]/g,'').trim().toLocaleLowerCase();
function normalizeColor(value) {
  const color=String(value||'#000000').toLowerCase();
  const rgb=/^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/.exec(color);
  return rgb ? '#'+rgb.slice(1).map(channel=>Number(channel).toString(16).padStart(2,'0')).join('') : color;
}

function matchesFormatting(token,format) {
  const style=token.marks.find(mark=>mark.type.name==='textStyle')?.attrs || {};
  return Object.entries(format).every(([key,value])=>{
    if (key==='fontFamily') return normalizeFont(style.fontFamily||'DengXian')===normalizeFont(value);
    if (key==='color') return normalizeColor(style.color)===normalizeColor(value);
    if (key==='textAlign') return (token.block?.textAlign||'justify')===value;
    return token.marks.some(mark=>mark.type.name===key)===value;
  });
}

const originalText=(tokens,start,end)=>tokens.slice(start,end).map(token=>token.char).join('');
function asResult(tokens,start,end,groups=[]) {
  const first=tokens[start], last=tokens[end-1];
  const atom=end-start===1&&first.nodeType&&first.nodeType!=='hardBreak';
  return {from:first.from,to:last.to,context:first.context||last.context,text:originalText(tokens,start,end),groups,
    ...(atom ? {nodeType:first.nodeType} : {})};
}

function* formattingRuns(tokens,format) {
  let start=-1;
  for (let index=0;index<=tokens.length;index++) {
    const token=tokens[index];
    const match=token&&!token.nodeType&&matchesFormatting(token,format);
    if (match&&start<0) start=index;
    if (!match&&start>=0) {
      yield asResult(tokens,start,index);
      start=-1;
    }
  }
}

function collectWordMatches(document,query,options) {
  const format=options.findFormat&&Object.keys(options.findFormat).length ? options.findFormat : null;
  if (!query&&!format) return [];
  const english=englishMatcher(query,options);
  const literalEnglish=options.allWordForms&&!options.wildcards&&!english;
  const syntax=query&&!english ? wordSearchPattern(query,literalEnglish ? {...options,matchCase:false,wholeWord:false} : options) : null;
  const matches=[];
  for (const run of searchRuns(document,0,syntax?.includesBreak)) {
    if (english) {
      for (const {first,end,form} of englishMatches(run,english,options)) {
        if (format&&!run.slice(first,end).every(token=>matchesFormatting(token,format))) continue;
        matches.push({...asResult(run,first,end),wordForm:form});
        if (matches.length>=searchLimit) return matches;
      }
      continue;
    }
    if (!syntax) {
      for (const match of formattingRuns(run,format)) {
        matches.push(match);
        if (matches.length>=searchLimit) return matches;
      }
      continue;
    }
    const tokens=run.map((source,index)=>({value:syntax.value(source.char),index,nodeType:source.nodeType}))
      .filter(token=>syntax.include(token.value));
    let offset=0;
    while (offset<tokens.length) {
      const match=nextPatternMatch(syntax.program,tokens,offset);
      if (!match) break;
      const first=tokens[match.start].index;
      const end=tokens[match.end-1].index+1;
      offset=match.end;
      if (format&&!run.slice(first,end).every(token=>matchesFormatting(token,format))) {
        offset=match.start+1;
        continue;
      }
      const groups=Array.from({length:syntax.captures},(_,index)=>{
        const from=match.slots[index*2], to=match.slots[index*2+1];
        return from==null||to==null||from===to ? '' : originalText(run,tokens[from].index,tokens[to-1].index+1);
      });
      const result=asResult(run,first,end,groups);
      matches.push(literalEnglish ? {...result,wordForm:'literal'} : result);
      if (matches.length>=searchLimit) return matches;
    }
  }
  return matches;
}

export function findDocumentText(document,query,options={}) {
  try {
    return collectWordMatches(document,String(query||''),options);
  } catch (error) {
    if (options.strict) throw error;
    return [];
  }
}

export function nextSearchIndex(results,selection,direction) {
  if (direction==='up') return results.findLastIndex(item => item.to <= selection.from);
  const next = results.findIndex(item => item.from >= selection.to && (selection.empty || item.from!==selection.from));
  return next >= 0 ? next : direction==='all' && results.length ? 0 : -1;
}
