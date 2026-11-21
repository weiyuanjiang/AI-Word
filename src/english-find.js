import { doubleMetaphone } from 'double-metaphone';

let loadForms, forms;
const letters=/^[a-z]+$/i;
const latinWord=/^\p{Script=Latin}+$/u;
const latinToken=/^[\p{Script=Latin}\p{M}0-9']+$/u;
const vowel=/^[aeiou]/;
const fold=(value,options)=>options.matchWidth===false?value.normalize('NFKC'):value;

export async function prepareEnglishFind(options) {
  if (options.allWordForms && !options.wildcards) {
    loadForms??=import('./english-word-forms.js');
    forms=await loadForms;
  }
}

function phoneticKey(word) {
  const value=word.replace(/^wr/,'r').replace(/^kn/,'n').replace(/^gh/,'g')
    .replace(/c+(?=[eiy])/g,'s').replace(/g(?=[eiy])/g,'j').replace(/(?:aught|ought)$/,'ot').replace(/ier$/,'eer');
  const onset=vowel.test(value) ? 'vowel' : /^(?:th|tw|ph|ch|sh)/.exec(value)?.[0] ||
    ({ c:'k',g:'k',q:'k' })[value[0]] || value[0];
  const glides=[...value.matchAll(/[aeiou]([wy])(?=[aeiou])/g)].map(match=>match[1]).join('');
  const spelled=/^(?:l|r|en|t|c)[ao]ugh$/.test(value) ? value.replace(/gh$/,'f') :
    value.replace(/gh$/,'k');
  const [code]=doubleMetaphone(spelled);
  return code ? `${onset}:${glides}:${code}` : null;
}

export function englishMatcher(query,options) {
  if (options.wildcards || !query || (!options.soundsLike&&!options.allWordForms)) return null;
  const term=fold(query,options).normalize('NFC').toLowerCase();
  if (options.allWordForms) {
    if (!latinWord.test(term)) return () => null;
    return letters.test(term) ? forms?.formMatcher(term) || null : null;
  }
  if (!letters.test(term)) return () => null;
  const requested=phoneticKey(term);
  const cache=new Map();
  return word=>{
    const plain=/^'[a-z]+'$/.test(word) ? word.slice(1,-1) : word;
    if (!letters.test(plain)) return null;
    if (!cache.has(plain)) cache.set(plain,plain===term||Boolean(requested&&phoneticKey(plain)===requested));
    return cache.get(plain)?'sound':null;
  };
}

export function* englishMatches(run, matcher, options) {
  let first=0, word='';
  for (let index=0; index<=run.length; index++) {
    const token=run[index], char=token ? fold(token.char,options) : '';
    if (char && !token.nodeType && latinToken.test(char)) {
      if (!word) first=index;
      word+=char;
      continue;
    }
    if (word) {
      const form=matcher(word.normalize('NFC').toLowerCase());
      if (form) yield {first,end:index,form};
    }
    word='';
  }
}

export function englishReplacement(match,replacement) {
  if (!match.wordForm || !replacement) return replacement;
  const canInflect=match.wordForm!=='sound'&&match.wordForm!=='literal'&&letters.test(replacement)&&replacement===replacement.toLowerCase();
  const value=canInflect ? forms?.replaceWordForm(match.wordForm,replacement) || replacement : replacement;
  if (match.text===match.text.toUpperCase()) return value.toUpperCase();
  return match.text[0]===match.text[0].toUpperCase() ? value[0].toUpperCase()+value.slice(1) : value;
}
