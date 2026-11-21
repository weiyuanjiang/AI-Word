import { Inflectors, infinitives } from 'en-inflectors';
import lemmatize from 'wink-lemmatizer';
import words from 'wink-lexicon/src/wn-words.js';

const beForms={be:'base',am:'base',is:'toPresentS',are:'toPresentS',was:'toPresentS',were:'toPast',been:'toPastParticiple',being:'toGerund'};
const verbLemma=word=>word==='being'?'be':lemmatize.verb(word);
const verbForms=['base','toPast','toPastParticiple','toPresentS','toGerund'];
const plural=word=>word==='person'?'persons':new Inflectors(word).toPlural();

export function formMatcher(query) {
  const noun=lemmatize.noun(query),verb=verbLemma(query),adjective=lemmatize.adjective(query);
  if (![query,noun,verb,adjective].some(word=>Object.hasOwn(words,word)||Object.hasOwn(infinitives,word))) return null;
  const matches=new Map();
  const add=(word,form)=>{
    if (word && !matches.has(word)) matches.set(word,form);
  };
  for (const base of new Set([verb,query])) {
    if (base==='be') {
      for (const [word,form] of Object.entries(beForms)) add(word,form);
    } else if (Object.hasOwn(infinitives,base)) {
      infinitives[base].forEach((word,index)=>add(word,verbForms[index]));
    }
  }
  add(noun,'base');
  if (Object.hasOwn(words,noun)) {
    add(plural(noun),'toPlural');
    if (noun==='person') add('people','toPlural');
  }
  const inflector=new Inflectors(adjective);
  for (const form of ['comparative','superlative']) {
    const word=inflector[form]();
    if (lemmatize.adjective(word)===adjective) add(word,form);
  }
  add(verb,'base');
  add(adjective,'base');
  add(query,'base');
  return word=>{
    if (matches.has(word)) return matches.get(word);
    if (verb!=='be' && verbLemma(word)===verb) {
      if (word.endsWith('ing') && !(verb.endsWith('e') && word===`${verb}ing`)) return 'toGerund';
      if (word.endsWith('ed')) return 'toPast';
      if (word.endsWith('s')) return 'toPresentS';
    }
    return null;
  };
}

export function replaceWordForm(form,word) {
  if (form==='toPlural') return plural(lemmatize.noun(word));
  if (form==='comparative'||form==='superlative') return new Inflectors(lemmatize.adjective(word))[form]();
  const base=Object.hasOwn(infinitives,word)?word:verbLemma(word);
  return form==='base' ? lemmatize.noun(base) : new Inflectors(base)[form]();
}
