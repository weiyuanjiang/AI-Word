import { paragraph } from './model.js';
import { attr, child, children, esc, float, nativeElement, nativeXml, val, w } from './word-xml.js';

const listType = { upperRoman: 'I', lowerRoman: 'i', upperLetter: 'A', lowerLetter: 'a' };
const abstractTypes = new Set(['singleLevel', 'multilevel', 'hybridMultilevel']);
const boundedLevel = value => Math.min(8, Math.max(0, Math.trunc(Number(value) || 0)));
const startAt = value => float(value) == null ? 1 : Math.trunc(Number(value));

function levelDefinitions(root) {
  return new Map(children(root, 'lvl').map(level => [boundedLevel(attr(level, 'ilvl')), level]));
}

function levelSnapshot(node, level) {
  const snapshot = nativeElement(node);
  if (!snapshot) return null;
  snapshot.attributes.ilvl = level;
  snapshot.children = snapshot.children.filter(item => item.name !== 'lvlPicBulletId');
  return snapshot;
}

export function readNumbering(root, styles, warnings) {
  const abstract = new Map(children(root, 'abstractNum').map(item => [attr(item, 'abstractNumId'), {
    type: val(item, 'multiLevelType'),
    name: val(item, 'name'),
    linkedStyle: val(item, 'numStyleLink'),
    restartAfterBreak: [...item.attributes].some(attribute => attribute.localName === 'restartNumberingAfterBreak' && ['1', 'true', 'on'].includes(attribute.value)),
    levels: levelDefinitions(item),
  }]));
  const nums = new Map(children(root, 'num').map(item => [attr(item, 'numId'), {
    abstractId: val(item, 'abstractNumId'),
    overrides: new Map(children(item, 'lvlOverride').map(level => [boundedLevel(attr(level, 'ilvl')), level])),
  }]));
  const templates = new Map();
  const counters = new Map();

  function sourceAbstract(id, depth = 0) {
    if (depth > 8) return null;
    const definition = abstract.get(nums.get(id)?.abstractId);
    const style = styles.get(definition?.linkedStyle);
    const linkedId = val(child(child(style, 'pPr'), 'numPr'), 'numId');
    return linkedId && linkedId !== id ? sourceAbstract(linkedId, depth + 1) || definition : definition;
  }

  function getTemplate(id) {
    if (templates.has(id)) return templates.get(id);
    const source = sourceAbstract(id);
    const overrides = nums.get(id)?.overrides || new Map();
    const levels = new Map(source?.levels || []);
    for (const [level, override] of overrides) {
      const definition = child(override, 'lvl');
      if (definition) levels.set(level, definition);
    }
    for (const level of levels.values()) if (child(level, 'lvlPicBulletId')) warnings.add('图片项目符号显示为普通项目符号');
    const overridesStart = Object.fromEntries([...overrides].map(([level, override]) => [level, float(val(override, 'startOverride'))]).filter(([, value]) => value != null));
    const template = {
      sourceId: String(id),
      type: abstractTypes.has(source?.type) ? source.type : 'multilevel',
      name: source?.name || null,
      restartAfterBreak: source?.restartAfterBreak || false,
      levels: [...levels].map(([level, definition]) => levelSnapshot(definition, level)).filter(Boolean),
      overrides: overridesStart,
    };
    const result = { template, levels };
    templates.set(id, result);
    return result;
  }

  function getNumbering(id, rawLevel) {
    const level = boundedLevel(rawLevel);
    const { template, levels } = getTemplate(id);
    const definition = levels.get(level) || levels.get(0);
    const format = val(definition, 'numFmt') || 'decimal';
    const kind = format === 'bullet' ? 'bulletList' : 'orderedList';
    if (!counters.has(id)) counters.set(id, new Map());
    const values = counters.get(id);
    const first = template.overrides[level] ?? val(definition, 'start');
    const start = values.has(level) ? values.get(level) + 1 : startAt(first);
    values.set(level, start);
    for (const deeper of values.keys()) {
      if (deeper <= level) continue;
      const restart = float(val(levels.get(deeper), 'lvlRestart')) ?? deeper;
      if (restart > 0 && level < restart) values.delete(deeper);
    }
    return { id, level, kind, start, htmlType: listType[format] || null, wordNumbering: { ...template, level, format, firstVisible: start } };
  }

  getNumbering.nextSection = () => {
    for (const id of counters.keys()) if (templates.get(id)?.template.restartAfterBreak) counters.delete(id);
  };
  return getNumbering;
}

export function packLists(entries) {
  const result = [];
  const stack = [];
  for (const { block, list } of entries) {
    if (!list) {
      stack.length = 0;
      result.push(block);
      continue;
    }
    while (stack.length && stack.at(-1).level > list.level) stack.pop();
    let current = stack.at(-1);
    if (current?.level === list.level && (current.id !== list.id || current.node.type !== list.kind)) {
      stack.pop();
      current = stack.at(-1);
    }
    if (current?.level !== list.level) {
      const parent = current?.node.content.at(-1)?.content || result;
      const attrs = { wordNumbering: list.wordNumbering };
      if (list.kind === 'orderedList') {
        attrs.start = list.start;
        attrs.type = list.htmlType;
      }
      current = { id: list.id, level: list.level, node: { type: list.kind, attrs, content: [] } };
      stack.push(current);
      parent.push(current.node);
    }
    current.node.content.push({ type: 'listItem', content: block.type === 'paragraph' ? [block] : [paragraph(), block] });
  }
  return result;
}

function defaultLevel(level, kind, start = 1, format = kind === 'bulletList' ? 'bullet' : 'decimal') {
  const marker = format === 'bullet' ? ['•', '◦', '▪'][level % 3] : `%${level + 1}.`;
  return `<w:lvl w:ilvl="${level}">${w('start', start)}${w('numFmt', format)}${w('lvlText', marker)}${w('lvlJc', 'left')}<w:pPr><w:ind w:left="${720 + 360 * level}" w:hanging="360"/></w:pPr></w:lvl>`;
}

const formatsByHtmlType = Object.fromEntries(Object.entries(listType).map(([key, value]) => [value, key]));

export function makeNumberingWriter() {
  const items = [];
  const shared = new Map();
  function register(node, depth) {
    const native = node.attrs?.wordNumbering;
    const level = boundedLevel(native?.level ?? depth);
    const start = startAt(node.attrs?.start);
    const changedStart = node.type === 'orderedList' && native?.firstVisible != null && start !== native.firstVisible;
    const key = native?.sourceId != null && !changedStart ? JSON.stringify([native.sourceId, native.levels, native.overrides]) : null;
    if (key && shared.has(key)) return { id: shared.get(key), level };
    const id = items.length + 1;
    const overrides = { ...native?.overrides };
    if (changedStart || !native) overrides[level] = start;
    items.push({ id, kind: node.type, level, native, overrides, htmlType: node.attrs?.type });
    if (key) shared.set(key, id);
    return { id, level };
  }

  function encode(namespace) {
    if (!items.length) return '';
    const abstracts = items.map(item => {
      const native = item.native;
      const snapshots = new Map((Array.isArray(native?.levels) ? native.levels : []).filter(level => level.name === 'lvl')
        .map(level => [boundedLevel(level.attributes?.ilvl), level]));
      if (!snapshots.size) {
        for (let level = 0; level < 9; level++) snapshots.set(level, null);
      } else if (!snapshots.has(item.level)) snapshots.set(item.level, null);
      const levels = [...snapshots].sort(([a], [b]) => a - b).map(([level, snapshot]) => nativeXml(snapshot) || defaultLevel(level, item.kind, 1, formatsByHtmlType[item.htmlType])).join('');
      const restart = native?.restartAfterBreak ? ' w15:restartNumberingAfterBreak="1"' : '';
      const type = abstractTypes.has(native?.type) ? native.type : 'multilevel';
      return `<w:abstractNum w:abstractNumId="${item.id - 1}"${restart}>${w('multiLevelType', type)}${w('name', native?.name)}${levels}</w:abstractNum>`;
    }).join('');
    const numbers = items.map(item => {
      const overrides = Object.entries(item.overrides).filter(([level, value]) => /^[0-8]$/.test(level) && float(value) != null)
        .map(([level, value]) => `<w:lvlOverride w:ilvl="${esc(level)}">${w('startOverride', startAt(value))}</w:lvlOverride>`).join('');
      return `<w:num w:numId="${item.id}">${w('abstractNumId', item.id - 1)}${overrides}</w:num>`;
    }).join('');
    return `<w:numbering ${namespace} xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w15">${abstracts}${numbers}</w:numbering>`;
  }
  return { register, encode };
}
