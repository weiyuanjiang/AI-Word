import { decodeVbaPart } from './office-vba.js';

const free = 0xffffffff;
const end = 0xfffffffe;
const compoundSignature = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const limit = 32 * 1024 * 1024;
const viewOf = bytes => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
const unicode = new TextDecoder('utf-16le');
const invalid = () => { throw new Error('无效的 VBA 项目流'); };

function words(bytes) {
  const view = viewOf(bytes);
  return Array.from({ length: bytes.length / 4 }, (_, index) => view.getUint32(index * 4, true));
}

function chain(first, table, maximum) {
  const ids = [];
  const visited = new Set();
  for (let id = first; id !== end; id = table[id]) {
    if (!Number.isInteger(id) || id >= table.length || ids.length >= maximum || visited.has(id)) invalid();
    ids.push(id);
    visited.add(id);
  }
  return ids;
}

function compoundStreams(bytes) {
  if (bytes.length < 512 || bytes.length > limit || compoundSignature.some((byte, index) => bytes[index] !== byte)) invalid();
  const header = viewOf(bytes);
  const major = header.getUint16(26, true);
  const shift = header.getUint16(30, true);
  if (!((major === 3 && shift === 9) || (major === 4 && shift === 12)) || header.getUint16(32, true) !== 6) invalid();
  const sectorSize = 2 ** shift;
  const sectorCount = Math.floor(bytes.length / sectorSize) - 1;
  const readSector = id => {
    if (id >= sectorCount) invalid();
    return bytes.subarray((id + 1) * sectorSize, (id + 2) * sectorSize);
  };
  const fatCount = header.getUint32(44, true);
  const difatCount = header.getUint32(72, true);
  if (fatCount > sectorCount || difatCount > sectorCount) invalid();
  const difat = words(bytes.subarray(76, 512));
  const visited = new Set();
  let nextDifat = header.getUint32(68, true);
  for (let index = 0; index < difatCount; index++) {
    if (visited.has(nextDifat)) invalid();
    visited.add(nextDifat);
    const row = words(readSector(nextDifat));
    nextDifat = row.pop();
    difat.push(...row);
  }
  const fatSectors = difat.filter(id => id !== free);
  if (fatSectors.length !== fatCount || new Set(fatSectors).size !== fatCount) invalid();
  const fat = fatSectors.flatMap(id => words(readSector(id)));
  function join(first, table, size, unit, sector) {
    if (size > limit) invalid();
    const ids = chain(first, table, size == null ? sectorCount : Math.ceil(size / unit));
    if (size != null && ids.length !== Math.ceil(size / unit)) invalid();
    const output = new Uint8Array(size ?? ids.length * unit);
    for (const [index, id] of ids.entries()) output.set(sector(id).subarray(0, output.length - index * unit), index * unit);
    return output;
  }
  const normal = (first, size) => join(first, fat, size, sectorSize, readSector);
  const directory = normal(header.getUint32(48, true));
  const entries = [];
  for (let offset = 0; offset + 128 <= directory.length; offset += 128) {
    const entry = viewOf(directory.subarray(offset, offset + 128));
    const type = entry.getUint8(66);
    const nameLength = entry.getUint16(64, true);
    const name = nameLength >= 2 && nameLength <= 64 && !(nameLength % 2) ? unicode.decode(directory.subarray(offset, offset + nameLength - 2)) : '';
    const size = major === 4 && entry.getUint32(124, true) ? Infinity : entry.getUint32(120, true);
    entries.push({ type, name, left: entry.getUint32(68, true), right: entry.getUint32(72, true), child: entry.getUint32(76, true), first: entry.getUint32(116, true), size });
  }
  const root = entries[0];
  if (root?.type !== 5) invalid();
  function directChildren(storage) {
    const nodes = [storage.child];
    const children = new Map();
    const visited = new Set();
    while (nodes.length) {
      const id = nodes.pop();
      if (id === free) continue;
      const entry = entries[id];
      if (!entry || visited.has(id) || (entry.type !== 1 && entry.type !== 2)) invalid();
      visited.add(id);
      children.set(entry.name.toLowerCase(), entry);
      nodes.push(entry.left, entry.right);
    }
    return children;
  }
  const storage = directChildren(root).get('vba');
  if (storage?.type !== 1) invalid();
  const streams = directChildren(storage);
  const cutoff = header.getUint32(56, true);
  if (cutoff !== 4096) invalid();
  const miniFatSize = header.getUint32(64, true) * sectorSize;
  let miniFat;
  let miniStream;
  return name => {
    const entry = streams.get(name.toLowerCase());
    if (entry?.type !== 2 || !entry.size) return new Uint8Array();
    if (entry.size >= cutoff) return normal(entry.first, entry.size);
    miniFat ??= words(normal(header.getUint32(60, true), miniFatSize));
    miniStream ??= normal(root.first, root.size);
    return join(entry.first, miniFat, entry.size, 64, id => {
      if ((id + 1) * 64 > miniStream.length) invalid();
      return miniStream.subarray(id * 64, (id + 1) * 64);
    });
  };
}

function decompress(bytes, maximum) {
  if (bytes[0] !== 1) invalid();
  const data = viewOf(bytes);
  const chunks = [];
  let length = 0;
  for (let offset = 1; offset < bytes.length;) {
    const header = data.getUint16(offset, true);
    const stop = offset + (header & 0xfff) + 3;
    if ((header & 0x7000) !== 0x3000 || stop > bytes.length) invalid();
    offset += 2;
    let chunk;
    if (!(header & 0x8000)) {
      if (stop - offset !== 4096) invalid();
      chunk = bytes.subarray(offset, stop);
    } else {
      const output = new Uint8Array(4096);
      let written = 0;
      while (offset < stop) {
        const flags = bytes[offset++];
        for (let bit = 0; bit < 8 && offset < stop; bit++) {
          if (!(flags & (1 << bit))) {
            if (written === output.length) invalid();
            output[written++] = bytes[offset++];
            continue;
          }
          if (offset + 2 > stop || !written) invalid();
          const token = data.getUint16(offset, true);
          offset += 2;
          const bits = Math.max(4, Math.ceil(Math.log2(written)));
          const distance = (token >>> (16 - bits)) + 1;
          const count = (token & (0xffff >>> bits)) + 3;
          if (distance > written || written + count > output.length) invalid();
          for (let index = 0; index < count; index++, written++) output[written] = output[written - distance];
        }
      }
      chunk = output.subarray(0, written);
    }
    offset = stop;
    length += chunk.length;
    if (length > maximum) invalid();
    chunks.push(chunk);
  }
  const result = new Uint8Array(length);
  let offset = 0;
  for (const chunk of chunks) { result.set(chunk, offset); offset += chunk.length; }
  return result;
}

function moduleRecords(directory) {
  const data = viewOf(directory);
  const id = offset => data.getUint16(offset, true);
  const size = offset => data.getUint32(offset + 2, true);
  let encoding = 'windows-1252';
  for (let offset = 0; offset + 8 <= directory.length && offset < 96; offset += 6 + size(offset)) {
    if (id(offset) !== 3 || size(offset) !== 2) continue;
    const page = id(offset + 6);
    encoding = ({ 932: 'shift_jis', 936: 'gbk', 949: 'euc-kr', 950: 'big5', 65001: 'utf-8' })[page] || `windows-${page}`;
    break;
  }
  let decoder;
  try { decoder = new TextDecoder(encoding); } catch { decoder = new TextDecoder('windows-1252'); }
  for (let start = 0; start + 16 <= directory.length; start++) {
    if (id(start) !== 15 || size(start) !== 2 || id(start + 8) !== 19 || size(start + 8) !== 2) continue;
    const count = id(start + 6);
    if (count > 2048) continue;
    const modules = [];
    let offset = start + 16;
    let module = {};
    while (modules.length < count && offset + 6 <= directory.length) {
      const record = id(offset);
      const payload = directory.subarray(offset + 6, offset + 6 + size(offset));
      offset += 6 + size(offset);
      if (offset > directory.length) break;
      if (record === 0x19) module.name = decoder.decode(payload);
      else if (record === 0x47) module.name = unicode.decode(payload);
      else if (record === 0x1a) module.stream = decoder.decode(payload);
      else if (record === 0x32) module.stream = unicode.decode(payload);
      else if (record === 0x31 && payload.length === 4) module.offset = viewOf(payload).getUint32(0, true);
      else if (record === 0x21) module.standard = true;
      else if (record === 0x28) module.private = true;
      else if (record === 0x2b) {
        if (!module.name || !module.stream || module.offset == null) break;
        modules.push(module);
        module = {};
      }
    }
    if (modules.length === count) return { modules, decoder };
  }
  return invalid();
}

export function listVbaMacros(project) {
  const macros = new Map();
  const identifier = /^[\p{L}_][\p{L}\p{N}_]{0,254}$/u;
  const add = (name, module) => {
    if (!identifier.test(name) || (module && !identifier.test(module))) return;
    const id = module ? `${module}.${name}` : name;
    macros.set(id.toLocaleLowerCase(), { id, name, module });
  };
  for (const value of project?.names || []) {
    const pieces = value.split('.');
    add(pieces.at(-1), pieces.at(-2));
  }
  let inspected = false;
  if (project?.project) try {
    if (project.project.length > Math.ceil(limit / 3) * 4) invalid();
    const stream = compoundStreams(decodeVbaPart(project.project));
    const { modules, decoder } = moduleRecords(decompress(stream('dir'), 2 * 1024 * 1024));
    let remaining = 8 * 1024 * 1024;
    for (const module of modules) {
      if (!module.standard || module.private) continue;
      const source = decompress(stream(module.stream).subarray(module.offset), remaining);
      remaining -= source.length;
      const code = decoder.decode(source).replace(/ _\r?\n/g, ' ');
      if (/^[ \t]*Option[ \t]+Private[ \t]+Module\b/im.test(code)) continue;
      const declarations = /^[ \t]*(?:Public[ \t]+)?(?:Static[ \t]+)?Sub[ \t]+([\p{L}_][\p{L}\p{N}_]*)[ \t]*(?:\([ \t]*\))?[ \t]*(?=[:'\r\n]|$)/gimu;
      for (const match of code.matchAll(declarations)) add(match[1], module.name);
    }
    inspected = true;
  } catch { /* Word may use project variants outside the static inspection range. */ }
  return { inspected, macros: [...macros.values()].sort((a, b) => a.id.localeCompare(b.id, 'zh-CN')) };
}
