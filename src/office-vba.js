import { all, attr, elements, esc } from './word-xml.js';

export const macroMainType = 'application/vnd.ms-word.document.macroEnabled.main+xml';
const relationshipNamespace = 'http://schemas.microsoft.com/office/2006/relationships/';
const projectRelationship = `${relationshipNamespace}vbaProject`;
const projectType = 'application/vnd.ms-office.vbaProject';
const attachments = {
  wordVbaData: { name: 'vbaData.xml', type: 'application/vnd.ms-word.vbaData+xml' },
  vbaProjectSignature: { name: 'vbaProjectSignature.bin', type: 'application/vnd.ms-office.vbaProjectSignature' },
  vbaProjectSignatureAgile: {
    name: 'vbaProjectSignatureAgile.bin', type: 'application/vnd.ms-office.vbaProjectSignatureAgile',
    relationship: 'http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile',
  },
  vbaProjectSignatureV3: {
    name: 'vbaProjectSignatureV3.bin', type: 'application/vnd.ms-office.vbaProjectSignatureV3',
    relationship: 'http://schemas.microsoft.com/office/2020/07/relationships/vbaProjectSignatureV3',
  },
};

function encodePart(bytes) {
  let value = '';
  for (let offset = 0; offset < bytes.length; offset += 0x4000) value += String.fromCharCode(...bytes.subarray(offset, offset + 0x4000));
  return btoa(value);
}

export const decodeVbaPart = value => Uint8Array.from(atob(value), character => character.charCodeAt(0));

export function readVbaPackage({ parts, read, documentPart, relationships, readRelationships, relationshipPart, normalizeTarget }) {
  const types = elements(read('[Content_Types].xml'));
  const overrides = new Map(types.filter(item => item.localName === 'Override').map(item => [attr(item, 'PartName'), attr(item, 'ContentType')]));
  const defaults = new Map(types.filter(item => item.localName === 'Default').map(item => [attr(item, 'Extension')?.toLowerCase(), attr(item, 'ContentType')]));
  const contentType = name => overrides.get(`/${name}`) || defaults.get(name.split('.').at(-1)?.toLowerCase());
  if (contentType(documentPart) !== macroMainType) return { format: 'docx', vbaProject: null };
  const relationship = [...relationships.values()].find(item => item.type === projectRelationship);
  if (!relationship) return { format: 'docm', vbaProject: null };
  const part = (item, source, expectedType) => {
    const name = normalizeTarget(item.target, source);
    if (item.external || !name.startsWith('word/') || contentType(name) !== expectedType || !parts[name]?.length) {
      throw new Error('无法完整读取此文档的 VBA 项目部件');
    }
    return name;
  };
  const projectName = part(relationship, documentPart, projectType);
  const associated = {};
  let names = [];
  const projectRelationships = [...readRelationships(read(relationshipPart(projectName))).values()];
  for (const [key, info] of Object.entries(attachments)) {
    const legacy = `${relationshipNamespace}${key}`;
    const related = projectRelationships.find(item => item.type === (info.relationship || legacy)) || projectRelationships.find(item => item.type === legacy);
    if (!related) continue;
    const name = part(related, projectName, info.type);
    associated[key] = encodePart(parts[name]);
    if (key === 'wordVbaData') names = all(read(name), 'mcd').slice(0, 2048)
      .map(item => attr(item, 'name') || attr(item, 'macroName')).filter(value => value && value.length <= 768);
  }
  return { format: 'docm', vbaProject: { project: encodePart(parts[projectName]), attachments: associated, names: [...new Set(names)] } };
}

export function writeVbaPackage(project, { parts, types, xml, relationships, relationshipPart, packageNamespace }) {
  if (!project?.project) return;
  const projectPath = 'word/vbaProject.bin';
  const copy = (name, value, type) => {
    parts[name] = decodeVbaPart(value);
    types.push(`<Override PartName="/${name}" ContentType="${type}"/>`);
  };
  copy(projectPath, project.project, projectType);
  const add = (list, type, target) => list.push(`<Relationship Id="rId${list.length + 1}" Type="${esc(type)}" Target="${esc(target)}"/>`);
  add(relationships, projectRelationship, 'vbaProject.bin');
  const associated = [];
  for (const [key, info] of Object.entries(attachments)) {
    const value = project.attachments?.[key];
    if (!value) continue;
    copy(`word/${info.name}`, value, info.type);
    add(associated, info.relationship || `${relationshipNamespace}${key}`, info.name);
  }
  if (associated.length) xml(relationshipPart(projectPath), `<Relationships xmlns="${packageNamespace}">${associated.join('')}</Relationships>`);
}
