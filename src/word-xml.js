import { escapeHtml } from './model.js';

export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const StrictW = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
export const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const esc = value => escapeHtml(String(value ?? '').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, ''));
export const w = (name, value) => value == null ? '' : `<w:${name} w:val="${esc(value)}"/>`;
export const el = (name, content) => content ? `<w:${name}>${content}</w:${name}>` : '';
export const elements = element => Array.from(element?.children || []);
export const child = (element, name) => elements(element).find(item => item.localName === name);
export const children = (element, name) => elements(element).filter(item => item.localName === name);
export const all = (element, name) => Array.from(element?.getElementsByTagNameNS('*', name) || []);
export const attr = (element, name = 'val') => element?.getAttributeNS(W, name) ?? element?.getAttributeNS(StrictW, name) ??
  Array.from(element?.attributes || []).find(attribute => attribute.localName === name)?.value ?? null;
export const val = (element, name) => attr(child(element, name));
export const on = node => node ? !['0', 'off', 'false', 'none'].includes(attr(node)) : undefined;
export const float = value => value != null && value !== '' && Number.isFinite(Number(value)) ? Number(value) : null;
export const millimeters = value => Number(value) * 25.4 / 1440;
export const twips = value => Math.round(Number(value) * 1440 / 25.4);

const xmlName = /^[A-Za-z_][\w.-]{0,63}$/;

export function nativeElement(node) {
  if (!node || (node.namespaceURI !== W && node.namespaceURI !== StrictW)) return null;
  return {
    name: node.localName,
    attributes: Object.fromEntries(Array.from(node.attributes).filter(item => item.namespaceURI === W || item.namespaceURI === StrictW)
      .map(item => [item.localName, item.value])),
    children: elements(node).map(nativeElement).filter(Boolean),
  };
}

export function nativeXml(node, depth = 0) {
  if (!node || !xmlName.test(node.name) || depth > 12) return '';
  const attrs = Object.entries(node.attributes || {}).filter(([key]) => xmlName.test(key))
    .map(([key, value]) => ` w:${key}="${esc(value)}"`).join('');
  const content = (node.children || []).map(item => nativeXml(item, depth + 1)).join('');
  return content ? `<w:${node.name}${attrs}>${content}</w:${node.name}>` : `<w:${node.name}${attrs}/>`;
}
