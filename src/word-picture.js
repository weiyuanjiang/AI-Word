import { colorIsValid } from './model.js';
import { all, attr, child, esc, float } from './word-xml.js';

const cropSides = { top: 't', right: 'r', bottom: 'b', left: 'l' };
const percent = value => value == null ? null : Number(value) / 1000;
const fromPercent = value => float(value) == null ? 0 : Math.round(Number(value) * 1000);

export function readPictureAttrs(node) {
  const blip = all(node, 'blip')[0];
  const box = all(node, 'srcRect')[0];
  const brightness = child(blip, 'lum');
  const saturation = child(blip, 'satMod');
  const opacity = child(blip, 'alphaModFix');
  const outline = child(all(node, 'spPr')[0], 'ln');
  const outlineColor = attr(child(child(outline, 'solidFill'), 'srgbClr'));
  return {
    wordCrop: box ? Object.fromEntries(Object.entries(cropSides).map(([side, key]) => [side, percent(attr(box, key)) || 0])) : null,
    brightness: percent(attr(brightness, 'bright')) || 0,
    contrast: percent(attr(brightness, 'contrast')) || 0,
    saturation: percent(attr(saturation)) ?? 100,
    transparency: 100 - (percent(attr(opacity, 'amt')) ?? 100),
    borderColor: /^[0-9a-f]{6}$/i.test(outlineColor || '') ? `#${outlineColor}` : null,
    borderWidth: float(attr(outline, 'w')) == null ? null : Number(attr(outline, 'w')) / 9525,
  };
}

export function writePictureAttrs(attrs) {
  const adjustments = [];
  if (Number(attrs.brightness) || Number(attrs.contrast)) {
    adjustments.push(`<a:lum bright="${fromPercent(attrs.brightness)}" contrast="${fromPercent(attrs.contrast)}"/>`);
  }
  if (float(attrs.saturation) != null && Number(attrs.saturation) !== 100) adjustments.push(`<a:satMod val="${fromPercent(attrs.saturation)}"/>`);
  if (float(attrs.transparency) != null && Number(attrs.transparency) !== 0) {
    adjustments.push(`<a:alphaModFix amt="${fromPercent(100 - Number(attrs.transparency))}"/>`);
  }
  const crop = attrs.wordCrop && Object.entries(cropSides).map(([side, key]) => ` ${key}="${fromPercent(attrs.wordCrop[side])}"`).join('');
  const border = colorIsValid(attrs.borderColor) ? `<a:ln w="${Math.max(0, Math.round((float(attrs.borderWidth) ?? 1) * 9525))}"><a:solidFill><a:srgbClr val="${esc(attrs.borderColor.slice(1).toUpperCase())}"/></a:solidFill></a:ln>` : '';
  return { adjustments: adjustments.join(''), crop: crop ? `<a:srcRect${crop}/>` : '', border };
}
