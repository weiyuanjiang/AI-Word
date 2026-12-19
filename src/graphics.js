import { clamp } from './model.js';

function surface(width,height) {
  const bitmap = document.createElement('canvas');
  bitmap.width = width;
  bitmap.height = height;
  return { bitmap, pen:bitmap.getContext('2d') };
}

function record(bitmap,alt,width = bitmap.width,height = bitmap.height) {
  return { src:bitmap.toDataURL('image/png'), alt, width, height };
}

const imageTypes = { jpg:'jpeg',jpeg:'jpeg',png:'png',gif:'gif',bmp:'bmp' };

function dataUri(blob) {
  return new Promise((resolve,reject)=>{
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(blob);
  });
}

async function decodeSvgBytes(bytes, alt) {
  const svgText = new TextDecoder('utf-8').decode(bytes).trim();
  const vbMatch = svgText.match(/viewBox\s*=\s*["']\s*([-\d.]+)[\s,]+([-\d.]+)[\s,]+([\d.]+)[\s,]+([\d.]+)\s*["']/i);
  const wMatch = svgText.match(/\bwidth\s*=\s*["']\s*([\d.]+)(px|pt)?\s*["']/i);
  const hMatch = svgText.match(/\bheight\s*=\s*["']\s*([\d.]+)(px|pt)?\s*["']/i);
  let rawW = wMatch ? Number(wMatch[1]) * (wMatch[2]?.toLowerCase() === 'pt' ? 96 / 72 : 1) : (vbMatch ? Number(vbMatch[3]) : 240);
  let rawH = hMatch ? Number(hMatch[1]) * (hMatch[2]?.toLowerCase() === 'pt' ? 96 / 72 : 1) : (vbMatch ? Number(vbMatch[4]) : 160);
  if (!(rawW > 0)) rawW = 240;
  if (!(rawH > 0)) rawH = 160;
  let patched = svgText;
  if (!/\bxmlns\s*=/.test(patched)) {
    patched = patched.replace(/<svg\b/i, '<svg xmlns="http://www.w3.org/2000/svg"');
  }
  const scale = Math.min(1, 500 / rawW, 650 / rawH);
  const width = Math.max(12, Math.round(rawW * scale));
  const height = Math.max(12, Math.round(rawH * scale));
  const dpr = Math.min(3, Math.max(2, Math.floor(2048 / Math.max(width, height))));
  const encoded = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(patched)}`;
  const img = await readBitmap(encoded);
  const { bitmap, pen } = surface(Math.max(1, width * dpr), Math.max(1, height * dpr));
  pen.clearRect(0, 0, bitmap.width, bitmap.height);
  pen.drawImage(img, 0, 0, bitmap.width, bitmap.height);
  return record(bitmap, alt, width, height);
}

/**
 * @brief 读取本地图片，并按 Word 图像质量设置保存嵌入数据。
 * @param {object} file 文件名和原始字节。
 * @param {object} [quality] 当前选项中的压缩与分辨率配置。
 * @returns {Promise<object>} 可插入的对象尺寸、替换文字及图片。
 */
export async function decodeImage({ bytes,name },quality) {
  const ext = String(name || 'image.png').split('.').at(-1).toLowerCase();
  const headText = ext === 'svg' ? '<svg' : new TextDecoder('utf-8', { fatal: false }).decode((bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes)).slice(0, 256)).trimStart();
  if (ext === 'svg' || /^<(?:svg|\?xml[\s\S]*?<svg)\b/i.test(headText)) {
    return decodeSvgBytes(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes), name || '矢量图形');
  }
  const type = imageTypes[ext];
  const blob = new Blob([bytes],type ? {type:`image/${type}`} : {});
  const source = await createImageBitmap(blob);
  try {
    const scale = Math.min(1,500/source.width,650/source.height);
    const width = Math.max(12,Math.round(source.width*scale));
    const height = Math.max(12,Math.round(source.height*scale));
    /// 按实际显示尺寸换算分辨率，保留收缩后的版面大小和透明通道。
    const dpi=quality?.doNotCompressImages===false?clamp(Number(quality.imageDpi)||220,96,330):null;
    const relative=dpi?Math.min(1,width*dpi/96/source.width,height*dpi/96/source.height):1;
    if (type && relative>=1) return { src:await dataUri(blob),alt:name,width,height };
    const rasterScale = Math.min(relative,4096/Math.max(source.width,source.height));
    const { bitmap,pen } = surface(Math.max(1,Math.round(source.width*rasterScale)),Math.max(1,Math.round(source.height*rasterScale)));
    pen.drawImage(source,0,0,bitmap.width,bitmap.height);
    if(type==='jpeg') return {src:bitmap.toDataURL('image/jpeg',.92),alt:name,width,height};
    return record(bitmap,name,width,height);
  } finally { source.close(); }
}

export function normalizeCrop(crop) {
  if (!crop || typeof crop !== 'object') return null;
  const result = Object.fromEntries(['top','right','bottom','left'].map(side=>[side,clamp(Number(crop[side])||0,0,99)]));
  if (result.left+result.right>=100 || result.top+result.bottom>=100) return null;
  return Object.values(result).some(Boolean) ? result : null;
}

export function cropRatio(crop) {
  return crop ? { w:1-(crop.left+crop.right)/100,h:1-(crop.top+crop.bottom)/100 } : {w:1,h:1};
}

export async function readBitmap(src) {
  const image = new Image();
  image.src = src;
  await image.decode();
  return image;
}

export async function rotateImage(attrs, degrees) {
  const current = await readBitmap(attrs.src);
  const crop = normalizeCrop(attrs.wordCrop);
  const rotatedCrop = crop && (degrees>0 ? {top:crop.left,right:crop.top,bottom:crop.right,left:crop.bottom} : {top:crop.right,right:crop.bottom,bottom:crop.left,left:crop.top});
  const { bitmap,pen } = surface(current.naturalHeight,current.naturalWidth);
  pen.translate(bitmap.width/2,bitmap.height/2);
  pen.rotate(degrees*Math.PI/180);
  pen.drawImage(current,-current.naturalWidth/2,-current.naturalHeight/2);
  return { ...record(bitmap,attrs.alt,attrs.height || Math.min(500,bitmap.width),attrs.width || Math.min(500,bitmap.height)),wordCrop:rotatedCrop };
}

export async function compressImage(attrs, dpi, removeCrop) {
  const current = await readBitmap(attrs.src);
  const crop = normalizeCrop(attrs.wordCrop);
  const ratio = cropRatio(crop);
  const sourceWidth = current.naturalWidth;
  const sourceHeight = current.naturalHeight;
  const visibleWidth = sourceWidth*ratio.w;
  const visibleHeight = sourceHeight*ratio.h;
  const scale = dpi ? clamp(Math.max((attrs.width||visibleWidth)/visibleWidth,(attrs.height||visibleHeight)/visibleHeight)*dpi/96,0.001,1) : 1;
  if (scale>=1 && !(removeCrop && crop)) return null;
  const cropWidth = removeCrop ? visibleWidth : sourceWidth;
  const cropHeight = removeCrop ? visibleHeight : sourceHeight;
  const left = removeCrop && crop ? crop.left/100*sourceWidth : 0;
  const top = removeCrop && crop ? crop.top/100*sourceHeight : 0;
  const { bitmap,pen } = surface(Math.max(1,Math.round(cropWidth*scale)),Math.max(1,Math.round(cropHeight*scale)));
  pen.drawImage(current,left,top,cropWidth,cropHeight,0,0,bitmap.width,bitmap.height);
  const format = attrs.src.startsWith('data:image/jpeg;') ? 'image/jpeg' : 'image/png';
  return { src:bitmap.toDataURL(format,.91),wordCrop:removeCrop?null:crop };
}

export function shape(index) {
  const labels = ['矩形','圆角矩形','椭圆','箭头','直线','三角形'];
  const { bitmap,pen } = surface(240,136);
  pen.fillStyle = '#5b9bd5';
  pen.strokeStyle = '#2f5597';
  pen.lineWidth = 3;
  pen.beginPath();
  const coordinates = index===3 ? [[20,52],[151,52],[151,23],[225,68],[151,113],[151,84],[20,84]] : [[120,16],[224,115],[16,115]];
  if (index===0) pen.rect(16,18,208,99);
  else if (index===1) pen.roundRect(16,18,208,99,18);
  else if (index===2) pen.ellipse(120,68,102,49,0,0,Math.PI*2);
  else if (index===4) { pen.moveTo(13,68); pen.lineTo(226,68); }
  else { coordinates.forEach(([x,y],i) => i===0 ? pen.moveTo(x,y) : pen.lineTo(x,y)); pen.closePath(); }
  if (index!==4) pen.fill();
  pen.stroke();
  return record(bitmap,labels[index] || '形状',156,88);
}

export function flowChart(labels) {
  const { bitmap,pen } = surface(720,172);
  const gap=31, width=(680-gap*(labels.length-1))/labels.length;
  labels.forEach((label,index) => {
    const left=20+index*(width+gap);
    pen.beginPath(); pen.roundRect(left,46,width,80,8); pen.fillStyle='#e4effa'; pen.fill(); pen.strokeStyle='#4472c4'; pen.lineWidth=2; pen.stroke();
    pen.fillStyle='#1c3b62'; pen.font='bold 20px "Microsoft YaHei", sans-serif'; pen.textAlign='center'; pen.fillText(label,left+width/2,93,width-11);
    if (index<labels.length-1) {
      const x=left+width; pen.beginPath(); pen.moveTo(x+4,86); pen.lineTo(x+gap-4,86); pen.lineTo(x+gap-10,80); pen.moveTo(x+gap-4,86); pen.lineTo(x+gap-10,92); pen.stroke();
    }
  });
  return record(bitmap,labels.join(' → '),504,120);
}
