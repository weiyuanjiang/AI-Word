const stretchBitmap = 77;
const srcAnd = 0x008800c6;
const srcInvert = 0x00660046;

function bitmap(records,offset,length) {
  if (length < 108) return null;
  const u32=position=>records.getUint32(offset+position,true);
  const info=u32(84), infoSize=u32(88), bits=u32(92), bitsSize=u32(96);
  if (info<108||infoSize<40||info+infoSize>length||bits<info+infoSize||bits+bitsSize>length) return null;
  const header=offset+info;
  const width=records.getInt32(header+4,true), signedHeight=records.getInt32(header+8,true);
  const height=Math.abs(signedHeight);
  const depth=records.getUint16(header+14,true);
  const compression=records.getUint32(header+16,true);
  if (records.getUint16(header+12,true)!==1||width<1||height<1||width>512||height>512||![1,24,32].includes(depth)) return null;
  if (compression!==0) {
    if (depth!==32||compression!==3||infoSize!==52
      ||u32(info+40)!==0x00ff0000||u32(info+44)!==0x0000ff00||u32(info+48)!==0x000000ff) return null;
  }
  const rowSize=Math.ceil(width*depth/32)*4;
  if (rowSize*height>bitsSize) return null;
  return {width,height,depth,rop:u32(40),rowSize,firstRow:offset+bits,bottomUp:signedHeight>0};
}

export function metafileIcon(data) {
  if (typeof document==='undefined'||!data||data.byteLength<88||data.byteLength>4*1024*1024) return '';
  const records=new DataView(data.buffer,data.byteOffset,data.byteLength);
  if (records.getUint32(0,true)!==1||records.getUint32(40,true)!==0x464d4520) return '';
  let mask, color;
  for(let offset=0;offset+8<=data.length;) {
    const type=records.getUint32(offset,true), length=records.getUint32(offset+4,true);
    if (length<8||length%4||offset+length>data.length) return '';
    if (type===stretchBitmap) {
      const frame=bitmap(records,offset,length);
      if (frame?.depth===1&&frame.rop===srcAnd) mask=frame;
      if (frame?.depth>1&&frame.rop===srcInvert) { color=frame; break; }
    }
    offset+=length;
  }
  if (!color||!mask||mask.width!==color.width||mask.height<color.height) return '';
  const row=(frame,y)=>frame.firstRow+(frame.bottomUp?frame.height-1-y:y)*frame.rowSize;
  const canvas=document.createElement('canvas');
  canvas.width=color.width;
  canvas.height=color.height;
  const ctx=canvas.getContext('2d');
  if (!ctx) return '';
  const output=ctx.createImageData(color.width,color.height);
  for(let y=0;y<color.height;y++) {
    const maskRow=row(mask,y), colorRow=row(color,y);
    for(let x=0;x<color.width;x++) {
      const and=(data[maskRow+(x>>3)]>>(7-(x&7)))&1 ? 255 : 0;
      const source=colorRow+x*(color.depth/8), target=(y*color.width+x)*4;
      const blue=data[source], green=data[source+1], red=data[source+2];
      output.data[target]=and^red;
      output.data[target+1]=and^green;
      output.data[target+2]=and^blue;
      output.data[target+3]=and&&!red&&!green&&!blue ? 0 : 255;
    }
  }
  ctx.putImageData(output,0,0);
  return canvas.toDataURL('image/png');
}
