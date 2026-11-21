const flag = value => value===true || value===1 || ['1','true','on'].includes(value);
const distance = (value,fallback) => value!=null&&value!==''&&Number.isFinite(Number(value)) ? Math.max(0,Math.min(100000,Number(value))) : fallback;

export function columnDefinition(layout) {
  const count=Math.max(1,Math.min(45,Math.trunc(Number(layout.columns))||1));
  const format=layout.columnFormat||{};
  const gap=distance(format.gap,24);
  const explicit=Array.isArray(format.widths)&&format.widths.length===count&&count>1&&
    format.widths.every(column=>distance(column?.width,0)>0);
  const widths=explicit ? format.widths.map(column=>({width:distance(column.width,0),gap:distance(column.gap,gap)})) : null;
  return {count,gap,widths,separator:flag(format.separator)};
}

export function selectedColumnPreset(layout) {
  const definition=columnDefinition(layout);
  if (!definition.widths) return String(definition.count);
  if (definition.widths.length!==2) return '';
  const ratio=definition.widths[0].width/(definition.widths[0].width+definition.widths[1].width);
  return Math.abs(ratio-1/3)<.015?'left':Math.abs(ratio-2/3)<.015?'right':'';
}

export function noColumnBalance(layout) {
  const options=layout.nativeCompatibility?.children||[];
  const mode=options.find(node=>node.name==='compatSetting'&&node.attributes?.name==='compatibilityMode');
  if (Number(mode?.attributes?.val)>14) return false;
  const setting=options.find(node=>node.name==='noColumnBalance');
  return Boolean(setting&&(setting.attributes?.val==null||flag(setting.attributes.val)));
}

export function columnSlots(layout,availableWidth) {
  const {count,gap,widths}=columnDefinition(layout);
  if (!widths) {
    const spacing=Math.min(gap,Math.max(0,availableWidth-count*12)/Math.max(1,count-1));
    const width=Math.max(1,(availableWidth-spacing*(count-1))/count);
    return Array.from({length:count},(_value,index)=>({left:index*(width+spacing),width}));
  }
  const total=widths.reduce((sum,column,index)=>sum+column.width+(index<count-1?column.gap:0),0);
  const scale=availableWidth/total;
  let left=0;
  return widths.map(column=>{
    const slot={left,width:column.width*scale};
    left+=(column.width+column.gap)*scale;
    return slot;
  });
}
