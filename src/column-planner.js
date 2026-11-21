import { columnSlots, noColumnBalance } from './column-settings.js';

const rounded=value=>Math.round(value*100)/100;

function balanceRow(row,slots,start,maxHeight) {
  const fit=height=>{
    const result=[];
    let column=0,y=start;
    for (const [index,item] of row.entries()) {
      const required=slot=>{
        let amount=item.block.heights[slot];
        for (let next=index;row[next]?.block.keepNext&&row[next+1];next++) amount+=row[next+1].block.heights[slot];
        return amount;
      };
      while (column<slots.length && y+required(column)>start+height+.01) {
        column++;
        y=start;
      }
      if (column>=slots.length) return null;
      const size=item.block.heights[column];
      result.push({...item,column,left:slots[column].left,width:slots[column].width,y,height:size});
      y+=size;
    }
    return result;
  };
  let low=0,high=maxHeight;
  let best=fit(high);
  if (!best) return row;
  for (let attempt=0;attempt<20 && high-low>.2;attempt++) {
    const height=(low+high)/2;
    const placements=fit(height);
    if (placements) { high=height;best=placements; }
    else low=height;
  }
  return best;
}

export function planColumns(groups,width,height) {
  const placements=[];
  const dividers=[];
  let page=0,column=0,y=0,rowTop=0;
  const advancePage=()=>{
    page++;
    column=0;
    y=rowTop=0;
  };
  for (const [index,group] of groups.entries()) {
    const slots=columnSlots(group.layout,width);
    const start=placements.length;
    const explicit=new Set();
    const advanceColumn=()=>{
      column++;
      y=rowTop;
      if (column>=slots.length) advancePage();
    };
    if (column>=slots.length) advancePage();
    for (const [blockIndex,block] of group.blocks.entries()) {
      if (block.break) {
        explicit.add(page);
        if (block.break==='column') advanceColumn();
        else advancePage();
        explicit.add(page);
        continue;
      }
      if (block.pageBreakBefore && (y>0 || column>0)) {
        explicit.add(page);
        advancePage();
        explicit.add(page);
      }
      // Keep a paragraph together in unequal columns. Very tall blocks get
      // the ordinary editable column view so their contents can still fragment.
      if (Math.min(...block.heights)>height) return null;
      let attempts=0;
      while (true) {
        const size=block.heights[column];
        let groupHeight=size;
        for (let next=blockIndex;group.blocks[next]?.keepNext;next++) {
          const nextBlock=group.blocks[next+1];
          if (!nextBlock||nextBlock.break||nextBlock.pageBreakBefore) break;
          groupHeight+=nextBlock.heights[column];
        }
        if (groupHeight>height-rowTop) groupHeight=size;
        if (y+groupHeight<=height+.5) break;
        advanceColumn();
        if (++attempts>slots.length*2) return null;
      }
      const size=block.heights[column];
      placements.push({block,page,column,left:slots[column].left,width:slots[column].width,y,height:size,rowTop,section:index});
      y+=size;
    }
    if (group.after==='continuous'&&slots.length>1&&!noColumnBalance(group.layout)&&!explicit.has(page)) {
      const row=placements.slice(start).filter(item=>item.page===page);
      if (row.length && row[0].column===0) {
        const balanced=balanceRow(row,slots,rowTop,height-rowTop);
        placements.splice(placements.length-row.length,row.length,...balanced);
      }
    }
    const rows=new Map();
    for (const item of placements.slice(start)) {
      const row=rows.get(item.page)||{top:item.rowTop,bottom:0};
      row.bottom=Math.max(row.bottom,item.y+item.height);
      rows.set(item.page,row);
    }
    if (group.separator) for (const [pageIndex,row] of rows) {
      for (let track=0;track<slots.length-1;track++) {
        dividers.push({page:pageIndex,left:(slots[track].left+slots[track].width+slots[track+1].left)/2,
          y:row.top,height:row.bottom-row.top});
      }
    }
    if (!group.after) continue;
    if (group.after==='continuous') {
      y=rowTop=rows.get(page)?.bottom??y;
      column=0;
    } else if (group.after==='nextColumn') advanceColumn();
    else {
      advancePage();
      if ((group.after==='oddPage'&&(page+1)%2===0)||(group.after==='evenPage'&&(page+1)%2===1)) advancePage();
    }
  }
  return {
    pages:page+1,
    placements:placements.map(({block,left,width,y,height,...rest})=>({...rest,pos:block.pos,end:block.end,index:block.index,
      left:rounded(left),width:rounded(width),y:rounded(y),height:rounded(height),compact:Boolean(block.compact?.[rest.column])})),
    dividers,
  };
}
