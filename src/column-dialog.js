import { checkbox, dialog, field } from './dialogs.js';
import { columnDefinition, columnSlots, selectedColumnPreset } from './column-settings.js';
import { clamp, dimensions, effectiveMargins } from './model.js';

const pixelsPerCentimeter=96/2.54;
const presetGap=425/15;
const limit=.6;
const names=[['1','一栏'],['2','两栏'],['3','三栏'],['left','偏左'],['right','偏右']];
const centimeters=value=>Math.round(value/pixelsPerCentimeter*100)/100;
const toPixels=value=>Number(value)*pixelsPerCentimeter;

function availableWidth(layout) {
  const [width]=dimensions(layout);
  const margins=effectiveMargins(layout);
  return (width-margins.left-margins.right)*96/25.4;
}

export function columnPreset(layout,preset) {
  const count=['left','right'].includes(preset)?2:clamp(Number(preset)||1,1,3);
  const space=availableWidth(layout);
  const gap=Math.min(presetGap,space/Math.max(3,count*2));
  const columnFormat={gap,separator:false};
  if (preset==='left'||preset==='right') {
    const narrow=(space-gap)/3;
    const wide=narrow*2;
    columnFormat.widths=preset==='left'?[{width:narrow,gap},{width:wide,gap:0}]:[{width:wide,gap},{width:narrow,gap:0}];
  }
  return {columns:count,columnFormat};
}

function formattedTracks(layout,width) {
  const {count,gap,widths}=columnDefinition(layout);
  const slots=columnSlots(layout,width);
  return {
    count,equal:!widths,gap:centimeters(gap),
    tracks:slots.map((slot,index)=>({width:centimeters(slot.width),
      gap:index+1<slots.length?centimeters(slots[index+1].left-slot.left-slot.width):0})),
  };
}

export async function showColumnsDialog(layout,sectionCount=1) {
  const width=availableWidth(layout);
  const total=centimeters(width);
  const current=columnDefinition(layout);
  let state=formattedTracks(layout,width);
  let result=null;
  let editedGeometry=false;
  const options={type:'number',min:0,max:total,step:'any'};
  const scope=[['document','整篇文档'],['section','本节'],['fromHere','插入点之后']];
  const presets=names.map(([value,label])=>{
    const counts=value==='3'?3:value==='1'?1:2;
    const lanes=Array.from({length:counts},()=>'<span></span>').join('');
    return `<button type="button" data-column-preset="${value}"><span class="office-column-example ${value}" aria-hidden="true">${lanes}</span>${label}</button>`;
  }).join('');
  const tracks=Array.from({length:3},(_slot,index)=>`<div data-column-track="${index}"><span>${index+1}:</span>
    ${field('宽度（厘米）',`columnWidth${index}`,'',options)}
    ${field('间距（厘米）',`columnGap${index}`,'',options)}</div>`).join('');
  const markup=`<fieldset class="office-fieldset"><legend>预设</legend><div class="office-column-presets">${presets}</div></fieldset>
    <div class="office-two-columns">${field('栏数(C)','count',current.count,{type:'number',min:1,max:3,step:1,required:true})}
    ${checkbox('分隔线(B)','separator',current.separator)}</div>
    <div class="office-column-properties">
      <fieldset class="office-fieldset"><legend>宽度和间距</legend><div class="office-column-tracks">${tracks}</div>
        ${checkbox('栏宽相等(E)','equal',state.equal)}</fieldset>
      <fieldset class="office-fieldset"><legend>预览</legend><div class="office-column-preview" data-column-preview></div></fieldset>
    </div>
    <div class="office-two-columns">${field('应用于(Y)','applyTo',sectionCount>1?'section':'document',{options:scope})}
    ${checkbox('开始新栏(S)','newColumn',false,true)}</div>`;
  /// 栏图库的“更多栏”命令使用本机窗体标题。
  const values=await dialog('栏',markup,{
    className:'office-native-dialog office-column-dialog',
    setup(root) {
      const {elements}=root;
      const fieldAt=(name,index)=>elements.namedItem(name+index);
      function refresh(skip) {
        const count=state.count;
        elements.count.value=String(count);
        elements.equal.checked=state.equal;
        elements.equal.disabled=count===1;
        elements.separator.disabled=count===1;
        elements.newColumn.disabled=count===1||elements.applyTo.value!=='fromHere';
        const preview=root.querySelector('[data-column-preview]');
        preview.replaceChildren();
        for (let index=0;index<3;index++) {
          const track=state.tracks[index];
          root.querySelector(`[data-column-track="${index}"]`).hidden=!track;
          const w=fieldAt('columnWidth',index),g=fieldAt('columnGap',index);
          w.disabled=count===1||!track||state.equal&&index>0;
          g.disabled=count===1||!track||index===count-1||state.equal&&index>0;
          if (w.name!==skip) w.value=track?.width??'';
          if (g.name!==skip) g.value=track?.gap??'';
          if (!track) continue;
          const sample=root.ownerDocument.createElement('span');
          sample.style.width=`${Math.max(0,track.width)/total*100}%`;
          sample.style.marginInlineEnd=`${Math.max(0,track.gap)/total*100}%`;
          sample.classList.toggle('with-rule',elements.separator.checked&&index<count-1);
          preview.append(sample);
        }
        root.querySelector('[type=submit]').disabled=state.tracks.some(track=>track.width<limit||track.gap<0);
        result={columns:count,columnFormat:{
          gap:toPixels(state.gap),separator:count>1&&elements.separator.checked,
          ...(!state.equal?{widths:state.tracks.map(track=>({width:toPixels(track.width),gap:toPixels(track.gap)}))}:{}),
        }};
        const preset=selectedColumnPreset(result);
        for (const button of root.querySelectorAll('[data-column-preset]')) {
          button.setAttribute('aria-pressed',String(button.dataset.columnPreset===preset));
        }
      }
      function reset(preset) {
        editedGeometry=true;
        const next=columnPreset(layout,preset);
        state=formattedTracks(next,width);
        elements.separator.checked=false;
        refresh();
      }
      for (const button of root.querySelectorAll('[data-column-preset]')) button.onclick=()=>reset(button.dataset.columnPreset);
      root.oninput=event=>{
        const {name,value,checked}=event.target;
        if (name==='count') {
          if (!event.target.checkValidity()) return;
          reset(value);
          return;
        }
        if (name==='equal') {
          editedGeometry=true;
          state.equal=checked;
          if (checked) {
            const format={columns:state.count,columnFormat:{gap:toPixels(state.gap)}};
            state=formattedTracks(format,width);
          }
          refresh();
          return;
        }
        if (!name.startsWith('column')) { refresh();return; }
        if (value===''||!event.target.checkValidity()) return;
        editedGeometry=true;
        const index=Number(name.at(-1));
        const property=name.startsWith('columnWidth')?'width':'gap';
        const amount=Number(value);
        if (state.equal) {
          const gap=property==='gap'?amount:(total-amount*state.count)/(state.count-1);
          const each=(total-gap*(state.count-1))/state.count;
          state.gap=gap;
          state.tracks=state.tracks.map((_track,i)=>({width:each,gap:i<state.count-1?gap:0}));
        } else {
          const last=state.count-1;
          const adjusted=index===last?last-1:last;
          const change=amount-state.tracks[index][property];
          state.tracks[index][property]=amount;
          state.tracks[adjusted].width-=change;
        }
        refresh(name);
      };
      refresh();
    },
  });
  if (!values||!result) return null;
  const {applyTo,newColumn}=values;
  if (!editedGeometry&&layout.columnFormat) result.columnFormat={...layout.columnFormat,separator:result.columnFormat.separator};
  return {...result,applyTo,...(applyTo==='fromHere'?{sectionType:newColumn?'nextColumn':'continuous'}:{})};
}
