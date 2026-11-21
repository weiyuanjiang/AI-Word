import { Node } from '@tiptap/core';
import { colorIsValid } from './model.js';
import { objectAttributes, renderObject, screenObjectSize } from './object-layout.js';
import './word-native-drawings.css';

const number = (value,fallback) => Number.isFinite(Number(value))&&value!==null&&value!=='' ? Number(value) : fallback;
const data = (element,name,fallback=null) => {
  try { return JSON.parse(element.getAttribute(name)) ?? fallback; }
  catch { return fallback; }
};
const image = value => /^data:image\/(png|jpeg|gif|webp|bmp);base64,[A-Za-z0-9+/=]+$/.test(value||'');
const color = (value,fallback='transparent') => colorIsValid(value)?value:fallback;
const clips={
  rightArrow:'polygon(0 25%,65% 25%,65% 0,100% 50%,65% 100%,65% 75%,0 75%)',
  leftArrow:'polygon(100% 25%,35% 25%,35% 0,0 50%,35% 100%,35% 75%,100% 75%)',
  chevron:'polygon(0 0,73% 0,100% 50%,73% 100%,0 100%,27% 50%)',
  diamond:'polygon(50% 0,100% 50%,50% 100%,0 50%)',
};

function smartArt(attrs) {
  const size=screenObjectSize(attrs,'wordSmartArt');
  const art=attrs.artwork||{};
  const width=Math.max(1,number(art.width,size.width)),height=Math.max(1,number(art.height,size.height));
  const shapes=Array.isArray(art.shapes)?art.shapes.filter(shape=>shape&&typeof shape==='object'):[];
  if (!shapes.length) {
    const labels=Array.isArray(art.labels)?art.labels:[];
    return ['span',{class:'word-smart-art-labels'},...labels.map(label=>['span',{},String(label)])];
  }
  const items=shapes.map(shape=>{
    const font=Math.max(1,Math.min(300,number(shape.fontSize,18)));
    const style=[
      `left:${number(shape.left,0)}px`,`top:${number(shape.top,0)}px`,
      `width:${Math.max(0,number(shape.width,0))}px`,`height:${Math.max(0,number(shape.height,0))}px`,
      `transform:rotate(${number(shape.rotation,0)}deg)`,`background:${color(shape.fill)}`,
      `border:${Math.max(0,number(shape.strokeWidth,0))}px solid ${color(shape.stroke)}`,
      `color:${color(shape.color,'#000000')}`,`font-size:${font}px`,
    ];
    if (Object.hasOwn(clips,shape.kind)) style.push(`clip-path:${clips[shape.kind]}`);
    if (shape.kind==='ellipse') style.push('border-radius:50%');
    if (shape.kind==='roundRect') style.push('border-radius:12px');
    if(shape.effect==='shadow') style.push('box-shadow:1px 2px 3px #24384e80');
    if(shape.effect==='bevel') style.push('box-shadow:inset 0 3px 3px #ffffff99,inset 0 -3px 4px #111d4888,2px 3px 4px #26344680');
    const label=shape.text?String(shape.text):shape.nodeId?['span',{class:'word-smartart-placeholder',
      style:`font-size:${Math.max(font,Math.min(number(shape.width,15)*.27,number(shape.height,20)*.57,52))}px`},'[文本]']:'';
    return ['span',{class:'word-smart-art-shape',style:style.join(';'),...(shape.nodeId?{'data-smart-art-node':String(shape.nodeId)}:{})},label];
  });
  const canvas=['span',{class:'word-smart-art-canvas',style:`width:${width}px;height:${height}px;transform:scale(${size.width/width},${size.height/height})`},...items];
  return ['span',{class:'word-smart-art'},canvas];
}

function olePreview(attrs) {
  if (image(attrs.preview)) return ['img',{class:'word-ole-preview',src:attrs.preview,alt:attrs.alt||attrs.objectName||'嵌入对象'}];
  return ['span',{class:'word-ole-placeholder'},['span',{class:'word-ole-glyph','aria-hidden':'true'}],
    ['span',{},attrs.objectName||'嵌入对象'],...(attrs.programId?[['small',{},attrs.programId]]:[])];
}

function nativeObject(name,label,render) {
  return Node.create({
    name,group:'inline',inline:true,atom:true,selectable:true,draggable:true,
    addAttributes() {
      return {
        ...objectAttributes(),
        width:{default:240,rendered:false,parseHTML:element=>number(element.getAttribute('data-object-width'),240)},
        height:{default:180,rendered:false,parseHTML:element=>number(element.getAttribute('data-object-height'),180)},
        ...(name==='wordSmartArt'?{smartDesign:{default:null,rendered:false,parseHTML:element=>data(element,'data-smart-design')}}:{}),
        alt:{default:'',rendered:false,parseHTML:element=>element.getAttribute('aria-label')||''},
        groupPosition:{default:null,rendered:false,parseHTML:element=>data(element,'data-group-position')},
        nativeDrawing:{default:null,rendered:false,parseHTML:element=>data(element,'data-native-drawing')},
        artwork:{default:null,rendered:false,parseHTML:element=>data(element,'data-native-artwork')},
        preview:{default:'',rendered:false,parseHTML:element=>element.getAttribute('data-native-preview')||''},
        programId:{default:'',rendered:false,parseHTML:element=>element.getAttribute('data-object-prog-id')||''},
        linked:{default:false,rendered:false,parseHTML:element=>element.hasAttribute('data-native-linked')},
        ...(name==='wordOle'?{oleZone:{default:null,rendered:false,parseHTML:element=>{
          const value=Number(element.getAttribute('data-ole-zone'));
          return element.hasAttribute('data-ole-zone')&&Number.isInteger(value)&&value>=0&&value<=4?value:null;
        }}}:{}),
      };
    },
    parseHTML:()=>[{tag:`span[data-word-object="${name}"]`}],
    renderHTML({node}) {
      const a=node.attrs;
      const spec=renderObject(name,a,render(a));
      Object.assign(spec[1],{
        'aria-label':a.alt||a.objectName||label,'data-object-width':a.width,'data-object-height':a.height,
        'data-native-drawing':JSON.stringify(a.nativeDrawing),'data-native-artwork':JSON.stringify(a.artwork),
        ...(a.groupPosition?{'data-group-position':JSON.stringify(a.groupPosition)}:{}),
        ...(a.preview&&image(a.preview)?{'data-native-preview':a.preview}:{}),
        ...(a.programId?{'data-object-prog-id':a.programId}:{}),
        ...(a.linked?{'data-native-linked':''}:{}),
        ...(Number.isInteger(a.oleZone)?{'data-ole-zone':a.oleZone}:{}),
      });
      if(name==='wordSmartArt'&&a.smartDesign) {
        spec[1]['data-smart-design']=JSON.stringify(a.smartDesign);
        spec[3].push(['button',{type:'button',class:'word-smartart-toggle','data-action':'smartArtPane',
          'aria-label':'SmartArt 文本窗格','aria-expanded':'false'},'‹']);
      }
      return spec;
    },
  });
}

export const WordSmartArt = nativeObject('wordSmartArt','SmartArt',smartArt);
export const WordOle = nativeObject('wordOle','嵌入对象',olePreview);
