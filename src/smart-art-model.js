import { gunzipSync, strFromU8, strToU8 } from 'fflate';
import { colorIsValid } from './model.js';
import { R, all, attr, child, elements } from './word-xml.js';

export const DGM='http://schemas.openxmlformats.org/drawingml/2006/diagram';
const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const drawingRelationship='http://schemas.microsoft.com/office/2007/relationships/diagramDrawing';
const diagramContentType='application/vnd.openxmlformats-officedocument.drawingml.diagram';
const relName=type=>type?.split('/').at(-1);
const guid=()=>`{${crypto.randomUUID().toUpperCase()}}`;
const serial=node=>new XMLSerializer().serializeToString(node);
const toBase64=text=>{
  const bytes=strToU8(text);
  let result='';
  for(let i=0;i<bytes.length;i+=16384) result+=String.fromCharCode(...bytes.subarray(i,i+16384));
  return btoa(result);
};
const fromBase64=data=>strFromU8(Uint8Array.from(atob(data),character=>character.charCodeAt(0)));
export const smartArtCategories=[
  ['all','全部'],['list','列表'],['process','流程'],['cycle','循环'],['hierarchy','层次结构'],
  ['relationship','关系'],['matrix','矩阵'],['pyramid','棱锥图'],['picture','图片'],
  ['timeline','时间线'],['meettheteam','了解团队'],['textcard','文本卡'],
];
const scheme={lt1:'#FFFFFF',lt2:'#E7E6E6',dk1:'#000000',dk2:'#44546A',accent1:'#4472C4',
  accent2:'#ED7D31',accent3:'#A5A5A5',accent4:'#FFC000',accent5:'#5B9BD5',accent6:'#70AD47'};
let library=null;
let pendingLibrary;

export const currentSmartArtLibrary=()=>library;
export function loadSmartArtLibrary() {
  if (library) return Promise.resolve(library);
  pendingLibrary ||= fetch(new URL('smart-art-presets.json.gz',document.baseURI)).then(async response=>{
    if(!response.ok) throw new Error('SmartArt 图形库无法读取。');
    const result=JSON.parse(strFromU8(gunzipSync(new Uint8Array(await response.arrayBuffer()))));
    for(const key of ['layouts','colors','styles']) result[key+'ById']=new Map(result[key].map(item=>[item.id,item]));
    result.themeColors=Object.fromEntries(elements(all(parseXml(result.theme),'clrScheme')[0]).map(item=>{
      const color=elements(item)[0];
      return [item.localName,'#'+(attr(color,'lastClr')||attr(color)||'')];
    }).filter(([,color])=>colorIsValid(color)));
    library=result;
    return library;
  }).catch(error=>{pendingLibrary=null;throw error;});
  return pendingLibrary;
}

function parseXml(source) {
  const root=new DOMParser().parseFromString(source,'application/xml').documentElement;
  if(!root||root.localName==='parsererror') throw new Error('SmartArt 数据格式无效。');
  return root;
}

const ptKind=point=>attr(point,'type')||'node';
const pointText=point=>elements(child(point,'t')).filter(node=>node.localName==='p')
  .map(line=>all(line,'t').map(value=>value.textContent).join('')).join('\n');
const rootPoint=model=>elements(child(model,'ptLst')).find(point=>ptKind(point)==='doc');
const relationships=model=>elements(child(model,'cxnLst'));
function rootPresentation(points,rootId) {
  return points.find(point=>ptKind(point)==='pres'&&attr(child(point,'prSet'),'presAssocID')===rootId
    &&attr(child(point,'prSet'),'presName')==='diagram');
}
const orgBranches={std:1,hang:2,l:3,r:4};
const orgValues={1:'std',2:'hang',3:'l',4:'r'};
export const isOrganizationChart=layout=>/orgChart|organizationChart|organizationalChart/i.test(layout||'');
function explicitColor(container) {
  const value=attr(child(child(container,'solidFill'),'srgbClr'));
  return /^[0-9a-f]{6}$/i.test(value||'')?`#${value}`:null;
}

export function readSmartArtDesign(model) {
  if(!model) return null;
  const points=elements(child(model,'ptLst'));
  const root=rootPoint(model);
  if(!root) return null;
  const settings=child(root,'prSet');
  const id=attr(root,'modelId');
  const logical=new Map(points.filter(point=>['node','asst'].includes(ptKind(point))).map(point=>[attr(point,'modelId'),point]));
  const edges=new Map();
  for(const relation of relationships(model)) {
    if(![null,'parOf'].includes(attr(relation,'type'))) continue;
    const parent=attr(relation,'srcId'),destination=attr(relation,'destId');
    if(!logical.has(destination)) continue;
    if(!edges.has(parent)) edges.set(parent,[]);
    edges.get(parent).push([destination,Number(attr(relation,'srcOrd'))||0]);
  }
  for(const edgesByParent of edges.values()) edgesByParent.sort((a,b)=>a[1]-b[1]);
  const visited=new Set();
  const nodes=[];
  function visit(pointId,level) {
    if(visited.has(pointId)||!logical.has(pointId)||level>80) return;
    visited.add(pointId);
    const point=logical.get(pointId);
    const properties=child(point,'spPr');
    const fill=explicitColor(properties), stroke=explicitColor(child(properties,'ln'));
    const textFill=explicitColor(all(child(point,'t'),'rPr')[0]);
    const kind=attr(child(properties,'prstGeom'),'prst');
    const orgLayout=orgBranches[attr(all(child(point,'prSet'),'hierBranch')[0])];
    nodes.push({id:pointId,text:pointText(point),level,assistant:ptKind(point)==='asst',
      ...(fill?{fill}:{}),...(stroke?{stroke}:{}),...(textFill?{textFill}:{}),...(kind?{kind}:{}),...(orgLayout?{orgLayout}:{}),
    });
    for(const [next] of edges.get(pointId)||[]) visit(next,level+1);
  }
  for(const [next] of edges.get(id)||[]) visit(next,0);
  for(const key of logical.keys()) visit(key,0);
  const presentation=child(rootPresentation(points,id),'prSet');
  return {
    layout:(attr(settings,'loTypeId')||'').replace(/#\d+$/,''),color:attr(settings,'csTypeId')||'',style:attr(settings,'qsTypeId')||'',
    category:attr(settings,'loCatId')||'list',reverse:['rev','reverse','1'].includes(attr(all(presentation,'dir')[0]||all(settings,'dir')[0])),
    nodes:nodes.length?nodes:[makeSmartArtNode()],local:false,
  };
}

export function smartArtPresentationMap(model) {
  return new Map(relationships(model).filter(relation=>attr(relation,'type')==='presOf').map(relation=>[attr(relation,'destId'),attr(relation,'srcId')]));
}

export const makeSmartArtNode=(level=0,text='',assistant=false)=>({id:guid(),text,level,assistant});
function branchEnd(nodes,index) {
  let end=index+1;
  while(end<nodes.length&&nodes[end].level>nodes[index].level) end++;
  return end;
}
export function smartArtNodeControls(design,id) {
  const nodes=design?.nodes||[];
  const index=Math.max(0,nodes.findIndex(node=>node.id===id));
  const node=nodes[index];
  if(!node) return {index,node,previous:-1,next:-1,parent:-1,end:index};
  let previous=-1,parent=-1;
  for(let i=index-1;i>=0;i--) {
    if(nodes[i].level<node.level) {parent=i;break;}
    if(nodes[i].level===node.level&&previous<0) previous=i;
  }
  const end=branchEnd(nodes,index);
  const next=end<nodes.length&&nodes[end].level===node.level?end:-1;
  return {index,node,previous,next,parent,end};
}

export function changeSmartArtNodes(design,id,operation) {
  const nodes=design.nodes.slice();
  const {index,node,previous,next,parent,end}=smartArtNodeControls(design,id);
  if(!node) return null;
  let nextId=node.id;
  if(['before','after','above','below','assistant','bullet'].includes(operation)) {
    const childNode=['below','assistant','bullet'].includes(operation);
    const addition=makeSmartArtNode(node.level+(childNode?1:0),'',operation==='assistant');
    const offset=childNode?index+1:operation==='after'?end:index;
    if(operation==='above') {
      for(let i=index;i<end;i++) nodes[i]={...nodes[i],level:nodes[i].level+1};
    }
    nodes.splice(offset,0,addition);
    nextId=addition.id;
  } else if(operation==='delete') {
    nodes.splice(index,end-index);
    if(!nodes.length) nodes.push(makeSmartArtNode());
    nextId=nodes[Math.min(index,nodes.length-1)].id;
  } else if(operation==='demote'&&previous>=0) {
    for(let i=index;i<end;i++) nodes[i]={...nodes[i],level:nodes[i].level+1};
  } else if(operation==='promote'&&parent>=0) {
    const destination=branchEnd(nodes,parent);
    const branch=nodes.splice(index,end-index).map(item=>({...item,level:item.level-1,assistant:false}));
    nodes.splice(destination-branch.length,0,...branch);
  } else if(operation==='up'&&previous>=0) {
    nodes.splice(previous,0,...nodes.splice(index,end-index));
  } else if(operation==='down'&&next>=0) {
    const destination=branchEnd(nodes,next);
    const branch=nodes.splice(index,end-index);
    nodes.splice(destination-branch.length,0,...branch);
  } else return null;
  return {design:{...design,nodes},id:nextId};
}

function nativePart(kind,xml) {
  return {type:`${diagramContentType}${kind}+xml`,extension:'xml',data:toBase64(xml),relations:[]};
}
const templateGraphic=`<a:graphic xmlns:a="${A}" xmlns:r="${R}" xmlns:dgm="${DGM}"><a:graphicData uri="${DGM}"><dgm:relIds r:dm="rId1" r:lo="rId2" r:qs="rId3" r:cs="rId4"/></a:graphicData></a:graphic>`;

export function createSmartArtData(preset,lib) {
  const layout=preset||lib.layoutsById.get(lib.defaultLayout)||lib.layouts[0];
  const style=lib.stylesById.get(lib.defaultStyle)||lib.styles[0];
  const color=lib.colorsById.get(lib.defaultColor)||lib.colors[0];
  const data=readSmartArtDesign(parseXml(lib.data));
  const count=Math.max(1,Math.min(15,layout.preview.filter(node=>node[9]&&node[2]>8&&node[3]>8).length||3));
  const defaults=layout.defaults?.length?layout.defaults:Array.from({length:count},()=>[0,false]);
  const smartDesign={...data,layout:layout.id,category:layout.category,color:color.id,style:style.id,local:true,
    nodes:defaults.map(([level,assistant])=>makeSmartArtNode(level,'',assistant))};
  const assets=[nativePart('Data',lib.data),nativePart('Layout',layout.xml),nativePart('Style',style.xml),nativePart('Colors',color.xml)];
  const references=['diagramData','diagramLayout','diagramQuickStyle','diagramColors'].map((type,asset)=>({id:`rId${asset+1}`,type:`${R}/${type}`,asset}));
  return editSmartArtData({width:lib.width,height:lib.height,
    nativeDrawing:{markup:templateGraphic,assets,references,theme:toBase64(lib.theme)},smartDesign},smartDesign,lib);
}

function ensure(parent,namespace,prefix,localName) {
  const current=child(parent,localName);
  if(current) return current;
  const element=parent.ownerDocument.createElementNS(namespace,`${prefix}:${localName}`);
  parent.append(element);
  return element;
}
function diagramElement(parent,name,settings) {
  const result=parent.ownerDocument.createElementNS(DGM,`dgm:${name}`);
  for(const [key,value] of Object.entries(settings)) result.setAttribute(key,String(value));
  parent.append(result);
  return result;
}
function updatePointText(point,value) {
  const nativeText=pointText(point);
  if(value===nativeText&&child(point,'t')) return;
  const text=ensure(point,DGM,'dgm','t');
  ensure(text,A,'a','bodyPr');
  ensure(text,A,'a','lstStyle');
  const paragraphs=elements(text).filter(node=>node.localName==='p');
  const lines=String(value).split('\n');
  for(const [index,line] of lines.entries()) {
    const p=paragraphs[index]||text.ownerDocument.createElementNS(A,'a:p');
    if(!p.parentNode) text.append(p);
    const prior=elements(p).find(item=>['r','fld'].includes(item.localName));
    const r=prior?.localName==='r'?prior:p.ownerDocument.createElementNS(A,'a:r');
    for(const item of elements(p)) if(item!==r&&['r','fld','br'].includes(item.localName)) item.remove();
    if(!r.parentNode) p.insertBefore(r,child(p,'endParaRPr')||null);
    ensure(r,A,'a','t').textContent=line;
  }
  for(const paragraph of paragraphs.slice(lines.length)) paragraph.remove();
}

function writeSolidFill(element,color) {
  if(!colorIsValid(color)) return;
  for(const fill of elements(element).filter(node=>['noFill','gradFill','solidFill','pattFill','blipFill','grpFill'].includes(node.localName))) fill.remove();
  const fill=element.ownerDocument.createElementNS(A,'a:solidFill');
  const value=element.ownerDocument.createElementNS(A,'a:srgbClr');
  value.setAttribute('val',color.slice(1).toUpperCase());
  fill.append(value);
  element.insertBefore(fill,elements(element).find(node=>['ln','effectLst','effectDag','scene3d','sp3d','extLst'].includes(node.localName))||null);
}

function writePointAppearance(point,settings,item) {
  if(item.orgLayout&&orgValues[item.orgLayout]) ensure(ensure(settings,DGM,'dgm','presLayoutVars'),DGM,'dgm','hierBranch').setAttribute('val',orgValues[item.orgLayout]);
  if(item.fill||item.stroke||item.kind) {
    const pr=child(point,'spPr')||point.insertBefore(point.ownerDocument.createElementNS(DGM,'dgm:spPr'),child(point,'t')||null);
    if(item.kind) {
      const geom=child(pr,'prstGeom')||pr.insertBefore(pr.ownerDocument.createElementNS(A,'a:prstGeom'),elements(pr).find(node=>node.localName!=='xfrm')||null);
      geom.setAttribute('prst',item.kind);
      ensure(geom,A,'a','avLst');
    }
    writeSolidFill(pr,item.fill);
    if(item.stroke) writeSolidFill(ensure(pr,A,'a','ln'),item.stroke);
  }
  if(item.textFill) for(const run of all(child(point,'t'),'r')) {
    const rPr=child(run,'rPr')||run.insertBefore(run.ownerDocument.createElementNS(A,'a:rPr'),run.firstChild);
    writeSolidFill(rPr,item.textFill);
  }
}

function writeDataModel(root,design,lib) {
  const points=child(root,'ptLst'), links=child(root,'cxnLst'), doc=rootPoint(root);
  const config=ensure(doc,DGM,'dgm','prSet');
  const docId=attr(doc,'modelId');
  const priorRootPresentation=rootPresentation(elements(points),docId);
  const oldPoints=new Map(elements(points).filter(point=>['node','asst'].includes(ptKind(point))).map(point=>[attr(point,'modelId'),point]));
  const oldLinks=new Map(relationships(root).filter(relation=>[null,'parOf'].includes(attr(relation,'type')))
    .map(relation=>[attr(relation,'destId'),relation]));
  for(const [key,type,category] of [['lo','layouts','layout'],['cs','colors','color'],['qs','styles','style']]) {
    const value=design[category];
    if(value) config.setAttribute(`${key}TypeId`,value);
    const preset=lib[type+'ById'].get(value);
    if(preset) config.setAttribute(`${key}CatId`,preset.category);
  }
  child(config,'varLst')?.remove();
  for(const point of elements(points)) if(point!==doc) point.remove();
  links.replaceChildren();
  const parents=[docId];
  const order=new Map();
  for(const item of design.nodes) {
    const level=Math.max(0,Math.min(parents.length-1,item.level));
    const parent=parents[level];
    const node=oldPoints.get(item.id)||diagramElement(points,'pt',{modelId:item.id});
    if(!node.parentNode) points.append(node);
    if(item.assistant) node.setAttribute('type','asst');
    else node.removeAttribute('type');
    const properties=child(node,'prSet')||node.insertBefore(node.ownerDocument.createElementNS(DGM,'dgm:prSet'),node.firstChild);
    if(item.text) properties.removeAttribute('phldr');
    else properties.setAttribute('phldr','1');
    updatePointText(node,item.text);
    writePointAppearance(node,properties,item);
    const prev=oldLinks.get(item.id);
    const modelId=attr(prev,'modelId')||guid(), parTransId=attr(prev,'parTransId')||guid(), sibTransId=attr(prev,'sibTransId')||guid();
    diagramElement(points,'pt',{modelId:parTransId,type:'parTrans',cxnId:modelId});
    diagramElement(points,'pt',{modelId:sibTransId,type:'sibTrans',cxnId:modelId});
    const srcOrd=order.get(parent)||0;
    order.set(parent,srcOrd+1);
    diagramElement(links,'cxn',{modelId,srcId:parent,destId:item.id,srcOrd,destOrd:0,parTransId,sibTransId});
    parents.length=level+1;
    parents.push(item.id);
  }
  if(design.reverse) {
    const display=priorRootPresentation||diagramElement(points,'pt',{modelId:guid(),type:'pres'});
    if(!display.parentNode) points.append(display);
    const attributes=ensure(display,DGM,'dgm','prSet');
    attributes.setAttribute('presName','diagram');
    attributes.setAttribute('presAssocID',docId);
    attributes.setAttribute('presStyleCnt',attr(attributes,'presStyleCnt')||'0');
    const direction=ensure(ensure(attributes,DGM,'dgm','presLayoutVars'),DGM,'dgm','dir');
    direction.setAttribute('val','rev');
    diagramElement(links,'cxn',{modelId:guid(),type:'presOf',srcId:docId,destId:attr(display,'modelId'),srcOrd:0,destOrd:0,presId:design.layout});
  }
  for(const extension of all(root,'dataModelExt')) {
    const wrapper=extension.parentElement;
    extension.remove();
    if(wrapper&&!wrapper.children.length) wrapper.remove();
  }
  return serial(root);
}

function editNativeData(native,design,lib) {
  const assets=native.assets.slice();
  const references=native.references.filter(item=>relName(item.type)!==relName(drawingRelationship));
  const indices=Object.fromEntries(references.map(item=>[relName(item.type),item.asset]));
  const original=assets[indices.diagramData];
  const data=writeDataModel(parseXml(original?.data?fromBase64(original.data):lib.data),design,lib);
  const {documentDrawingId,...part}=original||{};
  assets[indices.diagramData]={...nativePart('Data',data),relations:(part.relations||[]).filter(item=>relName(item.type)!=='diagramDrawing')};
  for(const [key,rel,kind] of [['layout','diagramLayout','Layout'],['style','diagramQuickStyle','Style'],['color','diagramColors','Colors']]) {
    const preset=lib[(key==='layout'?'layouts':key==='style'?'styles':'colors')+'ById'].get(design[key]);
    if(!preset||!Number.isInteger(indices[rel])) continue;
    let source=preset.xml;
    if(key==='layout'&&design.reverse) {
      const layout=parseXml(source);
      const node=child(layout,'layoutNode');
      if(node) ensure(ensure(node,DGM,'dgm','varLst'),DGM,'dgm','dir').setAttribute('val','rev');
      source=serial(layout);
    }
    assets[indices[rel]]=nativePart(kind,source);
  }
  return {...native,assets,references};
}

function smartColor(value='',theme=scheme) {
  const [name,adjustments]=value.split(':');
  const color=theme[name]||(colorIsValid(name)?name:null);
  if(!color||!adjustments) return color;
  const result=color.slice(1).match(/.{2}/g).map(byte=>parseInt(byte,16));
  for(const item of adjustments.split(',')) {
    const [kind,factor]=item.split('=');
    const amount=Number(factor)/100000;
    if(!Number.isFinite(amount)) continue;
    for(let index=0;index<3;index++) {
      if(kind==='tint') result[index]=255-(255-result[index])*amount;
      if(kind==='shade'||kind==='lumMod') result[index]*=amount;
      if(kind==='lumOff') result[index]+=255*amount;
    }
  }
  return '#'+result.map(byte=>Math.round(Math.max(0,Math.min(255,byte))).toString(16).padStart(2,'0')).join('');
}

export function presetArtwork(preset,lib,labels=[],palette,presetStyle) {
  const candidates=preset?.preview||[];
  const tones=(palette?.preview||[]).filter(shape=>shape[5]).map(shape=>smartColor(shape[5],lib.themeColors)).filter(Boolean);
  let index=0;
  return candidates.map(shape=>{
    const [left,top,width,height,kind,fill,stroke,strokeWidth,rotation,hasText]=shape;
    const node=hasText&&width>8&&height>8?labels[index++]:null;
    const scale=1+(node?.size||0)*.08;
    return {left:left+width*(1-scale)/2,top:top+height*(1-scale)/2,width:width*scale,height:height*scale,kind:node?.kind||kind,rotation,
      fill:node?.fill||(fill&&tones.length?tones[(Math.max(0,index-1))%tones.length]:smartColor(fill,lib.themeColors)),
      stroke:smartColor(node?.stroke,lib.themeColors)||smartColor(stroke,lib.themeColors),strokeWidth,text:node?.text||'',nodeId:node?.id||null,
      color:node?.textFill||'#FFFFFF',fontSize:Math.max(9,Math.min(22,height*.36)),
      effect:presetStyle?.category==='3D'?'bevel':presetStyle?.id?.endsWith('/simple1')?'':'shadow',
    };
  });
}

export function smartArtArtwork(design,lib) {
  const preset=lib.layoutsById.get(design.layout)||lib.layouts[0];
  const palette=lib.colorsById.get(design.color);
  const style=lib.stylesById.get(design.style);
  const shapes=presetArtwork(preset,lib,design.nodes,palette,style);
  const shown=new Set(shapes.map(shape=>shape.nodeId).filter(Boolean));
  for(const node of design.nodes) if(!shown.has(node.id)&&shapes.length<160) {
    const index=shown.size;
    const width=100, height=32, left=8+108*(index%4),top=lib.height+34*Math.floor(index/4);
    shapes.push({nodeId:node.id,text:node.text,left,top,width,height,kind:'rect',fill:node.fill||scheme.accent1,color:'#FFFFFF',fontSize:12});
    shown.add(node.id);
  }
  const height=Math.max(lib.height,...shapes.map(shape=>shape.top+shape.height));
  const order=design.reverse?shapes.map(shape=>({...shape,left:lib.width-shape.left-shape.width,rotation:-(shape.rotation||0),
    kind:shape.kind==='rightArrow'?'leftArrow':shape.kind==='leftArrow'?'rightArrow':shape.kind})):shapes;
  return {width:lib.width,height,shapes:order,labels:design.nodes.map(item=>item.text)};
}

export function editSmartArtData(attrs,design,lib) {
  const prior=attrs.smartDesign;
  const keys=['id','level','assistant','fill','stroke','textFill','kind','size','orgLayout'];
  const retained=prior&&attrs.artwork?.shapes?.length&&['layout','color','style','reverse'].every(key=>prior[key]===design[key])&&
    prior.nodes.length===design.nodes.length&&design.nodes.every((node,index)=>keys.every(key=>node[key]===prior.nodes[index]?.[key]));
  const labels=new Map(design.nodes.map(node=>[node.id,node.text]));
  const artwork=retained?{...attrs.artwork,labels:[...labels.values()],
    shapes:attrs.artwork.shapes.map(shape=>labels.has(shape.nodeId)?{...shape,text:labels.get(shape.nodeId)}:shape),
  }:smartArtArtwork(design,lib);
  return {...attrs,smartDesign:design,nativeDrawing:editNativeData(attrs.nativeDrawing,design,lib),artwork};
}
