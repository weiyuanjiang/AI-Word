import { closeHistory } from '@tiptap/pm/history';
import { NodeSelection } from '@tiptap/pm/state';
import { clamp } from './model.js';
import { screenObjectSize } from './object-layout.js';
import { contourExtent, contourModes, contourPoints, contourPolygon, pictureContour, projectContour, unprojectContour } from './wrap-contour.js';

const contourSessions=new WeakMap();
const svgNs='http://www.w3.org/2000/svg';

export function objectWrapContour(editor,entry,floating) {
  if (!floating || !contourModes.has(floating.wrap) || floating.polygon || entry.node.type.name!=='image') return floating;
  const image=editor.view.nodeDOM(entry.pos)?.querySelector('.word-object-content > img');
  const polygon=pictureContour(image,entry.node.attrs.wordCrop);
  return polygon ? {...floating,polygon} : floating;
}

function nearestEdge(points,x,y) {
  let nearest={distance:Infinity,index:0,x,y};
  for (let index=0; index<points.length; index++) {
    const a=points[index], b=points[(index+1)%points.length];
    const dx=b.x-a.x,dy=b.y-a.y;
    const length=dx*dx+dy*dy;
    if (!length) continue;
    const ratio=clamp(((x-a.x)*dx+(y-a.y)*dy)/length,0,1);
    const px=a.x+ratio*dx,py=a.y+ratio*dy;
    const distance=Math.hypot(x-px,y-py);
    if (distance<nearest.distance) nearest={distance,index,x:px,y:py};
  }
  return nearest;
}

export function editWrapPoints(editor,entry,floating) {
  const view=editor.view;
  if (!view.editable || !floating) return;
  contourSessions.get(view)?.();
  const {pos}=entry;
  const identity=entry.node.attrs.objectId;
  const wrap=objectWrapContour(editor,entry,{...floating,wrap:floating.wrap==='through'?'through':'tight',behindDoc:false});
  const viewDoc=view.dom.ownerDocument;
  const win=viewDoc.defaultView;
  const eventScope=new win.AbortController();
  const capture={capture:true,signal:eventScope.signal};
  const svg=viewDoc.createElementNS(svgNs,'svg');
  const path=viewDoc.createElementNS(svgNs,'polygon');
  const hit=viewDoc.createElementNS(svgNs,'polygon');
  const grips=viewDoc.createElementNS(svgNs,'g');
  const menu=viewDoc.createElement('div');
  svg.classList.add('word-wrap-point-layer');
  svg.setAttribute('aria-label','编辑环绕顶点');
  svg.setAttribute('role','group');
  hit.classList.add('word-wrap-point-hit');
  path.classList.add('word-wrap-point-line');
  menu.className='word-wrap-point-menu';
  menu.setAttribute('role','menu');
  svg.append(path,hit,grips);
  let points=contourPoints(wrap.polygon);
  let screen=[],drag,animation,selected=-1;
  let layout;

  function stop() {
    eventScope.abort();
    if (animation) win.cancelAnimationFrame(animation);
    menu.remove();
    svg.remove();
    view.dom.classList.remove('word-wrap-point-editing');
    editor.off('transaction',schedule);
    editor.off('destroy',stop);
    if (contourSessions.get(view)===stop) contourSessions.delete(view);
  }
  function draw() {
    animation=null;
    const node=view.state.doc.nodeAt(pos);
    const wrapper=view.nodeDOM(pos);
    const frame=wrapper?.querySelector?.('.word-object-frame');
    if (!frame || !view.editable || node?.attrs.objectId!==identity) { stop(); return; }
    const page=view.dom.closest('.canvas')?.getBoundingClientRect();
    const rect=frame.getBoundingClientRect();
    const scale=view.dom.getBoundingClientRect().width/view.dom.offsetWidth;
    if (!rect.width || !rect.height || !scale) { svg.hidden=true; return; }
    svg.hidden=false;
    svg.style.clipPath=page ? `inset(${Math.max(0,page.top)}px ${Math.max(0,win.innerWidth-page.right)}px ${Math.max(0,win.innerHeight-page.bottom)}px ${Math.max(0,page.left)}px)` : '';
    const {attrs}=node;
    const size=screenObjectSize(attrs,node.type.name);
    layout={attrs,size,rect,scale};
    screen=projectContour(points,attrs,size,rect,scale);
    const coordinates=screen.map(({x,y})=>`${x.toFixed(2)},${y.toFixed(2)}`).join(' ');
    path.setAttribute('points',coordinates);
    hit.setAttribute('points',coordinates);
    if (grips.childElementCount!==screen.length) {
      grips.replaceChildren(...screen.map((_,index) => {
        const grip=viewDoc.createElementNS(svgNs,'rect');
        grip.setAttribute('width','8'); grip.setAttribute('height','8');
        grip.setAttribute('data-wrap-vertex',String(index));
        return grip;
      }));
    }
    for (const [index,point] of screen.entries()) {
      const grip=grips.children[index];
      grip.setAttribute('x',(point.x-4).toFixed(2));
      grip.setAttribute('y',(point.y-4).toFixed(2));
      grip.classList.toggle('selected',index===selected);
    }
  }
  function schedule() {
    if (!animation) animation=win.requestAnimationFrame(draw);
  }
  function at(x,y) {
    const {attrs,size,rect,scale}=layout;
    const point=unprojectContour({x,y},attrs,size,rect,scale);
    return {
      x:clamp(point.x,-contourExtent,contourExtent*2),
      y:clamp(point.y,-contourExtent,contourExtent*2),
    };
  }
  function save(polygon) {
    const node=view.state.doc.nodeAt(pos);
    if (!view.editable || node?.attrs.objectId!==identity) { stop(); return; }
    const floating={...wrap,...node.attrs.floating,wrap:wrap.wrap,behindDoc:false,polygon};
    const transaction=closeHistory(view.state.tr).setMeta('skipRevision',true).setNodeAttribute(pos,'floating',floating);
    view.dispatch(transaction.setSelection(NodeSelection.create(transaction.doc,pos)));
  }
  function commit() {
    save(contourPolygon(points,true));
    schedule();
  }
  function remove(index) {
    if (points.length<=3) return;
    points.splice(index,1);
    selected=-1;
    commit();
  }
  function pointerStart(event) {
    if (event.button!==0 || !layout || drag) return;
    menu.remove();
    const grip=event.target.getAttribute('data-wrap-vertex');
    if (grip==null && event.target!==hit) return;
    event.preventDefault();
    event.stopPropagation();
    if (grip!=null && (event.ctrlKey||event.metaKey)) { remove(Number(grip)); return; }
    const before=points.slice();
    if (grip==null) {
      if (points.length>=4095) return;
      const nearest=nearestEdge(screen,event.clientX,event.clientY);
      selected=nearest.index+1;
      points.splice(selected,0,at(nearest.x,nearest.y));
    } else selected=Number(grip);
    const point=screen[selected]||{x:event.clientX,y:event.clientY};
    drag={before,id:event.pointerId,x:event.clientX,y:event.clientY,dx:grip==null?0:point.x-event.clientX,dy:grip==null?0:point.y-event.clientY,changed:grip==null};
    svg.setPointerCapture(event.pointerId);
    schedule();
  }
  function pointerMove(event) {
    if (!drag || drag.id!==event.pointerId) return;
    if (!drag.changed && Math.hypot(event.clientX-drag.x,event.clientY-drag.y)<1) return;
    event.preventDefault();
    drag.changed=true;
    points[selected]=at(event.clientX+drag.dx,event.clientY+drag.dy);
    schedule();
  }
  function pointerEnd(event,keep) {
    if (!drag || drag.id!==event.pointerId) return;
    if (!keep) points=drag.before;
    const changed=keep && drag.changed;
    drag=null;
    if (svg.hasPointerCapture(event.pointerId)) svg.releasePointerCapture(event.pointerId);
    if (changed) commit();
    else schedule();
  }
  function contextMenu(event) {
    if (!layout || drag) return;
    const grip=event.target.getAttribute('data-wrap-vertex');
    if (grip==null && event.target!==hit) return;
    event.preventDefault();
    event.stopPropagation();
    const button=viewDoc.createElement('button');
    button.type='button';
    button.setAttribute('role','menuitem');
    button.textContent=grip==null?'添加顶点':'删除顶点';
    button.disabled=grip==null?points.length>=4095:points.length<=3;
    button.addEventListener('click',()=>{
      menu.remove();
      if (grip!=null) { remove(Number(grip)); return; }
      const nearest=nearestEdge(screen,event.clientX,event.clientY);
      selected=nearest.index+1;
      points.splice(selected,0,at(nearest.x,nearest.y));
      commit();
    });
    menu.style.left=`${Math.min(event.clientX,win.innerWidth-122)}px`;
    menu.style.top=`${Math.min(event.clientY,win.innerHeight-36)}px`;
    menu.replaceChildren(button);
    viewDoc.body.append(menu);
    button.focus({preventScroll:true});
  }
  svg.addEventListener('pointerdown',pointerStart,capture);
  svg.addEventListener('pointermove',pointerMove,capture);
  svg.addEventListener('pointerup',event=>pointerEnd(event,true),capture);
  svg.addEventListener('pointercancel',event=>pointerEnd(event,false),capture);
  svg.addEventListener('contextmenu',contextMenu,capture);
  viewDoc.addEventListener('pointerdown',event=>{
    if (!svg.contains(event.target) && !menu.contains(event.target)) stop();
  },capture);
  viewDoc.addEventListener('keydown',event=>{
    if (event.key==='Escape' || event.key==='Enter') {
      event.preventDefault(); event.stopPropagation();
      if (drag && event.key==='Escape') pointerEnd({pointerId:drag.id},false);
      else stop();
    } else if (event.key==='Delete' && selected>=0 && !drag) {
      event.preventDefault(); event.stopPropagation();
      remove(selected);
    }
  },capture);
  viewDoc.addEventListener('scroll',schedule,capture);
  win.addEventListener('resize',schedule,capture);
  editor.on('transaction',schedule);
  editor.on('destroy',stop);
  contourSessions.set(view,stop);
  view.dom.classList.add('word-wrap-point-editing');
  viewDoc.body.append(svg);
  if (entry.node.attrs.floating?.wrap!==wrap.wrap || entry.node.attrs.floating?.polygon!==wrap.polygon) save(wrap.polygon);
  view.focus();
  schedule();
}
