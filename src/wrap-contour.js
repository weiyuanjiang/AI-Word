export const contourExtent = 21600;
export const contourModes = new Set(['tight', 'through']);
const rectangle = [
  { x:0, y:0 }, { x:0, y:contourExtent },
  { x:contourExtent, y:contourExtent }, { x:contourExtent, y:0 },
];
const samePoint = (a, b) => a.x === b.x && a.y === b.y;

export function contourPoints(polygon) {
  if (!Array.isArray(polygon?.points)) return rectangle.map(point => ({ ...point }));
  const points = [polygon.start, ...polygon.points.slice(0,4096)]
    .filter(point => Number.isFinite(point?.x) && Number.isFinite(point?.y))
    .filter((point, index, all) => !index || !samePoint(point,all[index-1]));
  if (points.length > 1 && samePoint(points[0],points.at(-1))) points.pop();
  return points.length >= 3 ? points : rectangle.map(point => ({ ...point }));
}

export function contourPolygon(points, edited) {
  const vertices = points.map(({x,y}) => ({ x:Math.round(x), y:Math.round(y) }));
  return { edited, start:vertices[0], points:[...vertices.slice(1),vertices[0]] };
}

function screenTransform(attrs, size, rect, scale) {
  const angle = (Number(attrs.rotation) || 0) * Math.PI / 180;
  return {
    x:rect.left + rect.width/2, y:rect.top + rect.height/2,
    cosine:Math.cos(angle), sine:Math.sin(angle),
    dx:scale*size.width*(attrs.flipHorizontal ? -1 : 1),
    dy:scale*size.height*(attrs.flipVertical ? -1 : 1),
  };
}

export function projectContour(points, attrs, size, rect, scale) {
  const { x,y,cosine,sine,dx,dy } = screenTransform(attrs,size,rect,scale);
  return points.map(point => {
    const u=(point.x/contourExtent-.5)*dx, v=(point.y/contourExtent-.5)*dy;
    return { x:x+u*cosine-v*sine, y:y+u*sine+v*cosine };
  });
}

export function unprojectContour(point, attrs, size, rect, scale) {
  const { x,y,cosine,sine,dx,dy } = screenTransform(attrs,size,rect,scale);
  const u=point.x-x, v=point.y-y;
  return { x:((u*cosine+v*sine)/dx+.5)*contourExtent, y:((v*cosine-u*sine)/dy+.5)*contourExtent };
}

export function mergeIntervals(intervals) {
  const merged=[];
  for (const interval of intervals.sort((a,b) => a[0]-b[0])) {
    const last=merged.at(-1);
    if (last && last[1]>=interval[0]) last[1]=Math.max(last[1],interval[1]);
    else merged.push([...interval]);
  }
  return merged;
}

export function wrapOutline(points, mode, side, distance) {
  const edges=[];
  const levels=new Set();
  let left=Infinity, right=-Infinity;
  for (let index=0; index<points.length; index++) {
    const a=points[index], b=points[(index+1)%points.length];
    levels.add(a.y);
    left=Math.min(left,a.x); right=Math.max(right,a.x);
    if (a.y===b.y) continue;
    const slope=(b.x-a.x)/(b.y-a.y);
    edges.push({ min:Math.min(a.y,b.y), max:Math.max(a.y,b.y), slope, intersection:a.x-slope*a.y });
  }
  const cuts=Array.from(levels).sort((a,b) => a-b);
  return { edges,cuts,mode,side,distance,left:left-distance.left,right:right+distance.right,
    top:cuts[0]-distance.top,bottom:cuts.at(-1)+distance.bottom };
}

export function occupiedWrapIntervals(outline, top, bottom) {
  if (top>=outline.bottom || bottom<=outline.top) return [];
  const { edges,cuts,distance,mode }=outline;
  const min=Math.max(cuts[0],top-distance.bottom);
  const max=Math.min(cuts.at(-1),bottom+distance.top);
  if (max<=min) return [];
  const bands=[min,...cuts.filter(y => y>min && y<max),max];
  const candidates=edges.filter(edge => edge.max>min && edge.min<max);
  const intervals=[];
  const xAt=(edge,y) => edge.intersection+edge.slope*y;
  for (let index=1; index<bands.length; index++) {
    const from=bands[index-1], to=bands[index], y=(from+to)/2;
    const crossings=candidates.filter(edge => edge.min<y && edge.max>y)
      .sort((a,b) => xAt(a,y)-xAt(b,y));
    for (let edge=1; edge<crossings.length; edge+=2) {
      const a=crossings[edge-1], b=crossings[edge];
      const left=Math.min(xAt(a,from),xAt(a,to),xAt(b,from),xAt(b,to));
      const right=Math.max(xAt(a,from),xAt(a,to),xAt(b,from),xAt(b,to));
      intervals.push([left-distance.left,right+distance.right]);
    }
  }
  const occupied=mergeIntervals(intervals);
  return mode==='tight' && occupied.length>1 ? [[occupied[0][0],occupied.at(-1)[1]]] : occupied;
}

export function freeWrapIntervals(outlines, top, bottom, left, right) {
  const blocked=[];
  for (const outline of outlines) {
    const occupied=occupiedWrapIntervals(outline,top,bottom);
    if (!occupied.length) continue;
    const side=outline.side==='largest' ? (outline.left-left>=right-outline.right ? 'left' : 'right') : outline.side;
    if (side==='left') blocked.push([occupied[0][0],Infinity]);
    else if (side==='right') blocked.push([-Infinity,occupied.at(-1)[1]]);
    else blocked.push(...occupied);
  }
  const free=[];
  let cursor=left;
  for (const [start,end] of mergeIntervals(blocked)) {
    const limit=Math.min(start,right);
    if (limit>cursor) free.push([cursor,limit]);
    cursor=Math.max(cursor,end);
    if (cursor>=right) return free;
  }
  if (cursor<right) free.push([cursor,right]);
  return free;
}

const imageContours=new WeakMap();
const cross=(a,b,c) => (b.x-a.x)*(c.y-a.y)-(b.y-a.y)*(c.x-a.x);

function convexHull(points) {
  const sorted=points.slice().sort((a,b) => a.x-b.x || a.y-b.y);
  function boundary(values) {
    const result=[];
    for (const point of values) {
      while (result.length>1 && cross(result.at(-2),result.at(-1),point)<=0) result.pop();
      result.push(point);
    }
    result.pop();
    return result;
  }
  return [...boundary(sorted),...boundary(sorted.reverse())];
}

function traceAlpha(alpha, width, height) {
  const stride=width+1;
  const next=new Map();
  const contains=(x,y) => x>=0 && y>=0 && x<width && y<height && alpha[4*(width*y+x)+3]>=72;
  function edge(from,to) {
    const list=next.get(from);
    if (list) list.push(to);
    else next.set(from,[to]);
  }
  for (let y=0; y<height; y++) {
    for (let x=0; x<width; x++) {
      if (!contains(x,y)) continue;
      const a=y*stride+x, b=a+1, c=b+stride, d=a+stride;
      if (!contains(x,y-1)) edge(a,b);
      if (!contains(x+1,y)) edge(b,c);
      if (!contains(x,y+1)) edge(c,d);
      if (!contains(x-1,y)) edge(d,a);
    }
  }
  const borders=[];
  const point=index => ({ x:index%stride, y:Math.floor(index/stride) });
  while (next.size) {
    const start=next.keys().next().value;
    const outline=[];
    let current=start;
    do {
      outline.push(point(current));
      const edges=next.get(current);
      if (!edges?.length) break;
      const end=edges.pop();
      if (!edges.length) next.delete(current);
      current=end;
    } while (current!==start);
    if (current!==start || outline.length<3) continue;
    const area=outline.reduce((sum,a,index) => {
      const b=outline[(index+1)%outline.length];
      return sum+a.x*b.y-a.y*b.x;
    },0);
    if (area>2) borders.push(outline.filter((p,index) => cross(outline.at(index-1),p,outline[(index+1)%outline.length])!==0));
  }
  if (!borders.length) return null;
  const outer=borders.length===1 ? borders[0] : convexHull(borders.flat());
  return outer.map(({x,y}) => ({ x:x*contourExtent/width, y:y*contourExtent/height }));
}

export function pictureContour(image, crop) {
  if (!image?.complete || !image.naturalWidth || !image.naturalHeight || !/^data:image\/(?:png|gif|webp);base64,/i.test(image.src)) return null;
  const key=JSON.stringify(crop || null);
  const prior=imageContours.get(image);
  if (prior?.key===key && prior.src===image.src) return prior.polygon;
  const { naturalWidth,naturalHeight }=image;
  const fraction=side => Math.max(0,Math.min(.98,(Number(crop?.[side])||0)/100));
  const left=fraction('left'), top=fraction('top');
  const width=naturalWidth*Math.max(.02,1-left-fraction('right'));
  const height=naturalHeight*Math.max(.02,1-top-fraction('bottom'));
  const scale=Math.min(1,112/Math.max(width,height));
  const raster=image.ownerDocument.createElement('canvas');
  raster.width=Math.max(1,Math.round(width*scale));
  raster.height=Math.max(1,Math.round(height*scale));
  const ctx=raster.getContext('2d',{willReadFrequently:true});
  ctx.drawImage(image,naturalWidth*left,naturalHeight*top,width,height,0,0,raster.width,raster.height);
  const points=traceAlpha(ctx.getImageData(0,0,raster.width,raster.height).data,raster.width,raster.height);
  const polygon=points?.length>=3 ? contourPolygon(points,false) : null;
  imageContours.set(image,{key,src:image.src,polygon});
  return polygon;
}
