const radians = Math.PI / 180;
const finite = (value, fallback) => typeof value === 'number' && Number.isFinite(value) ? value : fallback;
const dimension = (value, fallback) => Math.max(1, finite(value, fallback));
const isLineShape = attrs => ['line', 'straightConnector1'].includes(attrs?.shapeType);
export const groupChildTypes = new Set(['image', 'wordTextBox', 'wordGroup', 'wordSmartArt']);

export function groupMeasurements(attrs) {
  return { width:dimension(attrs.width,240), height:dimension(attrs.height,180) };
}

export function groupChildRect(group, child) {
  const outer = groupMeasurements(group);
  const transform = group.groupTransform || {};
  const offset = transform.childOffset || {};
  const extent = transform.childExtent || {};
  const native = child.groupPosition || {};
  const scaleX = outer.width / dimension(extent.width,outer.width);
  const scaleY = outer.height / dimension(extent.height,outer.height);
  const rawW = isLineShape(child) ? Math.max(0, finite(child.width, 0)) : dimension(child.width, 240);
  const rawH = isLineShape(child) ? Math.max(0, finite(child.height, 0)) : dimension(child.height, 180);
  return {
    left:(finite(native.x,0)-finite(offset.x,0))*scaleX,
    top:(finite(native.y,0)-finite(offset.y,0))*scaleY,
    width:rawW*scaleX,
    height:rawH*scaleY,
  };
}

export function positionUngroupedChild(group, child, frame) {
  const inner = groupChildRect(group,child);
  const outer = groupMeasurements(group);
  const angle = finite(group.rotation,0)*radians;
  const cosine = Math.cos(angle), sine = Math.sin(angle);
  const deltaX = (inner.left+inner.width/2-outer.width/2)*(group.flipHorizontal?-1:1);
  const deltaY = (inner.top+inner.height/2-outer.height/2)*(group.flipVertical?-1:1);
  const centerX = frame.left+frame.width/2;
  const centerY = frame.top+frame.height/2;
  const mirrored = Boolean(group.flipHorizontal)!==Boolean(group.flipVertical);
  const rotation = finite(group.rotation,0)+(mirrored?-1:1)*finite(child.rotation,0);
  const childCosine = Math.abs(Math.cos(rotation*radians));
  const childSine = Math.abs(Math.sin(rotation*radians));
  const boxWidth = Math.round(inner.width*childCosine+inner.height*childSine);
  const boxHeight = Math.round(inner.width*childSine+inner.height*childCosine);
  return {
    ...inner,
    left:centerX+deltaX*cosine-deltaY*sine-boxWidth/2,
    top:centerY+deltaX*sine+deltaY*cosine-boxHeight/2,
    rotation:(rotation%360+360)%360,
    flipHorizontal:Boolean(group.flipHorizontal)!==Boolean(child.flipHorizontal),
    flipVertical:Boolean(group.flipVertical)!==Boolean(child.flipVertical),
  };
}
