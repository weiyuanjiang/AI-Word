/** @file word-model-renderer.js
 *  @brief 导入真实三维网格，并将模型、视角和几何预览用于 Word 文档。
 */
import {
  AmbientLight, Box3, DirectionalLight, Euler, Group, LoadingManager, Mesh, MeshStandardMaterial,
  OrthographicCamera, PerspectiveCamera, Scene, SRGBColorSpace, Vector3, WebGLRenderer,
} from 'three';
import {paintModelFaces} from './word-model-software.js';
import {unzipSync} from 'fflate';
import {modelFileExtensions,normalizeModelBounds,normalizeModelView,wordModelLimit} from './word-model-3d.js';

/** @brief 使用单一渲染器和最多四个已解码模型，避免多个文档对象占用独立上下文。 */
const modelCache=new Map();
let renderer;
const maxTriangles=1250000;

/**
 * @brief 把文件记录的字节切为连续缓冲区。
 * @param {Uint8Array} bytes 选择器返回的文件字节。
 * @returns {ArrayBuffer} 精确覆盖当前模型的缓冲区。
 */
function modelBuffer(bytes) {
  /// IPC 接收者将缓冲区按文件范围复制，保留原始模型内容。
  return bytes.buffer.slice(bytes.byteOffset,bytes.byteOffset+bytes.byteLength);
}

/**
 * @brief 检查 GLB 2.0 头部和文件长度。
 * @param {ArrayBuffer} data 文档或文件选择器中的模型。
 */
function requireModelFile(data) {
  /// 提前拒绝损坏的文件及超过文档容量的模型。
  if (data.byteLength<20||data.byteLength>wordModelLimit) throw new Error('模型为空、已损坏或超过 24 MB。');
  const header=new DataView(data);
  if (header.getUint32(0,true)!==0x46546c67||header.getUint32(4,true)!==2||header.getUint32(8,true)!==data.byteLength) {
    throw new Error('请选择有效的 GLB 2.0 模型。');
  }
}

/**
 * @brief 创建只解析本地模型附件与内部资源的加载管理器。
 * @param {Map<string,string>} [resources] 可用的本地资源地址。
 * @returns {LoadingManager} 限定资源范围的加载器。
 */
function modelLoadingManager(resources=new Map()) {
  /// 对嵌入文件使用 GLB 的内部数据，不从文档内路径自动请求网络。
  return new LoadingManager().setURLModifier(url=>{
    if (/^(?:data:|blob:)/i.test(url)) return url;
    const key=String(url).replaceAll('\\','/').replace(/^\.\//,'');
    if (resources.has(key)) return resources.get(key);
    throw new Error('模型引用的资源需要嵌入文件或放在模型文件所在目录。');
  });
}

/**
 * @brief 使用 glTF 解码器读取可保存为原生 Word 对象的模型数据。
 * @param {ArrayBuffer} data GLB 2.0 文件。
 * @returns {Promise<object>} 网格层级和关联的动画。
 */
async function decodeGlb(data) {
  /// 只有使用模型功能时才加载三维格式的解码模块。
  requireModelFile(data);
  const {GLTFLoader}=await import('three/addons/loaders/GLTFLoader.js');
  return new GLTFLoader(modelLoadingManager()).parseAsync(data,'');
}

/**
 * @brief 读取 3MF、OBJ、PLY 或 STL 并得到可编辑的三维层级。
 * @param {object} record 本地模型记录。
 * @returns {Promise<Group|Mesh>} 模型层级。
 */
async function decodeModel(record) {
  /// 选择对应的网格解码器，PLY 和 STL 共享多边形材质与顶点法线生成。
  const buffer=modelBuffer(record.bytes);
  if (record.format==='obj') {
    const {OBJLoader}=await import('three/addons/loaders/OBJLoader.js');
    return new OBJLoader(modelLoadingManager()).parse(new TextDecoder().decode(buffer));
  }
  if (record.format==='3mf') {
    /// 利用 ZIP 目录预检解包容量，再将部件交给三维文件解码器。
    let entries=0,expanded=0;
    unzipSync(record.bytes,{filter:entry=>{
      expanded+=entry.originalSize;
      if (++entries>4096||expanded>144*1024*1024) throw new Error('3MF 模型部件超出可导入的大小。');
      return false;
    }});
    const {ThreeMFLoader}=await import('three/addons/loaders/3MFLoader.js');
    return new ThreeMFLoader(modelLoadingManager()).parse(buffer);
  }
  const geometry=record.format==='ply'?
    new (await import('three/addons/loaders/PLYLoader.js')).PLYLoader().parse(buffer):
    new (await import('three/addons/loaders/STLLoader.js')).STLLoader().parse(buffer);
  /// STL 和 PLY 的几何可以含顶点颜色，缺少法线时从真实曲面重算。
  if (!geometry.attributes.normal) geometry.computeVertexNormals();
  return new Mesh(geometry,new MeshStandardMaterial({
    color:geometry.attributes.color?0xffffff:0x68a6ca,vertexColors:Boolean(geometry.attributes.color),roughness:.72,
  }));
}

/**
 * @brief 检查模型曲面并构造归一化的渲染场景。
 * @param {object} source 导入的模型根节点。
 * @returns {object} 居中后的场景、光照与物理尺寸。
 */
function modelScene(source) {
  /// 保留模型层级和原始尺寸，将模型中心移动到统一的旋转原点。
  source.updateWorldMatrix(true,true);
  let triangles=0;
  source.traverse(node=>{
    if (node.isMesh) triangles+=Math.floor((node.geometry.index?.count||node.geometry.attributes.position?.count||0)/3);
  });
  if (!triangles||triangles>maxTriangles) throw new Error('该文件没有可绘制的模型曲面，或曲面数量超出导入限制。');
  const box=new Box3().setFromObject(source);
  const size=box.getSize(new Vector3()),center=box.getCenter(new Vector3());
  const largest=Math.max(size.x,size.y,size.z);
  if (!Number.isFinite(largest)||largest<1e-6) throw new Error('模型的几何尺寸无效。');
  const bounds=normalizeModelBounds({extent:largest,center:center.toArray()});
  const scene=new Scene(),pivot=new Group(),units=new Group(),centered=new Group();
  centered.position.copy(center).multiplyScalar(-1);
  units.scale.setScalar(1/largest);
  scene.add(pivot,new AmbientLight(0xffffff,1.68));
  pivot.add(units);
  units.add(centered);
  centered.add(source);
  const front=new DirectionalLight(0xffe6cc,2.05),back=new DirectionalLight(0xd4eaff,1.3);
  front.position.set(-2.5,4,4.5);
  back.position.set(2,-1,2.6);
  scene.add(front,back);
  return {scene,pivot,bounds,span:size.clone().divideScalar(largest),ratio:Math.max(.63,Math.min(1.65,size.x/Math.max(size.y,size.z*.5,.001)))};
}

/**
 * @brief 计算默认摄影机距离，使被导入的几何占据画框中的主要区域。
 * @param {object} bundle 已解码的网格场景。
 * @param {number} aspect 文档画框宽高比。
 * @returns {number} 模型空间中的摄影机距离。
 */
export function wordModelCameraDistance(bundle,aspect) {
  /// 利用模型的实际深度预留近面空间，并在边缘留出少量裁切余量。
  const {x,y,z}=bundle.span;
  return Math.round(Math.max(.35,Math.max(x/aspect,y)/(2*Math.tan(Math.PI/8))*1.10+z/2)*1e6)/1e6;
}

/**
 * @brief 按旋转后的投影边界重新调整画框宽高比。
 * @param {object} bundle 已准备的模型。
 * @param {object} state 旋转后的模型视角。
 * @param {object} model 正文中当前的画框。
 * @returns {{width:number,height:number}} 新画框的尺寸。
 */
export function fittedWordModelFrame(bundle,state,model) {
  /// 使用旋转后的包围盒近似画内投影，保持画框面积和总体尺寸。
  const radians=Math.PI/180;
  const euler=new Euler(state.x*radians,state.y*radians,state.z*radians,'XYZ');
  const bounds=new Box3();
  const corner=new Vector3();
  for (const x of [-1,1]) for (const y of [-1,1]) for (const z of [-1,1]) {
    corner.set(x*bundle.span.x,y*bundle.span.y,z*bundle.span.z).applyEuler(euler);
    bounds.expandByPoint(corner);
  }
  const extent=bounds.getSize(corner),ratio=Math.max(.25,Math.min(4,extent.x/Math.max(.001,extent.y)));
  const area=model.width*model.height;
  const size=value=>Math.min(1800,Math.max(24,Math.round(value)));
  return {width:size(Math.sqrt(area*ratio)),height:size(Math.sqrt(area/ratio))};
}

/**
 * @brief 获取供全部模型共享的 WebGL 绘图上下文。
 * @returns {WebGLRenderer|null} 支持硬件或软件 WebGL 的渲染器。
 */
function modelRenderer() {
  /// Chromium 在无显卡时改用基于顶点坐标的 Canvas 绘制。
  if (renderer===undefined) {
    const canvas=document.createElement('canvas');
    const context=canvas.getContext('webgl2',{alpha:true,antialias:true,preserveDrawingBuffer:true});
    renderer=context?new WebGLRenderer({canvas,context,alpha:true,antialias:true}):null;
    if (renderer) {
      renderer.outputColorSpace=SRGBColorSpace;
      renderer.setClearColor(0x000000,0);
    }
  }
  return renderer?.getContext().isContextLost()?null:renderer;
}

/**
 * @brief 绘制当前真实三维视角到调用方提供的画布。
 * @param {object} bundle 已载入的模型及光照场景。
 * @param {object} view 三维的旋转、平移和缩放。
 * @param {HTMLCanvasElement} canvas 用于实时预览或生成图片的二维画布。
 */
export function paintWordModel(bundle,view,canvas) {
  /// 缩放作用于模型画框内的视点，场景几何和图像框尺寸分别保留。
  const state=normalizeModelView(view);
  const aspect=canvas.width/canvas.height;
  const camera=new PerspectiveCamera(state.fov,aspect,.015,120);
  camera.position.set(state.cameraX,state.cameraY,state.cameraZ??wordModelCameraDistance(bundle,aspect));
  camera.lookAt(state.targetX,state.targetY,state.targetZ);
  camera.zoom=state.zoom/100;
  paintModelCamera(bundle,state,camera,canvas);
}

/**
 * @brief 从给定的投影相机绘制真实模型面。
 * @param {object} bundle 已解码模型和光照。
 * @param {object} state 旋转和模型变换。
 * @param {object} camera 当前投影相机。
 * @param {HTMLCanvasElement} canvas 目标画布。
 */
function paintModelCamera(bundle,state,camera,canvas) {
  /// 图库与正文共用同一网格材质和软件回退路径。
  const {scene,pivot}=bundle;
  const radian=Math.PI/180;
  camera.updateProjectionMatrix();
  camera.updateMatrixWorld();
  pivot.rotation.set(state.x*radian,state.y*radian,state.z*radian,'XYZ');
  pivot.position.set(state.panX/100,-state.panY/100,0);
  scene.updateMatrixWorld(true);
  const surface=canvas.getContext('2d');
  surface.clearRect(0,0,canvas.width,canvas.height);
  const engine=modelRenderer();
  if (engine) {
    engine.setSize(canvas.width,canvas.height,false);
    engine.render(scene,camera);
    surface.drawImage(engine.domElement,0,0);
    return;
  }
  /// 无 WebGL 时对真实三角面进行深度投影，保留视角变化及基本材质色。
  paintModelFaces(pivot,camera,surface,canvas.width,canvas.height);
}

/**
 * @brief 用固定等比例视口生成十八个真实几何缩略图。
 * @param {object} bundle 已准备的三维场景。
 * @param {object} view 视图库预设角度。
 * @returns {string} 可在高 DPI 下清楚显示的 4 倍采样图像。
 */
export function wordModelThumbnail(bundle,view) {
  /// 固定相机比例使左视图、顶视图等保留真实宽窄，所有模型按同一格距对齐。
  const canvas=document.createElement('canvas');
  canvas.width=192;
  canvas.height=192;
  const camera=new OrthographicCamera(-.57,.57,.57,-.57,.015,50);
  camera.position.z=2.4;
  camera.lookAt(0,0,0);
  paintModelCamera(bundle,normalizeModelView(view),camera,canvas);
  return canvas.toDataURL('image/png');
}

/**
 * @brief 将模型的当前视角生成透明 PNG 用于打印和兼容显示。
 * @param {object} bundle 已解码的模型。
 * @param {object} view 当前视图。
 * @param {number} [ratio=bundle.ratio] 显示画框宽高比。
 * @param {number} [edge=576] 输出光栅的最长边。
 * @returns {string} PNG data URL。
 */
export function wordModelPoster(bundle,view,ratio=bundle.ratio,edge=576) {
  /// 使用真实的显示宽高，保证变更视角时几何不会被拉伸。
  const canvas=document.createElement('canvas');
  canvas.width=Math.max(16,Math.round(edge*Math.min(1,ratio)));
  canvas.height=Math.max(16,Math.round(edge*Math.min(1,1/ratio)));
  paintWordModel(bundle,view,canvas);
  return canvas.toDataURL('image/png');
}

/**
 * @brief 从文档中加载内嵌的 GLB，模型相同的多个对象共用解码结果。
 * @param {string} model Base64 编码的 GLB。
 * @returns {Promise<object>} 可渲染的模型。
 */
export function loadWordModel(model) {
  /// 将已完成或正在进行的解码移到缓存末尾，控制高分辨率网格的驻留数量。
  if (!model||model.length>Math.ceil(wordModelLimit/3)*4) return Promise.reject(new Error('模型数据无效。'));
  const loaded=modelCache.get(model)||decodeGlb(Uint8Array.fromBase64(model).buffer).then(({scene})=>modelScene(scene));
  modelCache.delete(model);
  modelCache.set(model,loaded);
  if (modelCache.size>4) modelCache.delete(modelCache.keys().next().value);
  loaded.catch(()=>{ if (modelCache.get(model)===loaded) modelCache.delete(model); });
  return loaded;
}

/**
 * @brief 把所选文件导入为 Word 可以原生识别的 GLB 并生成首个视图。
 * @param {object} record 文件名、格式及字节。
 * @returns {Promise<object>} 编辑器中的三维模型属性。
 */
export async function prepareWordModel(record) {
  /// 保留既有 GLB 的原始部件，其他格式将几何、材质和颜色编码为同一封装。
  if (!modelFileExtensions.includes(record.format)) throw new Error('请选择 OBJ、3MF、PLY、STL 或 GLB 模型。');
  let bytes=record.bytes;
  let bundle;
  if (record.format==='glb') bundle=modelScene((await decodeGlb(modelBuffer(bytes))).scene);
  else {
    const mesh=await decodeModel(record);
    const {GLTFExporter}=await import('three/addons/exporters/GLTFExporter.js');
    const data=await new GLTFExporter().parseAsync(mesh,{binary:true,onlyVisible:true,maxTextureSize:2048});
    requireModelFile(data);
    bytes=new Uint8Array(data);
    bundle=modelScene(mesh);
  }
  const model=bytes.toBase64(),ratio=bundle.ratio;
  const view=normalizeModelView({cameraZ:wordModelCameraDistance(bundle,ratio)});
  modelCache.set(model,Promise.resolve(bundle));
  if (modelCache.size>4) modelCache.delete(modelCache.keys().next().value);
  return {model,modelView:view,modelBounds:bundle.bounds,preview:wordModelPoster(bundle,view,ratio),
    width:Math.round(250*Math.min(ratio,1)),height:Math.round(250*Math.min(1/ratio,1))};
}
