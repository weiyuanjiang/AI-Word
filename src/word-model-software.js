/** @file word-model-software.js
 *  @brief 无硬件图形上下文时从三维顶点重建模型投影。
 */
import {Color,Vector3} from 'three';

/** @brief 低资源环境中绘制可见曲面的上限。 */
const faceLimit=32000;
const lamp=new Vector3(-.28,.55,.8).normalize();

/**
 * @brief 使用普通 Canvas 绘制三维曲面和材质色。
 * @param {Object3D} root 已变换的模型层级。
 * @param {PerspectiveCamera} camera 模型相机。
 * @param {CanvasRenderingContext2D} pen 二维绘图接口。
 * @param {number} width 投影宽度。
 * @param {number} height 投影高度。
 */
export function paintModelFaces(root,camera,pen,width,height) {
  /// 从真实网格读取顶点及变换矩阵，忽略摄像机后面的三角面。
  const faces=[],first=new Vector3(),second=new Vector3(),third=new Vector3();
  const normal=new Vector3(),edge=new Vector3(),color=new Color();
  root.traverseVisible(mesh=>{
    if (!mesh.isMesh) return;
    const {geometry}=mesh,position=geometry.attributes.position,index=geometry.index;
    if (!position) return;
    const groups=geometry.groups,materials=Array.isArray(mesh.material)?mesh.material:[mesh.material];
    const vertices=geometry.attributes.color;
    const count=index?.count||position.count;
    const step=3*Math.max(1,Math.ceil(count/(Math.max(faceLimit-faces.length,1)*3)));
    let groupIndex=0;
    for (let offset=0;offset<count-2&&faces.length<faceLimit;offset+=step) {
      /// 使用组材料和顶点颜色，保持彩色模型在简化显示中仍可识别。
      while (groups[groupIndex+1]&&offset>=groups[groupIndex].start+groups[groupIndex].count) groupIndex++;
      const material=materials[groups[groupIndex]?.materialIndex||0];
      if (material?.visible===false) continue;
      const indexes=[offset,offset+1,offset+2].map(value=>index?index.getX(value):value);
      first.fromBufferAttribute(position,indexes[0]).applyMatrix4(mesh.matrixWorld);
      second.fromBufferAttribute(position,indexes[1]).applyMatrix4(mesh.matrixWorld);
      third.fromBufferAttribute(position,indexes[2]).applyMatrix4(mesh.matrixWorld);
      normal.subVectors(second,first).cross(edge.subVectors(third,first)).normalize();
      const projected=[first,second,third].map(point=>point.project(camera));
      if (projected.some(point=>!Number.isFinite(point.z)||point.z>1||point.z< -1)) continue;
      const shade=.63+.44*Math.max(0,normal.dot(lamp));
      if (material?.color) color.copy(material.color);
      else color.set(0x729bb8);
      if (vertices&&material?.vertexColors) for (const [channel,get] of [['r','getX'],['g','getY'],['b','getZ']]) {
        color[channel]*=indexes.reduce((sum,vertex)=>sum+vertices[get](vertex),0)/3;
      }
      const fill='#'+color.multiplyScalar(shade).getHexString();
      const depth=projected.reduce((sum,point)=>sum+point.z,0);
      faces.push({fill,depth,xy:projected.flatMap(point=>[(point.x+1)*width*.5,(1-point.y)*height*.5]),
        opacity:Number.isFinite(material?.opacity)?material.opacity:1});
    }
  });
  /// 从远到近显示表面，并用细线填补相邻三角面抗锯齿产生的间隙。
  faces.sort((a,b)=>b.depth-a.depth);
  pen.lineWidth=.4;
  for (const {xy,fill,opacity} of faces) {
    pen.beginPath();
    pen.moveTo(xy[0],xy[1]);
    pen.lineTo(xy[2],xy[3]);
    pen.lineTo(xy[4],xy[5]);
    pen.closePath();
    pen.globalAlpha=opacity;
    pen.fillStyle=pen.strokeStyle=fill;
    pen.fill();
    pen.stroke();
  }
  pen.globalAlpha=1;
}
