/**
 * @file chart-advanced-preview.js
 * @brief 绘制高级图表的数值、统计分布及层次结构。
 */
import { chartColor } from './chart-model.js';

const area={x:52,y:52,w:478,h:208};
/** @brief 瀑布图在上方主题与图例之后保留原生绘图区域。 */
const waterfallArea={x:34,y:78,w:520,h:211};
const number=value=>Number(Number(value).toPrecision(3)).toString();

/**
 * @brief 绘制数字网格及类别标签并返回坐标变换。
 * @param {CanvasRenderingContext2D} pen 图表画布。
 * @param {object} data 图表的网格线和文字显示配置。
 * @param {number[]} values 图表的数值边界样本。
 * @param {string[]} labels 刻度中的类别。
 * @param {boolean} [includeZero=true] 是否显示零基准。
 * @param {object} [plot=area] 绘图区的画布坐标。
 * @param {number} [tickTarget=6] 数值轴自动刻度的目标间隔数。
 * @returns {object} 类别和数值的画布坐标映射。
 */
function drawAxes(pen,data,values,labels,includeZero=true,plot=area,tickTarget=6) {
  /// 先计算数据边界，再将刻度扩展到便于读数的步长。
  const finite=values.filter(Number.isFinite);
  const low=Math.min(...finite,includeZero?0:Infinity);
  const high=Math.max(...finite,includeZero?0:-Infinity);
  const width=Number.isFinite(high-low)?Math.max(.00001,high-low):1;
  const target=width/tickTarget;
  const unit=10**Math.floor(Math.log10(target));
  const step=[1,2,2.5,5,10].map(multiplier=>multiplier*unit).find(value=>value>=target)||1;
  const from=Math.floor((Number.isFinite(low)?low:0)/step)*step;
  const to=Math.max(from+step,Math.ceil((Number.isFinite(high)?high:1)/step)*step);
  const x=index=>plot.x+plot.w*(index+.5)/Math.max(1,labels.length);
  const y=value=>plot.y+plot.h*(1-(value-from)/(to-from));
  pen.font='10px DengXian, sans-serif';
  pen.textAlign='right';
  pen.fillStyle=data.labelColor;
  pen.strokeStyle=data.gridColor;
  pen.lineWidth=1;
  /// 起点与终点分别向外取整，保留负值和最高值两端的刻度。
  for (let i=0;i<=tickTarget+2;i++) {
    const value=from+i*step;
    if (value>to+step*.01) break;
    const coordinate=y(value);
    pen.beginPath();
    pen.moveTo(plot.x,coordinate);
    pen.lineTo(plot.x+plot.w,coordinate);
    if (data.showGridlines) pen.stroke();
    pen.fillText(number(value),plot.x-6,coordinate+4);
  }
  pen.textAlign='center';
  labels.forEach((label,index)=>pen.fillText(label,x(index),plot.y+plot.h+17,plot.w/labels.length-2));
  return {x,y,from,to,step:plot.w/Math.max(1,labels.length)};
}

/**
 * @brief 绘制以顺序增减和合计为语义的瀑布图。
 * @param {CanvasRenderingContext2D} pen 图表画布。
 * @param {object} data 已检查的数据模型。
 */
function waterfall(pen,data) {
  /// 合计项从零基准显示，其余行累积到上一个值。
  let running=0;
  const totals=new Set(data.totals);
  const bars=data.categories.map((_,index)=>{
    const value=data.series[0].values[index]??0;
    const total=totals.has(index);
    const baseline=total?0:running;
    running=baseline+value;
    return {baseline,top:running,color:chartColor(data,total?2:value<0?1:0),value};
  });
  /// 使用实际累计值生成密刻度，示例数据的主刻度为 20。
  const {x,y,step}=drawAxes(pen,data,bars.flatMap(item=>[item.baseline,item.top]),data.categories,true,waterfallArea,9);
  const width=step*.66;
  bars.forEach((entry,index)=>{
    /// 连接相邻数据点，并分别定位正负数据的标签。
    pen.fillStyle=entry.color;
    pen.fillRect(x(index)-width/2,Math.min(y(entry.baseline),y(entry.top)),width,Math.max(1,Math.abs(y(entry.top)-y(entry.baseline))));
    if (index<bars.length-1) {
      pen.strokeStyle='#bfbfbf';
      pen.beginPath(); pen.moveTo(x(index)+width/2,y(entry.top)); pen.lineTo(x(index+1)-width/2,y(entry.top)); pen.stroke();
    }
    pen.fillStyle=data.labelColor;
    if (data.showDataLabels) pen.fillText(number(entry.value),x(index),y(entry.top)+(entry.value<0?12:-4));
  });
}

/**
 * @brief 绘制漏斗阶段、比例和数值标记。
 * @param {CanvasRenderingContext2D} pen 图表画布。
 * @param {object} data 已检查的数据模型。
 */
function funnel(pen,data) {
  /// 以最大阶段为基准，每行居中显示相同方向的宽度。
  const values=data.categories.map((_,i)=>Math.max(0,data.series[0].values[i]??0));
  const max=Math.max(1,...values);
  const stride=area.h/values.length;
  pen.font='11px DengXian, sans-serif';
  values.forEach((value,index)=>{
    const width=360*value/max;
    const y=area.y+index*stride;
    pen.fillStyle=chartColor(data,0);
    pen.fillRect(326-width/2,y,width,Math.max(1,stride-2));
    pen.textAlign='right';
    pen.fillStyle=data.labelColor;
    pen.fillText(data.categories[index],134,y+stride*.59,124);
    pen.textAlign='center';
    pen.fillStyle=width>32?'#fff':data.labelColor;
    if (data.showDataLabels) pen.fillText(number(value),width>32?326:326+width/2+12,y+stride*.59);
  });
}

/**
 * @brief 将同一工作表中的父子类别转换成带权重的树。
 * @param {object} data 已检查的数据模型。
 * @returns {object} 具有累计值的层次根节点。
 */
function hierarchy(data) {
  /// 让同名的父级合并，同时保留输入顺序与颜色。
  const root={weight:0,children:new Map()};
  data.categories.forEach((label,index)=>{
    const weight=Math.max(0,data.series[0].values[index]??0);
    if (!weight) return;
    const labels=label.split('/').map(part=>part.trim()).filter(Boolean).slice(0,4);
    root.weight+=weight;
    let parent=root;
    for (const key of labels.length?labels:['类别']) {
      if (!parent.children.has(key)) parent.children.set(key,{label:key,weight:0,children:new Map()});
      parent=parent.children.get(key);
      parent.weight+=weight;
    }
  });
  return root;
}

/**
 * @brief 绘制树状图及旭日图中的各级有效节点。
 * @param {CanvasRenderingContext2D} pen 图表画布。
 * @param {object} data 已检查的数据模型。
 */
function hierarchyChart(pen,data) {
  const layout=hierarchy(data);
  /// 矩形按权重分割，旭日图等比例分割圆周的每一层。
  const rectangles=(node,x,y,w,h,level,index)=>{
    if (!node.children.size) {
      pen.fillStyle=chartColor(data,index);
      pen.fillRect(x+1,y+1,Math.max(0,w-2),Math.max(0,h-2));
      if (w>24&&h>14) { pen.fillStyle='#fff'; pen.textAlign='center'; pen.fillText(node.label,x+w/2,y+h/2+4,w-5); }
      return;
    }
    let offset=0;
    Array.from(node.children.values()).forEach((part,i)=>{
      const ratio=part.weight/node.weight;
      if (level%2) rectangles(part,x,y+h*offset,w,h*ratio,level+1,index);
      else rectangles(part,x+w*offset,y,w*ratio,h,level+1,level===0?i:index);
      offset+=ratio;
    });
  };
  const rings=(node,start,end,depth,index)=>{
    const inner=depth*25;
    const outer=inner+24;
    if (depth) {
      pen.beginPath(); pen.arc(280,157,outer,start,end); pen.arc(280,157,inner,end,start,true); pen.closePath();
      pen.fillStyle=chartColor(data,index); pen.globalAlpha=Math.max(.5,1-depth*.08); pen.fill(); pen.globalAlpha=1;
      pen.strokeStyle='#fff'; pen.lineWidth=1; pen.stroke();
      if ((end-start)*outer>43) {
        const at=(start+end)/2;
        pen.fillStyle='#fff'; pen.textAlign='center'; pen.fillText(node.label,280+Math.cos(at)*(inner+12),161+Math.sin(at)*(inner+12),48);
      }
    }
    let angle=start;
    Array.from(node.children.values()).forEach((part,i)=>{
      const limit=angle+(end-start)*part.weight/node.weight;
      rings(part,angle,limit,depth+1,depth===0?i:index);
      angle=limit;
    });
  };
  pen.font='12px DengXian, sans-serif';
  if (data.type==='sunburst') rings(layout,-Math.PI/2,Math.PI*1.5,0,0);
  else rectangles(layout,24,area.y,512,area.h,0,0);
}

/**
 * @brief 为直方图或排列图构建可复现的统计分组。
 * @param {CanvasRenderingContext2D} pen 图表画布。
 * @param {object} data 已检查的数据模型。
 */
function histogram(pen,data) {
  /// 计算区间并统计每个区间；排列图对频率排序并叠加累计线。
  const values=data.series[0].values.filter(Number.isFinite);
  if (!values.length) return;
  const low=Math.min(...values),high=Math.max(...values);
  const count=Math.max(1,Math.min(12,Math.ceil(Math.sqrt(values.length))));
  const width=(high-low||1)/count;
  const bins=Array.from({length:count},(_,i)=>({label:`${number(low+i*width)}–${number(low+(i+1)*width)}`,value:0}));
  values.forEach(value=>bins[Math.min(count-1,Math.floor((value-low)/width))].value++);
  if (data.type==='pareto') bins.sort((a,b)=>b.value-a.value);
  const {x,y,step}=drawAxes(pen,data,bins.map(bin=>bin.value),bins.map(bin=>bin.label));
  bins.forEach((bin,index)=>{
    pen.fillStyle=chartColor(data,0); pen.fillRect(x(index)-step/2,y(bin.value),step-1,y(0)-y(bin.value));
  });
  if (data.type==='pareto') {
    let total=0;
    pen.strokeStyle=chartColor(data,1); pen.lineWidth=2; pen.beginPath();
    bins.forEach((bin,index)=>{
      total+=bin.value;
      const point=area.y+area.h*(1-total/values.length);
      if (index) pen.lineTo(x(index),point);
      else pen.moveTo(x(index),point);
    });
    pen.stroke();
  }
}

/**
 * @brief 绘制箱体、上下须、中位线和异常点。
 * @param {CanvasRenderingContext2D} pen 图表画布。
 * @param {object} data 已检查的数据模型。
 */
function boxWhisker(pen,data) {
  /// 分位点使用有序数值插值，上下须使用 1.5 倍四分位距。
  const ordered=data.series.map(entry=>entry.values.filter(Number.isFinite).sort((a,b)=>a-b));
  const {x,y,step}=drawAxes(pen,data,ordered.flat(),data.series.map(entry=>entry.name),false);
  ordered.forEach((values,index)=>{
    if (!values.length) return;
    const percentile=fraction=>{
      const position=(values.length-1)*fraction;
      const low=Math.floor(position);
      return values[low]+(values[Math.ceil(position)]-values[low])*(position-low);
    };
    const first=percentile(.25), median=percentile(.5), third=percentile(.75);
    const span=(third-first)*1.5;
    const lower=values.find(value=>value>=first-span),upper=values.findLast(value=>value<=third+span);
    const width=Math.min(step*.52,58), at=x(index);
    pen.strokeStyle=chartColor(data,index); pen.lineWidth=1.5; pen.beginPath();
    pen.moveTo(at,y(upper)); pen.lineTo(at,y(lower));
    [upper,lower].forEach(value=>{ pen.moveTo(at-width/4,y(value)); pen.lineTo(at+width/4,y(value)); });
    pen.stroke();
    pen.fillStyle=chartColor(data,index); pen.fillRect(at-width/2,y(third),width,Math.max(1,y(first)-y(third)));
    pen.strokeStyle='#fff'; pen.beginPath(); pen.moveTo(at-width/2,y(median)); pen.lineTo(at+width/2,y(median)); pen.stroke();
    values.filter(value=>value<lower||value>upper).forEach(value=>{ pen.beginPath(); pen.arc(at,y(value),2,0,Math.PI*2); pen.fill(); });
  });
}

/**
 * @brief 绘制气泡的双数值轴和按面积比例缩放的气泡。
 * @param {CanvasRenderingContext2D} pen 图表画布。
 * @param {object} data 已检查的数据模型。
 */
function bubble(pen,data) {
  /// 每对系列中的后一列对应气泡面积，空值使用零面积。
  const xValues=data.categories.map(Number);
  const left=Math.min(0,...xValues),right=Math.max(1,...xValues);
  const x=value=>area.x+15+(area.w-30)*(value-left)/Math.max(right-left,1);
  const areas=data.series.filter((_,i)=>i%2===1).flatMap(entry=>entry.values);
  const maximum=Math.max(1,...areas);
  const {y}=drawAxes(pen,data,data.series.filter((_,i)=>i%2===0).flatMap(entry=>entry.values),[]);
  pen.fillStyle=data.labelColor; pen.textAlign='center';
  for (let i=0;i<=5;i++) pen.fillText(number(left+(right-left)*i/5),x(left+(right-left)*i/5),area.y+area.h+16);
  data.series.forEach((entry,index)=>{
    if (index%2) return;
    entry.values.forEach((value,row)=>{
      if (value==null||!Number.isFinite(xValues[row])) return;
      const radius=23*Math.sqrt(Math.max(0,data.series[index+1]?.values[row]??10)/maximum);
      if (!radius) return;
      const at=x(xValues[row]),height=y(value);
      const fill=data.bubble3D?pen.createRadialGradient(at-radius*.3,height-radius*.3,0,at,height,radius):null;
      if (fill) { fill.addColorStop(0,'#ffffff'); fill.addColorStop(1,chartColor(data,index/2)); }
      pen.fillStyle=fill||chartColor(data,index/2); pen.globalAlpha=.78;
      pen.beginPath(); pen.arc(at,height,radius,0,Math.PI*2); pen.fill(); pen.globalAlpha=1;
    });
  });
}

/**
 * @brief 绘制股票最高最低价格、开收盘价格和可选成交量。
 * @param {CanvasRenderingContext2D} pen 图表画布。
 * @param {object} data 已检查的数据模型。
 */
function stock(pen,data) {
  /// 成交量始终相对于自己的量尺，价格保持独立的读数范围。
  const prices=data.stock?.startsWith('v')?data.series.slice(1):data.series;
  if (prices.length<3) return;
  const [high,low,close]=prices.slice(-3);
  const open=prices.length>3?prices[0]:null;
  const {x,y,step}=drawAxes(pen,data,prices.flatMap(entry=>entry.values),data.categories,false);
  const volume=data.stock?.startsWith('v')?data.series[0].values:null;
  const max=Math.max(1,...(volume||[]));
  if (volume) volume.forEach((value,index)=>{
    const height=area.h*.7*Math.max(0,value??0)/max;
    pen.fillStyle='#d9eaf3'; pen.fillRect(x(index)-step*.32,area.y+area.h-height,step*.64,height);
  });
  data.categories.forEach((_,index)=>{
    const h=high.values[index],l=low.values[index],c=close.values[index],o=open?.values[index];
    if (![h,l,c].every(Number.isFinite)) return;
    const at=x(index);
    pen.strokeStyle='#303030'; pen.lineWidth=1.5; pen.beginPath(); pen.moveTo(at,y(h)); pen.lineTo(at,y(l)); pen.stroke();
    if (o==null) {
      pen.beginPath(); pen.moveTo(at-8,y(c)); pen.lineTo(at+8,y(c)); pen.stroke();
    } else {
      pen.fillStyle=c>=o?'#fff':'#303030';
      const top=Math.min(y(c),y(o)),height=Math.max(1,Math.abs(y(c)-y(o)));
      pen.fillRect(at-8,top,16,height); pen.strokeRect(at-8,top,16,height);
    }
  });
}

/**
 * @brief 绘制投影曲面或俯视等值图。
 * @param {CanvasRenderingContext2D} pen 图表画布。
 * @param {object} data 已检查的数据模型。
 */
function surface(pen,data) {
  /// 按不同系列深度投影网格，俯视图保留每个网格面的相对数值。
  const numbers=data.series.flatMap(entry=>entry.values).filter(Number.isFinite);
  const low=Math.min(0,...numbers),high=Math.max(1,...numbers);
  const rowCount=data.series.length,columns=data.categories.length;
  const point=(row,col)=>{
    const depth=row/Math.max(1,rowCount-1),gap=col/Math.max(1,columns-1);
    const ratio=((data.series[row].values[col]??0)-low)/(high-low);
    return data.contour?[54+gap*454,58+depth*192,ratio]:[72+gap*360+depth*65,245-depth*67-ratio*126,ratio];
  };
  for (let r=rowCount-2;r>=0;r--) for (let col=0;col<columns-1;col++) {
    const polygon=[point(r,col),point(r,col+1),point(r+1,col+1),point(r+1,col)];
    const average=polygon.reduce((sum,next)=>sum+next[2],0)/4;
    pen.beginPath(); polygon.forEach(([x,y],i)=>i?pen.lineTo(x,y):pen.moveTo(x,y)); pen.closePath();
    pen.strokeStyle='#365164'; pen.lineWidth=.8;
    if (!data.wireframe) { pen.fillStyle=chartColor(data,Math.min(4,Math.floor(average*5))); pen.fill(); }
    pen.stroke();
  }
}

/**
 * @brief 绘制分别归属主次坐标轴的柱形、折线和面积系列。
 * @param {CanvasRenderingContext2D} pen 图表画布。
 * @param {object} data 已检查的数据模型。
 */
function combo(pen,data) {
  /// 两个量尺共享类别位置，并在右侧呈现次坐标刻度。
  const first=data.series.filter(entry=>!entry.secondAxis);
  const second=data.series.filter(entry=>entry.secondAxis);
  const main=drawAxes(pen,data,(first.length?first:second).flatMap(entry=>entry.values),data.categories);
  const secondary=second.flatMap(entry=>entry.values).filter(Number.isFinite);
  const low=Math.min(0,...secondary),high=Math.max(1,...secondary);
  const other=value=>area.y+area.h*(1-(value-low)/(high-low));
  if (second.length&&first.length) {
    pen.textAlign='left';
    for (let i=0;i<=4;i++) pen.fillText(number(low+(high-low)*i/4),area.x+area.w+3,area.y+area.h*(1-i/4)+4);
  }
  const bars=data.series.filter(entry=>entry.chartType==='column');
  const thickness=main.step*.66/Math.max(1,bars.length);
  const base=[[],[]];
  ['area','column','line'].forEach(kind=>data.series.forEach((entry,index)=>{
    if (entry.chartType!==kind) return;
    const y=entry.secondAxis&&first.length?other:main.y;
    pen.fillStyle=chartColor(data,index); pen.strokeStyle=chartColor(data,index);
    if (kind==='column') {
      entry.values.forEach((value,row)=>{
        if (value==null) return;
        pen.fillRect(main.x(row)-main.step*.33+bars.indexOf(entry)*thickness,Math.min(y(0),y(value)),thickness-1,Math.abs(y(value)-y(0)));
      });
      return;
    }
    const baseline=base[entry.secondAxis?1:0];
    const path=entry.values.map((value,row)=>[main.x(row),y((value??0)+(kind==='area'?baseline[row]||0:0))]);
    pen.beginPath(); path.forEach(([x,height],i)=>i?pen.lineTo(x,height):pen.moveTo(x,height));
    if (kind==='area') {
      path.slice().reverse().forEach(([x],i)=>pen.lineTo(x,y(baseline[path.length-i-1]||0)));
      pen.closePath(); pen.globalAlpha=.5; pen.fill(); pen.globalAlpha=1;
      entry.values.forEach((value,row)=>{ baseline[row]=(baseline[row]||0)+(value??0); });
    } else { pen.lineWidth=2; pen.stroke(); }
  }));
}

/** @brief 通过同一入口分配高级图库的绘制方式。 */
const renderers={waterfall,funnel,treemap:hierarchyChart,sunburst:hierarchyChart,histogram,pareto:histogram,boxWhisker,bubble,stock,surface,combo};

/**
 * @brief 绘制受支持的高级图表类型。
 * @param {CanvasRenderingContext2D} pen 图表画布。
 * @param {object} data 已检查的数据模型。
 * @returns {boolean} 是否由高级图表处理。
 */
export function drawAdvancedChart(pen,data) {
  /// 普通图表继续走原有绘图路径。
  if (!Object.hasOwn(renderers,data.type)) return false;
  renderers[data.type](pen,data);
  return true;
}
