const { spawn } = require('node:child_process');
const { readFileSync } = require('node:fs');
const path = require('node:path');
const readline = require('node:readline');

const presetId=/^urn:microsoft\.com\/office\/officeart\/[a-z\d/_-]{1,150}$/i;
const hex=/^#[a-f\d]{6}$/i;
const shapeKinds=new Set(['rect','roundRect','ellipse','diamond']);

function checkedRequest(value) {
  if (!presetId.test(value?.layout)||!Array.isArray(value.nodes)||value.nodes.length<1||value.nodes.length>150) return null;
  const size=number=>typeof number==='number'&&Number.isFinite(number)&&number>=12&&number<=3200;
  if (!size(value.width)||!size(value.height)) return null;
  let textSize=0,level=-1;
  for (const node of value.nodes) {
    if (!Number.isInteger(node?.level)||node.level<0||node.level>20||node.level>level+1||typeof node.text!=='string'||node.text.length>32767) return null;
    level=node.level;
    textSize+=node.text.length;
  }
  if(textSize>120000) return null;
  return {
    layout:value.layout,color:presetId.test(value.color)?value.color:'',style:presetId.test(value.style)?value.style:'',
    reverse:value.reverse===true,width:value.width,height:value.height,
    nodes:value.nodes.map(node=>({level:node.level,text:node.text,assistant:node.assistant===true,
      fill:hex.test(node.fill)?node.fill:'',stroke:hex.test(node.stroke)?node.stroke:'',
      textFill:hex.test(node.textFill)?node.textFill:'',kind:shapeKinds.has(node.kind)?node.kind:'',
      orgLayout:[1,2,3,4].includes(node.orgLayout)?node.orgLayout:0,
      size:Math.max(-4,Math.min(4,Math.trunc(Number(node.size))||0)),
    })),
  };
}

function makeNativeSmartArt() {
  let worker, nextId=0, disabled=false;
  const pending=new Map();
  function stop() {
    worker?.stdin.end();
    worker=null;
    for(const ticket of pending.values()) {
      clearTimeout(ticket.timer);
      ticket.resolve(null);
    }
    pending.clear();
  }
  function start() {
    const script=readFileSync(path.join(__dirname,'smart-art-native.ps1'),'utf8');
    const encoded=Buffer.from(script,'utf16le').toString('base64');
    const process=spawn('powershell.exe',['-NoLogo','-NoProfile','-NonInteractive','-EncodedCommand',encoded],
      {windowsHide:true,stdio:['pipe','pipe','ignore']});
    worker=process;
    const lines=readline.createInterface({input:process.stdout,crlfDelay:Infinity});
    lines.on('line',line=>{
      if(line.length>24*1024*1024) return;
      let message;
      try {message=JSON.parse(line);} catch {return;}
      const ticket=pending.get(message.id);
      if(!ticket) return;
      pending.delete(message.id);
      clearTimeout(ticket.timer);
      if(message.error==='Isolated Word unavailable.'||/Invalid class string|类字符串无效/.test(message.error||'')) disabled=true;
      ticket.resolve(message.result?.xml?message.result:null);
    });
    process.stdin.on('error',()=>{if(worker===process) stop();});
    process.on('error',()=>{disabled=true;if(worker===process) stop();});
    process.on('close',()=>{lines.close();if(worker===process) stop();});
  }
  function render(request) {
    if(disabled||process.platform!=='win32'||pending.size>12) return null;
    const value=checkedRequest(request);
    if(!value) return null;
    if(!worker) start();
    const id=++nextId;
    return new Promise(resolve=>{
      const timer=setTimeout(()=>{pending.delete(id);resolve(null);},25000);
      pending.set(id,{resolve,timer});
      worker.stdin.write(JSON.stringify({id,...value})+'\n');
    });
  }
  return {render,stop};
}

module.exports={makeNativeSmartArt};
