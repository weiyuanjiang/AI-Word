/**
 * @file word-table-formulas.js
 * @brief 读取表格坐标并求值 Word 的本地计算域。
 */
import { TableMap } from '@tiptap/pm/tables';

/** @brief 单元格公式标识，区别于正文中的其他域指令。 */
export const isWordTableFormula = instruction => /^\s*=/.test(String(instruction || ''));
const columnName = /^[A-Z]{1,3}([1-9]\d{0,3})$/;
const precedence = {'=':1,'<>':1,'<':1,'>':1,'<=':1,'>=':1,'+':2,'-':2,'*':3,'/':3,'^':4};

/**
 * @brief 获取正文位置所在的表格和当前单元格坐标。
 * @param {import('@tiptap/pm/model').Node} doc 文档。
 * @param {number} position 段落中或计算域起始的位置。
 * @returns {object|null} 表格地图和当前单元格。
 */
export function wordTableFormulaContext(doc,position) {
  const resolved=doc.resolve(position);
  let cellDepth=0;
  /// 嵌套表格优先使用最近的一层表格和单元格。
  for(let depth=resolved.depth;depth>0;depth--) {
    const node=resolved.node(depth);
    if(!cellDepth && ['cell','header_cell'].includes(node.type.spec.tableRole)) cellDepth=depth;
    if(node.type.spec.tableRole==='table' && cellDepth) {
      const tableStart=resolved.start(depth);
      const offset=resolved.before(cellDepth)-tableStart;
      const map=TableMap.get(node);
      return {table:node,map,offset,...map.findCell(offset)};
    }
  }
  return null;
}

/**
 * @brief 按 Excel 式 A1 坐标解码 Word 单元格引用。
 * @param {string} address 单元格名。
 * @returns {{row:number,col:number}} 从零开始的表格坐标。
 */
function addressOf(address) {
  /// 列字母通过二十六进制前缀展开，例如 AA 对应第 27 列。
  const match=columnName.exec(address);
  if(!match) throw new Error('无效的单元格引用');
  const letters=address.slice(0,-match[1].length);
  let col=0;
  for(const letter of letters) col=col*26+letter.charCodeAt(0)-64;
  return {row:Number(match[1])-1,col:col-1};
}

/**
 * @brief 解析表格值，在单次求值中保留合并单元格与循环引用信息。
 * @param {object} context 表格地图。
 * @param {Set<number>} stack 正在计算的单元格偏移量。
 * @returns {Function} 以坐标矩形读取数值的函数。
 */
function rangeReader(context,stack) {
  const {map,table}=context;
  return (top,left,bottom,right)=>{
    /// 合并后的同一格在地图中可能重复出现，汇总时只取一次。
    if(top<0||left<0||bottom>map.height||right>map.width) throw new Error('引用超出表格范围');
    const offsets=new Set();
    for(let row=top;row<bottom;row++) for(let col=left;col<right;col++) offsets.add(map.map[row*map.width+col]);
    offsets.delete(context.offset);
    const values=[];
    for(const offset of offsets) {
      const cell=table.nodeAt(offset);
      if(!cell) continue;
      let nested=null;
      let text='';
      /// 遇到计算域时重新求值，使 F9 更新跨单元格依赖。
      cell.descendants(node=>{
        if(node.type.name==='wordField'&&isWordTableFormula(node.attrs.instruction)) nested=node.attrs.instruction;
        else if(node.isText) text+=node.text;
      });
      if(nested) {
        if(stack.has(offset)) throw new Error('公式存在循环引用');
        const target={...context,offset,...map.findCell(offset)};
        stack.add(offset);
        try { values.push(evaluateTableExpression(tableInstruction(nested).expression,target,stack)); }
        finally { stack.delete(offset); }
      } else {
        /// 数字分隔符、百分数与普通小数遵循当前表格的显示值。
        const normalized=text.trim().replace(/[,，\s]/g,'');
        const percent=normalized.endsWith('%');
        if(/^[-+]?\d+(?:\.\d+)?%?$/.test(normalized)) values.push(Number(normalized.replace('%',''))/(percent?100:1));
      }
    }
    return values;
  };
}

/**
 * @brief 去除 Word 数字格式开关，保留输入表达式。
 * @param {string} instruction 完整的原生计算域指令。
 * @returns {{expression:string,format:string}} 表达式和数字格式。
 */
function tableInstruction(instruction) {
  /// 当前格式开关与公式主体分开解析，原指令本身按原样保存。
  const match=/^\s*=\s*([^\\]+?)(?:\s+\\#\s+(?:"([^"]*)"|(\S+)))?\s*$/u.exec(instruction);
  if(!match||match[1].length>1024) throw new Error('表格公式格式无效');
  return {expression:match[1],format:match[2]||match[3]||''};
}

/**
 * @brief 计算含引用、四则运算及常用 Word 函数的表达式。
 * @param {string} expression 不含数字格式开关的公式。
 * @param {object} context 表格坐标。
 * @param {Set<number>} stack 当前依赖路径。
 * @returns {number} 公式结果。
 */
function evaluateTableExpression(expression,context,stack) {
  /// 每个符号均被词法扫描覆盖，公式执行过程中无 JavaScript 求值。
  const lexer=/\s*(\d+(?:\.\d*)?|\.\d+|[A-Z]+[0-9]*|<=|>=|<>|[-+*/^=<>(),:;%])/igy;
  const tokens=[];
  while(lexer.lastIndex<expression.length) {
    const hit=lexer.exec(expression);
    if(!hit) throw new Error('公式包含无法识别的字符');
    tokens.push(hit[1].toUpperCase());
  }
  const readRange=rangeReader(context,stack);
  let cursor=0;
  let depth=0;
  const take=token=>tokens[cursor]===token&&Boolean(++cursor);
  const scalar=value=>Array.isArray(value)?(value[0]??0):value;

  /** @brief 调用 Word 的本地表格汇总及数值函数。 */
  function call(name,args) {
    const numbers=args.flat();
    const sum=numbers.reduce((total,x)=>total+x,0);
    const first=scalar(args[0]??0),second=scalar(args[1]??0);
    /// 空范围和缺失参数使用 Word 表格中的数值零表示。
    switch(name) {
      case 'SUM': return sum;
      case 'AVERAGE': return sum/numbers.length;
      case 'PRODUCT': return numbers.reduce((total,x)=>total*x,1);
      case 'COUNT': return numbers.length;
      case 'MIN': return Math.min(...numbers);
      case 'MAX': return Math.max(...numbers);
      case 'ABS': return Math.abs(first);
      case 'INT': return Math.floor(first);
      case 'MOD': return first%second;
      case 'ROUND': {
        const scale=10**Math.max(-15,Math.min(15,Math.trunc(second)));
        return Math.round(first*scale)/scale;
      }
      case 'IF': return first?second:scalar(args[2]??0);
      case 'AND': return Number(numbers.every(Boolean));
      case 'OR': return Number(numbers.some(Boolean));
      case 'NOT': return Number(!first);
      default: throw new Error('当前公式函数超出可计算范围');
    }
  }

  /** @brief 读取数字、括号、方向引用、单元格或函数参数。 */
  function primary() {
    const token=tokens[cursor++];
    if(++depth>40 || !token) throw new Error('公式括号或参数无效');
    let value;
    if(token==='(') {
      value=binary(1);
      if(!take(')')) throw new Error('公式缺少右括号');
    } else if(token==='-'||token==='+') {
      value=scalar(primary())*(token==='-'?-1:1);
    } else if(/^\d|\./.test(token)) {
      value=Number(token);
      if(take('%')) value/=100;
    } else if(take('(')) {
      const args=[];
      /// Word 可使用逗号或分号分隔同一函数的参数。
      if(!take(')')) {
        do { args.push(binary(1)); } while(take(',')||take(';'));
        if(!take(')')) throw new Error('公式函数缺少右括号');
      }
      value=call(token,args);
    } else if(['ABOVE','BELOW','LEFT','RIGHT'].includes(token)) {
      const {top,left,bottom,right,map}=context;
      const positions={ABOVE:[0,left,top,left+1],BELOW:[bottom,left,map.height,left+1],
        LEFT:[top,0,top+1,left],RIGHT:[top,right,top+1,map.width]};
      value=readRange(...positions[token]);
    } else if(token==='TRUE'||token==='FALSE') {
      value=Number(token==='TRUE');
    } else {
      const first=addressOf(token);
      const last=take(':')?addressOf(tokens[cursor++]||''):first;
      value=readRange(Math.min(first.row,last.row),Math.min(first.col,last.col),
        Math.max(first.row,last.row)+1,Math.max(first.col,last.col)+1);
      if(first===last) value=scalar(value);
    }
    depth--;
    return value;
  }

  /** @brief 用运算优先级连接表达式的各个操作数。 */
  function binary(minimum) {
    let result=primary();
    while(precedence[tokens[cursor]]>=minimum) {
      /// 指数按右结合处理，其余运算按左结合处理。
      const operator=tokens[cursor++];
      const level=precedence[operator];
      const a=scalar(result),b=scalar(binary(level+(operator==='^'?0:1)));
      const calculate={'+':()=>a+b,'-':()=>a-b,'*':()=>a*b,'/':()=>a/b,'^':()=>a**b,
        '=':()=>Number(a===b),'<>':()=>Number(a!==b),'<':()=>Number(a<b),'>':()=>Number(a>b),
        '<=':()=>Number(a<=b),'>=':()=>Number(a>=b)};
      result=calculate[operator]();
    }
    return result;
  }

  const result=scalar(binary(1));
  if(cursor!==tokens.length || !Number.isFinite(result)) throw new Error('公式结果无效');
  return result;
}

/**
 * @brief 计算当前表格计算域，并应用常见的 Word 数字格式。
 * @param {import('@tiptap/pm/model').Node} doc 文档。
 * @param {number} position 计算域位置。
 * @param {string} instruction 原生域指令。
 * @returns {string|null} 可显示的值，失败时返回空。
 */
export function evaluateWordTableFormula(doc,position,instruction) {
  const context=wordTableFormulaContext(doc,position);
  if(!context) return null;
  try {
    /// 普通数值、千分位、固定小数位和百分比对应 Word 常用数字图片格式。
    const {expression,format}=tableInstruction(instruction);
    const number=evaluateTableExpression(expression,context,new Set([context.offset]));
    if(!format) return String(Number(number.toPrecision(14)));
    const digits=Math.min(15,(format.split('.')[1]?.match(/[0#]/g)||[]).length);
    const percent=format.endsWith('%');
    return (number*(percent?100:1)).toLocaleString('en-US',{useGrouping:format.includes(','),
      minimumFractionDigits:digits,maximumFractionDigits:digits})+(percent?'%':'');
  } catch {
    /// 无效引用由界面提示，文档已有的缓存结果可以继续展示。
    return null;
  }
}
