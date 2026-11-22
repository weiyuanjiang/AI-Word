/**
 * @file word-equations.js
 * @brief 保存、显示及编辑 Word 文档中的原生 Office Math 公式。
 */
import { W, StrictW, attr, child, children, elements, esc } from './word-xml.js';

/** @brief Office Math 与 XML 的命名空间。 */
const mathNS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const strictMathNS = 'http://purl.oclc.org/ooxml/officeDocument/math';
const xmlNS = 'http://www.w3.org/XML/1998/namespace';
const supportedNamespaces = new Map([[mathNS,'m'],[strictMathNS,'m'],[W,'w'],[StrictW,'w'],[xmlNS,'xml']]);
const maxLinear = 4096;
const maxOfficeMath = 262144;

/**
 * @brief 使用安全的名称与文本重新编码 Office Math 子树。
 * @param {Element} node 文档公式元素。
 * @param {number} depth 当前层级。
 * @returns {string} 带有标准前缀的公式 XML 片段。
 */
function mathXml(node, depth = 0) {
  /// 限定公式与文字属性的命名空间，避免把外部引用带入文档。
  const prefix = supportedNamespaces.get(node.namespaceURI);
  if (!prefix || prefix === 'xml' || depth > 40) return '';
  const tag = prefix + ':' + node.localName;
  const attributes = Array.from(node.attributes).map(attribute => {
    /// 原生命名空间属性在转换严格格式时也采用兼容前缀。
    const namespace = supportedNamespaces.get(attribute.namespaceURI);
    return namespace ? ' ' + namespace + ':' + attribute.localName + '="' + esc(attribute.value) + '"' : '';
  }).join('');
  const content = node.localName === 't' ? esc(node.textContent) : elements(node).map(item => mathXml(item,depth+1)).join('');
  return '<' + tag + attributes + (content ? '>' + content + '</' + tag + '>' : '/>');
}

/**
 * @brief 在公式根节点声明标准命名空间。
 * @param {string} body 公式子元素。
 * @param {boolean} display 是否使用独立的公式段落。
 * @returns {string} 可独立解析的原生片段。
 */
function mathRoot(body, display) {
  /// 显示公式在段落中通过 oMathPara 容器保持居中与高度。
  const namespace = ' xmlns:m="' + mathNS + '" xmlns:w="' + W + '"';
  return display ? '<m:oMathPara' + namespace + '><m:oMath>' + body + '</m:oMath></m:oMathPara>' :
    '<m:oMath' + namespace + '>' + body + '</m:oMath>';
}

/**
 * @brief 解析线性公式并生成标准分式、上下标、根式、括号和矩阵。
 * @param {string} source 输入的数学表达式。
 * @param {boolean} display 是否独立显示。
 * @returns {string} 兼容 Word 的公式 XML。
 * @throws {Error} 表达式为空、结构不平衡或超过长度。
 */
export function createOfficeMath(source, display = false) {
  const text = String(source || '').trim();
  if (!text || text.length > maxLinear) throw new Error('请输入 1 到 4096 个字符的公式。');
  /// 全角运算符与常见输入形式使用同一套解析规则，中文和希腊文本仍保留。
  const tokens = text.match(/sqrt(?=\s*\()|root(?=\s*\()|frac(?=\s*\()|matrix(?=\s*\()|abs(?=\s*\()|integral(?=\s*\()|sum(?=\s*\()|\d+(?:\.\d+)?|[^\s]/gu) || [];
  let index = 0;
  let depth = 0;
  const run = value => '<m:r><m:t xml:space="preserve">' + esc(value) + '</m:t></m:r>';
  const element = (name,value) => '<m:' + name + '>' + value + '</m:' + name + '>';
  const value = (name,content) => '<m:' + name + ' m:val="' + esc(content) + '"/>';
  const operand = (name,content) => element(name,content || run('□'));
  const take = token => tokens[index] === token && Boolean(++index);

  /** @brief 括号容器在专业模式下随内容等比例拉伸。 */
  function delimiter(body, left, right) {
    /// 保存起止字符，使矩阵、绝对值和分组可以在 Word 中继续编辑。
    return element('d',element('dPr',value('begChr',left)+value('endChr',right))+operand('e',body));
  }

  /** @brief 读取命名结构的参数和矩阵单元格。 */
  function structure(name) {
    /// 使用逗号分隔同一行的参数，分号开始新的矩阵行。
    const rows = [[]];
    do {
      rows.at(-1).push(row(new Set([',',';',')'])));
      if (take(')')) break;
      if (take(';') && name === 'matrix') rows.push([]);
      else if (!take(',')) throw new Error('请补齐公式的右括号或参数分隔符。');
    } while (index <= tokens.length);
    const [first, second, third] = rows[0];
    const count = rows[0].length;
    if (name === 'matrix') {
      /// 等宽矩阵结构按最长行补空单元格，生成可编辑的原生矩阵。
      const columns = Math.max(...rows.map(line=>line.length));
      if (columns > 20 || rows.length > 20) throw new Error('矩阵最多为 20 行、20 列。');
      return delimiter(element('m',rows.map(line=>element('mr',Array.from({length:columns},(_,i)=>operand('e',line[i])).join(''))).join('')),'[',']');
    }
    if (name === 'abs' && count === 1) return delimiter(first,'|','|');
    if (name === 'frac' && count === 2) return element('f',operand('num',first)+operand('den',second));
    if (name === 'sqrt' && count === 1) return element('rad',element('radPr',value('degHide',1))+'<m:deg/>'+operand('e',first));
    if (name === 'root' && count === 2) return element('rad',operand('deg',first)+operand('e',second));
    if (['sum','integral'].includes(name) && count === 3) {
      /// 上下限与表达式作为大型运算符的三个参数写入。
      return element('nary',element('naryPr',value('chr',name==='sum'?'∑':'∫'))+operand('sub',first)+operand('sup',second)+operand('e',third));
    }
    throw new Error('请检查公式结构的参数数量。');
  }

  /** @brief 读取独立符号、分组和命名结构。 */
  function atom() {
    const token = tokens[index++];
    if (!token || '^_/,;)]}'.includes(token)) throw new Error('请补齐公式结构中的表达式。');
    /// 递归层数限制涵盖由文档剪贴板导入的大表达式。
    if (++depth > 24) throw new Error('公式嵌套过深。');
    let body;
    if (['(','[','{'].includes(token)) {
      const right = {'(':')','[':']','{':'}'}[token];
      const content = row(new Set([right]));
      if (!take(right)) throw new Error('请补齐公式的成对括号。');
      body = token==='{' ? content : delimiter(content,token,right);
    } else {
      /// 函数名只在与左括号相邻时构成结构；普通字母继续作为数学变量。
      body = token.length>1 && /^[a-z]+$/i.test(token) && take('(') ? structure(token) : run(token);
    }
    depth--;
    return body;
  }

  /** @brief 将紧跟底数的上下标组合为原生 Word 结构。 */
  function scripted() {
    const base = atom();
    const scripts = {};
    /// 按输入顺序读取脚标，组合结构按 OMML 规定先写下标。
    while (['^','_'].includes(tokens[index])) {
      const key = tokens[index++];
      if (scripts[key]) throw new Error('请使用括号分组多层上下标。');
      scripts[key] = atom();
    }
    if (!scripts._ && !scripts['^']) return base;
    const kind = scripts._ ? (scripts['^']?'sSubSup':'sSub') : 'sSup';
    return element(kind,operand('e',base)+(scripts._?operand('sub',scripts._):'')+(scripts['^']?operand('sup',scripts['^']):''));
  }

  /** @brief 读取一行表达式，保证除法优先于相邻的加减符号。 */
  function row(stops) {
    let content = '';
    while (index < tokens.length && !stops.has(tokens[index])) {
      /// 支持 a/b 与 (a+b)/(c+d) 两种输入；乘号和比较符号仍是独立数学字符。
      let term = scripted();
      while (take('/')) term = element('f',operand('num',term)+operand('den',scripted()));
      content += term;
    }
    return content;
  }

  const xml = mathRoot(row(new Set()),display);
  if (xml.length > maxOfficeMath) throw new Error('公式部件超出文档允许的大小。');
  return xml;
}

/**
 * @brief 将 OMML 树转换为可搜索、可再次编辑的线性文本。
 * @param {Element} node 当前公式元素。
 * @returns {string} 包含必要分组符号的线性表达式。
 */
function linearMath(node) {
  const read = name => child(node,name) ? linearMath(child(node,name)) : '';
  const delimiter = child(node,'dPr');
  const args = elements(node).filter(item=>!item.localName.endsWith('Pr'));
  /// 线性表达式保留结构参数；未知元素保留其正文并由原 XML 完整往返。
  switch (node.localName) {
    case 't': return node.textContent;
    case 'f': return 'frac(' + read('num') + ',' + read('den') + ')';
    case 'rad': return read('deg') ? 'root(' + read('deg') + ',' + read('e') + ')' : 'sqrt(' + read('e') + ')';
    case 'sSub': case 'sSup': case 'sSubSup':
      return read('e')+(child(node,'sub')?'_{'+read('sub')+'}':'')+(child(node,'sup')?'^{'+read('sup')+'}':'');
    case 'd': {
      const left = attr(child(delimiter,'begChr')) ?? '(';
      const right = attr(child(delimiter,'endChr')) ?? ')';
      const body = children(node,'e').map(linearMath).join(',');
      if (child(child(node,'e'),'m') && left==='[' && right===']') return body;
      if (left==='|' && right==='|') return 'abs(' + body + ')';
      return left + body + right;
    }
    case 'm': return 'matrix(' + children(node,'mr').map(row=>children(row,'e').map(linearMath).join(',')).join(';') + ')';
    case 'nary': return (attr(child(child(node,'naryPr'),'chr'))==='∑'?'sum':'integral')+
      '('+read('sub')+','+read('sup')+','+read('e')+')';
    default: return args.map(linearMath).join('');
  }
}

/**
 * @brief 将 Word 公式读取为单个可选择的文档节点。
 * @param {Element} node 原生 oMath 或 oMathPara。
 * @returns {object|null} 便携版公式节点及唯一本地 XML 表示。
 */
export function readWordEquation(node) {
  /// 保留完整的 OMML 子树，常见结构还能通过线性表达式编辑。
  if (!supportedNamespaces.get(node.namespaceURI) || node.outerHTML.length > maxOfficeMath) return null;
  const raw = mathXml(node);
  if (!raw) return null;
  const xml = raw.replace(/^<m:\w+/,root=>root+' xmlns:m="'+mathNS+'" xmlns:w="'+W+'"');
  return {type:'wordEquation',attrs:{xml,linear:linearMath(node).slice(0,maxLinear),display:node.localName==='oMathPara'}};
}

/**
 * @brief 验证保存在节点属性里的公式 XML 并返回结构树。
 * @param {string} xml OMML 文本。
 * @returns {Element|null} 已验证的根元素。
 */
export function equationRoot(xml) {
  /// 按根和命名空间校验剪贴板或现有文档载入的节点属性。
  if (typeof xml !== 'string' || xml.length > maxOfficeMath || /<!/i.test(xml)) return null;
  const node = new DOMParser().parseFromString(xml,'text/xml').documentElement;
  return node.namespaceURI===mathNS && ['oMath','oMathPara'].includes(node.localName) ? node : null;
}

/**
 * @brief 输出经过校验的原生 Word 公式。
 * @param {object} attrs 公式的文本和 XML 属性。
 * @returns {string} 可嵌入 WordprocessingML 的 OMML。
 */
export function writeWordEquation(attrs) {
  const root = equationRoot(attrs.xml);
  /// 编码时再次限定命名空间，跨文档复制后仍写出安全独立的片段。
  if (root) return readWordEquation(root)?.attrs.xml || '';
  try { return createOfficeMath(attrs.linear,attrs.display); }
  catch { return mathRoot('<m:r><m:t>'+esc(attrs.linear)+'</m:t></m:r>',attrs.display); }
}

/**
 * @brief 为屏幕和打印构造 MathML 节点。
 * @param {Element} node 当前 OMML 节点。
 * @returns {Array} ProseMirror 可序列化的 MathML 片段。
 */
export function mathSpec(node) {
  const read = name => child(node,name) ? mathSpec(child(node,name)) : ['mrow'];
  const body = () => elements(node).filter(item=>!item.localName.endsWith('Pr')).map(mathSpec);
  /// 对要对齐的公式结构使用 MathML 原生排版，而普通数学文字由字体决定样式。
  switch (node.localName) {
    case 't': {
      const content = node.textContent;
      return [/^[0-9.]+$/.test(content)?'mn':/^\p{L}+$/u.test(content)?'mi':'mo',content];
    }
    case 'f': return ['mfrac',read('num'),read('den')];
    case 'sSub': return ['msub',read('e'),read('sub')];
    case 'sSup': return ['msup',read('e'),read('sup')];
    case 'sSubSup': return ['msubsup',read('e'),read('sub'),read('sup')];
    case 'rad': return child(node,'deg')?.textContent ? ['mroot',read('e'),read('deg')] : ['msqrt',read('e')];
    case 'm': return ['mtable',...children(node,'mr').map(row=>['mtr',...children(row,'e').map(cell=>['mtd',mathSpec(cell)])])];
    case 'd': {
      const properties = child(node,'dPr');
      const separator = attr(child(properties,'sepChr')) ?? '|';
      const argumentsList = children(node,'e').flatMap((entry,index)=>index?[['mo',separator],mathSpec(entry)]:[mathSpec(entry)]);
      return ['mrow',['mo',{stretchy:'true'},attr(child(properties,'begChr')) ?? '('],...argumentsList,
        ['mo',{stretchy:'true'},attr(child(properties,'endChr')) ?? ')']];
    }
    case 'nary': return ['mrow',['munderover',['mo',attr(child(child(node,'naryPr'),'chr')) ?? '∫'],read('sub'),read('sup')],read('e')];
    default: return ['mrow',...body()];
  }
}
