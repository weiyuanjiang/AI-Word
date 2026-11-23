/**
 * @file word-mail-rules.js
 * @brief 在本地预览和 Word 文件中共用邮件合并域指令。
 */

/** @brief 无附加参数的记录控制指令及带条件的指令。 */
const recordRules=new Set(['MERGEREC','MERGESEQ','NEXT']);
const conditionalRules=new Set(['IF','NEXTIF','SKIPIF']);
const operators=new Set(['=','<>','>','<','>=','<=']);

/**
 * @brief 生成包含一个收件人字段的条件合并指令。
 * @param {string} kind Word 域名称。
 * @param {object} values 比较列、运算符和两条分支内容。
 * @returns {string} 指令文字，包含供 DOCX 按结构写入的内嵌域。
 */
export function wordMailCondition(kind,values) {
  /// 引号保留地址、姓名和分支内的空格。
  const quote=text=>JSON.stringify(String(text||'').slice(0,1500));
  const compare=`{ MERGEFIELD ${quote(values.column)} } ${operators.has(values.operator)?values.operator:'='} ${quote(values.value)}`;
  return `${kind} ${compare}${kind==='IF'?` ${quote(values.yes)} ${quote(values.no)}`:''}`;
}

/**
 * @brief 从合并规则域指令中提取本地预览所需的参数。
 * @param {string} instruction Word 的域指令文字。
 * @returns {object|null} 可执行的离线邮件规则。
 */
export function wordMailRule(instruction) {
  /// 将引号内文字作为一个参数处理，保留普通域的默认行为。
  const fields=String(instruction||'').match(/"(?:[^"\\]|\\.)*"|[{}]|[^\s{}"]+/g)||[];
  const kind=fields.shift()?.toUpperCase();
  const value=token=>{
    if (!token?.startsWith('"')) return token||'';
    try { return JSON.parse(token); } catch { return token.slice(1,-1); }
  };
  if (recordRules.has(kind)) return {kind};
  if (conditionalRules.has(kind)&&fields[0]==='{'&&fields[1]?.toUpperCase()==='MERGEFIELD'&&fields[3]==='}'&&operators.has(fields[4])) {
    return {kind,column:value(fields[2]),operator:fields[4],value:value(fields[5]),yes:value(fields[6]),no:value(fields[7])};
  }
  if (kind==='SET'&&fields[0]) return {kind,bookmark:value(fields[0]),value:value(fields[1])};
  if (kind==='ASK'||kind==='FILLIN') {
    const offset=kind==='ASK'?1:0;
    const fallback=fields.indexOf('\\d');
    return {kind,bookmark:offset?value(fields[0]):'',question:value(fields[offset]),fallback:fallback<0?'':value(fields[fallback+1]),
      once:fields.includes('\\o')};
  }
  return null;
}

/**
 * @brief 比较当前收件人的字段值与规则中的条件。
 * @param {object} rule 规范化的条件规则。
 * @param {object} fields 活动收件人的字段。
 * @returns {boolean} 字段符合条件时为真。
 */
export function wordMailMatches(rule,fields) {
  /// 数字按数值比较，其他字段使用同一中文排序规则处理大小关系。
  const left=String(fields?.[rule.column]??''),right=rule.value;
  const order=left!==''&&right!==''&&Number.isFinite(Number(left))&&Number.isFinite(Number(right))
    ? Math.sign(Number(left)-Number(right)) : left.localeCompare(right,'zh-CN',{sensitivity:'base'});
  return ({'=':order===0,'<>':order!==0,'>':order>0,'<':order<0,'>=':order>=0,'<=':order<=0})[rule.operator];
}
