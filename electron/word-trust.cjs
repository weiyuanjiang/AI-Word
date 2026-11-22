/** @file word-trust.cjs
 *  @brief 实现便携版的文档信任、来源判定和文件阻止策略。
 */
const path=require('node:path').win32;
const {createHash}=require('node:crypto');

/** @brief 便携版支持的信任中心选项和文件类型。 */
const baseWordTrust={
  protectInternet:true,protectUnsafeLocations:true,protectOutlook:true,
  disableLocations:false,networkLocations:false,disableDocuments:false,networkDocuments:true,
  macroNotice:'notify',messageBar:'show',policyTips:true,logging:false,
  fileMode:'readonly',fileBlocks:{modern:{open:false,save:false},text:{open:false,save:false}},
  warnMarkup:false,printHiddenMarkup:true,removePersonalInfo:false,
  linkProtocol:{'http:':true,'https:':true,'mailto:':true},locations:[],
};

/**
 * @brief 规范 Windows 绝对路径，用于目录边界和文档指纹比较。
 * @param {unknown} input 文件或目录路径。
 * @returns {string} 已规范化的绝对路径，路径无效时为空。
 */
function trustPath(input) {
  /// 标准化普通驱动器及 UNC 路径，拒绝设备和任意 NT 命名空间路径。
  if (typeof input!=='string'||input.length>2048||/[\x00-\x1f<>"|?*]/.test(input)) return '';
  const value=input.replaceAll('/','\\');
  if (!/^(?:[a-z]:\\|\\\\[^\\.][^\\]*\\[^\\]+)/i.test(value)||value.slice(2).includes(':')) return '';
  const canonical=path.normalize(value);
  return canonical===path.parse(canonical).root?canonical:canonical.replace(/\\+$/,'');
}

/**
 * @brief 判断给定路径是否属于远程共享。
 * @param {string} input 已规范的路径。
 * @returns {boolean} UNC 共享路径标记。
 */
function networkPath(input) {
  /// UNC 根目录以两个反斜线起始。
  return input.startsWith('\\\\');
}

/**
 * @brief 读取用户设置并补齐缺失字段，兼容旧版本的受保护视图选项。
 * @param {object} [input] 已保存或即将保存的信任中心数据。
 * @param {boolean} [legacyInternet=true] 旧版 Internet 保护设置。
 * @returns {object} 应用策略的规范副本。
 */
function normalizeWordTrust(input={},legacyInternet=true) {
  /// 字段采用白名单，配置文件和 IPC 都使用相同的默认值。
  const source=input&&typeof input==='object'?input:{};
  const policy={...baseWordTrust,protectInternet:legacyInternet!==false};
  const keys=Object.keys(policy).filter(key=>typeof policy[key]==='boolean');
  for (const key of keys) if (typeof source[key]==='boolean') policy[key]=source[key];
  policy.macroNotice=source.macroNotice==='silent'?'silent':'notify';
  policy.messageBar=source.messageBar==='never'?'never':'show';
  policy.fileMode=['block','readonly','editable'].includes(source.fileMode)?source.fileMode:'readonly';
  policy.fileBlocks=Object.fromEntries(Object.keys(baseWordTrust.fileBlocks).map(type=>[type,{
    open:source.fileBlocks?.[type]?.open===true,save:source.fileBlocks?.[type]?.save===true,
  }]));
  policy.linkProtocol=Object.fromEntries(Object.entries(baseWordTrust.linkProtocol).map(([protocol,enabled])=>[
    protocol,typeof source.linkProtocol?.[protocol]==='boolean'?source.linkProtocol[protocol]:enabled,
  ]));
  const known=new Set();
  policy.locations=[];
  for (const entry of Array.isArray(source.locations)?source.locations.slice(0,128):[]) {
    /// 每个目录只出现一次，描述和修改日期均限制在合理范围内。
    const folder=trustPath(entry?.path);
    if (!folder||known.has(folder.toLowerCase())) continue;
    known.add(folder.toLowerCase());
    policy.locations.push({
      path:folder,subfolders:entry.subfolders===true,description:String(entry.description||'').slice(0,255),
      updated:/^\d{4}-\d{2}-\d{2}T/.test(entry.updated||'')?entry.updated.slice(0,32):null,
    });
  }
  return policy;
}

/**
 * @brief 将应用支持的扩展名对应到文件阻止列表。
 * @param {string} filename 文档路径。
 * @returns {string} 文件阻止分组。
 */
function wordFileType(filename) {
  /// DOCX 和 DOCM 共用 Word 2007 及以后格式，纯文本单独处理。
  return /\.txt$/i.test(filename)?'text':'modern';
}

/**
 * @brief 为文件路径及字节生成可复查的信任指纹。
 * @param {string} filename 文档的最终文件系统路径。
 * @param {Uint8Array} bytes 读取到的文档内容。
 * @returns {{key:string,digest:string}} 文档的路径及内容标识。
 */
function wordTrustFingerprint(filename,bytes) {
  /// 改名、替换内容或修改连接位置后的文件重新判定来源。
  return {key:trustPath(filename).toLowerCase(),digest:createHash('sha256').update(bytes).digest('hex')};
}

/**
 * @brief 识别文件的受信任目录、网络、Internet 和 Outlook 来源。
 * @param {object} policy 已规范的信任中心策略。
 * @param {string} filename 用户选择的原始文件路径。
 * @param {string} real 文件经文件系统解析后的最终路径。
 * @param {number} zone Windows 来源区域。
 * @param {object} fingerprint 文档实际字节的指纹。
 * @param {object[]} records 已明确受信任的文档。
 * @returns {{reason:string,locked:boolean,fingerprint:object}|null} 受保护视图信息。
 */
function wordOpenProtection(policy,filename,real,zone,fingerprint,records) {
  /// 文件类型限制优先于历史信任或目录规则。
  if (policy.fileBlocks[wordFileType(filename)].open) {
    if (policy.fileMode==='block') throw new Error('信任中心的文件阻止设置禁止打开此文件类型。');
    return {reason:'fileBlock',locked:policy.fileMode==='readonly',fingerprint};
  }
  const original=trustPath(filename).toLowerCase(),canonical=trustPath(real).toLowerCase();
  const remote=networkPath(original)||networkPath(canonical);
  const outlook=[original,canonical].some(value=>/\\(?:content\.outlook|microsoft\\outlook\\roamcache)\\/i.test(value));
  const unsafe=remote||zone===4||[original,canonical].some(value=>/\\(?:inetcache|temporary internet files)\\/i.test(value));
  /// 比较目录的规范路径和真实子目录边界，排除前缀碰撞。
  const locationTrusted=!policy.disableLocations&&(!remote||policy.networkLocations)&&policy.locations.some(entry=>{
    const folder=entry.path.toLowerCase();
    const directory=path.dirname(canonical);
    return directory===folder||entry.subfolders&&directory.startsWith(folder.endsWith('\\')?folder:folder+'\\');
  });
  const fileTrusted=fingerprint.key&&!policy.disableDocuments&&(!remote||policy.networkDocuments)&&records.some(item=>
    item?.key===fingerprint.key&&item.digest===fingerprint.digest);
  if (locationTrusted||fileTrusted) return null;
  const reason=outlook&&policy.protectOutlook?'outlook':zone>=3&&policy.protectInternet?'internet':
    unsafe&&policy.protectUnsafeLocations?'location':'';
  return reason?{reason,locked:false,fingerprint}:null;
}

/**
 * @brief 在保存和另存为入口执行文件类型阻止规则。
 * @param {object} policy 当前信任中心。
 * @param {string} filename 将要写入的文件。
 */
function assertWordTrustSave(policy,filename) {
  /// 在写入临时文件前拒绝被阻止的格式。
  if (policy.fileBlocks[wordFileType(filename)].save) throw new Error('信任中心的文件阻止设置禁止以此格式保存。');
}

module.exports={normalizeWordTrust,trustPath,networkPath,wordFileType,wordTrustFingerprint,wordOpenProtection,assertWordTrustSave};
