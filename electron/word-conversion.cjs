/**
 * @file word-conversion.cjs
 * @brief 使用本机 Microsoft Word 的文件转换器处理离线旧文档和固定版式。
 */
const fs=require('node:fs/promises');
const os=require('node:os');
const path=require('node:path');
const {execFile}=require('node:child_process');
const {promisify}=require('node:util');

const execute=promisify(execFile);
/** @brief 本地导入格式和已知的 Word 保存编码。 */
const wordImportExtensions=new Set(['doc','rtf','odt','pdf']);
const wordSaveFormats=Object.freeze({docx:16,doc:0,rtf:6,odt:23,xps:18});

/** @brief 转换使用独立 Word 实例及内部暂存文件，避免接触前台文档。 */
const wordConversionScript=[
  '$ErrorActionPreference = "Stop"',
  '$word = $null',
  '$document = $null',
  '$owned = $false',
  '$no = $false',
  '$yes = $true',
  '$discard = 0',
  'try {',
  '  # @details 使用新的隐藏实例而且禁止打开文档时执行宏。',
  '  $word = New-Object -ComObject Word.Application',
  '  $owned = $word.Documents.Count -eq 0 -and -not $word.Visible',
  '  if (!$owned) { throw "Word conversion instance is occupied" }',
  '  $word.AutomationSecurity = 3',
  '  $word.DisplayAlerts = 0',
  '  $source = $env:WE_CONVERSION_SOURCE',
  '  $destination = $env:WE_CONVERSION_TARGET',
  '  [int]$format = $env:WE_CONVERSION_FORMAT',
  '  # @details 禁止加入最近列表；密码参数使受密码保护的输入直接返回错误。',
  '  $unavailable = "WordElectronConversionUnavailable"',
  '  $document = $word.Documents.Open([ref]$source,[ref]$no,[ref]$yes,[ref]$no,[ref]$unavailable)',
  '  if ($format -eq 18) {',
  '    # @details 使用固定版式导出器生成 XPS，保留文档的原生页设置。',
  '    $document.ExportAsFixedFormat($destination,18,$false,0,0,1,1,0,$false,$true,1,$true,$true,$false)',
  '  } else {',
  '    # @details 文档格式转换后写入独立目的路径。',
  '    $document.SaveAs2($destination,$format,$false,"",$false)',
  '  }',
  '} finally {',
  '  # @details 关闭由转换器拥有的 COM 文档，不保存中间输入文件。',
  '  if ($document) { $document.Close([ref]$discard) }',
  '  if ($owned) { $word.Quit([ref]$discard) }',
  '}',
].join('\r\n');
const invocation=Buffer.from(wordConversionScript,'utf16le').toString('base64');

/**
 * @brief 使用应用已读入的本地快照进行转换。
 * @param {Uint8Array} bytes 本地文件的字节或应用生成的 DOCX。
 * @param {string} sourceExtension 已验证的来源扩展名。
 * @param {string} targetExtension 已验证的保存扩展名。
 * @param {number} limit 输入及输出限制。
 * @returns {Promise<Buffer>} 转换后的文件字节。
 */
async function convertWordFile(bytes,sourceExtension,targetExtension,limit) {
  if (process.platform!=='win32') throw new Error('此文件转换需要 Windows 和本机 Microsoft Word。');
  if (!['docx',...wordImportExtensions].includes(sourceExtension)||!Object.hasOwn(wordSaveFormats,targetExtension)||
      !(bytes instanceof Uint8Array)||bytes.byteLength>limit) throw new Error('文件格式或大小超出转换范围。');
  /// 完整文件通过快照暂存，转换器无需重新读取源文件或接受任意路径。
  const directory=await fs.mkdtemp(path.join(os.tmpdir(),'word-electron-convert-'));
  const source=path.join(directory,'source.'+sourceExtension);
  const target=path.join(directory,'result.'+targetExtension);
  try {
    await fs.writeFile(source,bytes,{flag:'wx'});
    const powershell=path.join(process.env.SystemRoot||'C:\\Windows','System32','WindowsPowerShell','v1.0','powershell.exe');
    try {
      await execute(powershell,['-NoProfile','-NonInteractive','-EncodedCommand',invocation],{
        timeout:60000,windowsHide:true,maxBuffer:128*1024,
        env:{...process.env,WE_CONVERSION_SOURCE:source,WE_CONVERSION_TARGET:target,
          WE_CONVERSION_FORMAT:String(wordSaveFormats[targetExtension])},
      });
    } catch(error) {
      throw new Error('本机 Microsoft Word 无法转换此文件。请确认 Word 已安装且可以打开该文件。',{cause:error});
    }
    /// 大小复核发生在将输出写回用户指定位置之前。
    const stat=await fs.stat(target);
    if (!stat.isFile()||!stat.size||stat.size>limit) throw new Error('转换后的文档超过大小范围。');
    return await fs.readFile(target);
  } finally {
    /// 仅清除此调用创建并命名的文件，随后移除空目录。
    await fs.rm(source,{force:true}).catch(()=>{});
    await fs.rm(target,{force:true}).catch(()=>{});
    await fs.rmdir(directory).catch(()=>{});
  }
}

module.exports={convertWordFile,wordImportExtensions,wordSaveFormats};
