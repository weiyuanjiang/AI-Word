/**
 * @file word-thesaurus.cjs
 * @brief 查询 Windows 上已安装的本地 Word 同义词词库。
 */
const {execFile}=require('node:child_process');
const path=require('node:path');
const {promisify}=require('node:util');
const run=promisify(execFile);

/** @brief 词库服务使用查词内容以及已安装的对应校对语言。 */
const languages={'zh-cn':2052,'zh-tw':1028,'en-us':1033,'en-gb':2057,'ja-jp':1041,'fr-fr':1036,'de-de':1031};
const script=String.raw`
  $ErrorActionPreference = 'Stop'
  $ProgressPreference = 'SilentlyContinue'
  [Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
  $initial=@(Get-Process WINWORD -ErrorAction SilentlyContinue).Id
  $word=$null
  $info=$null
  try {
    $word=New-Object -ComObject Word.Application
    $property=[System.Reflection.BindingFlags]::GetProperty
    $info=$word.GetType().InvokeMember('SynonymInfo',$property,$null,$word,@($env:WORD_ELECTRON_THESAURUS_QUERY,[int]$env:WORD_ELECTRON_THESAURUS_LANGUAGE))
    $output=@(
      for ($index=1; $index -le [Math]::Min(24,$info.MeaningCount); $index++) {
        foreach ($entry in @($info.GetType().InvokeMember('SynonymList',$property,$null,$info,@([int]$index)))) {
          if ($entry -is [string] -and $entry.Trim()) { $entry.Trim() }
        }
      }
    )
    ConvertTo-Json -InputObject @($output | Select-Object -Unique -First 100) -Compress
  } finally {
    if ($info) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($info) }
    if ($word) {
      $newProcesses=@(Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.Id -notin $initial })
      if ($newProcesses.Count -eq 1 -and $word.Documents.Count -eq 0 -and !$word.Visible) {
        $save=0
        try { $word.Quit([ref]$save) } catch {}
      }
      [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
  }`;

/**
 * @brief 通过系统已安装的 Word 词库返回一个词语的同义词。
 * @param {string} text 用户确认的词语。
 * @param {string} language 当前文档的校对语言。
 * @returns {Promise<string[]|null>} 查询结果或本机词库不可用状态。
 */
async function readWordSynonyms(text,language) {
  /// 查询参数由独立环境变量传递，执行内容使用固定的脚本。
  const query=typeof text==='string'?text.trim():'';
  if (!query||query.length>80||/[\x00-\x1f]/.test(query)) return [];
  if (process.platform!=='win32') return null;
  const id=/^[a-z\s'-]+$/i.test(query)?1033:languages[String(language).toLowerCase()]||2052;
  const executable=path.join(process.env.SystemRoot||'C:\\Windows','System32','WindowsPowerShell','v1.0','powershell.exe');
  const command=Buffer.from(script,'utf16le').toString('base64');
  try {
    const {stdout}=await run(executable,['-NoLogo','-NoProfile','-NonInteractive','-EncodedCommand',command],{
      windowsHide:true,timeout:9000,maxBuffer:128*1024,encoding:'utf8',
      env:{...process.env,WORD_ELECTRON_THESAURUS_QUERY:query,WORD_ELECTRON_THESAURUS_LANGUAGE:String(id)},
    });
    /// 返回简单字符串数组，正文及其他用户文档始终由编辑器单独管理。
    const result=JSON.parse(stdout.trim().replace(/^\uFEFF/,''));
    return Array.isArray(result)?result.filter(item=>typeof item==='string'&&item.toLocaleLowerCase()!==query.toLocaleLowerCase()):[];
  } catch {
    return null;
  }
}

module.exports={readWordSynonyms};
