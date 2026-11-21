const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const { execFile } = require('node:child_process');
const { promisify } = require('node:util');

const run = promisify(execFile);
const command = `
$ErrorActionPreference = 'Stop'
$word = $null
$document = $null
$owned = $false
$oldSecurity = $null
$source = $env:WORD_LAYOUT_SOURCE
$readOnly = $true
$no = $false
$discard = 0
try {
  $word = New-Object -ComObject Word.Application
  $owned = $word.Documents.Count -eq 0 -and -not $word.Visible
  if (!$owned) { throw 'Word is already in use by this automation instance.' }
  $oldSecurity = $word.AutomationSecurity
  $word.AutomationSecurity = 3
  $word.DisplayAlerts = 0
  $document = $word.Documents.Open([ref]$source,[ref]$no,[ref]$readOnly,[ref]$no)
  $document.Repaginate()
  $document.ExportAsFixedFormat($env:WORD_LAYOUT_PDF,17,$false,0,0,1,1,0,$false,$true,1,$true,$true,$false)
} finally {
  if ($document) { $document.Close([ref]$discard) }
  if ($owned) {
    if ($null -ne $oldSecurity) { $word.AutomationSecurity = $oldSecurity }
    $word.Quit([ref]$discard)
  }
}
`;
const encoded = Buffer.from(command,'utf16le').toString('base64');

async function readWordLayout(filename) {
  if (process.platform !== 'win32') throw new Error('原始版式需要本机安装 Microsoft Word。');
  const directory = await fs.mkdtemp(path.join(os.tmpdir(),'word-electron-layout-'));
  const output = path.join(directory,'layout.pdf');
  try {
    const system = process.env.SystemRoot || 'C:\\Windows';
    const powershell = path.join(system,'System32','WindowsPowerShell','v1.0','powershell.exe');
    try {
      await run(powershell,['-NoProfile','-NonInteractive','-EncodedCommand',encoded],{
        windowsHide:true,timeout:60000,maxBuffer:128*1024,
        env:{ ...process.env,WORD_LAYOUT_SOURCE:filename,WORD_LAYOUT_PDF:output },
      });
    } catch (error) {
      throw new Error('本机 Microsoft Word 无法生成原始版式。请确认文件可在 Word 中打开。',{cause:error});
    }
    const stat = await fs.stat(output);
    if (stat.size < 5 || stat.size > 80*1024*1024) throw new Error('原始版式超出预览大小范围。');
    const bytes = await fs.readFile(output);
    if (bytes.toString('ascii',0,5) !== '%PDF-') throw new Error('无法读取 Word 生成的原始版式。');
    return bytes;
  } finally {
    await fs.rm(output,{force:true}).catch(()=>{});
    await fs.rmdir(directory).catch(()=>{});
  }
}

module.exports = { readWordLayout };
