const fs = require('node:fs/promises');
const path = require('node:path');
const { spawn } = require('node:child_process');

const wordExecutable = ['root/Office16/WINWORD.EXE', 'Office16/WINWORD.EXE', 'Office15/WINWORD.EXE'];
const zoneStream = filename => `${filename}:Zone.Identifier`;
function wordZoneId(value) {
  if (!value) return -1;
  const encoding = value[0] === 0xff && value[1] === 0xfe ? 'utf16le' : 'utf8';
  return Number(value.toString(encoding).match(/^ZoneId[ \t]*=[ \t]*([0-4])[ \t]*\r?$/im)?.[1] ?? -1);
}

const wordZoneFromId = zone => Number.isInteger(zone) && zone >= 0 && zone <= 4 ? Buffer.from(`[ZoneTransfer]\r\nZoneId=${zone}\r\n`) : null;

async function readWordZone(filename) {
  if (process.platform !== 'win32' || !filename) return null;
  let stream;
  try { stream = await fs.open(zoneStream(filename), 'r'); }
  catch (error) {
    if (['ENOENT', 'ENOTDIR', 'EINVAL', 'ENOTSUP'].includes(error.code)) return null;
    throw error;
  }
  try {
    const data = Buffer.alloc(16384);
    const { bytesRead } = await stream.read(data);
    const contents = data.subarray(0, bytesRead);
    const zone = wordZoneId(contents);
    if (zone >= 0) return contents;
    return null;
  } finally { await stream.close(); }
}

function strongestWordZone(...values) {
  return values.reduce((strongest, value) => wordZoneId(value) > wordZoneId(strongest) ? value : strongest, null);
}

async function writeWordZone(filename, value) {
  if (value) await fs.writeFile(zoneStream(filename), value);
}

async function openInstalledWord(filename) {
  if (process.platform !== 'win32') throw new Error('此功能需要 Windows 版本的 Microsoft Word');
  const roots = [...new Set([process.env.ProgramW6432, process.env.ProgramFiles, process.env['ProgramFiles(x86)']].filter(Boolean))];
  let executable;
  for (const root of roots) {
    for (const relative of wordExecutable) {
      const candidate = path.join(root, 'Microsoft Office', relative);
      if ((await fs.stat(candidate).catch(() => null))?.isFile()) { executable = candidate; break; }
    }
    if (executable) break;
  }
  if (!executable) throw new Error('找不到本机安装的 Microsoft Word');
  if (!(await fs.stat(filename).catch(() => null))?.isFile()) throw new Error('找不到已保存的 Word 文档');
  await new Promise((resolve, reject) => {
    const word = spawn(executable, [filename], { detached: true, stdio: 'ignore', shell: false });
    word.once('error', reject);
    word.once('spawn', () => { word.unref(); resolve(); });
  });
}

module.exports = { openInstalledWord, readWordZone, strongestWordZone, wordZoneId, wordZoneFromId, writeWordZone };
