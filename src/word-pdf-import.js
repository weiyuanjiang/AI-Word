/**
 * @file word-pdf-import.js
 * @brief 将本地 PDF 的文字层和扫描页作为可保存的编辑文档载入。
 */
import {makeDocument,paragraph} from './model.js';
import {openPdf} from './printing.js';

/**
 * @brief 将已解码的页面文字按实际行位置组合。
 * @param {object[]} items PDF 页的文字项。
 * @returns {string[]} 可在正文中编辑的段落。
 */
function pdfLines(items) {
  const lines=[];
  let text='',baseline=null,end=null;
  for(const item of items) {
    if(typeof item.str!=='string'||!item.transform) continue;
    const [,,,,x,y]=item.transform;
    /// 使用文字行基线和实际间距保留断行、词间距与中英文同排。
    if(baseline!==null&&Math.abs(y-baseline)>Math.max(2,item.height*.46)) {
      if(text.trim()) lines.push(text.trimEnd());
      text='';
      end=null;
    }
    if(text&&end!==null&&x-end>Math.max(1,item.height*.2)&&!/\s$/u.test(text)&&!/^\s/u.test(item.str)) text+=' ';
    text+=item.str;
    baseline=y;
    end=x+item.width;
    if(item.hasEOL) {
      if(text.trim()) lines.push(text.trimEnd());
      text='';
      end=null;
    }
  }
  if(text.trim()) lines.push(text.trimEnd());
  return lines;
}

/**
 * @brief 扫描页保留为可移动和缩放的页面图像。
 * @param {object} page PDF 页面。
 * @returns {Promise<object>} 作为正文段落插入的图像。
 */
async function scanPage(page) {
  const original=page.getViewport({scale:1});
  const viewport=page.getViewport({scale:Math.min(1.65,1200/Math.max(original.width,original.height))});
  const canvas=document.createElement('canvas');
  canvas.width=Math.ceil(viewport.width);
  canvas.height=Math.ceil(viewport.height);
  /// 保留没有文字层的页图，避免导入后只剩空白页。
  await page.render({canvas,canvasContext:canvas.getContext('2d'),viewport}).promise;
  const ratio=Math.min(1,500/canvas.width,665/canvas.height);
  return {type:'paragraph',content:[{type:'image',attrs:{src:canvas.toDataURL('image/jpeg',.92),
    width:Math.round(canvas.width*ratio),height:Math.round(canvas.height*ratio),alt:'PDF 扫描页'}}]};
}

/**
 * @brief 离线读取 PDF 并生成可以编辑的 Word 文档副本。
 * @param {Uint8Array} bytes 用户选中的本地文件。
 * @param {string} title 原文件标题。
 * @returns {Promise<object>} 正文及导入范围说明。
 */
export async function importWordPdf(bytes,title) {
  const loading=await openPdf(bytes);
  const blocks=[];
  let scans=0;
  try {
    const pdf=await loading.promise;
    if(pdf.numPages>150) throw new Error('PDF 导入支持最多 150 页。');
    for(let index=1;index<=pdf.numPages;index++) {
      const page=await pdf.getPage(index);
      const lines=pdfLines((await page.getTextContent()).items);
      /// 沿用编辑器自己的分页节点，保存后的 Word 文档能继续分页编辑。
      if(index>1) blocks.push({type:'pageBreak',attrs:{kind:'page'}});
      if(lines.length) blocks.push(...lines.map(line=>paragraph(line)));
      else { blocks.push(await scanPage(page)); scans++; }
      page.cleanup();
    }
  } finally {
    /// 解析完成后释放工作线程、页面缓存和 PDF 字节。
    await loading.destroy();
  }
  const document=makeDocument(title,blocks.length?blocks:[paragraph()]);
  document.warnings=['PDF 文字按页面重新排版'+(scans?'，'+scans+' 个扫描页以图片保留':'')];
  return document;
}
