/**
 * @file word-design-files.js
 * @brief 读写用于设计图库的本地 Word 主题及样式模板部件。
 */
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { wordCustomTheme, wordDesignTheme } from './word-design.js';

/** @brief 主题管理器和样式模板使用 Open Packaging 的固定关系名称。 */
const packageNamespace='http://schemas.openxmlformats.org/package/2006';
const relationships='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const drawing='http://schemas.openxmlformats.org/drawingml/2006/main';

/**
 * @brief 从本地 THMX 文件取得 Word 可用的主题。
 * @param {ArrayBuffer|Uint8Array} bytes 用户选择的主题文件。
 * @returns {object} 带原生元素的当前主题。
 */
export function readThemeFile(bytes) {
  /// 只解包主题资源，限制体积并以管理器的标准位置为优先。
  const source=new Uint8Array(bytes);
  if (source.length>24*1024*1024) throw new Error('主题文件超出可读取的大小。');
  const parts=unzipSync(source,{filter:entry=>/^theme\/(?:theme\/)?theme1\.xml$/i.test(entry.name)&&entry.originalSize<=1024*1024});
  const main=parts['theme/theme/theme1.xml']||parts['theme/theme1.xml']||Object.values(parts)[0];
  const theme=main&&wordCustomTheme(strFromU8(main));
  if (!theme) throw new Error('所选文件中找不到可用的 Word 主题。');
  return theme;
}

/**
 * @brief 创建可由 Word 打开的主题文件。
 * @param {object} document 当前文档及其设计属性。
 * @returns {Uint8Array} 标准 THMX 主题包。
 */
export function writeThemeFile(document) {
  /// 以当前主题、颜色、字体和效果搭建主题管理器的直接关系。
  const theme=wordDesignTheme(document.layout,document.nativeTheme)||
    wordDesignTheme({...document.layout,theme:'Office Theme'});
  const parts={
    '[Content_Types].xml':`<Types xmlns="${packageNamespace}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Override PartName="/theme/theme/themeManager.xml" ContentType="application/vnd.openxmlformats-officedocument.themeManager+xml"/>
      <Override PartName="/theme/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>`,
    '_rels/.rels':`<Relationships xmlns="${packageNamespace}/relationships"><Relationship Id="rId1" Type="${relationships}/officeDocument" Target="theme/theme/themeManager.xml"/></Relationships>`,
    'theme/theme/themeManager.xml':`<a:themeManager xmlns:a="${drawing}"/>`,
    'theme/theme/_rels/themeManager.xml.rels':`<Relationships xmlns="${packageNamespace}/relationships"><Relationship Id="rId1" Type="${relationships}/theme" Target="theme1.xml"/></Relationships>`,
    'theme/theme/theme1.xml':theme.xml,
  };
  return zipSync(Object.fromEntries(Object.entries(parts).map(([name,xml])=>[name,strToU8(xml)])));
}

/**
 * @brief 将包含当前样式及默认版式的空白文档转为 DOTX 样式模板。
 * @param {Uint8Array} documentBytes 已生成的空白 Word 文档。
 * @returns {Uint8Array} Word 模板包。
 */
export function writeStyleSetFile(documentBytes) {
  /// 模板沿用 Word 文档各部件，只将主部件声明为文档模板。
  const parts=unzipSync(documentBytes);
  const name='[Content_Types].xml';
  parts[name]=strToU8(strFromU8(parts[name]).replace(
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml'));
  return zipSync(parts);
}
