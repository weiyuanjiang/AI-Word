const installedAliases = new Map(Object.entries({
  '楷体': 'KaiTi',
  '楷体_gb2312': 'KaiTi',
  'kaiti_gb2312': 'KaiTi',
  '仿宋': 'FangSong',
  '仿宋_gb2312': 'FangSong',
  'fangsong_gb2312': 'FangSong',
  '宋体': 'SimSun',
  '新宋体': 'NSimSun',
  '黑体': 'SimHei',
  '等线': 'DengXian',
  '等线 light': 'DengXian Light',
  '微软雅黑': 'Microsoft YaHei',
  '微软雅黑 ui': 'Microsoft YaHei UI',
  '新細明體': 'PMingLiU',
  '細明體': 'MingLiU',
  '微軟正黑體': 'Microsoft JhengHei',
}));

export function wordFontCss(value) {
  if (typeof value !== 'string' || !value.trim() || /[;{}\r\n]/.test(value)) return '';
  const plain = value.trim().replace(/^(["'])(.*)\1$/u,'$2');
  const alias = installedAliases.get(plain.toLowerCase());
  return alias ? JSON.stringify(alias) : value;
}

export function wordParagraphFontCss(fonts) {
  if (!fonts) return '';
  return Array.from(new Set([wordFontCss(fonts.latin),wordFontCss(fonts.eastAsia)].filter(Boolean))).join(', ');
}

/**
 * @brief 获取功能区字体控件使用的当前选区字体。
 * @param {object} editor 活动的编辑器实例。
 * @returns {{fontFamily:string|null,fontSize:string|number|null}} 按选择格式解析的字体与字号。
 */
export function wordSelectionFont(editor) {
  const text = editor.getAttributes('textStyle');
  /// 普通段落从文档默认格式继承字体，已写入的段落和字符格式优先。
  const parent=editor.state.selection.$from.parent;
  const paragraph = parent.attrs;
  const layout=editor.state.doc.attrs.wordSectionLayout;
  const managed=layout?.styleManagement?.entries;
  const normal=parent.type.name==='paragraph'&&!paragraph.paragraphStyle&&!paragraph.wordStyleId;
  const id=paragraph.wordStyleId||(parent.type.name==='heading'?`Heading${paragraph.level}`:normal?'Normal':null);
  const paragraphFont=managed?.[id]?.font||(id==='Normal'?layout?.defaultTextFormat:null);
  const characterFont=managed?.[text.wordRunStyleId]?.font;
  return {
    fontFamily: text.fontFamily || characterFont?.chinese || characterFont?.latin || paragraph.wordParagraphFonts?.eastAsia ||
      paragraph.wordParagraphFonts?.latin || paragraphFont?.chinese || paragraphFont?.latin || null,
    fontSize: text.fontSize || characterFont?.size || paragraph.wordParagraphFontSize || paragraphFont?.size || null,
  };
}

const eastAsian = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\u3000-\u303f\uff01-\uffef]+/gu;

export function wordScriptRuns(text) {
  const runs = [];
  let end = 0;
  for (const match of text.matchAll(eastAsian)) {
    if (match.index > end) runs.push({text:text.slice(end,match.index),eastAsia:false});
    runs.push({text:match[0],eastAsia:true});
    end=match.index+match[0].length;
  }
  if (end < text.length) runs.push({text:text.slice(end),eastAsia:false});
  return runs;
}
