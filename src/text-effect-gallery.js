/**
 * @file text-effect-gallery.js
 * @brief 生成功能区文字效果预设和各效果的级联菜单。
 */
import { escapeHtml as h } from './model.js';
import { menuItems } from './ui.js';
import { textEffectCss } from './word-text-effects.js';

const blue='#156082',orange='#e97132',purple='#a02b93',cyan='#0f9ed5',green='#196b24';
const outline=(color,width=1)=>({color,width});
const shadow=(distance,angle,blur=3,color='#000000')=>({distance,angle,blur,color});
const reflection=(distance,opacity=.35)=>({distance,opacity});
const glow=(color,radius)=>({color,radius});

/** @brief 以五列三行排列的文字效果预设。 */
const presets=[
  ['黑色填充，阴影',{fill:'#111111',shadow:shadow(1,45,2)}],
  ['蓝色填充，阴影',{fill:blue,shadow:shadow(1,45,2,blue)}],
  ['浅橙色填充，橙色轮廓',{fill:'#fbe2d5',outline:outline(orange)}],
  ['浅紫色填充，紫色轮廓',{fill:'#ffffff',outline:outline(purple)}],
  ['浅蓝色填充，蓝色轮廓',{fill:cyan,outline:outline(blue,.55)}],
  ['灰色填充',{fill:'#898989'}],
  ['紫色填充，映像',{fill:purple,reflection:reflection(0,.45)}],
  ['浅蓝色填充，浅蓝色轮廓',{fill:'#a7e8fc',outline:outline(cyan)}],
  ['白色填充，蓝色轮廓',{fill:'#ffffff',outline:outline(blue)}],
  ['绿色填充，阴影',{fill:green,shadow:shadow(1,45,2,green)}],
  ['白色填充，黑色轮廓',{fill:'#ffffff',outline:outline('#000000',1.4),shadow:shadow(2,45,1)}],
  ['深色填充，紫色发光',{fill:'#131313',glow:glow(purple,2),outline:outline('#ffffff',.4)}],
  ['紫色填充，紫色轮廓',{fill:purple,outline:outline('#e0b6da',.65),shadow:shadow(1,45,1,purple)}],
  ['白色填充，橙色轮廓',{fill:'#ffffff',outline:outline(orange),shadow:shadow(2,36,1,orange)}],
  ['白色填充，灰色阴影',{fill:'#ffffff',shadow:shadow(2,45,1,'#606060')}],
];

/** @brief 级联预设将每项效果独立合成到当前文字格式。 */
const options={
  outline:[
    ['黑色',outline('#000000')],['蓝色',outline(blue)],['橙色',outline(orange)],['绿色',outline(green)],
    ['浅蓝色',outline(cyan)],['紫色',outline(purple)],['细线',outline('#000000',.5)],['粗线',outline('#000000',2)],
  ],
  shadow:[
    ['右下偏移',shadow(3,45)],['下偏移',shadow(3,90)],['左下偏移',shadow(3,135)],
    ['右偏移',shadow(3,0)],['居中',shadow(0,0,4)],['左偏移',shadow(3,180)],
    ['右上偏移',shadow(3,315)],['上偏移',shadow(3,270)],['左上偏移',shadow(3,225)],
  ],
  reflection:[
    ['紧密映像',reflection(0,.3)],['紧密映像，接触',reflection(0,.5)],['完整映像',reflection(0,.7)],
    ['映像，偏移 2 像素',reflection(2,.3)],['紧密映像，偏移 2 像素',reflection(2,.5)],['完整映像，偏移 2 像素',reflection(2,.7)],
    ['映像，偏移 4 像素',reflection(4,.3)],['紧密映像，偏移 4 像素',reflection(4,.5)],['完整映像，偏移 4 像素',reflection(4,.7)],
  ],
  glow:[blue,orange,green,cyan,purple].flatMap((color,index)=>[3,5,8].map(radius=>[
    `${['蓝色','橙色','绿色','浅蓝色','紫色'][index]}发光 ${radius}`,glow(color,radius),
  ])),
};
const names={outline:'轮廓',shadow:'阴影',reflection:'映像',glow:'发光'};

/**
 * @brief 根据图库选项变更当前组合效果。
 * @param {string} value 图库项目标识。
 * @param {object} existing 当前字符效果。
 * @returns {object|null} 组合后的效果。
 */
export function selectedTextEffect(value,existing) {
  /// 分辨完整预设与单项选项，各子菜单只更新自身属性。
  const [kind,index]=String(value).split(',');
  if (kind==='preset') return presets[Number(index)]?.[1] || null;
  if (!Object.hasOwn(options,kind)) return existing;
  const effect={...existing};
  if (index==='none') delete effect[kind];
  else {
    const choice=options[kind][Number(index)];
    if (choice) effect[kind]=choice[1];
  }
  return effect;
}

/**
 * @brief 渲染文字效果主菜单及其各级图库。
 * @param {string} key 功能区菜单键。
 * @returns {string|null} 文字效果菜单或空值。
 */
export function textEffectMenu(key) {
  /// 按效果预设绘制同一字母的实况样例，标签提供完整命令名称。
  const tile=(label,value,effect)=>`<button type="button" class="word-text-effect-tile" data-action="textEffect" data-arg="${h(value)}" aria-label="${h(label)}" title="${h(label)}"><span style="${h(textEffectCss(effect))}">A</span></button>`;
  if (key==='textEffects') {
    const rows=Object.entries(names).map(([kind,name],index)=>({label:name+'('+['O','S','R','G'][index]+')',menu:'textEffect-'+kind,glyph:'=A'}));
    return '<div class="word-text-effect-gallery">'+presets.map(([label,effect],index)=>tile(label,`preset,${index}`,effect)).join('')+'</div>'+
      menuItems([null,...rows,...['编号样式(N)','连字(L)','样式集(T)'].map(label=>({label,disabled:true,glyph:'=Aa'}))]);
  }
  const kind=key.startsWith('textEffect-')?key.slice('textEffect-'.length):'';
  if (!Object.hasOwn(options,kind)) return null;
  return menuItems([{label:'无'+names[kind],action:'textEffect',arg:kind+',none',glyph:'Ban'}])+
    '<div class="popup-title">'+names[kind]+'变体</div><div class="word-text-effect-gallery word-text-effect-variants">'+
    options[kind].map(([label,value],index)=>tile(label,`${kind},${index}`,{[kind]:value})).join('')+'</div>';
}
