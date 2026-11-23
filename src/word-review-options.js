/**
 * @file word-review-options.js
 * @brief 修订显示、跟踪选项和审阅批注框设置。
 */
import { checkbox, dialog, field, pageOptionsDialog } from './dialogs.js';
import { clamp } from './model.js';

/** @brief 审阅选项中的标记方式和固定颜色。 */
const markStyles=[['none','(无)'],['bold','加粗'],['italic','斜体'],['underline','单下划线'],['double','双下划线'],
  ['strike','删除线'],['doubleStrike','双删除线'],['color','仅颜色']];
const colors=[['author','按作者'],['#000000','黑色'],['#002060','蓝色'],['#00a7c4','青色'],['#008000','绿色'],
  ['#a000a0','品红'],['#c00000','红色'],['#f1c232','黄色'],['#ffffff','白色'],['#3274ad','深蓝色'],
  ['#cfe2f3','浅蓝色'],['#fff2cc','浅黄色'],['#f4cccc','粉红'],['#fce5cd','浅橙色'],['#d9ead3','浅绿色'],['#d9d9d9','灰色']];
const lines=[['none','(无)'],['left','左边框'],['right','右边框'],['outside','外侧框线']];
const units=[['cm','厘米'],['percent','百分比']];
const orientations=[['keep','保留'],['portrait','纵向'],['landscape','横向']];

/**
 * @brief 从本机设置或选项窗口读入允许的审阅配置。
 * @param {object} value 修订显示和跟踪设置。
 * @returns {object} 安全且完整的显示配置。
 */
export function wordReviewAppearance(value) {
  /// 颜色、线型和纸张方向只接受下拉提供的固定值。
  const pick=(items,key,fallback)=>items.some(([option])=>option===value?.[key])?value[key]:fallback;
  return {insert:pick(markStyles,'insert','underline'),insertColor:pick(colors,'insertColor','author'),
    delete:pick(markStyles,'delete','strike'),deleteColor:pick(colors,'deleteColor','author'),
    changeLine:pick(lines,'changeLine','outside'),lineColor:pick(colors,'lineColor','#c00000'),
    moveFrom:pick(markStyles,'moveFrom','doubleStrike'),moveFromColor:pick(colors,'moveFromColor','#008000'),
    moveTo:pick(markStyles,'moveTo','double'),moveToColor:pick(colors,'moveToColor','#008000'),
    insertCell:pick(colors,'insertCell','#cfe2f3'),mergeCell:pick(colors,'mergeCell','#fff2cc'),
    deleteCell:pick(colors,'deleteCell','#f4cccc'),splitCell:pick(colors,'splitCell','#fce5cd'),
    format:pick(markStyles,'format','none'),formatColor:pick(colors,'formatColor','author'),
    trackFormat:value?.trackFormat!==false,trackMoves:value?.trackMoves!==false,
    balloonWidth:clamp(Number(value?.balloonWidth)||3.7,.5,100),balloonUnit:pick(units,'balloonUnit','cm'),
    balloonConnector:value?.balloonConnector!==false,paperOrientation:pick(orientations,'paperOrientation','keep')};
}

/** @brief 将图形方式映射为编辑器及打印视图的固定样式声明。 */
const markRules={
  none:'text-decoration:none',bold:'font-weight:bold;text-decoration:none',italic:'font-style:italic;text-decoration:none',
  underline:'text-decoration:underline',double:'text-decoration:underline double',strike:'text-decoration:line-through',
  doubleStrike:'text-decoration:line-through double',color:'text-decoration:none',
};

/**
 * @brief 生成当前 Word 文档和打印中使用的修订外观。
 * @param {object} appearance 已保存的修订配置。
 * @param {string} scope 应用外观的选择器。
 * @returns {string} 仅引用固定属性和安全颜色的 CSS。
 */
export function wordReviewRules(appearance,scope) {
  /// 先按照普通文字设置结果，再为移动、格式和表格覆盖显示方式。
  const options=wordReviewAppearance(appearance);
  const style=(selector,key,fallback)=>`${scope} ${selector}{color:${options[key+'Color']==='author'?fallback:options[key+'Color']};${markRules[options[key]]}}`;
  const content=`:where([data-revision]:not([data-revision-category="format"]):not([data-revision-category="move"]))`;
  const table=(kind,color)=>`${scope} [data-revision-category="table"][data-kind="${kind}"] :is(td,th){background-color:${color==='author'?'#cfe2f3':color}}`;
  return [
    style(`[data-kind="insert"]${content}`,'insert','#1d5eae'),style(`[data-kind="delete"]${content}`,'delete','#bd223c'),
    style('[data-revision-category="move"][data-kind="insert"]','moveTo','#008000'),
    style('[data-revision-category="move"][data-kind="delete"]','moveFrom','#008000'),
    style('[data-revision-category="format"]','format','#1d5eae'),
    table('insert',options.insertCell),table('delete',options.deleteCell),
    `${scope} [data-revision-category="table"][data-kind="insert"] :is(td,th)[colspan]:not([colspan="1"]){background-color:${options.mergeCell==='author'?'#fff2cc':options.mergeCell}}`,
    `${scope} [data-revision-category="table"][data-kind="delete"] :is(td,th)[colspan]:not([colspan="1"]){background-color:${options.splitCell==='author'?'#fce5cd':options.splitCell}}`,
  ].join('\n');
}

/** @brief 构建与本机相同的分区式高级修订窗。 */
async function advancedReview(appearance) {
  /// 颜色和显示方式对应同一条修订，记录开关独立于显示开关。
  const values=wordReviewAppearance(appearance);
  const section=(name,body)=>`<fieldset class="office-fieldset"><legend>${name}</legend>${body}</fieldset>`;
  const select=(label,key,items)=>field(label,key,values[key],{options:items});
  const pair=(label,key)=>`<div class="word-review-pair">${select(label,key,markStyles)}${select('颜色(C):',key+'Color',colors)}</div>`;
  const body=
    section('标记',pair('插入内容(I):','insert')+pair('删除内容(D):','delete')+
      `<div class="word-review-pair">${select('修订行(A):','changeLine',lines)}${select('颜色(C):','lineColor',colors)}</div>`)+
    section('移动',checkbox('跟踪移动(K)','trackMoves',values.trackMoves)+pair('源位置(O):','moveFrom')+pair('目标位置(V):','moveTo'))+
    section('表格单元格突出显示',
      `<div class="word-review-pair">${select('插入的单元格(L):','insertCell',colors)}${select('合并的单元格(L):','mergeCell',colors)}</div>`+
      `<div class="word-review-pair">${select('删除的单元格(L):','deleteCell',colors)}${select('拆分单元格(L):','splitCell',colors)}</div>`)+
    section('格式',checkbox('跟踪格式化(T)','trackFormat',values.trackFormat)+pair('格式(F):','format'))+
    section('批注框',`<div class="word-review-pair">
    ${field('指定宽度(W):','balloonWidth',values.balloonWidth,{type:'number',min:.5,max:100,step:.1})}${select('度量单位(E):','balloonUnit',units)}</div>`+
      checkbox('显示与文字的连线(S)','balloonConnector',values.balloonConnector)+select('打印时的纸张方向(P):','paperOrientation',orientations));
  const result=await pageOptionsDialog('高级修订选项',body,undefined,'word-review-advanced-dialog');
  return result?wordReviewAppearance({...result,trackMoves:Boolean(result.trackMoves),trackFormat:Boolean(result.trackFormat),
    balloonConnector:Boolean(result.balloonConnector)}):null;
}

/**
 * @brief 打开 Word 样式修订选项并暂存子窗口的更改。
 * @param {object} state 当前的审阅设置和本机应用选项。
 * @returns {Promise<object|null>} 确认后的审阅及用户信息。
 */
export async function showWordReviewOptions(state) {
  /// 默认仅调整显示，子窗口确认后继续等待主窗口提交。
  let appearance=wordReviewAppearance(state.prefs.reviewAppearance);
  let author=state.prefs.author||'作者';
  const body=`<div class="word-review-options">
    <fieldset class="office-fieldset"><legend>显示</legend><div class="word-review-flags"><div>
      ${checkbox('墨迹(I)','ink',!state.inkHidden)}${checkbox('插入和删除(D)','content',state.reviewFlags.content)}
      ${checkbox('格式(F)','format',state.reviewFlags.format)}</div></div></fieldset>
    ${field('“所有标记”视图中的批注框显示(B):','balloons',state.reviewBalloons,{options:[
      ['all','修订'],['inline','无'],['format','批注和格式'],
    ]})}
    ${field('审阅窗格(P):','pane',state.side==='revisions'?state.reviewPane:'off',{options:[
      ['off','关闭'],['vertical','垂直'],['horizontal','水平'],
    ]})}
    </div>`;
  const result=await dialog('修订选项',body,{className:'office-native-dialog word-review-options-dialog',
    leftActions:'<button type="button" data-review-advanced>高级选项(A)…</button><button type="button" data-review-user>更改用户名(N)…</button>',
    setup(root) {
      /// 子窗口使用临时值，主窗口取消时保留原配置。
      root.querySelector('[data-review-advanced]').onclick=async()=>{appearance=await advancedReview(appearance)||appearance;};
      root.querySelector('[data-review-user]').onclick=async()=>{
        const result=await pageOptionsDialog('更改用户名',field('用户名(U):','author',author,{required:true}));
        if(result?.author.trim()) author=result.author.trim().slice(0,120);
      };
    },
  });
  return result?{...result,appearance,author}:null;
}
