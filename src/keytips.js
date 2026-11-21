const tabTips = { file:'F',home:'H',insert:'N',design:'G',layout:'P',references:'S',mailings:'M',review:'R',view:'W',help:'Y',developer:'L' };
const commandTips = {
  home: { 'menu:paste':'V','clipboard:cut':'X','clipboard:copy':'C','mark:bold':'1','mark:italic':'2','mark:underline':'3','align:left':'AL','align:center':'AC','align:right':'AR','align:justify':'AJ','find':'FD','replaceDialog':'R','stylesPane':'ST','fontDialog':'FN' },
  insert: { 'menu:insertTable':'T','menu:pictures':'P','menu:shapes':'SH','menu:links':'I','newComment':'C','menu:headers':'H','menu:footers':'O','menu:pageNumbers':'NU','pageBreak':'B' },
  layout: { 'menu:margins':'M','menu:orientation':'O','menu:size':'S','menu:columns':'J','menu:breaks':'B','pageSetup':'SP' },
  references: { 'menu:toc':'T','footnote':'F','endnote':'E','caption':'C' },
  review: { 'wordCount':'W','newComment':'C','menu:tracking':'G','menu:accept':'A','menu:reject':'J','compare':'M' },
  view: { 'readMode':'F','printMode':'P','webMode':'L','newWindow':'N','arrangeAll':'A','toggleSplit':'S','menu:windowSwitch':'W' },
};
const fileTips = { home:'H',new:'N',open:'O',info:'I',save:'S',saveAs:'A',print:'P',share:'Z',export:'E',close:'C',account:'D',options:'T' };

export function createKeyTips({ tab, backstage, isOpen, onTab, onCommand }) {
  let scope = '';
  let sequence = '';
  let altDown = false;

  function setScope(next) {
    document.body.classList.remove('keytips-tabs','keytips-ribbon','keytips-file');
    scope = next;
    sequence = '';
    if (scope) document.body.classList.add(`keytips-${scope}`);
    sync();
  }

  function sync() {
    for (const element of document.querySelectorAll('[data-keytip]')) delete element.dataset.keytip;
    if (scope==='tabs') {
      for (const element of document.querySelectorAll('#tabs [data-arg]')) element.dataset.keytip = tabTips[element.dataset.arg] || '';
      const quick = [...document.querySelectorAll('#quick-access [data-action]:not([hidden])')].filter(element=>element.dataset.action!=='autosave');
      quick.slice(0,9).forEach((element,index) => { element.dataset.keytip=String(index+1); });
    } else if (scope==='ribbon') {
      const seen = new Set();
      for (const element of document.querySelectorAll('#ribbon button:not([disabled])')) {
        const { action,arg,menu } = element.dataset;
        if (!element.getClientRects().length) continue;
        const key = commandTips[tab()]?.[menu?`menu:${menu}`:arg?`${action}:${arg}`:action];
        if (key && !seen.has(key)) { element.dataset.keytip=key; seen.add(key); }
      }
    } else if (scope==='file') {
      for (const element of document.querySelectorAll('.backstage-nav [data-arg]')) if (fileTips[element.dataset.arg]) element.dataset.keytip=fileTips[element.dataset.arg];
    }
  }

  function chooseTab(key) {
    onTab(key);
    setScope(key==='file'?'file':'ribbon');
  }

  function keydown(event) {
    if (event.key==='Alt' && !event.ctrlKey&&!event.shiftKey) { altDown=true; return false; }
    if (event.key==='F10' && !event.altKey&&!event.ctrlKey&&!event.shiftKey) {
      setScope(scope?'':backstage()?'file':'tabs');
      return true;
    }
    if (event.key==='Escape' && scope) {
      setScope(scope==='ribbon'?'tabs':'');
      return true;
    }
    const letter = event.key.toUpperCase();
    if (event.altKey && !event.ctrlKey && !event.shiftKey && /^[A-Z]$/.test(letter) && isOpen()) {
      altDown=false;
      const entry = Object.entries(tabTips).find(([,key])=>key===letter);
      if (entry) { chooseTab(entry[0]); return true; }
    }
    if (!scope || !/^[A-Z0-9]$/.test(letter) || event.ctrlKey || event.metaKey || event.altKey) return false;
    sequence += letter;
    const entries = [...document.querySelectorAll('[data-keytip]')].filter(item=>item.getClientRects().length);
    const exact = entries.find(item=>item.dataset.keytip===sequence);
    if (exact) {
      if (scope==='tabs' && exact.closest('#tabs')) chooseTab(exact.dataset.arg);
      else { setScope(''); onCommand(exact); }
    } else if (!entries.some(item=>item.dataset.keytip.startsWith(sequence))) sequence='';
    return true;
  }

  function keyup(event) {
    if (event.key!=='Alt' || !altDown) return;
    altDown=false;
    if (isOpen()||backstage()) setScope(scope?'':backstage()?'file':'tabs');
  }

  return { keydown,keyup,sync,clear:() => setScope('') };
}
