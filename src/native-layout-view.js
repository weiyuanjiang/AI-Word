import { openPdf } from './printing.js';
import './native-layout-view.css';

export async function showNativeLayout(container,bytes,scrollElement,zoom) {
  const loading = await openPdf(bytes.slice());
  const pdf = await loading.promise;
  const cards = [];
  const viewer = container.ownerDocument;
  let closed = false;
  const targets = new Map();
  const normalize = value => String(value || '').replace(/\s+/g,'').trim();

  async function resolvePage(destination) {
    const dest = typeof destination === 'string' ? await pdf.getDestination(destination) : destination;
    if (!dest?.[0] && dest?.[0] !== 0) return null;
    return (typeof dest[0] === 'number' ? dest[0] : await pdf.getPageIndex(dest[0])) + 1;
  }

  async function collectOutline(items) {
    for (const item of items || []) {
      const number = await resolvePage(item.dest).catch(()=>null);
      if (number) targets.set(normalize(item.title),number);
      await collectOutline(item.items);
    }
  }

  function jump(number) {
    const card = cards[number-1]?.card;
    if (!card) return false;
    card.scrollIntoView({block:'start'});
    return true;
  }

  async function draw(entry) {
    if (closed || entry.rendering) return;
    entry.rendering = true;
    const { page, card, viewport } = entry;
    const density = Math.min(2,Math.max(1,devicePixelRatio)) * 96/72;
    const scaled = page.getViewport({scale:density});
    const canvas = viewer.createElement('canvas');
    canvas.width = Math.ceil(scaled.width);
    canvas.height = Math.ceil(scaled.height);
    canvas.setAttribute('aria-hidden','true');
    await page.render({canvas,canvasContext:canvas.getContext('2d'),viewport:scaled}).promise;
    if (closed) return;
    card.append(canvas);
    for (const item of await page.getAnnotations({intent:'display'})) {
      if (item.subtype !== 'Link' || !item.dest || !item.rect) continue;
      const [x1,y1] = viewport.convertToViewportPoint(item.rect[0],item.rect[1]);
      const [x2,y2] = viewport.convertToViewportPoint(item.rect[2],item.rect[3]);
      const link = viewer.createElement('button');
      link.type='button';
      link.className='word-layout-link';
      link.setAttribute('aria-label',item.overlaidText?.replace(/\.{3,}/g,' ').trim() || '转到文档中的链接目标');
      link.style.left=`${Math.min(x1,x2)/viewport.width*100}%`;
      link.style.top=`${Math.min(y1,y2)/viewport.height*100}%`;
      link.style.width=`${Math.abs(x2-x1)/viewport.width*100}%`;
      link.style.height=`${Math.abs(y2-y1)/viewport.height*100}%`;
      link.onclick=()=>void resolvePage(item.dest).then(number=>number && jump(number)).catch(()=>{});
      card.append(link);
    }
  }

  const observer = new IntersectionObserver(events => {
    for (const event of events) {
      if (!event.isIntersecting) continue;
      observer.unobserve(event.target);
      const entry = cards[Number(event.target.dataset.wordLayoutPage)-1];
      void draw(entry).catch(()=>{
        if (closed || entry.card.querySelector('canvas')) return;
        entry.card.textContent='无法显示此页。';
      });
    }
  },{root:scrollElement,rootMargin:'550px'});
  const fragment = viewer.createDocumentFragment();
  for (let number=1;number<=pdf.numPages;number++) {
    const page = await pdf.getPage(number);
    const viewport = page.getViewport({scale:1});
    const card = viewer.createElement('section');
    card.className='word-layout-page';
    card.dataset.wordLayoutPage=String(number);
    card.setAttribute('aria-label',`第 ${number} 页`);
    card.style.setProperty('--word-pdf-width',`${viewport.width*96/72}px`);
    card.style.aspectRatio=`${viewport.width} / ${viewport.height}`;
    fragment.append(card);
    cards.push({page,viewport,card,rendering:false});
  }
  container.replaceChildren(fragment);
  const setZoom = value => container.style.setProperty('--word-preview-zoom',value/100);
  setZoom(zoom);
  for (const {card} of cards) observer.observe(card);
  const outline = pdf.getOutline().then(collectOutline).catch(()=>{});
  return {
    bytes,
    count:pdf.numPages,
    setZoom,
    jump,
    async jumpHeading(text) {
      await outline;
      return jump(targets.get(normalize(text)));
    },
    currentPage() {
      const origin=scrollElement.getBoundingClientRect().top;
      for (const [index,{card}] of cards.entries()) if (card.getBoundingClientRect().bottom>origin+20) return index+1;
      return cards.length;
    },
    close() {
      closed=true;
      observer.disconnect();
      void loading.destroy().catch(()=>{});
      container.replaceChildren();
    },
  };
}
