// PowerPoint (.pptx and .ppt) viewer: thumbnails on the left, slides stacked on the right,
// and a full-screen slideshow. Slides are drawn lazily as they scroll into view.
import { DomFinder } from '../lib/find.js';
import { isCfb } from '../lib/cfb.js';
import { setFullscreen } from '../platform.js';

const THUMB_W = 140;

export async function createPowerPointView(file, ctx) {
  // PowerPoint 97-2003 files are OLE compound files; newer ones are zip packages.
  const legacy = isCfb(new Uint8Array(file.data, 0, Math.min(512, file.data.byteLength)));
  const engine = legacy ? await import('./ppt-render.js') : await import('./pptx-render.js');
  const { loadPresentation, renderSlide, slideNotes, slideText, disposePresentation } = engine;
  let pres;
  let props = {};
  if (legacy) {
    pres = await loadPresentation(file.data);
  } else {
    const { default: JSZip } = await import('jszip');
    const zip = await JSZip.loadAsync(file.data);
    pres = await loadPresentation(zip);
    props = await ctx.readProps(zip);
  }
  if (!pres.slides.length) { disposePresentation(pres); throw new Error('This presentation has no slides.'); }

  const el = document.createElement('div');
  el.className = 'view ppt-view';
  const thumbs = document.createElement('div');
  thumbs.className = 'ppt-thumbs';
  const main = document.createElement('div');
  main.className = 'ppt-main';
  const stack = document.createElement('div');
  stack.className = 'ppt-stack';
  main.append(stack);
  el.append(thumbs, main);

  let zoom = 1;
  let base = 1;
  const W = pres.width;
  const H = pres.height;
  const wraps = [];
  const slidesEls = [];   // filled as slides are drawn
  const thumbFrames = [];
  const rendering = new Map();

  // Slides are drawn when they come near the screen (or their thumbnail does), so a
  // 300-slide deck opens as fast as a 3-slide one.
  pres.slides.forEach((s, i) => {
    const wrap = document.createElement('div');
    wrap.className = 'slide-wrap pending';
    wrap.dataset.index = String(i);
    stack.append(wrap);
    wraps.push(wrap);

    const t = document.createElement('button');
    t.className = `ppt-thumb${s.hidden ? ' hidden-slide' : ''}`;
    t.title = s.hidden ? `Slide ${i + 1} (hidden in slideshow)` : `Slide ${i + 1}`;
    t.dataset.index = String(i);
    const numEl = document.createElement('span');
    numEl.className = 'num';
    numEl.textContent = String(i + 1);
    const frame = document.createElement('div');
    frame.className = 'frame';
    frame.style.height = `${H * (THUMB_W / W)}px`;
    t.append(numEl, frame);
    t.addEventListener('click', () => goTo(i));
    thumbs.append(t);
    thumbFrames.push(frame);
  });

  function ensure(i) {
    if (rendering.has(i)) return rendering.get(i);
    const job = (async () => {
      const s = pres.slides[i];
      let big;
      try {
        big = await renderSlide(pres, s, i);
      } catch (err) {
        console.error(err);
        big = document.createElement('div');
        big.className = 'slide';
        big.style.width = `${W}px`;
        big.style.height = `${H}px`;
        big.innerHTML = '<div class="unsupported">This slide could not be drawn.</div>';
      }
      slidesEls[i] = big;
      const wrap = wraps[i];
      wrap.classList.remove('pending');
      wrap.append(big);
      const notes = await slideNotes(pres, s).catch(() => '');
      if (notes) {
        const n = document.createElement('div');
        n.className = 'slide-notes';
        n.textContent = notes;
        wrap.after(n);
        wrap._notes = n;
      }
      const k = THUMB_W / W;
      const small = big.cloneNode(true);
      small.style.transform = `scale(${k})`;
      small.querySelectorAll('[data-href]').forEach((n) => n.removeAttribute('data-href'));
      thumbFrames[i].append(small);
      sizeSlide(i);
      return big;
    })();
    rendering.set(i, job);
    return job;
  }

  layout(); // give the empty slide frames their size before watching them
  const near = new IntersectionObserver((entries) => {
    for (const e of entries) if (e.isIntersecting) ensure(+e.target.dataset.index);
  }, { root: main, rootMargin: '1200px 0px' });
  wraps.forEach((w) => near.observe(w));
  const nearThumb = new IntersectionObserver((entries) => {
    for (const e of entries) if (e.isIntersecting) ensure(+e.target.dataset.index);
  }, { root: thumbs, rootMargin: '600px 0px' });
  thumbs.querySelectorAll('.ppt-thumb').forEach((t) => nearThumb.observe(t));
  await ensure(0);
  ctx.guardLinks(stack);

  function sizeSlide(i) {
    const s = base * zoom;
    const w = wraps[i];
    w.style.width = `${W * s}px`;
    w.style.height = `${H * s}px`;
    if (slidesEls[i]) slidesEls[i].style.transform = `scale(${s})`;
    if (w._notes) w._notes.style.width = `${W * s}px`;
  }
  function layout() {
    wraps.forEach((_, i) => sizeSlide(i));
  }
  function computeBase() {
    const avail = Math.max(200, main.clientWidth - 48);
    return Math.min(avail / W, 1.4);
  }

  // Highlight the thumbnail of the slide that is mostly in view.
  const io = new IntersectionObserver((entries) => {
    for (const e of entries) if (e.isIntersecting) setCurrent(+e.target.dataset.index);
  }, { root: main, threshold: 0.55 });
  wraps.forEach((w) => io.observe(w));
  let current = 0;
  function setCurrent(i) {
    current = i;
    thumbs.querySelectorAll('.ppt-thumb').forEach((b, k) => b.classList.toggle('active', k === i));
    thumbs.children[i]?.scrollIntoView({ block: 'nearest' });
    ctx.setStatus(status());
  }
  function goTo(i) {
    i = Math.max(0, Math.min(wraps.length - 1, i));
    wraps[i].scrollIntoView({ block: 'start' });
    setCurrent(i);
  }

  main.tabIndex = 0;
  main.addEventListener('keydown', (e) => {
    if (e.key === 'PageDown' || (e.key === 'ArrowDown' && e.altKey)) { goTo(current + 1); e.preventDefault(); }
    if (e.key === 'PageUp' || (e.key === 'ArrowUp' && e.altKey)) { goTo(current - 1); e.preventDefault(); }
    if (e.key === 'Home' && e.ctrlKey) { goTo(0); e.preventDefault(); }
    if (e.key === 'End' && e.ctrlKey) { goTo(wraps.length - 1); e.preventDefault(); }
  });

  const ro = new ResizeObserver(() => {
    const b = computeBase();
    if (Math.abs(b - base) > 0.001) { base = b; layout(); }
  });
  ro.observe(main);
  base = 1;
  layout();

  const finder = new DomFinder(stack);
  // Find first picks the slides whose text (or notes) matches, draws them, then marks the
  // matches on the page.
  async function find(q) {
    if (!q) return finder.search('');
    const needle = q.toLocaleLowerCase();
    const want = [];
    for (let i = 0; i < pres.slides.length; i++) {
      const s = pres.slides[i];
      const notes = await slideNotes(pres, s).catch(() => '');
      if (`${slideText(s)} ${notes}`.toLocaleLowerCase().includes(needle)) want.push(i);
    }
    await Promise.all(want.map(ensure));
    return finder.search(q);
  }
  const status = () => `${legacy ? 'PowerPoint 97-2003' : 'PowerPoint'} · slide ${current + 1} of ${wraps.length}`;

  // ---- Slideshow ----
  async function slideshow(from = current) {
    const order = pres.slides.map((s, i) => (s.hidden ? -1 : i)).filter((i) => i >= 0);
    if (!order.length) return;
    let pos = Math.max(0, order.indexOf(from));
    if (order.indexOf(from) < 0) pos = 0;
    const overlay = document.createElement('div');
    overlay.className = 'show-overlay';
    const wrap = document.createElement('div');
    wrap.className = 'slide-wrap';
    const hint = document.createElement('div');
    hint.className = 'show-hint';
    overlay.append(wrap, hint);
    document.body.append(overlay);
    await setFullscreen(true);

    async function draw() {
      const k = Math.min(window.innerWidth / W, window.innerHeight / H);
      const want = pos;
      const big = await ensure(order[pos]);
      if (want !== pos || !overlay.isConnected) return;
      const node = big.cloneNode(true);
      node.style.transform = `scale(${k})`;
      wrap.replaceChildren(node);
      wrap.style.width = `${W * k}px`;
      wrap.style.height = `${H * k}px`;
      hint.textContent = `${pos + 1} / ${order.length} · Esc to exit`;
    }
    const step = (d) => {
      const next = pos + d;
      if (next >= order.length) { close(); return; }
      pos = Math.max(0, next);
      draw();
    };
    const onKey = (e) => {
      if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter', 'n'].includes(e.key)) step(1);
      else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace', 'p'].includes(e.key)) step(-1);
      else if (e.key === 'Home') { pos = 0; draw(); } else if (e.key === 'End') { pos = order.length - 1; draw(); } else if (e.key === 'Escape') close();
      else return;
      e.preventDefault();
      e.stopPropagation();
    };
    const onResize = () => draw();
    async function close() {
      window.removeEventListener('keydown', onKey, true);
      window.removeEventListener('resize', onResize);
      overlay.remove();
      await setFullscreen(false);
      goTo(order[pos] ?? current);
    }
    overlay.addEventListener('click', (e) => step(e.clientX < window.innerWidth / 4 ? -1 : 1));
    overlay.addEventListener('contextmenu', (e) => { e.preventDefault(); step(-1); });
    window.addEventListener('keydown', onKey, true);
    window.addEventListener('resize', onResize);
    draw();
    setTimeout(draw, 250); // the window size settles after going full screen
  }

  return {
    el,
    kind: legacy ? 'ppt-legacy' : 'ppt',
    get status() { return status(); },
    props,
    canPrint: true,
    slideshow,
    getZoom: () => zoom,
    setZoom(z) { zoom = z; layout(); },
    fitZoom() { return 1; },
    afterShow() { base = computeBase(); layout(); setCurrent(current); },
    find,
    get findCapped() { return finder.capped; },
    findStep: (d) => {
      const i = finder.step(d);
      const hit = finder.groups[i]?.[0];
      const wrap = hit?.closest('.slide-wrap');
      if (wrap) setCurrent(+wrap.dataset.index);
      return i;
    },
    destroy() { io.disconnect(); near.disconnect(); nearThumb.disconnect(); ro.disconnect(); disposePresentation(pres); },
  };
}
