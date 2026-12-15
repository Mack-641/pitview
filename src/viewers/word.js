// Word viewer: .docx through docx-preview (Apache-2.0), and Word 97-2003 .doc through our
// own reader in lib/doc.js.
import { DomFinder } from '../lib/find.js';
import { isCfb } from '../lib/cfb.js';

let seq = 0;

export async function createWordView(file, ctx) {
  if (isCfb(new Uint8Array(file.data, 0, Math.min(512, file.data.byteLength)))) return createLegacyView(file, ctx);
  const { renderAsync } = await import('docx-preview');
  const el = document.createElement('div');
  el.className = 'view word-view';
  const zoomEl = document.createElement('div');
  zoomEl.className = 'word-zoom';
  const styleHost = document.createElement('div');
  const body = document.createElement('div');
  zoomEl.append(styleHost, body);
  el.append(zoomEl);

  const cls = `docx-${++seq}`; // keeps each tab's generated styles apart
  const doc = await renderAsync(file.data, body, styleHost, {
    className: cls,
    inWrapper: true,
    breakPages: true,
    ignoreLastRenderedPageBreak: true,
    experimental: true,
    renderHeaders: true,
    renderFooters: true,
    renderFootnotes: true,
    renderEndnotes: true,
    renderComments: false,
    renderAltChunks: false, // embedded HTML chunks would need an iframe; never render them
    useBase64URL: true,
    trimXmlDeclaration: true,
  });

  // Remove anything that could run code or load from the network. docx-preview does not
  // emit scripts, but a hostile file should not be able to change that assumption.
  body.querySelectorAll('script, iframe, object, embed, link, meta, base').forEach((n) => n.remove());
  body.querySelectorAll('img').forEach((img) => {
    const src = img.getAttribute('src') || '';
    if (!/^(data:|blob:)/i.test(src)) img.removeAttribute('src');
  });
  body.querySelectorAll('*').forEach((n) => {
    for (const a of Array.from(n.attributes)) if (/^on/i.test(a.name)) n.removeAttribute(a.name);
  });
  ctx.guardLinks(body);

  // Theme the page background, and swap Symbol/Wingdings bullet code points (shown as boxes
  // without those fonts) for ordinary characters.
  body.querySelector(`.${cls}-wrapper`)?.classList.add('docx-wrapper');
  const BULLETS = { '\uF0B7': '\u2022', '\uF0A7': '\u25AA', '\uF0D8': '\u27A2', '\uF0FC': '\u2713', '\uF076': '\u2756', '\uF06E': '\u25A0', '\uF0A8': '\u25A1' };
  const fixBullets = (t) => t.replace(/[\uF000-\uF0FF]/g, (ch) => BULLETS[ch] || '\u2022');
  for (const st of [...styleHost.querySelectorAll('style'), ...body.querySelectorAll('style')]) {
    if (/[\uF000-\uF0FF]/.test(st.textContent)) st.textContent = fixBullets(st.textContent);
  }

  const pages = body.querySelectorAll(`.${cls}-wrapper > section.${cls}, section.${cls}`).length || 1;
  // Reuse the archive docx-preview already opened (pinned 0.4.x keeps it on _package._zip)
  // instead of unzipping the file a second time.
  let zip = doc?._package?._zip;
  if (!zip?.file) zip = await (await import('jszip')).default.loadAsync(file.data);
  const props = await ctx.readProps(zip);
  const finder = new DomFinder(body);
  let zoom = 1;

  function pageWidth() {
    const first = body.querySelector(`section.${cls}`);
    return first ? first.offsetWidth : 816;
  }

  return {
    el,
    kind: 'word',
    status: `Word document · ${pages} page${pages === 1 ? '' : 's'}`,
    props,
    canPrint: true,
    getZoom: () => zoom,
    setZoom(z) {
      zoom = z;
      zoomEl.style.zoom = String(z);
    },
    fitZoom() {
      return Math.max(0.25, Math.min(3, (el.clientWidth - 48) / pageWidth()));
    },
    find: (q) => finder.search(q),
    get findCapped() { return finder.capped; },
    findStep: (d) => finder.step(d),
    destroy() {},
  };
}

// Word 97-2003: the reader returns HTML built only from our own tags and escaped text, one
// string per page (pages break where the document asks for a page break).
async function createLegacyView(file, ctx) {
  const { readDoc, docToHtml } = await import('../lib/doc.js');
  const model = readDoc(file.data);
  const pagesHtml = docToHtml(model);
  const el = document.createElement('div');
  el.className = 'view word-view';
  const zoomEl = document.createElement('div');
  zoomEl.className = 'word-zoom';
  const wrapper = document.createElement('div');
  wrapper.className = 'docx-wrapper doc-legacy';
  for (const html of pagesHtml.length ? pagesHtml : ['']) {
    const section = document.createElement('section');
    section.className = 'doc-page';
    section.innerHTML = html;
    wrapper.append(section);
  }
  zoomEl.append(wrapper);
  el.append(zoomEl);
  if (model.truncated) ctx.toast?.('This document is very long, so only its first part is shown.');
  const finder = new DomFinder(wrapper);
  const pages = wrapper.children.length;
  let zoom = 1;
  return {
    el,
    kind: 'word-legacy',
    status: `Word 97-2003 document · ${pages} page${pages === 1 ? '' : 's'}`,
    props: {},
    canPrint: true,
    getZoom: () => zoom,
    setZoom(z) {
      zoom = z;
      zoomEl.style.zoom = String(z);
    },
    fitZoom() {
      const first = wrapper.querySelector('section');
      return Math.max(0.25, Math.min(3, (el.clientWidth - 48) / (first ? first.offsetWidth : 816)));
    },
    find: (q) => finder.search(q),
    get findCapped() { return finder.capped; },
    findStep: (d) => finder.step(d),
    destroy() {},
  };
}
