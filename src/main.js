import './style.css';
import './edit/edit.css';
import { mountMascots, mascot } from './mascot.js';
import { icon, mountIcons } from './icons.js';
import { readCoreProps, formatDate, formatBytes } from './lib/props.js';
import { checkFile, FileCheckError } from './lib/filecheck.js';
import { createEditBar, ask } from './edit/toolbar.js';
import {
  isTauri, EXTENSIONS, extOf, baseName, pickFiles, loadFile, onOpenRequests, onDrop,
  openExternal, setTitle, getRecent, addRecent, removeRecent, getSession, saveSession, samePath,
  saveFile, setUnsaved, onCloseRequest, closeWindow,
} from './platform.js';

const $ = (sel) => document.querySelector(sel);
const ZOOM_STEPS = [0.25, 0.33, 0.5, 0.67, 0.75, 0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4];

const state = { tabs: [], active: null, seq: 0 };

const KIND_OF = { docx: 'word', docm: 'word', doc: 'word', xlsx: 'excel', xlsm: 'excel', xls: 'excel', csv: 'csv', pptx: 'ppt', pptm: 'ppt', ppt: 'ppt' };
const KIND_LABEL = { word: 'Word', excel: 'Excel', csv: 'CSV', ppt: 'PowerPoint' };

// ---------- Theme ----------
function applyTheme(t) {
  document.documentElement.dataset.theme = t;
  localStorage.setItem('pitview.theme', t);
  $('#btn-theme').innerHTML = icon(t === 'dark' ? 'sun' : 'moon');
}
// ?theme=light|dark is for screenshots and tests.
const urlTheme = new URLSearchParams(location.search).get('theme');
const savedTheme = ['light', 'dark'].includes(urlTheme) ? urlTheme : localStorage.getItem('pitview.theme');
applyTheme(savedTheme || (matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light'));

mountMascots();
mountIcons();
applyTheme(document.documentElement.dataset.theme);
setTimeout(() => $('#splash').classList.add('gone'), new URLSearchParams(location.search).has('nosplash') ? 0 : 900);
setTimeout(() => $('#splash').remove(), 1400);

// ---------- Helpers given to viewers ----------
function toast(msg, ms = 3200) {
  const t = $('#toast');
  t.textContent = msg;
  t.hidden = false;
  clearTimeout(toast.timer);
  toast.timer = setTimeout(() => { t.hidden = true; }, ms);
}

function setStatus(text, tab = activeTab()) {
  if (tab && tab === activeTab()) $('#status-left').textContent = text;
}

// Links inside documents never navigate the app window. Ctrl/Cmd+click opens web and
// mail links in the system browser; anything else is ignored.
function guardLinks(root) {
  root.addEventListener('click', (e) => {
    const a = e.target.closest('a[href], [data-href]');
    if (!a) return;
    e.preventDefault();
    const href = a.getAttribute('data-href') || a.getAttribute('href') || '';
    if (href.startsWith('#')) {
      const id = decodeURIComponent(href.slice(1));
      const target = root.querySelector(`[id="${CSS.escape(id)}"], a[name="${CSS.escape(id)}"]`);
      target?.scrollIntoView({ block: 'start' });
      return;
    }
    if (!/^(https?:|mailto:)/i.test(href)) return;
    if (e.ctrlKey || e.metaKey) openExternal(href);
    else toast('Ctrl+click to open this link in your browser.');
  });
  root.querySelectorAll('a[href]').forEach((a) => { a.title = `${a.getAttribute('href')}\nCtrl+click to open`; });
}

// Middle-click and Shift+click on a link would open a new window inside the app. Block
// both everywhere; the Rust side also refuses any navigation or new window.
document.addEventListener('auxclick', (e) => {
  if (e.target.closest?.('a[href], [data-href]')) e.preventDefault();
}, true);

function viewerCtx(tab) {
  return {
    toast,
    setStatus: (t) => setStatus(t, tab),
    guardLinks,
    openLink: (url) => openExternal(url),
    readProps: (zip) => readCoreProps(zip).catch(() => ({})),
    // Used by the editors.
    changed: () => markChanged(tab),
    selection: () => { if (tab === activeTab()) editBar.refresh(); },
    save: (as) => save(tab, as),
  };
}

async function createEditor(kind, file, ctx) {
  if (kind === 'word') return (await import('./edit/word-edit.js')).createWordEditor(file, ctx);
  if (kind === 'ppt') return (await import('./edit/ppt-edit.js')).createPptEditor(file, ctx);
  return (await import('./viewers/excel.js')).createExcelView(file, { ...ctx, edit: true });
}

async function createViewer(kind, file, ctx) {
  if (kind === 'word') return (await import('./viewers/word.js')).createWordView(file, ctx);
  if (kind === 'excel' || kind === 'csv') return (await import('./viewers/excel.js')).createExcelView(file, ctx);
  if (kind === 'ppt') return (await import('./viewers/powerpoint.js')).createPowerPointView(file, ctx);
  throw new Error('This file type is not supported.');
}

// ---------- Tabs ----------
function activeTab() {
  return state.tabs.find((t) => t.id === state.active) || null;
}

function errorCard(title, detail) {
  const box = document.createElement('div');
  box.className = 'view';
  box.innerHTML = '<div class="error-card"><div class="home-dog"></div><h2></h2><p></p></div>';
  box.querySelector('.home-dog').innerHTML = mascot();
  box.querySelector('h2').textContent = title;
  box.querySelector('p').textContent = detail;
  return box;
}

async function openItems(items) {
  for (const item of items) await openItem(item);
}

async function openItem(item) {
  const ext = extOf(item.name || item.path || '');
  const kind = KIND_OF[ext];
  if (!kind) {
    toast(`Pitview opens ${EXTENSIONS.map((e) => `.${e}`).join(', ')} files.`);
    return;
  }
  if (item.path) {
    const existing = state.tabs.find((t) => t.path && samePath(t.path, item.path));
    if (existing) { activate(existing.id); return; }
  }
  const tab = { id: ++state.seq, title: item.name || baseName(item.path), path: item.path || null, kind, viewer: null, zoom: 1, query: '' };
  const holder = document.createElement('div');
  holder.className = 'view';
  holder.innerHTML = '<div class="loading"><div class="home-dog"></div><span>Fetching your file…</span></div>';
  holder.querySelector('.home-dog').innerHTML = mascot();
  tab.el = holder;
  state.tabs.push(tab);
  $('#views').append(holder);
  renderTabs();
  activate(tab.id);

  try {
    const file = await loadFile(item);
    tab.size = file.data.byteLength;
    tab.data = file.data;
    const found = checkFile(file.data, kind);
    if (found?.legacy) {
      tab.kind = found.kind;
      tab.legacy = true;
      renderTabs();
    }
    const viewer = await createViewer(tab.kind, file, viewerCtx(tab));
    if (!state.tabs.includes(tab)) { viewer.destroy?.(); return; }
    tab.viewer = viewer;
    holder.replaceWith(viewer.el);
    tab.el = viewer.el;
    if (tab.path) addRecent(tab.path);
    rememberSession();
    if (state.active === tab.id) activate(tab.id);
  } catch (err) {
    console.error(err);
    const card = errorCard(`Couldn't open ${tab.title}`, friendlyError(err, tab.kind));
    holder.replaceWith(card);
    tab.el = card;
    tab.failed = true;
    if (item.path) removeRecent(item.path);
    if (state.active === tab.id) activate(tab.id);
  }
}

function friendlyError(err, kind) {
  if (err instanceof FileCheckError) return err.message;
  const msg = String(err?.message || err);
  // The old-format readers explain their own errors in plain words.
  if (/^(encrypted|old-word|old-biff|old-ppt|not-doc|not-xls|not-ppt|corrupt|empty)$/.test(err?.code || '')) return msg;
  if (/zip|central directory|signature|corrupt/i.test(msg)) {
    return `This doesn't look like a ${KIND_LABEL[kind]} file Pitview can read. It may be damaged or password-protected.`;
  }
  if (/out of memory|allocation|Maximum call stack|Invalid array length|Invalid string length/i.test(msg)) {
    return 'This file is too large or complex for Pitview to show.';
  }
  if (/merge/i.test(msg)) {
    return `This ${KIND_LABEL[kind]} file has damaged merged cells, so Pitview can't show it. Office may be able to repair it.`;
  }
  return msg;
}

function renderTabs() {
  const host = $('#tabs');
  host.replaceChildren();
  for (const t of state.tabs) {
    const b = document.createElement('div');
    b.className = `tab${t.id === state.active ? ' active' : ''}`;
    b.setAttribute('role', 'tab');
    b.tabIndex = 0;
    b.title = t.path || t.title;
    b.innerHTML = `<span class="tab-kind ${t.kind}">${icon(t.kind, 16)}</span><span class="tab-title"></span>${t.dirty ? '<span class="tab-dot" title="Not saved yet"></span>' : ''}<button class="tab-close" title="Close (Ctrl+W)">${icon('close', 14)}</button>`;
    b.querySelector('.tab-title').textContent = t.title;
    b.addEventListener('click', (e) => {
      if (e.target.closest('.tab-close')) closeTab(t.id);
      else activate(t.id);
    });
    b.addEventListener('auxclick', (e) => { if (e.button === 1) closeTab(t.id); });
    b.addEventListener('keydown', (e) => { if (e.key === 'Enter') activate(t.id); });
    host.append(b);
  }
  host.querySelector('.tab.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
}

// The tab row has no scrollbar, so let the mouse wheel move along it.
$('#tabs').addEventListener('wheel', (e) => { e.currentTarget.scrollLeft += e.deltaY; }, { passive: true });

function activate(id) {
  state.active = id;
  const tab = activeTab();
  for (const t of state.tabs) t.el.hidden = t.id !== id;
  $('#home').hidden = !!tab;
  $('#toolbar').hidden = !tab || !tab.viewer;
  renderTabs();
  if (!tab) {
    editBar.show(null);
    setTitle('Pitview');
    $('#status-left').textContent = 'Ready';
    $('#status-right').textContent = '';
    renderRecent();
    return;
  }
  setTitle(`${tab.title} - Pitview`);
  const v = tab.viewer;
  $('#btn-slideshow').hidden = !v?.slideshow;
  $('#btn-print').hidden = !v?.canPrint;
  const canEdit = !!v && !tab.legacy && v.canEdit !== false;
  $('#btn-edit').hidden = !canEdit;
  $('#btn-edit').classList.toggle('on', !!v?.editing);
  $('#btn-edit .label').textContent = v?.editing ? 'Done' : 'Edit';
  $('#btn-save').hidden = !v || (!v.editing && !tab.dirty);
  editBar.show(v?.editing ? v : null);
  $('#find-input').value = tab.query || '';
  $('#find-count').textContent = '';
  $('#info-pop').hidden = true;
  if (v) {
    v.afterShow?.();
    v.setZoom(tab.zoom);
    $('#zoom-label').textContent = `${Math.round(tab.zoom * 100)}%`;
    $('#status-left').textContent = v.status;
    $('#status-right').textContent = `${KIND_LABEL[tab.kind]}${tab.legacy ? ' 97-2003' : ''} · ${formatBytes(tab.size)}${canEdit ? '' : ' · view only'}`;
  } else {
    $('#status-left').textContent = tab.failed ? 'Could not open this file' : 'Opening…';
    $('#status-right').textContent = '';
  }
}

// ---------- Editing and saving ----------
const editBar = createEditBar($('#editbar'), (name, value) => activeTab()?.viewer?.command?.(name, value));

function markChanged(tab) {
  tab.version = (tab.version || 0) + 1;
  if (tab.dirty) return;
  tab.dirty = true;
  renderTabs();
  if (tab === activeTab()) $('#btn-save').hidden = false;
  tellUnsaved();
}
let toldUnsaved = false;
function tellUnsaved() {
  const on = state.tabs.some((t) => t.dirty);
  if (on !== toldUnsaved) { toldUnsaved = on; setUnsaved(on).catch((e) => console.warn(e)); }
}

const toBuffer = (bytes) => (bytes.byteLength === bytes.buffer.byteLength ? bytes.buffer : bytes.slice().buffer);
const working = (tab, on) => { tab.busy = on; document.body.classList.toggle('busy', on); };

// Switches a tab between viewing and editing.
async function setEditing(tab, on) {
  if (!tab?.viewer || tab.busy || !!tab.viewer.editing === on) return;
  if (on && (tab.legacy || tab.viewer.canEdit === false)) {
    toast(tab.legacy ? 'This is an old Office format, which Pitview can show but not change.' : 'This file is too large to edit in Pitview.');
    return;
  }
  working(tab, true);
  const old = tab.viewer;
  const at = old.slide;
  try {
    if (!on && tab.dirty) tab.data = toBuffer(await old.serialize());
    const file = { name: tab.title, path: tab.path, data: tab.data };
    const next = on ? await createEditor(tab.kind, file, viewerCtx(tab)) : await createViewer(tab.kind, file, viewerCtx(tab));
    if (!state.tabs.includes(tab)) { next.destroy?.(); return; }
    old.destroy?.();
    tab.viewer = next;
    tab.el.replaceWith(next.el);
    tab.el = next.el;
    tab.query = '';
    if (tab === activeTab()) activate(tab.id); else next.el.hidden = true;
    if (at) next.goTo?.(at);
    if (on) next.focus?.();
  } catch (err) {
    console.error(err);
    toast(`${on ? 'Couldn\'t open this for editing' : 'Couldn\'t finish editing'}: ${friendlyError(err, tab.kind)}`, 7000);
  } finally { working(tab, false); }
}

// The first save of an opened file goes to a copy, unless the person picks the original.
function copyName(name) {
  const ext = extOf(name);
  return `${name.slice(0, -ext.length - 1).replace(/ \(edited\)$/, '')} (edited).${ext}`;
}

// Returns true when the file was saved.
async function save(tab, as = false) {
  if (!tab?.viewer || tab.busy || (!tab.viewer.editing && !tab.dirty)) return false;
  working(tab, true);
  try {
    const data = tab.viewer.editing ? toBuffer(await tab.viewer.serialize()) : tab.data;
    const { version } = tab;
    const dir = tab.path ? tab.path.slice(0, -baseName(tab.path).length) : null;
    const spot = await saveFile(new Uint8Array(data), { id: as ? null : tab.saveId, name: tab.saveId ? tab.title : copyName(tab.title), dir });
    if (!spot) return false;
    tab.saveId = spot.id;
    if (spot.path) { tab.path = spot.path; addRecent(spot.path); }
    tab.title = spot.name;
    tab.size = data.byteLength;
    if (tab.version === version) tab.dirty = false; // unless something was typed meanwhile
    tellUnsaved();
    rememberSession();
    renderTabs();
    if (tab === activeTab()) {
      setTitle(`${tab.title} - Pitview`);
      $('#btn-save').hidden = !tab.viewer.editing && !tab.dirty;
      $('#status-right').textContent = `${KIND_LABEL[tab.kind]} · ${formatBytes(tab.size)}`;
    }
    toast(`Saved ${tab.title}`);
    return true;
  } catch (err) {
    console.error(err);
    const msg = String(err?.message || err);
    if (/changed outside Pitview/.test(msg)) {
      working(tab, false);
      const choice = await ask('This file changed outside Pitview', 'Another program saved it since you last did. Save your version under another name to keep both.', [['as', 'Save under another name'], ['cancel', 'Cancel']]);
      return choice === 'as' ? save(tab, true) : false;
    }
    toast(`Couldn't save: ${msg}`, 8000);
    return false;
  } finally { working(tab, false); }
}

// Asks about unsaved changes. Returns true when the tab may go.
async function mayClose(tab) {
  if (!tab.dirty) return true;
  activate(tab.id);
  const choice = await ask(`Save changes to ${tab.title}?`, 'Your changes will be lost if you don\'t save them.', [['save', 'Save'], ['drop', 'Don\'t save'], ['cancel', 'Cancel']]);
  return choice === 'drop' || (choice === 'save' && save(tab));
}

async function closeTab(id) {
  const found = state.tabs.find((t) => t.id === id);
  if (!found || found.asking) return;
  found.asking = true;
  const ok = await mayClose(found);
  found.asking = false;
  const i = state.tabs.indexOf(found);
  if (!ok || i < 0) return;
  const [tab] = state.tabs.splice(i, 1);
  tellUnsaved();
  tab.viewer?.destroy?.();
  tab.el.remove();
  rememberSession();
  if (state.active === id) state.active = state.tabs[Math.min(i, state.tabs.length - 1)]?.id ?? null;
  activate(state.active);
}

// Open files are remembered so the home screen can offer to reopen them next time.
function rememberSession() {
  saveSession(state.tabs.filter((t) => t.path && !t.failed).map((t) => t.path));
}

function renderSession() {
  const btn = $('#home-session');
  const paths = state.tabs.length ? [] : getSession();
  btn.hidden = !paths.length;
  if (!paths.length) return;
  btn.querySelector('span:last-child').textContent = `Reopen last files (${paths.length})`;
  btn.onclick = () => openItems(paths.map((p) => ({ name: baseName(p), path: p })));
}

function renderRecent() {
  renderSession();
  const list = getRecent();
  $('#recent').hidden = !list.length;
  const ul = $('#recent-list');
  ul.replaceChildren();
  for (const r of list) {
    const li = document.createElement('li');
    const b = document.createElement('button');
    const kind = KIND_OF[extOf(r.path)] || 'word';
    b.innerHTML = `<span class="tab-kind ${kind}">${icon(kind, 18)}</span><span style="min-width:0"><div class="r-name"></div><div class="r-path"></div></span>`;
    b.querySelector('.r-name').textContent = baseName(r.path);
    b.querySelector('.r-path').textContent = r.path;
    b.addEventListener('click', () => openItem({ name: baseName(r.path), path: r.path }));
    li.append(b);
    ul.append(li);
  }
}

// ---------- Zoom, find, print, info ----------
function setZoom(z) {
  const tab = activeTab();
  if (!tab?.viewer) return;
  tab.zoom = Math.max(0.25, Math.min(4, Math.round(z * 100) / 100));
  tab.viewer.setZoom(tab.zoom);
  $('#zoom-label').textContent = `${Math.round(tab.zoom * 100)}%`;
}
function zoomStep(dir) {
  const tab = activeTab();
  if (!tab?.viewer) return;
  const z = tab.zoom;
  const next = dir > 0 ? ZOOM_STEPS.find((s) => s > z + 0.001) : [...ZOOM_STEPS].reverse().find((s) => s < z - 0.001);
  setZoom(next ?? z);
}

let findTimer;
async function runFind() {
  const tab = activeTab();
  if (!tab?.viewer) return 0;
  const q = $('#find-input').value;
  tab.query = q;
  const n = await tab.viewer.find(q);
  if (tab.query !== q) return n; // a newer search started while this one ran
  tab.findLabel = `${n.toLocaleString()}${tab.viewer.findCapped ? '+' : ''}`;
  $('#find-count').textContent = q ? (n ? `0 of ${tab.findLabel}` : 'No match') : '';
  if (tab.viewer.findCapped) toast(`Showing the first ${n.toLocaleString()} matches. Type more of the word to narrow it down.`);
  tab.findTotal = n;
  if (n) stepFind(1);
  return n;
}
function stepFind(dir) {
  const tab = activeTab();
  if (!tab?.viewer || !tab.findTotal) return;
  const i = tab.viewer.findStep(dir);
  if (i >= 0) $('#find-count').textContent = `${(i + 1).toLocaleString()} of ${tab.findLabel || tab.findTotal}`;
}

function showInfo() {
  const pop = $('#info-pop');
  if (!pop.hidden) { pop.hidden = true; return; }
  const tab = activeTab();
  if (!tab?.viewer) return;
  const p = tab.viewer.props || {};
  const rows = [
    ['File', tab.title],
    ['Location', tab.path || ''],
    ['Size', formatBytes(tab.size)],
    ['Title', p.title],
    ['Author', p.author],
    ['Last saved by', p.lastModifiedBy],
    ['Created', formatDate(p.created)],
    ['Modified', formatDate(p.modified)],
  ].filter(([, v]) => v);
  pop.innerHTML = '<h3>File info</h3><dl></dl>';
  const dl = pop.querySelector('dl');
  for (const [k, v] of rows) {
    const dt = document.createElement('dt');
    dt.textContent = k;
    const dd = document.createElement('dd');
    dd.textContent = v;
    dl.append(dt, dd);
  }
  pop.hidden = false;
}

async function openDialog() {
  try {
    const items = await pickFiles($('#file-input'));
    await openItems(items);
  } catch (err) {
    toast(String(err?.message || err));
  }
}

// ---------- Wiring ----------
$('#btn-open').addEventListener('click', openDialog);
$('#home-open').addEventListener('click', openDialog);
$('#btn-theme').addEventListener('click', () => applyTheme(document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark'));
$('#btn-zoom-in').addEventListener('click', () => zoomStep(1));
$('#btn-zoom-out').addEventListener('click', () => zoomStep(-1));
$('#zoom-label').addEventListener('click', () => setZoom(1));
$('#btn-fit').addEventListener('click', () => { const v = activeTab()?.viewer; if (v) setZoom(v.fitZoom()); });
function printActive() {
  const v = activeTab()?.viewer;
  if (!v?.canPrint) return;
  if (v.print) v.print();
  else window.print();
}
$('#btn-print').addEventListener('click', printActive);
const toggleEdit = () => { const t = activeTab(); if (t) setEditing(t, !t.viewer?.editing); };
$('#btn-edit').addEventListener('click', toggleEdit);
$('#btn-save').addEventListener('mousedown', (e) => e.preventDefault()); // keep the caret where it is
$('#btn-save').addEventListener('click', () => save(activeTab()));
$('#btn-info').addEventListener('click', showInfo);
$('#btn-slideshow').addEventListener('click', () => activeTab()?.viewer?.slideshow?.());
$('#btn-find-next').addEventListener('click', () => stepFind(1));
$('#btn-find-prev').addEventListener('click', () => stepFind(-1));
$('#find-input').addEventListener('input', () => { clearTimeout(findTimer); findTimer = setTimeout(runFind, 200); });
$('#find-input').addEventListener('keydown', (e) => {
  if (e.key === 'Enter') { e.preventDefault(); clearTimeout(findTimer); if (activeTab()?.query !== e.target.value) runFind(); else stepFind(e.shiftKey ? -1 : 1); }
  if (e.key === 'Escape') { e.target.value = ''; runFind(); e.target.blur(); }
});
document.addEventListener('click', (e) => {
  if (!e.target.closest('#info-pop, #btn-info')) $('#info-pop').hidden = true;
});

const EDIT_KEYS = { z: 'undo', y: 'redo', b: 'bold', i: 'italic', u: 'underline' };
window.addEventListener('keydown', (e) => {
  const mod = e.ctrlKey || e.metaKey;
  const key = e.key.toLowerCase();
  if (mod && !e.altKey && EDIT_KEYS[key] && activeTab()?.viewer?.editing && !e.target.closest?.('input, textarea, select')) {
    e.preventDefault();
    activeTab().viewer.command(key === 'z' && e.shiftKey ? 'redo' : EDIT_KEYS[key]);
    editBar.refresh();
    return;
  }
  if (mod && key === 's') { e.preventDefault(); save(activeTab(), e.shiftKey); return; }
  if (mod && key === 'e') { e.preventDefault(); toggleEdit(); return; }
  if (mod && e.key.toLowerCase() === 'o') { e.preventDefault(); openDialog(); }
  else if (mod && e.key.toLowerCase() === 'f') { e.preventDefault(); if (activeTab()?.viewer) { $('#find-input').focus(); $('#find-input').select(); } }
  else if (mod && e.key.toLowerCase() === 'w') { e.preventDefault(); if (state.active) closeTab(state.active); }
  else if (mod && (e.key === '=' || e.key === '+')) { e.preventDefault(); zoomStep(1); }
  else if (mod && e.key === '-') { e.preventDefault(); zoomStep(-1); }
  else if (mod && e.key === '0') { e.preventDefault(); setZoom(1); }
  else if (mod && e.key === 'Tab') {
    e.preventDefault();
    const i = state.tabs.findIndex((t) => t.id === state.active);
    const next = state.tabs[(i + (e.shiftKey ? -1 : 1) + state.tabs.length) % state.tabs.length];
    if (next) activate(next.id);
  } else if (mod && e.key.toLowerCase() === 'p') {
    e.preventDefault();
    printActive();
  } else if (e.key === 'F5') {
    e.preventDefault();
    activeTab()?.viewer?.slideshow?.(e.shiftKey ? undefined : 0);
  }
});

// Ctrl + mouse wheel zooms, like Office.
window.addEventListener('wheel', (e) => {
  if (!(e.ctrlKey || e.metaKey) || !activeTab()?.viewer) return;
  e.preventDefault();
  zoomStep(e.deltaY < 0 ? 1 : -1);
}, { passive: false });

onDrop({
  enter: () => { $('#drop-overlay').hidden = false; },
  leave: () => { $('#drop-overlay').hidden = true; },
  drop: (items) => openItems(items),
}).catch((e) => console.warn('Drag and drop unavailable', e));

let closing = false;
onCloseRequest({
  unsaved: () => state.tabs.some((t) => t.dirty),
  async ask() {
    if (closing) return;
    closing = true;
    try {
      for (const tab of state.tabs.filter((t) => t.dirty)) if (!await mayClose(tab)) return;
      await closeWindow();
    } finally { closing = false; }
  },
}).catch((e) => console.warn('Close check unavailable', e));

onOpenRequests((items) => openItems(items)).catch((e) => console.warn('Open-with unavailable', e));

if (isTauri) document.addEventListener('contextmenu', (e) => {
  // Keep the right-click menu for copying text, but hide the browser's reload and inspect items in release builds.
  if (!import.meta.env.DEV && !window.getSelection()?.toString() && !e.target.closest?.('[contenteditable="true"], input, textarea')) e.preventDefault();
});

renderRecent();
activate(null);

// Used by the automated screenshot and smoke tests in the browser preview. Not exposed in
// the desktop app's release build.
if (!isTauri || import.meta.env.DEV) window.pitview = {
  openBuffer: (name, data) => openItem({ name, data }),
  state,
  activate,
  closeTab,
  setEditing: (on) => setEditing(activeTab(), on),
  save: (as) => save(activeTab(), as),
  runFind: async (q) => { $('#find-input').value = q; return runFind(); },
};
