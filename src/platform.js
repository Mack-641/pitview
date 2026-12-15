// Desktop (Tauri) and browser differences live here, so the viewers never need to know.
export const isTauri = typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window;

export const EXTENSIONS = ['docx', 'docm', 'doc', 'xlsx', 'xlsm', 'xls', 'csv', 'pptx', 'pptm', 'ppt'];
// Largest file Pitview opens. The Rust side enforces the same limit.
export const MAX_BYTES = 100 * 1024 * 1024;

export function extOf(name) {
  const m = /\.([^.\\/]+)$/.exec(name || '');
  return m ? m[1].toLowerCase() : '';
}

export function baseName(path) {
  return String(path).split(/[\\/]/).pop();
}

let core, dialog, opener, event, webview, win;
async function tauri() {
  if (!core) {
    [core, dialog, opener, event, webview, win] = await Promise.all([
      import('@tauri-apps/api/core'),
      import('@tauri-apps/plugin-dialog'),
      import('@tauri-apps/plugin-opener'),
      import('@tauri-apps/api/event'),
      import('@tauri-apps/api/webview'),
      import('@tauri-apps/api/window'),
    ]);
  }
  return { core, dialog, opener, event, webview, win };
}

// Reads a file chosen by path (desktop only). Returns { name, path, data }.
export async function readPath(path) {
  const { core } = await tauri();
  const data = await core.invoke('read_file', { path });
  return { name: baseName(path), path, data: data instanceof ArrayBuffer ? data : new Uint8Array(data).buffer };
}

// Saves a file (desktop: through Rust, which only writes where the user said; browser: a download).
// `id` is the permission from an earlier save of the same file. Returns { id, path, name },
// or null when the user cancels the dialog.
export async function saveFile(bytes, { id = null, name, dir = null }) {
  if (!isTauri) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([bytes]));
    a.download = name;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
    return { id: 1, path: null, name };
  }
  const { core } = await tauri();
  const spot = id ? { id } : await core.invoke('choose_save_path', { name, dir });
  if (!spot) return null;
  const path = await core.invoke('write_file', bytes, { headers: { 'x-save-id': String(spot.id) } });
  return { id: spot.id, path, name: baseName(path) };
}

// Tells Rust whether closing the window would lose work, so it asks first.
export async function setUnsaved(on) {
  if (!isTauri) return;
  const { core } = await tauri();
  await core.invoke('set_unsaved', { on });
}
export async function onCloseRequest({ unsaved, ask }) {
  if (!isTauri) {
    window.addEventListener('beforeunload', (e) => { if (unsaved()) e.preventDefault(); });
    return;
  }
  const { event } = await tauri();
  await event.listen('close-requested', () => ask());
}
export async function closeWindow() {
  const { core } = await tauri();
  await core.invoke('close_window');
}

// Shows an Open dialog. Returns a list of { name, path?, data } or loaders for desktop paths.
export async function pickFiles(fileInput) {
  if (isTauri) {
    const { dialog } = await tauri();
    const picked = await dialog.open({
      multiple: true,
      directory: false,
      filters: [
        { name: 'Office files', extensions: EXTENSIONS },
        { name: 'Word', extensions: ['docx', 'docm', 'doc'] },
        { name: 'Excel', extensions: ['xlsx', 'xlsm', 'xls', 'csv'] },
        { name: 'PowerPoint', extensions: ['pptx', 'pptm', 'ppt'] },
      ],
    });
    if (!picked) return [];
    return (Array.isArray(picked) ? picked : [picked]).map((p) => ({ name: baseName(p), path: p }));
  }
  return new Promise((resolve) => {
    fileInput.value = '';
    fileInput.onchange = () => resolve(Array.from(fileInput.files || []).map(browserFile));
    fileInput.click();
  });
}

export function browserFile(file) {
  return { name: file.name, file, size: file.size };
}

// Turns any of the shapes above into { name, path, data }.
export async function loadFile(item) {
  if (item.data) return item;
  if (item.file) {
    if (item.file.size > MAX_BYTES) throw new Error('This file is larger than 100 MB, the most Pitview opens.');
    return { name: item.name, data: await item.file.arrayBuffer() };
  }
  if (item.path) return readPath(item.path);
  throw new Error('Nothing to open.');
}

// Files passed on the command line or by "Open with", plus later hand-offs from a second launch.
export async function onOpenRequests(handler) {
  if (!isTauri) return;
  const { core, event, webview } = await tauri();
  // Listen first, then ask for the files that arrived before the page loaded, so a file
  // handed over in between is not missed. Opening the same path twice just focuses its tab.
  await event.listen('open-files', (e) => {
    const paths = e.payload || [];
    if (paths.length) handler(paths.map((p) => ({ name: baseName(p), path: p })));
  });
  const initial = await core.invoke('initial_files');
  if (initial?.length) handler(initial.map((p) => ({ name: baseName(p), path: p })));
  return webview.getCurrentWebview();
}

// Drag and drop. Tauri gives paths; the browser gives File objects.
export async function onDrop({ enter, leave, drop }) {
  if (isTauri) {
    const { webview } = await tauri();
    await webview.getCurrentWebview().onDragDropEvent((e) => {
      const t = e.payload.type;
      if (t === 'enter' || t === 'over') enter();
      else if (t === 'leave') leave();
      else if (t === 'drop') {
        leave();
        const paths = (e.payload.paths || []).filter((p) => EXTENSIONS.includes(extOf(p)));
        if (paths.length) drop(paths.map((p) => ({ name: baseName(p), path: p })));
      }
    });
    return;
  }
  let depth = 0;
  window.addEventListener('dragenter', (e) => { if (hasFiles(e)) { depth++; enter(); e.preventDefault(); } });
  window.addEventListener('dragover', (e) => { if (hasFiles(e)) e.preventDefault(); });
  window.addEventListener('dragleave', () => { if (--depth <= 0) { depth = 0; leave(); } });
  window.addEventListener('drop', (e) => {
    e.preventDefault(); depth = 0; leave();
    const files = Array.from(e.dataTransfer?.files || []).filter((f) => EXTENSIONS.includes(extOf(f.name)));
    if (files.length) drop(files.map(browserFile));
  });
}
function hasFiles(e) { return Array.from(e.dataTransfer?.types || []).includes('Files'); }

// External links from documents open in the system browser, never inside the app.
export async function openExternal(url) {
  if (!/^(https?:|mailto:)/i.test(url)) return false;
  if (isTauri) {
    const { opener } = await tauri();
    await opener.openUrl(url);
  } else {
    window.open(url, '_blank', 'noopener,noreferrer');
  }
  return true;
}

export async function setFullscreen(on) {
  if (isTauri) {
    const { win } = await tauri();
    await win.getCurrentWindow().setFullscreen(on);
  } else if (on) {
    await document.documentElement.requestFullscreen?.().catch(() => {});
  } else if (document.fullscreenElement) {
    await document.exitFullscreen().catch(() => {});
  }
}

export async function setTitle(title) {
  document.title = title;
  if (isTauri) {
    const { win } = await tauri();
    await win.getCurrentWindow().setTitle(title).catch(() => {});
  }
}

// Recent files are only kept on the desktop, where a path can be opened again.
const RECENT_KEY = 'pitview.recent';
export function getRecent() {
  try { return JSON.parse(localStorage.getItem(RECENT_KEY) || '[]').filter((r) => r && r.path); } catch { return []; }
}
export function addRecent(path) {
  if (!isTauri || !path) return;
  const list = [{ path, at: Date.now() }, ...getRecent().filter((r) => !samePath(r.path, path))].slice(0, 8);
  localStorage.setItem(RECENT_KEY, JSON.stringify(list));
}
export function removeRecent(path) {
  localStorage.setItem(RECENT_KEY, JSON.stringify(getRecent().filter((r) => !samePath(r.path, path))));
}

// Windows paths ignore case (C:\Docs\A.xlsx is c:\docs\a.xlsx); others don't.
export function samePath(a, b) {
  if (a === b) return true;
  if (!a || !b) return false;
  const win = /^[a-z]:[\\/]|^\\\\/i;
  if (win.test(a) && win.test(b)) return a.replace(/\//g, '\\').toLowerCase() === b.replace(/\//g, '\\').toLowerCase();
  return false;
}

// The files open when the app was last used, offered on the home screen.
const SESSION_KEY = 'pitview.session';
export function getSession() {
  if (!isTauri) return [];
  try { return JSON.parse(localStorage.getItem(SESSION_KEY) || '[]').filter((p) => typeof p === 'string').slice(0, 20); } catch { return []; }
}
export function saveSession(paths) {
  if (!isTauri) return;
  // Keep the last non-empty set, so closing every tab before quitting still leaves it.
  if (paths.length) localStorage.setItem(SESSION_KEY, JSON.stringify(paths.slice(0, 20)));
}
