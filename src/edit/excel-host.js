// Adding or removing rows and columns changes the whole workbook file, so the changed file
// is opened again as a new grid. This keeps the earlier grids (with their own undo lists)
// so Undo can step back to them, and makes the set look like one editor to the app.
import { restructure } from './xlsx-structure.js';

const KEEP = 8;                    // earlier grids kept for Undo
const KEEP_BIG = 2;                // the same for files over BIG bytes
const BIG = 8 * 1024 * 1024;

export async function createWorkbookEditor(file, ctx, open) {
  const el = document.createElement('div');
  el.className = 'view excel-host';
  const steps = [];
  let at = 0;
  let zoom = 1;
  let job = null;

  const inner = {
    ...ctx,
    edit: true,
    edited() { for (const v of steps.splice(at + 1)) v.destroy(); ctx.changed(); },
    structure: (sheet, ops, place) => run(sheet, ops, place),
  };
  const grid = (data, extra = {}) => open({ ...file, data }, { ...inner, ...extra });
  steps.push(await grid(file.data));
  const now = () => steps[at];
  el.append(now().el);

  function show(i, place) {
    const keep = place || now().place();
    at = i;
    el.replaceChildren(now().el);
    now().setZoom(zoom);
    now().goPlace(keep);
    ctx.setStatus(now().status);
    ctx.selection();
  }

  function run(sheet, ops, place) {
    if (job) return job;
    const from = now();
    const back = { ...from.place(), ...place, reveal: true };
    from.el.inert = true;
    document.body.classList.add('busy');
    job = (async () => {
      try {
        const { default: JSZip } = await import('jszip');
        const { zipBytes } = await import('./xml.js');
        const zip = await JSZip.loadAsync(await from.serialize());
        const recalc = await restructure(zip, sheet, ops);
        const bytes = await zipBytes(zip);
        const next = await grid(bytes.buffer, { recalc });
        for (const v of steps.splice(at + 1)) v.destroy();
        from.clearRedo();
        steps.push(next);
        while (steps.length - 1 > (file.data.byteLength > BIG ? KEEP_BIG : KEEP)) { steps.shift().destroy(); }
        show(steps.length - 1, back);
        ctx.changed();
      } catch (e) {
        if (!/^[A-Z].*\.$/s.test(e.message)) console.error(e);
        ctx.toast(/^[A-Z].*\.$/s.test(e.message) ? e.message : `Couldn't do that: ${e.message}`, 7000);
      } finally {
        from.el.inert = false;
        document.body.classList.remove('busy');
        job = null;
        now().focus();
      }
    })();
    return job;
  }

  const own = {
    el,
    command(name, value) {
      if (job) return;
      if (name === 'undo' && !now().live && !now().canUndo && at > 0) { show(at - 1); ctx.changed(); return; }
      if (name === 'redo' && !now().live && !now().canRedo && at < steps.length - 1) { show(at + 1); ctx.changed(); return; }
      now().command(name, value);
    },
    async serialize() { await job; return now().serialize(); },
    setZoom(z) { zoom = z; now().setZoom(z); },
    getZoom: () => zoom,
    destroy() { for (const v of steps) v.destroy(); },
  };
  return new Proxy(own, { get: (t, k) => (k in t ? t[k] : now()[k]), has: (t, k) => k in t || k in now() });
}
