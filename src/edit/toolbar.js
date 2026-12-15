// The formatting bar shown while a file is being edited. Each editor lists the groups it
// wants; the bar sends commands to it and shows its state.
import { icon } from '../icons.js';

const FONTS = ['Aptos', 'Arial', 'Calibri', 'Cambria', 'Comic Sans MS', 'Consolas', 'Courier New', 'Georgia', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 72, 96];
const COLORS = ['000000', '404040', '7F7F7F', 'BFBFBF', 'FFFFFF', 'C00000', 'FF0000', 'ED7D31', 'FFC000', 'FFFF00', '92D050', '00B050', '00B0F0', '0070C0', '002060', '7030A0'];
const FORMATS = [
  ['General', 'General'], ['#,##0', 'Whole number'], ['#,##0.00', 'Number'], ['"R" #,##0.00', 'Rand (R)'], ['"$"#,##0.00', 'Dollar ($)'], ['"€"#,##0.00', 'Euro (€)'], ['"£"#,##0.00', 'Pound (£)'],
  ['0%', 'Percent'], ['0.00%', 'Percent, 2 decimals'], ['yyyy-mm-dd', 'Date'], ['@', 'Text'],
];

const btn = (cmd, title, ic, value) => `<button class="icon-btn" data-cmd="${cmd}"${value ? ` data-value="${value}"` : ''} title="${title}" aria-label="${title}">${icon(ic)}</button>`;
const label = (cmd, title, html) => `<button class="icon-btn glyph" data-cmd="${cmd}" title="${title}" aria-label="${title}">${html}</button>`;
const aligns = () => btn('align', 'Align left', 'alignLeft', 'left') + btn('align', 'Centre', 'alignCenter', 'center') + btn('align', 'Align right', 'alignRight', 'right');
const GROUPS = {
  style: () => '<select data-cmd="style" title="Paragraph style" class="wide"></select>',
  font: () => '<select data-cmd="font" title="Font" class="wide"></select>',
  size: () => '<select data-cmd="size" title="Text size"></select>',
  text: () => label('bold', 'Bold (Ctrl+B)', '<b>B</b>') + label('italic', 'Italic (Ctrl+I)', '<i>I</i>') + label('underline', 'Underline (Ctrl+U)', '<u>U</u>') + label('strike', 'Strikethrough', '<s>S</s>'),
  color: () => '<button class="icon-btn glyph" data-menu="color" title="Text colour" aria-label="Text colour"><span class="ink">A</span></button>',
  fill: () => `<button class="icon-btn" data-menu="fill" title="Fill colour" aria-label="Fill colour">${icon('fill')}</button>`,
  align: () => aligns() + btn('align', 'Justify', 'alignJustify', 'justify'),
  align3: aligns,
  list: () => btn('bullet', 'Bullets', 'bullets') + btn('number', 'Numbering', 'numbers') + btn('outdent', 'Less indent (Shift+Tab)', 'outdent') + btn('indent', 'More indent (Tab)', 'indent'),
  row: () => btn('rowAdd', 'Add a table row below', 'rowAdd') + btn('rowDelete', 'Delete this table row', 'rowDelete'),
  rowCsv: () => btn('rowAdd', 'Insert a row below', 'rowAdd') + btn('rowDelete', 'Delete the selected rows', 'rowDelete'),
  numFmt: () => `<select data-cmd="numFmt" title="Number format" class="wide">${FORMATS.map(([v, n]) => `<option value="${v.replace(/"/g, '&quot;')}">${n}</option>`).join('')}</select>`,
  slides: () => btn('slideAdd', 'New slide', 'slideAdd') + btn('slideCopy', 'Duplicate slide', 'copy') + btn('slideUp', 'Move slide up', 'up') + btn('slideDown', 'Move slide down', 'down') + btn('slideDelete', 'Delete slide', 'trash'),
  object: () => btn('textBox', 'Add a text box', 'textBox') + btn('objectDelete', 'Delete the selected object (Delete)', 'close'),
};

export function createEditBar(host, run) {
  let editor = null;
  const menu = document.createElement('div');
  menu.className = 'color-menu popover';
  menu.hidden = true;
  document.body.append(menu);

  const option = (sel, value, text = value) => {
    if (!Array.from(sel.options).some((o) => o.value === String(value))) sel.add(new Option(text, value));
  };

  function refresh() {
    if (!editor) return;
    const s = editor.toolbarState();
    for (const n of ['bold', 'italic', 'underline', 'strike', 'bullet', 'number']) host.querySelector(`[data-cmd="${n}"]`)?.classList.toggle('on', !!s[n]);
    host.querySelectorAll('[data-cmd="align"]').forEach((b) => b.classList.toggle('on', b.dataset.value === s.align));
    const set = (n, v) => {
      const sel = host.querySelector(`select[data-cmd="${n}"]`);
      if (!sel || document.activeElement === sel) return;
      if (v === null || v === undefined) { sel.selectedIndex = -1; return; }
      option(sel, v);
      sel.value = String(v);
    };
    set('font', s.font);
    set('size', s.size);
    set('numFmt', s.numFmt);
    set('style', s.style);
    if ('table' in s) host.querySelectorAll('[data-cmd="rowAdd"], [data-cmd="rowDelete"]').forEach((b) => { b.disabled = !s.table; });
    const ink = host.querySelector('.ink');
    if (ink) ink.style.borderBottomColor = s.color ? `#${s.color}` : '';
  }

  function show(next) {
    menu.hidden = true;
    editor = next;
    host.hidden = !next;
    if (!next) { host.replaceChildren(); return; }
    host.innerHTML = `<div class="group">${btn('undo', 'Undo (Ctrl+Z)', 'undo')}${btn('redo', 'Redo (Ctrl+Y)', 'redo')}</div>${next.tools.map((t) => `<div class="group">${GROUPS[t]()}</div>`).join('')}`;
    const fill = (name, list) => { const sel = host.querySelector(`[data-cmd="${name}"]`); if (sel) for (const [v, t] of list) option(sel, v, t); };
    fill('style', (next.styles || []).map((s) => [s.id, s.label]));
    fill('font', FONTS.map((f) => [f, f]));
    fill('size', SIZES.map((s) => [s, s]));
    refresh();
  }

  // Keep the text selection: buttons must not take the focus.
  host.addEventListener('mousedown', (e) => { if (!e.target.closest('select')) e.preventDefault(); });
  menu.addEventListener('mousedown', (e) => { if (!e.target.closest('input, label')) e.preventDefault(); });
  const send = (name, value) => { run(name, value); refresh(); };
  host.addEventListener('click', (e) => {
    const m = e.target.closest('[data-menu]');
    if (m) {
      const which = m.dataset.menu;
      if (!menu.hidden && menu.dataset.for === which) { menu.hidden = true; return; }
      menu.dataset.for = which;
      menu.innerHTML = `<div class="swatches">${COLORS.map((c) => `<button data-color="${c}" style="background:#${c}" title="#${c}" aria-label="Colour ${c}"></button>`).join('')}</div>`
        + `${which === 'fill' ? '<button class="text-btn" data-color="">No fill</button>' : ''}<label class="text-btn">Other… <input type="color"></label>`;
      const r = m.getBoundingClientRect();
      menu.style.left = `${Math.max(8, Math.min(r.left, window.innerWidth - 240))}px`;
      menu.style.top = `${r.bottom + 4}px`;
      menu.hidden = false;
      return;
    }
    const b = e.target.closest('button[data-cmd]');
    if (b && !b.disabled) send(b.dataset.cmd, b.dataset.value);
  });
  host.addEventListener('change', (e) => {
    const sel = e.target.closest('select[data-cmd]');
    if (!sel) return;
    const v = sel.dataset.cmd === 'size' ? +sel.value : sel.value;
    sel.blur();
    send(sel.dataset.cmd, v);
  });
  menu.addEventListener('click', (e) => {
    const b = e.target.closest('[data-color]');
    if (b) { menu.hidden = true; send(menu.dataset.for, b.dataset.color || null); }
  });
  menu.addEventListener('change', (e) => { if (e.target.type === 'color') { menu.hidden = true; send(menu.dataset.for, e.target.value.slice(1).toUpperCase()); } });
  document.addEventListener('mousedown', (e) => { if (!menu.hidden && !menu.contains(e.target) && !e.target.closest('[data-menu]')) menu.hidden = true; });

  let raf = 0;
  return { show, refresh: () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; refresh(); }); } };
}

// A question with buttons, in the app's own style. Resolves with the chosen key; Esc = last.
export function ask(title, detail, buttons) {
  return new Promise((resolve) => {
    const back = document.createElement('div');
    back.className = 'ask-back';
    back.innerHTML = '<div class="ask" role="alertdialog" aria-modal="true" aria-labelledby="ask-title"><h2 id="ask-title"></h2><p></p><div class="ask-buttons"></div></div>';
    back.querySelector('h2').textContent = title;
    back.querySelector('p').textContent = detail;
    const before = document.activeElement;
    const row = back.querySelector('.ask-buttons');
    const onKey = (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') { e.preventDefault(); done(buttons[buttons.length - 1][0]); }
      else if (e.key === 'Tab') {
        e.preventDefault();
        const all = Array.from(row.children);
        all[(all.indexOf(document.activeElement) + (e.shiftKey ? -1 : 1) + all.length) % all.length].focus();
      } else if (e.key !== 'Enter' && e.key !== ' ') e.preventDefault();
    };
    function done(key) {
      back.remove();
      window.removeEventListener('keydown', onKey, true);
      before?.focus?.({ preventScroll: true });
      resolve(key);
    }
    buttons.forEach(([key, text], i) => {
      const b = document.createElement('button');
      b.className = i ? 'secondary-btn' : 'primary-btn';
      b.textContent = text;
      b.addEventListener('click', () => done(key));
      row.append(b);
    });
    window.addEventListener('keydown', onKey, true);
    document.body.append(back);
    row.firstElementChild.focus();
  });
}
