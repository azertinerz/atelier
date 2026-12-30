// Utilitaires d'interface : création d'éléments, ruban, dialogues, fichiers.

export const LIBS = {
  jszip: 'https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js',
  mammoth: 'https://cdn.jsdelivr.net/npm/mammoth@1.8.0/mammoth.browser.min.js',
  xlsx: 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js',
  pptxgen: 'https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js',
};


const ICONS = {
  undo: 'M9 14 4 9l5-5M4 9h10a6 6 0 0 1 0 12h-3', redo: 'M15 14l5-5-5-5M20 9H10a6 6 0 0 0 0 12h3',
  alignLeft: 'M4 6h16M4 10h10M4 14h16M4 18h10', alignCenter: 'M4 6h16M7 10h10M4 14h16M7 18h10', alignRight: 'M4 6h16M10 10h10M4 14h16M10 18h10', justify: 'M4 6h16M4 10h16M4 14h16M4 18h16',
  bullets: 'M9 6h11M9 12h11M9 18h11M4.5 6h.01M4.5 12h.01M4.5 18h.01', numbers: 'M10 6h10M10 12h10M10 18h10M4 5l1.5-1v4M4 15.5c0-1.2 2.5-1.2 2.5 0S4 17.5 4 19h2.5',
  indent: 'M4 6h16M11 10h9M11 14h9M4 18h16M4 10l3 2-3 2', outdent: 'M4 6h16M11 10h9M11 14h9M4 18h16M7 10l-3 2 3 2',
  top: 'M4 4h16M12 20V9M8 12l4-4 4 4', middle: 'M4 12h16M12 3v5M9.5 6 12 8.5 14.5 6M12 21v-5M9.5 18 12 15.5 14.5 18', bottom: 'M4 20h16M12 4v11M8 12l4 4 4-4',
  table: 'M3 5h18v14H3zM3 10h18M3 15h18M9 5v14M15 5v14', grid: 'M4 4h16v16H4zM4 9.5h16M4 14.5h16M9.5 4v16M14.5 4v16', borders: 'M4 4h16v16H4zM12 4v16M4 12h16',
  image: 'M4 5h16v14H4zM4 16l4.5-4.5 3.5 3.5 3-3 5 5M9 9.5h.01', link: 'M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1M14 10a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1',
  search: 'M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14zM20 20l-4-4', plus: 'M12 5v14M5 12h14', trash: 'M5 7h14M10 7V4h4v3M7 7l1 13h8l1-13',
  copy: 'M9 9h10v11H9zM5 15V4h10', paste: 'M8 5H6v15h12V5h-2M9 3h6v4H9z', cut: 'M8.5 8.5 20 20M8.5 15.5 20 4M6 9a3 3 0 1 0 0-6 3 3 0 0 0 0 6zM6 21a3 3 0 1 0 0-6 3 3 0 0 0 0 6z',
  sum: 'M17 5H7l6 7-6 7h10', sortAsc: 'M7 4v16M4 17l3 3 3-3M13 6h4M13 12h6M13 18h8', sortDesc: 'M7 4v16M4 17l3 3 3-3M13 6h8M13 12h6M13 18h4',
  fillDown: 'M12 3v13M7 11l5 5 5-5M5 20h14', fillRight: 'M3 12h13M11 7l5 5-5 5M20 5v14', eraser: 'M9 20h11M4.5 15.5 14 6l5 5-8.5 9H8z', wrap: 'M4 6h16M4 12h13a3 3 0 0 1 0 6h-4M4 18h5M14 16l-2 2 2 2',
  chartBar: 'M5 20V10M12 20V4M19 20v-7M3 20h18', chartLine: 'M3 20h18M4 16l5-6 4 3 6-8', chartPie: 'M11 4a8.5 8.5 0 1 0 9 9h-9zM14.5 3v6.5H21A6.5 6.5 0 0 0 14.5 3z',
  play: 'M7 4l13 8-13 8z', playFrom: 'M5 4v16M9.5 4.5 20 12 9.5 19.5z', textBox: 'M4 5h16v14H4zM9 9h6M12 9v7', shapes: 'M4 13h7v7H4zM16.5 11a4 4 0 1 0 0-8 4 4 0 0 0 0 8zM17 14l4 7h-8z',
  front: 'M12 3l8 4.5-8 4.5-8-4.5zM4 12l8 4.5 8-4.5M4 16l8 4.5 8-4.5', back: 'M12 12l8 4.5-8 4.5-8-4.5zM4 12l8-4.5 8 4.5M4 8l8-4.5L20 8',
  up: 'M12 19V5M6 11l6-6 6 6', down: 'M12 5v14M6 13l6 6 6-6', pageBreak: 'M6 3v6h12V3M6 21v-6h12v6M3 12h2M8 12h2M13 12h2M18 12h3', hr: 'M4 12h16',
  toc: 'M4 6h3M10 6h10M4 12h3M10 12h10M4 18h3M10 18h10', calendar: 'M4 6h16v14H4zM4 10h16M8 3v4M16 3v4', print: 'M7 8V3h10v5M7 17H4V9h16v8h-3M7 14h10v7H7z',
  pencil: 'M4 20l1-4L16 5l3 3L8 19zM14 7l3 3', download: 'M12 4v11M7 11l5 5 5-5M5 20h14', footer: 'M4 4h16v16H4zM4 15h16M9 17.5h6', spell: 'M3 15l4-10 4 10M4.5 12h5M13 15l3 3 5-6',
  cloud: 'M7 18a4 4 0 0 1-.5-8 6 6 0 0 1 11.5 1.5A3.5 3.5 0 0 1 17.5 18z', home: 'M4 11l8-7 8 7v9h-5v-6H9v6H4z',
  highlighter: 'M14 4l6 6-8 8H8l-2-2v-4zM4 21h6', bucket: 'M5 13l7-7 7 7-6 6a1.5 1.5 0 0 1-2 0zM12 6V3M20.5 18.5c0 1.2-1 2-1 2s-1-.8-1-2 1-2.5 1-2.5 1 1.3 1 2.5z', clearFormat: 'M6 5h12M12 5 9 19M15 15l5 5M20 15l-5 5',
};
// Icône au trait (24x24) suivie d'un libellé facultatif, en HTML.
export function ic(name, label) {
  return `<svg class="i" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="${ICONS[name] || ''}"/></svg>` + (label ? `<span>${label}</span>` : '');
}

export function h(tag, attrs, ...kids) {
  const el = document.createElement(tag);
  if (attrs) for (const [k, v] of Object.entries(attrs)) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'style' && typeof v === 'object') Object.assign(el.style, v);
    else if (k === 'html') el.innerHTML = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k.includes('-')) el.setAttribute(k, v);
    else { try { el[k] = v; } catch { el.setAttribute(k, v); } }
  }
  for (const kid of kids.flat(Infinity)) {
    if (kid == null || kid === false) continue;
    el.append(kid.nodeType ? kid : document.createTextNode(String(kid)));
  }
  return el;
}

export const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);

const loaded = {};
export function loadScript(url) {
  if (!loaded[url]) loaded[url] = new Promise((res, rej) => {
    const s = document.createElement('script');
    s.src = url;
    s.onload = res;
    s.onerror = () => { delete loaded[url]; s.remove(); rej(new Error('Module introuvable (une connexion est nécessaire la première fois).')); };
    document.head.append(s);
  });
  return loaded[url];
}

let toastTimer;
export function toast(msg, ms = 2600) {
  let t = document.getElementById('toast');
  if (!t) { t = h('div', { id: 'toast' }); document.body.append(t); }
  t.textContent = msg;
  t.classList.add('visible');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.remove('visible'), ms);
}

export function dialog({ title, text, fields = [], ok = 'OK', cancel = 'Annuler' }) {
  return new Promise(resolve => {
    const inputs = {};
    const close = v => { ov.remove(); resolve(v); };
    const form = h('form', { class: 'dlg' },
      h('h3', null, title),
      text && h('div', { class: 'dlg-text', html: text }),
      fields.map(f => {
        let inp;
        if (f.type === 'select') inp = h('select', null, f.options.map(([v, l]) => h('option', { value: v, selected: v == f.value }, l)));
        else if (f.type === 'textarea') inp = h('textarea', { rows: f.rows || 4, value: f.value || '' });
        else if (f.type === 'checkbox') inp = h('input', { type: 'checkbox', checked: !!f.value });
        else inp = h('input', { type: f.type || 'text', value: f.value ?? '', placeholder: f.placeholder || '', autocomplete: 'off', min: f.min, max: f.max });
        inputs[f.name] = inp;
        return h('label', { class: 'dlg-field' + (f.type === 'checkbox' ? ' row' : '') }, h('span', null, f.label), inp);
      }),
      h('div', { class: 'dlg-btns' },
        cancel && h('button', { type: 'button', class: 'btn', onclick: () => close(null) }, cancel),
        h('button', { type: 'submit', class: 'btn primary' }, ok)));
    form.addEventListener('submit', e => {
      e.preventDefault();
      const out = {};
      for (const f of fields) {
        const i = inputs[f.name];
        out[f.name] = f.type === 'checkbox' ? i.checked : f.type === 'number' ? +i.value : i.value;
      }
      close(out);
    });
    const ov = h('div', { class: 'overlay', onpointerdown: e => { if (e.target === ov) close(null); } }, form);
    ov.addEventListener('keydown', e => { if (e.key === 'Escape') close(null); e.stopPropagation(); });
    document.body.append(ov);
    const first = Object.values(inputs)[0] || form.querySelector('.primary');
    first.focus();
    if (first.select && first.type !== 'checkbox') first.select();
  });
}

export const confirmBox = (title, text, ok = 'Confirmer') => dialog({ title, text, ok }).then(v => !!v);

export function menu(anchor, items) {
  document.querySelectorAll('.popmenu').forEach(m => m.remove());
  const m = h('div', { class: 'popmenu' }, items.filter(Boolean).map(it =>
    h('button', { class: it.danger ? 'danger' : '', html: it.html, onclick: () => { m.remove(); it.on(); } }, it.html ? null : it.label)));
  document.body.append(m);
  const r = anchor.getBoundingClientRect();
  m.style.left = Math.max(6, Math.min(r.left, innerWidth - m.offsetWidth - 6)) + 'px';
  m.style.top = (r.bottom + m.offsetHeight + 6 > innerHeight ? Math.max(6, r.top - m.offsetHeight - 2) : r.bottom + 2) + 'px';
  setTimeout(() => {
    const off = e => { if (!m.contains(e.target)) { m.remove(); document.removeEventListener('pointerdown', off, true); } };
    document.addEventListener('pointerdown', off, true);
  });
}

export function pickFile(accept) {
  return new Promise(resolve => {
    const inp = h('input', { type: 'file', accept, style: { display: 'none' } });
    inp.addEventListener('change', () => { resolve(inp.files[0] || null); inp.remove(); });
    inp.addEventListener('cancel', () => { resolve(null); inp.remove(); });
    document.body.append(inp);
    inp.click();
  });
}

export function download(blob, name) {
  const a = h('a', { href: URL.createObjectURL(blob), download: name });
  document.body.append(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
}

// Charge une image, la réduit si besoin, et renvoie un PNG ou JPEG en data URL.
export function imageToDataURL(file, max = 1400) {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      const k = Math.min(1, max / Math.max(img.naturalWidth || 300, img.naturalHeight || 150));
      const w = Math.max(1, Math.round((img.naturalWidth || 300) * k)), hh = Math.max(1, Math.round((img.naturalHeight || 150) * k));
      const cv = h('canvas', { width: w, height: hh });
      cv.getContext('2d').drawImage(img, 0, 0, w, hh);
      URL.revokeObjectURL(url);
      const jpeg = /jpe?g/i.test(file.type);
      resolve({ src: cv.toDataURL(jpeg ? 'image/jpeg' : 'image/png', 0.86), w, h: hh });
    };
    img.onerror = () => { URL.revokeObjectURL(url); reject(new Error('Image illisible')); };
    img.src = url;
  });
}

/* Ruban.
   tabs = [{ name, groups: [{ label, items: [item] }] }]
   item = { t:'btn', html, title, on, active?:()=>bool, big?:bool }
        | { t:'sel', title, opts:[[value,label]], value?:()=>string, on:(v)=>void, width? }
        | { t:'color', html, title, value, on:(v)=>void }
   Renvoie une fonction qui rafraîchit les états actifs sans reconstruire. */
export function renderRibbon(root, tabs, active, onTab) {
  root.innerHTML = '';
  const ups = [];
  const tabBar = h('div', { class: 'rb-tabs' }, tabs.map((t, i) =>
    h('button', { class: 'rb-tab' + (i === active ? ' on' : ''), onclick: () => onTab(i) }, t.name)));
  const body = h('div', { class: 'rb-body' });
  for (const g of (tabs[active] || tabs[0]).groups) {
    const items = h('div', { class: 'rb-items' });
    for (const it of g.items) if (it) items.append(makeItem(it, ups));
    body.append(h('div', { class: 'rb-group' }, items, h('div', { class: 'rb-label' }, g.label)));
  }
  root.append(tabBar, body);
  return () => ups.forEach(u => u());
}

function makeItem(it, ups) {
  if (it.t === 'sel') {
    const s = h('select', { class: 'rb-sel', title: it.title || '', style: it.width ? { width: it.width + 'px' } : null, onchange: () => it.on(s.value) },
      it.opts.map(o => { const [v, l] = Array.isArray(o) ? o : [o, o]; return h('option', { value: v }, l); }));
    const up = () => {
      if (!it.value || document.activeElement === s) return;
      const v = it.value();
      s.value = v ?? '';
      if (v == null || s.value != v) s.selectedIndex = -1;
    };
    up(); ups.push(up);
    return s;
  }
  if (it.t === 'color') {
    const bar = h('i', { style: { background: it.value || '#000000' } });
    const inp = h('input', { type: 'color', value: it.value || '#000000', oninput: () => { bar.style.background = inp.value; }, onchange: () => it.on(inp.value) });
    return h('label', { class: 'rb-btn rb-color', title: it.title || '' }, h('span', { html: it.html || 'A' }), bar, inp);
  }
  const b = h('button', {
    class: 'rb-btn' + (it.big ? ' big' : ''), title: it.title || '', html: it.html,
    onmousedown: e => e.preventDefault(), onclick: e => it.on(e),
  });
  if (it.active) { const up = () => b.classList.toggle('on', !!it.active()); up(); ups.push(up); }
  return b;
}
