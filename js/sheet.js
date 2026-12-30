// Sous-app « Classeur » : grille, formules, mise en forme, graphiques, import/export.

import { ic, h, dialog, download, loadScript, LIBS, toast, menu, esc, uid, pickFile } from './ui.js';
import { FErr, parse, evaluate, colName, colIdx, convertFormula, shiftRefs, serialToDate, dateToSerial, FUNCTION_NAMES } from './formula.js';

export const newBook = () => ({ active: 0, sheets: [{ name: 'Feuil1', cells: {}, colW: {}, charts: [] }] });

const K = (c, r) => colName(c) + (r + 1);
const PK = k => { const m = /^([A-Z]+)(\d+)$/.exec(k); return { c: colIdx(m[1]), r: +m[2] - 1 }; };
const NUM = /^-?\d+(?:[.,]\d+)?(?:[eE][+-]?\d+)?$/;
const PALETTE = ['#2f6fde', '#e8743b', '#19a979', '#945ecf', '#f0b429', '#13a4b4', '#d6336c', '#6c8893'];
const FORMATS = [['', 'Standard'], ['num', 'Nombre (0,00)'], ['int', 'Entier'], ['eur', 'Monétaire (€)'], ['pct', 'Pourcentage'], ['date', 'Date'], ['text', 'Texte']];
const XL_FMT = { num: '#,##0.00', int: '0', eur: '#,##0.00 "€"', pct: '0.00%', date: 'dd/mm/yyyy' };

export function parseLiteral(raw) {
  const s = String(raw).trim();
  if (s === '') return null;
  if (s[0] === "'") return s.slice(1);
  let m;
  if (NUM.test(s)) return parseFloat(s.replace(',', '.'));
  if ((m = /^(-?\d+(?:[.,]\d+)?)\s*%$/.exec(s))) return parseFloat(m[1].replace(',', '.')) / 100;
  if ((m = /^(-?\d+(?:[.,]\d+)?)\s*€$/.exec(s))) return parseFloat(m[1].replace(',', '.'));
  if ((m = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/.exec(s))) {
    const y = +m[3] < 100 ? +m[3] + 2000 : +m[3], d = new Date(Date.UTC(y, +m[2] - 1, +m[1]));
    if (d.getUTCMonth() === +m[2] - 1) return dateToSerial(d);
  }
  const u = s.toUpperCase();
  if (u === 'VRAI' || u === 'TRUE') return true;
  if (u === 'FAUX' || u === 'FALSE') return false;
  return s;
}
function autoFmt(raw) {
  const s = String(raw).trim();
  if (/^-?\d.*%$/.test(s)) return 'pct';
  if (/^-?\d.*€$/.test(s)) return 'eur';
  if (/^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(s) && typeof parseLiteral(s) === 'number') return 'date';
  return null;
}
export function formatVal(v, fmt) {
  if (v == null) return '';
  if (v instanceof FErr) return v.code;
  if (typeof v === 'boolean') return v ? 'VRAI' : 'FAUX';
  if (typeof v !== 'number') return String(v);
  const loc = (min, max) => v.toLocaleString('fr-FR', { minimumFractionDigits: min, maximumFractionDigits: max });
  switch (fmt) {
    case 'num': return loc(2, 2);
    case 'int': return loc(0, 0);
    case 'eur': return loc(2, 2) + ' €';
    case 'pct': return (v * 100).toLocaleString('fr-FR', { maximumFractionDigits: 2 }) + ' %';
    case 'date': { const d = serialToDate(v), p = n => String(n).padStart(2, '0'); return `${p(d.getUTCDate())}/${p(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}`; }
    default: return String(+v.toPrecision(10)).replace('.', ',');
  }
}

export class SheetEditor {
  constructor(file, ctx) {
    this.file = file; this.ctx = ctx; this.d = file.data;
    if (!this.d.sheets || !this.d.sheets.length) Object.assign(this.d, newBook());
    this.d.sheets.forEach(s => { s.cells ||= {}; s.colW ||= {}; s.charts ||= []; });
    this.si = Math.min(this.d.active || 0, this.d.sheets.length - 1);
    this.a = { c: 0, r: 0 }; this.b = { c: 0, r: 0 };
    this.rows = 40; this.cols = 26;
    this.undoStack = []; this.redoStack = [];
    this.cache = new Map(); this.busy = new Set(); this.asts = new Map(); this.bnd = new Map();
    this.grid = true; this.editing = false;
    this.build();
  }

  get sh() { return this.d.sheets[this.si]; }
  serialize() { this.d.active = this.si; return this.d; }
  destroy() { window.removeEventListener('pointerup', this.onUp); }
  onShow() { this.drawSel(); }

  // ---------- Construction ----------
  build() {
    this.nameBox = h('input', { class: 'namebox', spellcheck: false, onkeydown: e => { if (e.key === 'Enter') { this.goto(this.nameBox.value); e.preventDefault(); } } });
    this.fx = h('input', { class: 'fx', spellcheck: false, autocapitalize: 'off', autocomplete: 'off', placeholder: 'Valeur ou formule (=SOMME(A1:A5))' });
    this.fx.addEventListener('focus', () => { if (this.editing && this.editEl === this.input) { const v = this.input.value; this.input.style.display = 'none'; this.fx.value = v; } this.editing = true; this.editEl = this.fx; });
    this.fx.addEventListener('keydown', e => this.editKey(e));
    this.fx.addEventListener('blur', () => { if (this.editing && this.editEl === this.fx) this.commitEdit(); });
    this.table = h('table', { class: 'grid' });
    this.selBox = h('div', { class: 'sel-range' });
    this.actBox = h('div', { class: 'sel-active' });
    this.input = h('input', { class: 'cell-input', spellcheck: false, autocapitalize: 'off', autocomplete: 'off' });
    this.input.addEventListener('keydown', e => this.editKey(e));
    this.input.addEventListener('input', () => { this.fx.value = this.input.value; });
    this.input.addEventListener('blur', () => { if (this.editing && this.editEl === this.input) this.commitEdit(); });
    this.chartLayer = h('div', { class: 'chart-layer' });
    this.inner = h('div', { class: 'grid-inner' }, this.table, this.selBox, this.actBox, this.chartLayer, this.input);
    this.scroll = h('div', { class: 'grid-scroll', tabIndex: 0 }, this.inner);
    this.tabs = h('div', { class: 'sheet-tabs' });
    this.el = h('div', { class: 'sheet-wrap' }, h('div', { class: 'fxbar' }, this.nameBox, h('span', { class: 'fx-ic' }, 'fx'), this.fx), this.scroll, this.tabs);

    const sc = this.scroll;
    sc.addEventListener('pointerdown', e => this.onDown(e));
    sc.addEventListener('pointermove', e => {
      if (!this.drag) return;
      const td = document.elementFromPoint(e.clientX, e.clientY)?.closest?.('td');
      if (td && this.table.contains(td)) { const c = +td.dataset.c, r = +td.dataset.r; if (c !== this.b.c || r !== this.b.r) { this.b = { c, r }; this.drawSel(); } }
    });
    this.onUp = () => { this.drag = false; };
    window.addEventListener('pointerup', this.onUp);
    sc.addEventListener('click', e => this.onTap(e));
    sc.addEventListener('dblclick', e => { if (e.target.closest('td') && !this.editing) this.startEdit(); });
    sc.addEventListener('keydown', e => this.onKey(e));
    sc.addEventListener('copy', e => this.onCopy(e, false));
    sc.addEventListener('cut', e => this.onCopy(e, true));
    sc.addEventListener('paste', e => { if (this.editing) return; e.preventDefault(); this.pasteText(e.clipboardData.getData('text/plain')); });
    sc.addEventListener('scroll', () => {
      if (sc.scrollTop + sc.clientHeight > sc.scrollHeight - 30 && this.rows < 5000) { this.rows += 30; this.rebuild(); }
      if (sc.scrollLeft + sc.clientWidth > sc.scrollWidth - 30 && this.cols < 200 && sc.scrollLeft > 0) { this.cols += 6; this.rebuild(); }
    });
    this.rebuild();
  }

  used(si = this.si) {
    if (this.bnd.has(si)) return this.bnd.get(si);
    const b = { c: 0, r: 0 };
    for (const k in this.d.sheets[si].cells) { const p = PK(k); if (p.c > b.c) b.c = p.c; if (p.r > b.r) b.r = p.r; }
    this.bnd.set(si, b);
    return b;
  }

  rebuild() {
    const u = this.used();
    this.rows = Math.max(this.rows, u.r + 12, this.b.r + 2, this.a.r + 2);
    this.cols = Math.max(this.cols, u.c + 3, this.b.c + 2, this.a.c + 2);
    const sh = this.sh, W = c => sh.colW[c] || 96;
    let total = 46;
    const cg = h('colgroup', null, h('col', { style: { width: '46px' } }));
    const hr = h('tr', null, h('th', { class: 'corner' }));
    for (let c = 0; c < this.cols; c++) {
      total += W(c);
      cg.append(h('col', { style: { width: W(c) + 'px' } }));
      hr.append(h('th', { 'data-c': c }, colName(c), h('span', { class: 'col-rs', 'data-c': c })));
    }
    const tb = h('tbody');
    for (let r = 0; r < this.rows; r++) {
      const tr = h('tr', null, h('th', { 'data-r': r }, r + 1));
      for (let c = 0; c < this.cols; c++) tr.append(h('td', { 'data-c': c, 'data-r': r }));
      tb.append(tr);
    }
    this.table.replaceChildren(cg, h('thead', null, hr), tb);
    this.table.style.width = total + 'px';
    this.table.classList.toggle('nogrid', !this.grid);
    this.tbody = tb;
    this.paint(); this.drawSel(); this.renderTabs(); this.renderCharts();
  }

  td(c, r) { const tr = this.tbody.rows[r]; return tr ? tr.cells[c + 1] : null; }
  raw(c, r, sh = this.sh) { const cell = sh.cells[K(c, r)]; return cell && cell.v != null ? cell.v : ''; }

  // ---------- Calcul ----------
  sheetIdx(name) {
    const i = this.d.sheets.findIndex(s => s.name.toUpperCase() === name.toUpperCase());
    if (i < 0) throw new FErr('#REF!');
    return i;
  }
  getVal(si, c, r) {
    const key = si + '!' + c + ',' + r;
    if (this.cache.has(key)) return this.cache.get(key);
    const cell = this.d.sheets[si].cells[K(c, r)];
    let v = null;
    if (cell && cell.v != null && cell.v !== '') {
      if (cell.v[0] === '=' && cell.v.length > 1) {
        if (this.busy.has(key)) return new FErr('#CIRC!');
        this.busy.add(key);
        try {
          let ast = this.asts.get(cell.v);
          if (!ast) { ast = parse(cell.v.slice(1)); this.asts.set(cell.v, ast); }
          v = evaluate(ast, {
            cell: (s, cc, rr) => this.getVal(s ? this.sheetIdx(s) : si, cc, rr),
            bounds: s => this.used(s ? this.sheetIdx(s) : si),
          });
          if (v && v.range) v = v.rows[0] ? v.rows[0][0] ?? null : null;
          if (typeof v === 'number' && !isFinite(v)) v = new FErr('#NOMBRE!');
        } catch (e) { v = e instanceof FErr ? e : new FErr('#ERREUR!'); }
        this.busy.delete(key);
      } else v = cell.s && cell.s.fmt === 'text' ? String(cell.v) : parseLiteral(cell.v);
    }
    this.cache.set(key, v);
    return v;
  }

  paint() {
    for (let r = 0; r < this.rows; r++) for (let c = 0; c < this.cols; c++) {
      const td = this.td(c, r), cell = this.sh.cells[K(c, r)];
      let v = null;
      if (cell && cell.v != null) v = this.getVal(this.si, c, r);
      const s = cell && cell.s, txt = cell ? formatVal(v, s && s.fmt) : '';
      if (td.textContent !== txt) td.textContent = txt;
      const cls = typeof v === 'number' ? 'n' : (typeof v === 'boolean' || v instanceof FErr) ? 'm' : '';
      if (td.className !== cls) td.className = cls;
      let css = '';
      if (s) {
        if (s.b) css += 'font-weight:700;';
        if (s.i) css += 'font-style:italic;';
        if (s.u) css += 'text-decoration:underline;';
        if (s.color) css += 'color:' + s.color + ';';
        if (s.bg) css += 'background:' + s.bg + ';';
        if (s.align) css += 'text-align:' + s.align + ';';
        if (s.bd) css += 'border:1px solid #222;';
        if (s.wrap) css += 'white-space:normal;word-break:break-word;';
      }
      if (td.style.cssText !== css) td.style.cssText = css;
    }
  }

  changed() {
    this.cache.clear(); this.bnd.clear();
    if (this.asts.size > 5000) this.asts.clear();
    this.paint(); this.drawSel(); this.renderCharts(); this.ctx.changed();
  }
  snap() { return JSON.stringify(this.d.sheets); }
  pushUndo() { this.undoStack.push(this.snap()); if (this.undoStack.length > 60) this.undoStack.shift(); this.redoStack = []; }
  restore(from, to) {
    if (!from.length) return;
    to.push(this.snap());
    this.d.sheets = JSON.parse(from.pop());
    this.si = Math.min(this.si, this.d.sheets.length - 1);
    this.cache.clear(); this.bnd.clear(); this.rebuild(); this.ctx.changed();
  }

  // ---------- Sélection ----------
  rng() { return { c1: Math.min(this.a.c, this.b.c), r1: Math.min(this.a.r, this.b.r), c2: Math.max(this.a.c, this.b.c), r2: Math.max(this.a.r, this.b.r) }; }
  eachSel(fn) {
    const g = this.rng(), u = this.used();
    const r2 = Math.min(g.r2, Math.max(u.r, this.rows - 1)), c2 = Math.min(g.c2, Math.max(u.c, this.cols - 1));
    for (let r = g.r1; r <= r2; r++) for (let c = g.c1; c <= c2; c++) fn(c, r);
  }
  cellObj(c, r) { return this.sh.cells[K(c, r)] ||= {}; }
  clean(c, r) { const k = K(c, r), cell = this.sh.cells[k]; if (cell && cell.v == null && (!cell.s || !Object.keys(cell.s).length)) delete this.sh.cells[k]; }

  drawSel(scrollTo) {
    const g = this.rng(), t1 = this.td(g.c1, g.r1), t2 = this.td(Math.min(g.c2, this.cols - 1), Math.min(g.r2, this.rows - 1)), ta = this.td(this.a.c, this.a.r);
    if (!t1 || !t2 || !ta) return;
    const place = (box, x, y, w, hh) => Object.assign(box.style, { left: x + 'px', top: y + 'px', width: w + 'px', height: hh + 'px' });
    place(this.selBox, t1.offsetLeft, t1.offsetTop, t2.offsetLeft + t2.offsetWidth - t1.offsetLeft, t2.offsetTop + t2.offsetHeight - t1.offsetTop);
    place(this.actBox, ta.offsetLeft, ta.offsetTop, ta.offsetWidth, ta.offsetHeight);
    const single = g.c1 === g.c2 && g.r1 === g.r2;
    this.selBox.style.display = single ? 'none' : 'block';
    if (document.activeElement !== this.nameBox) this.nameBox.value = single ? K(g.c1, g.r1) : K(g.c1, g.r1) + ':' + K(g.c2, g.r2);
    if (!this.editing) this.fx.value = this.raw(this.a.c, this.a.r);
    if (scrollTo) {
      const sc = this.scroll, tb = this.td(this.b.c, this.b.r) || ta, hl = 46, ht = this.table.tHead.offsetHeight;
      if (tb.offsetLeft - hl < sc.scrollLeft) sc.scrollLeft = tb.offsetLeft - hl;
      else if (tb.offsetLeft + tb.offsetWidth > sc.scrollLeft + sc.clientWidth) sc.scrollLeft = tb.offsetLeft + tb.offsetWidth - sc.clientWidth + 2;
      if (tb.offsetTop - ht < sc.scrollTop) sc.scrollTop = tb.offsetTop - ht;
      else if (tb.offsetTop + tb.offsetHeight > sc.scrollTop + sc.clientHeight) sc.scrollTop = tb.offsetTop + tb.offsetHeight - sc.clientHeight + 2;
    }
    let status = '';
    if (!single) {
      const ns = [];
      let cnt = 0;
      const u = this.used();
      for (let r = g.r1; r <= Math.min(g.r2, u.r); r++) for (let c = g.c1; c <= Math.min(g.c2, u.c); c++) {
        const v = this.getVal(this.si, c, r);
        if (v != null && v !== '') cnt++;
        if (typeof v === 'number') ns.push(v);
      }
      if (ns.length) { const s = ns.reduce((x, y) => x + y, 0); status = `Somme : ${formatVal(s)}   Moyenne : ${formatVal(s / ns.length)}   Nb : ${cnt}`; }
      else if (cnt) status = 'Nb : ' + cnt;
    }
    this.ctx.setStatus(status || 'Prêt');
    this.ctx.updateRibbon();
  }

  select(c, r, extend) {
    c = Math.max(0, c); r = Math.max(0, r);
    const grow = r >= this.rows - 1 || c >= this.cols - 1;
    this.b = { c, r };
    if (!extend) this.a = { c, r };
    if (grow) { if (r >= this.rows - 1) this.rows = r + 20; if (c >= this.cols - 1) this.cols = c + 6; this.rebuild(); }
    this.drawSel(true);
  }
  goto(txt) {
    const m = /^\s*\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?\s*$/.exec(txt);
    if (!m) return toast('Référence invalide');
    this.select(colIdx(m[1]), +m[2] - 1);
    if (m[3]) this.select(colIdx(m[3]), +m[4] - 1, true);
    this.scroll.focus({ preventScroll: true });
  }

  onDown(e) {
    this.lastPT = e.pointerType;
    if (e.target === this.input || e.target.closest('.chart')) return;
    if (e.target.classList.contains('col-rs')) return this.colResize(e);
    const td = e.target.closest('td'), th = e.target.closest('th');
    if (!td && !th) return;
    if (td && this.editing && this.editEl.value[0] === '=') {
      e.preventDefault(); this.skipTap = true;
      return this.insertText(K(+td.dataset.c, +td.dataset.r));
    }
    if (this.editing) this.commitEdit();
    if (e.pointerType === 'touch') return;
    e.preventDefault();
    this.scroll.focus({ preventScroll: true });
    this.pick(td, th, e.shiftKey);
    this.drag = !!td;
  }
  onTap(e) {
    if (this.lastPT !== 'touch') return;
    if (this.skipTap) { this.skipTap = false; return; }
    if (e.target === this.input || e.target.closest('.chart')) return;
    const td = e.target.closest('td'), th = e.target.closest('th');
    if (!td && !th) return;
    if (td && +td.dataset.c === this.a.c && +td.dataset.r === this.a.r && this.a.c === this.b.c && this.a.r === this.b.r) return this.startEdit();
    this.pick(td, th, false);
  }
  pick(td, th, shift) {
    if (td) {
      const c = +td.dataset.c, r = +td.dataset.r;
      if (shift) this.b = { c, r }; else { this.a = { c, r }; this.b = { c, r }; }
    } else if (th.dataset.c != null) { this.a = { c: +th.dataset.c, r: 0 }; this.b = { c: +th.dataset.c, r: this.rows - 1 }; }
    else if (th.dataset.r != null) { this.a = { c: 0, r: +th.dataset.r }; this.b = { c: this.cols - 1, r: +th.dataset.r }; }
    else { this.a = { c: 0, r: 0 }; this.b = { c: this.cols - 1, r: this.rows - 1 }; }
    this.drawSel();
  }
  colResize(e) {
    e.preventDefault(); e.stopPropagation();
    const c = +e.target.dataset.c, x0 = e.clientX, w0 = this.sh.colW[c] || 96, col = this.table.querySelector('colgroup').children[c + 1];
    const mv = ev => { const w = Math.max(30, Math.round(w0 + ev.clientX - x0)); this.table.style.width = (this.table.offsetWidth - parseInt(col.style.width) + w) + 'px'; col.style.width = w + 'px'; this.sh.colW[c] = w; this.drawSel(); };
    const up = () => { window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up); this.renderCharts(); this.ctx.changed(); };
    window.addEventListener('pointermove', mv); window.addEventListener('pointerup', up);
  }

  // ---------- Saisie ----------
  startEdit(initial) {
    const td = this.td(this.a.c, this.a.r);
    if (!td) return;
    this.b = { ...this.a };
    const inp = this.input;
    Object.assign(inp.style, { display: 'block', left: td.offsetLeft + 'px', top: td.offsetTop + 'px', minWidth: td.offsetWidth + 1 + 'px', height: td.offsetHeight + 1 + 'px' });
    inp.value = initial != null ? initial : this.raw(this.a.c, this.a.r);
    this.editing = true; this.editEl = inp; this.fx.value = inp.value;
    inp.focus();
    inp.setSelectionRange(inp.value.length, inp.value.length);
  }
  insertText(t) {
    const inp = this.editEl, s = inp.selectionStart ?? inp.value.length, e = inp.selectionEnd ?? s;
    inp.value = inp.value.slice(0, s) + t + inp.value.slice(e);
    inp.setSelectionRange(s + t.length, s + t.length);
    if (inp === this.input) this.fx.value = inp.value;
  }
  editKey(e) {
    if (e.key === 'Enter') { e.preventDefault(); this.commitEdit(e.shiftKey ? [0, -1] : [0, 1]); }
    else if (e.key === 'Tab') { e.preventDefault(); this.commitEdit(e.shiftKey ? [-1, 0] : [1, 0]); }
    else if (e.key === 'Escape') { e.preventDefault(); this.editing = false; this.input.style.display = 'none'; this.fx.value = this.raw(this.a.c, this.a.r); this.scroll.focus({ preventScroll: true }); }
    e.stopPropagation();
  }
  commitEdit(move) {
    if (!this.editing) return;
    this.editing = false;
    const v = this.editEl.value;
    this.input.style.display = 'none';
    if (v !== this.raw(this.a.c, this.a.r)) { this.pushUndo(); this.setRaw(this.a.c, this.a.r, v, true); this.changed(); }
    if (move) { this.scroll.focus({ preventScroll: true }); this.select(this.a.c + move[0], this.a.r + move[1]); }
  }
  setRaw(c, r, v, auto) {
    const cell = this.cellObj(c, r);
    if (v == null || v === '') delete cell.v;
    else {
      cell.v = String(v);
      if (auto) { const f = autoFmt(v); if (f && !(cell.s && cell.s.fmt)) (cell.s ||= {}).fmt = f; }
    }
    this.clean(c, r);
  }

  onKey(e) {
    if (this.editing || e.target !== this.scroll) return;
    const mod = e.ctrlKey || e.metaKey, k = e.key;
    const mv = (dc, dr) => { e.preventDefault(); const p = e.shiftKey ? this.b : this.a; this.select(p.c + dc, p.r + dr, e.shiftKey); };
    if (mod) {
      const lk = k.toLowerCase();
      if (lk === 'z') { e.preventDefault(); e.shiftKey ? this.restore(this.redoStack, this.undoStack) : this.restore(this.undoStack, this.redoStack); }
      else if (lk === 'y') { e.preventDefault(); this.restore(this.redoStack, this.undoStack); }
      else if (lk === 'b') { e.preventDefault(); this.toggle('b'); }
      else if (lk === 'i') { e.preventDefault(); this.toggle('i'); }
      else if (lk === 'u') { e.preventDefault(); this.toggle('u'); }
      else if (lk === 'd') { e.preventDefault(); this.fill('down'); }
      else if (lk === 'r') { e.preventDefault(); this.fill('right'); }
      else if (lk === 'a') { e.preventDefault(); const u = this.used(); this.a = { c: 0, r: 0 }; this.b = { ...u }; this.drawSel(); }
      return;
    }
    if (k === 'ArrowUp') mv(0, -1); else if (k === 'ArrowDown') mv(0, 1); else if (k === 'ArrowLeft') mv(-1, 0); else if (k === 'ArrowRight') mv(1, 0);
    else if (k === 'Enter') { e.preventDefault(); this.select(this.a.c, this.a.r + (e.shiftKey ? -1 : 1)); }
    else if (k === 'Tab') { e.preventDefault(); this.select(this.a.c + (e.shiftKey ? -1 : 1), this.a.r); }
    else if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); this.clearSel(); }
    else if (k === 'F2') { e.preventDefault(); this.startEdit(); }
    else if (k.length === 1 && !e.altKey) { e.preventDefault(); this.startEdit(k); }
  }

  // ---------- Actions ----------
  clearSel(all) {
    this.pushUndo();
    this.eachSel((c, r) => { const cell = this.sh.cells[K(c, r)]; if (!cell) return; delete cell.v; if (all) delete cell.s; this.clean(c, r); });
    this.changed();
  }
  style(prop, val) {
    this.pushUndo();
    this.eachSel((c, r) => { const cell = this.cellObj(c, r); cell.s ||= {}; if (val) cell.s[prop] = val; else delete cell.s[prop]; if (!Object.keys(cell.s).length) delete cell.s; this.clean(c, r); });
    this.changed();
  }
  cur(prop) { const cell = this.sh.cells[K(this.a.c, this.a.r)]; return cell && cell.s ? cell.s[prop] : undefined; }
  toggle(prop) { this.style(prop, !this.cur(prop)); }

  structural(axis, del) {
    const g = this.rng(), at = axis === 'r' ? g.r1 : g.c1, delta = del ? -1 : 1, sh = this.sh;
    this.pushUndo();
    const move = p => { const x = axis === 'r' ? p.r : p.c; if (del && x === at) return null; const nx = x >= at ? x + delta : x; return axis === 'r' ? { c: p.c, r: nx } : { c: nx, r: p.r }; };
    const out = {};
    for (const [k, cell] of Object.entries(sh.cells)) { const p = move(PK(k)); if (p) out[K(p.c, p.r)] = cell; }
    sh.cells = out;
    if (axis === 'c') { const w = {}; for (const [c, v] of Object.entries(sh.colW)) { const p = move({ c: +c, r: 0 }); if (p) w[p.c] = v; } sh.colW = w; }
    const name = sh.name.toUpperCase();
    for (const s2 of this.d.sheets) for (const cell of Object.values(s2.cells)) {
      if (!cell.v || cell.v[0] !== '=') continue;
      cell.v = '=' + shiftRefs(cell.v.slice(1), (t, sheet) => {
        if (sheet ? sheet.toUpperCase() !== name : s2 !== sh) return undefined;
        return move(t);
      });
    }
    this.asts.clear(); this.cache.clear(); this.bnd.clear(); this.rebuild(); this.ctx.changed();
  }

  shifted(raw, dc, dr) {
    if (!raw || raw[0] !== '=') return raw;
    return '=' + shiftRefs(raw.slice(1), t => ({ c: t.ac ? t.c : t.c + dc, r: t.ar ? t.r : t.r + dr }));
  }
  fill(dir) {
    const g = this.rng();
    if (dir === 'down' ? g.r1 === g.r2 : g.c1 === g.c2) return toast('Sélectionnez la cellule source et les cellules à remplir');
    this.pushUndo();
    this.eachSel((c, r) => {
      const sc = dir === 'down' ? c : g.c1, sr = dir === 'down' ? g.r1 : r;
      if (c === sc && r === sr) return;
      const src = this.sh.cells[K(sc, sr)], dst = this.cellObj(c, r);
      delete dst.v; delete dst.s;
      if (src) { if (src.v != null) dst.v = this.shifted(src.v, c - sc, r - sr); if (src.s) dst.s = { ...src.s }; }
      this.clean(c, r);
    });
    this.changed();
  }
  sort(desc) {
    const g = this.rng(), u = this.used();
    g.r2 = Math.min(g.r2, u.r); g.c2 = Math.min(g.c2, u.c);
    if (g.r1 >= g.r2) return toast('Sélectionnez la plage à trier (la colonne de la cellule active sert de clé)');
    this.pushUndo();
    const key = Math.min(Math.max(this.a.c, g.c1), g.c2), rows = [];
    for (let r = g.r1; r <= g.r2; r++) {
      const row = [];
      for (let c = g.c1; c <= g.c2; c++) row.push(this.sh.cells[K(c, r)]);
      rows.push({ row, k: this.getVal(this.si, key, r) });
    }
    const rk = v => v == null ? 3 : typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;
    rows.sort((x, y) => {
      if (rk(x.k) === 3 || rk(y.k) === 3) return rk(x.k) - rk(y.k);
      const d = rk(x.k) !== rk(y.k) ? rk(x.k) - rk(y.k) : typeof x.k === 'string' ? x.k.localeCompare(y.k, 'fr') : x.k - y.k;
      return desc ? -d : d;
    });
    rows.forEach((o, i) => o.row.forEach((cell, j) => { const k = K(g.c1 + j, g.r1 + i); if (cell) this.sh.cells[k] = cell; else delete this.sh.cells[k]; }));
    this.changed();
  }
  autoSum() {
    const g = this.rng();
    this.pushUndo();
    if (g.r1 !== g.r2 || g.c1 !== g.c2) {
      for (let c = g.c1; c <= g.c2; c++) this.setRaw(c, g.r2 + 1, `=SOMME(${K(c, g.r1)}:${K(c, g.r2)})`);
    } else {
      const { c, r } = this.a, isN = (cc, rr) => typeof this.getVal(this.si, cc, rr) === 'number';
      let r0 = r - 1; while (r0 >= 0 && isN(c, r0)) r0--;
      let c0 = c - 1; while (c0 >= 0 && isN(c0, r)) c0--;
      if (r0 < r - 1) this.setRaw(c, r, `=SOMME(${K(c, r0 + 1)}:${K(c, r - 1)})`);
      else if (c0 < c - 1) this.setRaw(c, r, `=SOMME(${K(c0 + 1, r)}:${K(c - 1, r)})`);
      else { this.undoStack.pop(); return this.startEdit('=SOMME('); }
    }
    this.changed();
  }
  insertFn(name) {
    if (this.editing) return this.insertText(name + '(');
    this.startEdit('=' + name + '(');
  }

  // ---------- Presse-papiers ----------
  makeClip() {
    const g = this.rng(), u = this.used(), rows = [], cells = [];
    for (let r = g.r1; r <= Math.min(g.r2, Math.max(u.r, g.r1)); r++) {
      const line = [], crow = [];
      for (let c = g.c1; c <= Math.min(g.c2, Math.max(u.c, g.c1)); c++) {
        const cell = this.sh.cells[K(c, r)];
        line.push(cell && cell.v != null ? formatVal(this.getVal(this.si, c, r), cell.s && cell.s.fmt).replace(/[\t\n]/g, ' ') : '');
        crow.push(cell ? JSON.parse(JSON.stringify(cell)) : null);
      }
      rows.push(line.join('\t')); cells.push(crow);
    }
    return { text: rows.join('\n'), c1: g.c1, r1: g.r1, cells };
  }
  onCopy(e, cut) {
    if (this.editing) return;
    e.preventDefault();
    this.clip = this.makeClip();
    e.clipboardData.setData('text/plain', this.clip.text);
    if (cut) this.clearSel(true);
  }
  async copyBtn(cut) {
    this.clip = this.makeClip();
    try { await navigator.clipboard.writeText(this.clip.text); } catch { /* copie interne seulement */ }
    if (cut) this.clearSel(true);
    toast(cut ? 'Coupé' : 'Copié');
  }
  async pasteBtn() {
    let t = null;
    try { t = await navigator.clipboard.readText(); } catch { /* accès refusé */ }
    if (t == null || t === '') { if (!this.clip) return toast('Presse-papiers vide ou inaccessible'); t = this.clip.text; }
    this.pasteText(t);
  }
  pasteText(text) {
    text = String(text).replace(/\r/g, '');
    if (text.endsWith('\n')) text = text.slice(0, -1);
    this.pushUndo();
    const { c: c0, r: r0 } = this.rng().c1 != null ? { c: this.rng().c1, r: this.rng().r1 } : this.a;
    let hh = 0, w = 0;
    if (this.clip && text === this.clip.text) {
      const dc = c0 - this.clip.c1, dr = r0 - this.clip.r1;
      this.clip.cells.forEach((row, i) => row.forEach((src, j) => {
        const k = K(c0 + j, r0 + i);
        if (!src) delete this.sh.cells[k];
        else { const cp = JSON.parse(JSON.stringify(src)); if (cp.v != null) cp.v = this.shifted(cp.v, dc, dr); this.sh.cells[k] = cp; }
        w = Math.max(w, j + 1);
      }));
      hh = this.clip.cells.length;
    } else {
      const lines = text.split('\n');
      lines.forEach((ln, i) => ln.split('\t').forEach((v, j) => { this.setRaw(c0 + j, r0 + i, v, true); w = Math.max(w, j + 1); }));
      hh = lines.length;
    }
    this.a = { c: c0, r: r0 }; this.b = { c: c0 + Math.max(w, 1) - 1, r: r0 + Math.max(hh, 1) - 1 };
    this.cache.clear(); this.bnd.clear(); this.rebuild(); this.ctx.changed();
  }

  // ---------- Feuilles ----------
  renderTabs() {
    this.tabs.replaceChildren(
      ...this.d.sheets.map((s, i) => h('button', {
        class: 'sheet-tab' + (i === this.si ? ' on' : ''),
        onclick: e => { if (i !== this.si) this.switchSheet(i); else this.sheetMenu(e.currentTarget, i); },
        ondblclick: () => this.renameSheet(i),
      }, s.name)),
      h('button', { class: 'sheet-tab add', title: 'Nouvelle feuille', onclick: () => this.addSheet() }, '＋'));
  }
  switchSheet(i) { if (this.editing) this.commitEdit(); this.si = i; this.a = { c: 0, r: 0 }; this.b = { c: 0, r: 0 }; this.rows = 40; this.cols = 26; this.rebuild(); }
  sheetMenu(anchor, i) {
    menu(anchor, [
      { label: 'Renommer', on: () => this.renameSheet(i) },
      this.d.sheets.length > 1 && { label: 'Supprimer la feuille', danger: true, on: () => { this.pushUndo(); this.d.sheets.splice(i, 1); this.si = Math.max(0, i - 1); this.cache.clear(); this.bnd.clear(); this.rebuild(); this.ctx.changed(); } },
    ]);
  }
  addSheet() {
    this.pushUndo();
    let n = this.d.sheets.length + 1;
    while (this.d.sheets.some(s => s.name === 'Feuil' + n)) n++;
    this.d.sheets.push({ name: 'Feuil' + n, cells: {}, colW: {}, charts: [] });
    this.switchSheet(this.d.sheets.length - 1); this.ctx.changed();
  }
  async renameSheet(i) {
    const s = this.d.sheets[i], v = await dialog({ title: 'Renommer la feuille', fields: [{ name: 'n', label: 'Nom', value: s.name }] });
    const name = v && v.n.trim().replace(/[!':\[\]*?\/\\]/g, '');
    if (!name || name === s.name) return;
    if (this.d.sheets.some(x => x !== s && x.name.toUpperCase() === name.toUpperCase())) return toast('Ce nom existe déjà');
    this.pushUndo();
    const old = s.name.toUpperCase(), q = /[^\wÀ-ÿ.]/.test(name) ? `'${name}'` : name;
    for (const s2 of this.d.sheets) for (const cell of Object.values(s2.cells)) {
      if (cell.v && cell.v[0] === '=' && cell.v.includes('!')) cell.v = cell.v.replace(/(?:'([^']+)'|([A-Za-zÀ-ÿ_][\wÀ-ÿ.]*))!/g, (m, a, b) => (a || b).toUpperCase() === old ? q + '!' : m);
    }
    s.name = name;
    this.asts.clear(); this.cache.clear(); this.renderTabs(); this.paint(); this.ctx.changed();
  }

  // ---------- Graphiques ----------
  addChart(type) {
    const g = this.rng();
    if (g.r1 === g.r2 && g.c1 === g.c2) return toast('Sélectionnez d\'abord la plage de données du graphique');
    const u = this.used(), t = this.td(Math.min(g.c2 + 1, this.cols - 1), g.r1);
    this.sh.charts.push({ id: uid(), type, range: K(g.c1, g.r1) + ':' + K(Math.min(g.c2, u.c), Math.min(g.r2, u.r)), title: 'Graphique', x: t.offsetLeft + 30, y: t.offsetTop + 10, w: 420, h: 280 });
    this.renderCharts(); this.ctx.changed();
  }
  chartData(ch) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(ch.range);
    if (!m) return null;
    const c1 = colIdx(m[1]), r1 = +m[2] - 1, c2 = colIdx(m[3]), r2 = +m[4] - 1, M = [];
    for (let r = r1; r <= r2; r++) { const row = []; for (let c = c1; c <= c2; c++) { const v = this.getVal(this.si, c, r); row.push(v instanceof FErr ? null : v); } M.push(row); }
    const isN = v => typeof v === 'number';
    const labelCol = M[0].length > 1 && M.slice(1).some(r => r[0] != null) && M.slice(1).every(r => !isN(r[0]));
    const header = M.length > 1 && M[0].slice(labelCol ? 1 : 0).every(v => !isN(v)) && M[0].some(v => typeof v === 'string');
    const body = header ? M.slice(1) : M, off = labelCol ? 1 : 0;
    const labels = body.map((r, i) => labelCol ? formatVal(r[0]) : String(i + 1));
    const series = [];
    for (let j = off; j < M[0].length; j++) series.push({ name: header && M[0][j] != null ? String(M[0][j]) : 'Série ' + (j - off + 1), vals: body.map(r => isN(r[j]) ? r[j] : 0) });
    return { labels, series };
  }
  chartSvg(ch, W, H) {
    const d = this.chartData(ch);
    const open = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Helvetica,Arial,sans-serif" font-size="11">`;
    if (!d || !d.series.length || !d.labels.length) return open + `<text x="${W / 2}" y="${H / 2}" text-anchor="middle" fill="#888">Aucune donnée</text></svg>`;
    let s = open + `<rect width="${W}" height="${H}" fill="#fff"/><text x="${W / 2}" y="18" text-anchor="middle" font-size="14" font-weight="600" fill="#222">${esc(ch.title)}</text>`;
    const cut = (t, n) => t.length > n ? t.slice(0, n - 1) + '…' : t;
    if (ch.type === 'pie') {
      const vals = d.series[0].vals.map(v => Math.max(0, v)), tot = vals.reduce((x, y) => x + y, 0) || 1;
      const cx = W * 0.36, cy = (H + 24) / 2, R = Math.max(10, Math.min(W * 0.3, (H - 44) / 2));
      let a = -Math.PI / 2;
      vals.forEach((v, i) => {
        const a2 = a + v / tot * Math.PI * 2, col = PALETTE[i % PALETTE.length];
        if (v / tot > 0.999) s += `<circle cx="${cx}" cy="${cy}" r="${R}" fill="${col}"/>`;
        else if (v > 0) s += `<path d="M${cx},${cy} L${cx + R * Math.cos(a)},${cy + R * Math.sin(a)} A${R},${R} 0 ${a2 - a > Math.PI ? 1 : 0} 1 ${cx + R * Math.cos(a2)},${cy + R * Math.sin(a2)} Z" fill="${col}" stroke="#fff"/>`;
        a = a2;
        const ly = 40 + i * 17;
        if (ly < H - 6) s += `<rect x="${W * 0.7}" y="${ly - 9}" width="10" height="10" fill="${col}"/><text x="${W * 0.7 + 15}" y="${ly}" fill="#333">${esc(cut(d.labels[i], 16))} (${(v / tot * 100).toFixed(0)} %)</text>`;
      });
      return s + '</svg>';
    }
    const legend = d.series.length > 1, L = 48, R = 12, T = 30, B = 26 + (legend ? 18 : 0), pw = W - L - R, ph = H - T - B;
    const all = d.series.flatMap(x => x.vals);
    let lo = Math.min(0, ...all), hi = Math.max(0, ...all);
    if (hi === lo) hi = lo + 1;
    const rawStep = (hi - lo) / 5, mag = Math.pow(10, Math.floor(Math.log10(rawStep))), step = [1, 2, 5, 10].map(x => x * mag).find(x => x >= rawStep);
    lo = Math.floor(lo / step) * step; hi = Math.ceil(hi / step) * step;
    const y = v => T + ph - (v - lo) / (hi - lo) * ph, n = d.labels.length, bw = pw / n;
    for (let v = lo; v <= hi + step / 2; v += step) s += `<line x1="${L}" x2="${W - R}" y1="${y(v)}" y2="${y(v)}" stroke="#e3e3e3"/><text x="${L - 5}" y="${y(v) + 4}" text-anchor="end" fill="#666">${esc(formatVal(+v.toPrecision(10)))}</text>`;
    const every = Math.ceil(n / Math.max(1, Math.floor(pw / 46)));
    d.labels.forEach((lb, i) => { if (i % every === 0) s += `<text x="${L + bw * (i + 0.5)}" y="${T + ph + 15}" text-anchor="middle" fill="#444">${esc(cut(lb, 10))}</text>`; });
    d.series.forEach((se, k) => {
      const col = PALETTE[k % PALETTE.length];
      if (ch.type === 'line') {
        s += `<polyline fill="none" stroke="${col}" stroke-width="2.5" points="${se.vals.map((v, i) => `${L + bw * (i + 0.5)},${y(v)}`).join(' ')}"/>`;
        se.vals.forEach((v, i) => { s += `<circle cx="${L + bw * (i + 0.5)}" cy="${y(v)}" r="3" fill="${col}"/>`; });
      } else {
        const gw = bw * 0.72, w = gw / d.series.length;
        se.vals.forEach((v, i) => { const y0 = y(0), y1 = y(v); s += `<rect x="${L + bw * i + (bw - gw) / 2 + w * k}" y="${Math.min(y0, y1)}" width="${Math.max(1, w - 1)}" height="${Math.abs(y1 - y0)}" fill="${col}"/>`; });
      }
      if (legend) { const lx = L + k * Math.min(110, pw / d.series.length); s += `<rect x="${lx}" y="${H - 15}" width="10" height="10" fill="${col}"/><text x="${lx + 14}" y="${H - 6}" fill="#333">${esc(cut(se.name, 14))}</text>`; }
    });
    return s + `<line x1="${L}" x2="${W - R}" y1="${y(0)}" y2="${y(0)}" stroke="#888"/></svg>`;
  }
  renderCharts() {
    this.chartLayer.replaceChildren(...this.sh.charts.map(ch => {
      const body = h('div', { class: 'chart-body', html: this.chartSvg(ch, ch.w, ch.h - 28) });
      const node = h('div', { class: 'chart', style: { left: ch.x + 'px', top: ch.y + 'px', width: ch.w + 'px', height: ch.h + 'px' } },
        h('div', { class: 'chart-bar' },
          h('span', { class: 'chart-grip' }, '⠿ ' + ch.range),
          h('button', { title: 'Options', onclick: e => this.chartMenu(e.currentTarget, ch) }, '⋯')),
        body, h('span', { class: 'chart-rs' }));
      const dragger = (handle, fn) => handle.addEventListener('pointerdown', e => {
        if (e.target.closest('button')) return;
        e.preventDefault(); e.stopPropagation();
        const x0 = e.clientX, y0 = e.clientY, o = { ...ch };
        const mv = ev => { fn(o, ev.clientX - x0, ev.clientY - y0); Object.assign(node.style, { left: ch.x + 'px', top: ch.y + 'px', width: ch.w + 'px', height: ch.h + 'px' }); };
        const up = () => { window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up); this.renderCharts(); this.ctx.changed(); };
        window.addEventListener('pointermove', mv); window.addEventListener('pointerup', up);
      });
      dragger(node.querySelector('.chart-bar'), (o, dx, dy) => { ch.x = Math.max(46, o.x + dx); ch.y = Math.max(24, o.y + dy); });
      dragger(node.querySelector('.chart-rs'), (o, dx, dy) => { ch.w = Math.max(200, o.w + dx); ch.h = Math.max(150, o.h + dy); });
      return node;
    }));
  }
  chartMenu(anchor, ch) {
    const set = t => () => { ch.type = t; this.renderCharts(); this.ctx.changed(); };
    menu(anchor, [
      { label: 'Barres', on: set('bar') }, { label: 'Courbes', on: set('line') }, { label: 'Secteurs', on: set('pie') },
      { label: 'Titre et plage…', on: async () => {
        const v = await dialog({ title: 'Graphique', fields: [{ name: 'title', label: 'Titre', value: ch.title }, { name: 'range', label: 'Plage de données', value: ch.range }] });
        if (!v) return;
        ch.title = v.title; if (/^[A-Za-z]+\d+:[A-Za-z]+\d+$/.test(v.range.trim())) ch.range = v.range.trim().toUpperCase();
        this.renderCharts(); this.ctx.changed();
      } },
      { label: 'Copier comme image (vers un document ou une diapositive)', on: () => this.chartToImage(ch) },
      { label: 'Supprimer', danger: true, on: () => { this.sh.charts.splice(this.sh.charts.indexOf(ch), 1); this.renderCharts(); this.ctx.changed(); } },
    ]);
  }
  chartToImage(ch) {
    const W = ch.w, H = ch.h - 28, img = new Image();
    img.onload = () => {
      const cv = h('canvas', { width: W * 2, height: H * 2 });
      cv.getContext('2d').drawImage(img, 0, 0, W * 2, H * 2);
      this.ctx.shared.image = { src: cv.toDataURL('image/png'), w: W, h: H };
      toast('Graphique copié : Insertion ▸ Image copiée dans un document ou une présentation');
    };
    img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(this.chartSvg(ch, W, H));
  }

  // ---------- Fichier ----------
  async exportXlsx() {
    await loadScript(LIBS.xlsx);
    const X = window.XLSX, wb = X.utils.book_new();
    this.d.sheets.forEach((sh, si) => {
      const ws = {};
      let mc = 0, mr = 0;
      for (const [k, cell] of Object.entries(sh.cells)) {
        if (cell.v == null || cell.v === '') continue;
        const { c, r } = PK(k), v = this.getVal(si, c, r), o = {};
        mc = Math.max(mc, c); mr = Math.max(mr, r);
        if (v instanceof FErr || v == null) { o.t = 's'; o.v = v ? v.code : ''; }
        else if (typeof v === 'number') { o.t = 'n'; o.v = v; const z = XL_FMT[cell.s && cell.s.fmt]; if (z) o.z = z; }
        else if (typeof v === 'boolean') { o.t = 'b'; o.v = v; }
        else { o.t = 's'; o.v = String(v); }
        if (cell.v[0] === '=' && cell.v.length > 1) o.f = convertFormula(cell.v.slice(1), 'fr', 'en');
        ws[k] = o;
      }
      ws['!ref'] = X.utils.encode_range({ s: { c: 0, r: 0 }, e: { c: mc, r: mr } });
      ws['!cols'] = Array.from({ length: mc + 1 }, (_, c) => ({ wpx: sh.colW[c] || 96 }));
      X.utils.book_append_sheet(wb, ws, sh.name.slice(0, 31));
    });
    const buf = X.write(wb, { type: 'array', bookType: 'xlsx' });
    download(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), this.file.name + '.xlsx');
  }
  exportCsv() {
    const u = this.used(), lines = [];
    for (let r = 0; r <= u.r; r++) {
      const row = [];
      for (let c = 0; c <= u.c; c++) { const cell = this.sh.cells[K(c, r)]; const t = cell && cell.v != null ? formatVal(this.getVal(this.si, c, r), cell.s && cell.s.fmt) : ''; row.push(/[";\n]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t); }
      lines.push(row.join(';'));
    }
    download(new Blob(['\ufeff' + lines.join('\r\n')], { type: 'text/csv' }), this.file.name + '.csv');
  }
  print() {
    const u = this.used(), t = h('table', { class: 'print-grid' });
    for (let r = 0; r <= u.r; r++) {
      const tr = h('tr');
      for (let c = 0; c <= u.c; c++) { const src = this.td(c, r), td = h('td', null, src ? src.textContent : ''); if (src) { td.style.cssText = src.style.cssText; if (src.className === 'n') td.style.textAlign ||= 'right'; } tr.append(td); }
      t.append(tr);
    }
    this.ctx.print(h('div', null, h('h2', { class: 'print-title' }, this.file.name + ' — ' + this.sh.name), t), '@page{size:A4 landscape;margin:12mm}');
  }

  ribbon() {
    const B = (html, title, on, active) => ({ t: 'btn', html, title, on, active });
    return [
      { name: 'Fichier', groups: [
        { label: 'Fichier', items: [B(ic('pencil', 'Renommer'), 'Renommer le classeur', () => this.ctx.rename()), B(ic('print', 'Imprimer / PDF'), 'Imprimer ou enregistrer en PDF', () => this.print())] },
        { label: 'Exporter', items: [B(ic('download', 'Excel (.xlsx)'), 'Exporter au format Excel', () => this.exportXlsx().catch(e => toast(e.message))), B('CSV', 'Exporter la feuille en CSV', () => this.exportCsv())] },
      ] },
      { name: 'Accueil', groups: [
        { label: 'Historique', items: [B(ic('undo'), 'Annuler (Ctrl+Z)', () => this.restore(this.undoStack, this.redoStack)), B(ic('redo'), 'Rétablir (Ctrl+Y)', () => this.restore(this.redoStack, this.undoStack))] },
        { label: 'Presse-papiers', items: [B(ic('paste', 'Coller'), 'Coller', () => this.pasteBtn()), B(ic('copy', 'Copier'), 'Copier', () => this.copyBtn(false)), B(ic('cut', 'Couper'), 'Couper', () => this.copyBtn(true))] },
        { label: 'Police', items: [
          B('<b>G</b>', 'Gras (Ctrl+B)', () => this.toggle('b'), () => this.cur('b')),
          B('<i>I</i>', 'Italique (Ctrl+I)', () => this.toggle('i'), () => this.cur('i')),
          B('<u>S</u>', 'Souligné (Ctrl+U)', () => this.toggle('u'), () => this.cur('u')),
          B(ic('borders'), 'Bordures', () => this.toggle('bd'), () => this.cur('bd')),
          { t: 'color', html: 'A', title: 'Couleur du texte', value: '#c00000', on: v => this.style('color', v) },
          { t: 'color', html: ic('bucket'), title: 'Couleur de remplissage', value: '#fff2ab', on: v => this.style('bg', v) },
          B(ic('eraser'), 'Sans remplissage ni couleur', () => { this.style('bg', null); this.style('color', null); }),
        ] },
        { label: 'Alignement', items: [
          B(ic('alignLeft'), 'Aligner à gauche', () => this.style('align', 'left'), () => this.cur('align') === 'left'),
          B(ic('alignCenter'), 'Centrer', () => this.style('align', 'center'), () => this.cur('align') === 'center'),
          B(ic('alignRight'), 'Aligner à droite', () => this.style('align', 'right'), () => this.cur('align') === 'right'),
          B(ic('wrap'), 'Renvoyer à la ligne', () => this.toggle('wrap'), () => this.cur('wrap')),
        ] },
        { label: 'Nombre', items: [{ t: 'sel', title: 'Format de nombre', width: 140, opts: FORMATS, value: () => this.cur('fmt') || '', on: v => this.style('fmt', v || null) }] },
        { label: 'Cellules', items: [
          B('＋ Ligne', 'Insérer une ligne au-dessus', () => this.structural('r', false)), B('− Ligne', 'Supprimer la ligne', () => this.structural('r', true)),
          B('＋ Colonne', 'Insérer une colonne à gauche', () => this.structural('c', false)), B('− Colonne', 'Supprimer la colonne', () => this.structural('c', true)),
        ] },
        { label: 'Édition', items: [
          B(ic('sum', 'Somme'), 'Somme automatique', () => this.autoSum()), B(ic('eraser', 'Effacer'), 'Effacer le contenu et la mise en forme', () => this.clearSel(true)),
          B(ic('sortAsc', 'A→Z'), 'Trier par ordre croissant', () => this.sort(false)), B(ic('sortDesc', 'Z→A'), 'Trier par ordre décroissant', () => this.sort(true)),
          B(ic('fillDown', 'Recopier'), 'Recopier vers le bas (Ctrl+D)', () => this.fill('down')), B(ic('fillRight', 'Recopier'), 'Recopier vers la droite (Ctrl+R)', () => this.fill('right')),
        ] },
      ] },
      { name: 'Insertion', groups: [
        { label: 'Graphiques', items: [
          { t: 'btn', big: true, html: ic('chartBar', 'Barres'), title: 'Graphique en barres à partir de la sélection', on: () => this.addChart('bar') },
          { t: 'btn', big: true, html: ic('chartLine', 'Courbes'), title: 'Graphique en courbes', on: () => this.addChart('line') },
          { t: 'btn', big: true, html: ic('chartPie', 'Secteurs'), title: 'Graphique en secteurs', on: () => this.addChart('pie') },
        ] },
        { label: 'Feuilles', items: [B(ic('plus', 'Feuille'), 'Ajouter une feuille', () => this.addSheet())] },
      ] },
      { name: 'Formules', groups: [
        { label: 'Fonctions courantes', items: ['SOMME', 'MOYENNE', 'NB', 'MAX', 'MIN', 'SI', 'RECHERCHEV', 'ARRONDI', 'NB.SI', 'SOMME.SI', 'AUJOURDHUI', 'CONCATENER'].map(n => B(n, 'Insérer ' + n, () => this.insertFn(n))) },
        { label: 'Bibliothèque', items: [{ t: 'sel', title: 'Toutes les fonctions', width: 170, opts: [['', 'Toutes les fonctions…'], ...FUNCTION_NAMES.map(n => [n, n])], value: () => '', on: v => { if (v) this.insertFn(v); } }] },
      ] },
      { name: 'Affichage', groups: [
        { label: 'Afficher', items: [B(ic('grid', 'Quadrillage'), 'Afficher ou masquer le quadrillage', () => { this.grid = !this.grid; this.table.classList.toggle('nogrid', !this.grid); this.ctx.updateRibbon(); }, () => this.grid)] },
      ] },
    ];
  }
}

// Import .xlsx / .csv -> données de classeur
export async function importXlsx(file) {
  await loadScript(LIBS.xlsx);
  const X = window.XLSX, wb = X.read(await file.arrayBuffer(), { cellFormula: true, cellNF: true });
  const sheets = wb.SheetNames.map(name => {
    const ws = wb.Sheets[name], cells = {}, colW = {};
    for (const [k, c] of Object.entries(ws)) {
      if (k[0] === '!' || !/^[A-Z]+\d+$/.test(k) || c.v === undefined && !c.f) continue;
      const cell = {};
      if (c.f) cell.v = '=' + convertFormula(c.f, 'en', 'fr');
      else if (c.t === 'n') cell.v = String(c.v).replace('.', ',');
      else if (c.t === 'b') cell.v = c.v ? 'VRAI' : 'FAUX';
      else if (c.t === 'e') cell.v = '#N/A';
      else { cell.v = String(c.v); if (NUM.test(cell.v.trim())) cell.s = { fmt: 'text' }; }
      if (c.t === 'n' && c.z && c.z !== 'General') {
        const z = String(c.z);
        const f = X.SSF && X.SSF.is_date && X.SSF.is_date(z) ? 'date' : z.includes('%') ? 'pct' : /[€$£]/.test(z) ? 'eur' : /^0$/.test(z) ? 'int' : /0\.00/.test(z) ? 'num' : null;
        if (f) cell.s = { fmt: f };
      }
      cells[k] = cell;
    }
    (ws['!cols'] || []).forEach((col, i) => { if (col && col.wpx) colW[i] = Math.max(30, Math.round(col.wpx)); });
    return { name, cells, colW, charts: [] };
  });
  return { active: 0, sheets: sheets.length ? sheets : newBook().sheets };
}
