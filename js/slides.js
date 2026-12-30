// Sous-app « Présentation » : diapositives, objets, thèmes, diaporama, export .pptx.

import { ic, h, dialog, download, toast, uid, pickFile, imageToDataURL, loadScript, LIBS, menu } from './ui.js';
import { inlineRuns, hex } from './docx-io.js';

export const THEMES = {
  clair: { name: 'Clair', bg: '#ffffff', title: '#1f2937', text: '#374151', accent: '#c43e1c' },
  sombre: { name: 'Sombre', bg: '#1b1f2a', title: '#ffffff', text: '#d5d9e2', accent: '#f59e0b' },
  ocean: { name: 'Océan', bg: '#0b3954', title: '#ffffff', text: '#bfd7ea', accent: '#ff6663' },
  foret: { name: 'Forêt', bg: '#f1f6ee', title: '#1e4d2b', text: '#33523c', accent: '#6a994e' },
  corail: { name: 'Corail', bg: '#fff4ef', title: '#b23a48', text: '#4a3b3b', accent: '#fb8b24' },
  ardoise: { name: 'Ardoise', bg: '#e9edf2', title: '#243447', text: '#3d4f63', accent: '#2b7de9' },
};
const FONT = 'Aptos, Calibri, Carlito, "Helvetica Neue", Helvetica, Arial, sans-serif';
const FONTS = ['', 'Arial', 'Helvetica', 'Times New Roman', 'Georgia', 'Verdana', 'Courier New'];
const PTS = [10, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 54, 66, 80];
const LAYOUTS = [['title', 'Diapositive de titre'], ['content', 'Titre et contenu'], ['two', 'Deux contenus'], ['section', 'Titre de section'], ['titleonly', 'Titre seul'], ['blank', 'Vide']];
const SHAPES = [['rect', '▭ Rectangle'], ['round', '▢ Rectangle arrondi'], ['ellipse', '◯ Ellipse'], ['triangle', '△ Triangle'], ['arrow', '➡ Flèche'], ['line', '─ Ligne']];
const CLIP = { triangle: 'polygon(50% 0,100% 100%,0 100%)', arrow: 'polygon(0 28%,62% 28%,62% 0,100% 50%,62% 100%,62% 72%,0 72%)' };
const PH_T = 'Cliquez pour ajouter un titre', PH_B = 'Cliquez pour ajouter du texte';

const T = o => ({ id: uid(), type: 'text', html: '', align: 'left', valign: 'top', ...o });
export function makeSlide(layout = 'content') {
  const title = o => T({ x: 50, y: 28, w: 860, h: 84, size: 34, bold: true, valign: 'middle', role: 'title', ph: PH_T, ...o });
  const body = o => T({ x: 50, y: 126, w: 860, h: 380, size: 22, role: 'body', ph: PH_B, ...o });
  const els = {
    title: () => [title({ x: 80, y: 150, w: 800, h: 130, size: 44, align: 'center', valign: 'bottom' }), body({ x: 130, y: 296, w: 700, h: 80, size: 24, align: 'center', ph: 'Cliquez pour ajouter un sous-titre' })],
    content: () => [title(), body()],
    two: () => [title(), body({ w: 420 }), body({ x: 490, w: 420 })],
    section: () => [title({ x: 80, y: 190, w: 800, h: 110, size: 40, valign: 'bottom' }), body({ x: 80, y: 310, w: 800, h: 70, size: 20 })],
    titleonly: () => [title()],
    blank: () => [],
  }[layout] || (() => []);
  return { id: uid(), layout, els: els(), notes: '', trans: 'none' };
}
export const newPres = () => ({ theme: 'clair', slides: [makeSlide('title')] });

function bodyStyle(n, e, th) {
  Object.assign(n.style, {
    fontSize: (e.size || 18) * 4 / 3 + 'px', fontWeight: e.bold ? '700' : '400', fontStyle: e.italic ? 'italic' : 'normal',
    textDecoration: e.underline ? 'underline' : 'none', textAlign: e.align || 'left', fontFamily: e.font || '',
    color: e.color || (e.type === 'shape' ? '#ffffff' : e.role === 'title' ? th.title : th.text),
    justifyContent: { top: 'flex-start', middle: 'center', bottom: 'flex-end' }[e.valign || 'top'],
  });
}
function elNode(e, th) {
  const n = h('div', { class: 'sl-el el-' + e.type, 'data-id': e.id, style: { left: e.x + 'px', top: e.y + 'px', width: e.w + 'px', height: e.h + 'px' } });
  if (e.type === 'image') { n.append(h('img', { src: e.src, draggable: false })); return n; }
  if (e.type === 'shape') {
    const bg = h('div', { class: 'shape-bg', style: { background: e.fill || th.accent } });
    if (e.shape === 'ellipse') bg.style.borderRadius = '50%';
    if (e.shape === 'round') bg.style.borderRadius = '18px';
    if (CLIP[e.shape]) bg.style.clipPath = CLIP[e.shape];
    n.append(bg);
  }
  const body = h('div', { class: 'el-body', 'data-ph': e.ph || '', html: e.html || '' });
  bodyStyle(body, e, th);
  n.append(h('div', { class: 'el-flex', style: { justifyContent: body.style.justifyContent } }, body));
  return n;
}
export function slideNode(slide, th, edit) {
  const n = h('div', { class: 'slide' + (edit ? '' : ' static'), style: { background: slide.bg || th.bg, fontFamily: FONT } });
  for (const e of slide.els) n.append(elNode(e, th));
  return n;
}

export class SlidesEditor {
  constructor(file, ctx) {
    this.file = file; this.ctx = ctx; this.d = file.data;
    if (!this.d.slides || !this.d.slides.length) Object.assign(this.d, newPres());
    this.cur = 0; this.sel = null; this.editing = null; this.undoStack = []; this.redoStack = []; this.scale = 1;
    this.thumbs = h('div', { class: 'sl-thumbs' });
    this.stageBox = h('div', { class: 'sl-stagebox' });
    this.stageWrap = h('div', { class: 'sl-stagewrap' }, this.stageBox);
    this.notes = h('textarea', { class: 'sl-notes', placeholder: 'Cliquez pour ajouter des notes', oninput: () => { this.slide.notes = this.notes.value; this.ctx.changed(); } });
    this.el = h('div', { class: 'sl-wrap', tabIndex: 0 }, this.thumbs, h('div', { class: 'sl-main' }, this.stageWrap, this.notes));
    this.el.addEventListener('keydown', e => this.onKey(e));
    this.stageWrap.addEventListener('pointerdown', e => { if (e.target === this.stageWrap || e.target === this.stageBox) { this.stopEdit(); this.select(null); } });
    this.ro = new ResizeObserver(() => this.fit());
    this.ro.observe(this.stageWrap);
    this.onSel = () => {
      const s = getSelection();
      if (this.editing && s.rangeCount && this.slideEl && this.slideEl.contains(s.anchorNode)) { this.range = s.getRangeAt(0).cloneRange(); this.ctx.updateRibbon(); }
    };
    document.addEventListener('selectionchange', this.onSel);
    this.render();
  }

  get slide() { return this.d.slides[this.cur]; }
  get theme() { return THEMES[this.d.theme] || THEMES.clair; }
  get selEl() { return this.slide.els.find(e => e.id === this.sel) || null; }
  serialize() { this.commitText(); return this.d; }
  destroy() { this.ro.disconnect(); document.removeEventListener('selectionchange', this.onSel); }
  onShow() { this.fit(); this.status(); }
  status() { this.ctx.setStatus(`Diapositive ${this.cur + 1} sur ${this.d.slides.length}`); }

  pushUndo() { this.undoStack.push(JSON.stringify({ s: this.d.slides, t: this.d.theme, c: this.cur })); if (this.undoStack.length > 50) this.undoStack.shift(); this.redoStack = []; }
  restore(from, to) {
    this.stopEdit();
    if (!from.length) return;
    to.push(JSON.stringify({ s: this.d.slides, t: this.d.theme, c: this.cur }));
    const o = JSON.parse(from.pop());
    this.d.slides = o.s; this.d.theme = o.t; this.cur = Math.min(o.c, o.s.length - 1); this.sel = null;
    this.render(); this.ctx.changed();
  }
  commit() { this.renderThumbs(); this.ctx.changed(); this.ctx.updateRibbon(); }

  // ---------- Rendu ----------
  render() { this.renderThumbs(); this.renderStage(); this.notes.value = this.slide.notes || ''; this.status(); this.ctx.updateRibbon(); }
  renderThumbs() {
    const th = this.theme;
    this.thumbs.replaceChildren(...this.d.slides.map((s, i) => {
      const n = slideNode(s, th, false);
      n.style.transform = 'scale(0.15)';
      return h('div', { class: 'sl-thumb' + (i === this.cur ? ' on' : ''), onclick: () => this.go(i) }, h('span', null, i + 1), h('div', { class: 'sl-thumb-box' }, n));
    }));
    const on = this.thumbs.querySelector('.on');
    if (on && on.scrollIntoView) on.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
  renderStage() {
    this.editing = null;
    const n = slideNode(this.slide, this.theme, true);
    n.addEventListener('pointerdown', e => this.onDown(e));
    n.addEventListener('dblclick', e => { const el = e.target.closest('.sl-el'); if (el) this.startEdit(el.dataset.id); });
    n.addEventListener('paste', e => { if (!this.editing) return; e.preventDefault(); document.execCommand('insertText', false, e.clipboardData.getData('text/plain')); });
    this.slideEl = n;
    this.stageBox.replaceChildren(n);
    this.fit(); this.drawSel();
  }
  fit() {
    if (!this.slideEl) return;
    const w = this.stageWrap.clientWidth - 24, hh = this.stageWrap.clientHeight - 24;
    if (w <= 0 || hh <= 0) return;
    const s = Math.max(0.1, Math.min(w / 960, hh / 540, 2));
    this.scale = s;
    Object.assign(this.stageBox.style, { width: 960 * s + 'px', height: 540 * s + 'px' });
    this.slideEl.style.transform = `scale(${s})`;
    this.slideEl.style.setProperty('--hs', 11 / s + 'px');
    this.slideEl.style.setProperty('--sc', s);
  }
  node(id) { return this.slideEl.querySelector(`.sl-el[data-id="${id}"]`); }
  drawSel() {
    this.slideEl.querySelectorAll('.selbox').forEach(x => x.remove());
    const e = this.selEl;
    if (!e) return;
    const box = h('div', { class: 'selbox', style: { left: e.x + 'px', top: e.y + 'px', width: e.w + 'px', height: e.h + 'px' } },
      ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].map(d => h('div', { class: 'hd hd-' + d, 'data-dir': d })));
    this.slideEl.append(box);
  }
  place(e) {
    const n = this.node(e.id), b = this.slideEl.querySelector('.selbox'), st = { left: e.x + 'px', top: e.y + 'px', width: e.w + 'px', height: e.h + 'px' };
    if (n) Object.assign(n.style, st);
    if (b) Object.assign(b.style, st);
  }
  select(id) { this.sel = id; this.drawSel(); this.ctx.updateRibbon(); }
  go(i) { this.stopEdit(); this.cur = Math.max(0, Math.min(this.d.slides.length - 1, i)); this.sel = null; this.render(); }

  // ---------- Souris / tactile ----------
  onDown(ev) {
    const hd = ev.target.closest('.hd'), elN = ev.target.closest('.sl-el');
    if (hd) { ev.preventDefault(); return this.track(ev, hd.dataset.dir); }
    if (!elN) { this.stopEdit(); this.select(null); this.el.focus({ preventScroll: true }); return; }
    const id = elN.dataset.id;
    if (this.editing === id) return;
    ev.preventDefault();
    this.stopEdit();
    const was = this.sel === id;
    this.select(id);
    this.el.focus({ preventScroll: true });
    this.track(ev, null, was);
  }
  track(ev, dir, was) {
    const e = this.selEl;
    if (!e) return;
    const o = { ...e }, x0 = ev.clientX, y0 = ev.clientY, ratio = o.w / o.h;
    let moved = false;
    const mv = m => {
      const dx = (m.clientX - x0) / this.scale, dy = (m.clientY - y0) / this.scale;
      if (!moved) { if (Math.abs(dx) + Math.abs(dy) < 3) return; moved = true; this.pushUndo(); }
      if (!dir) { e.x = Math.round(o.x + dx); e.y = Math.round(o.y + dy); }
      else {
        let { x, y, w, h: hh } = o;
        if (dir.includes('e')) w = o.w + dx;
        if (dir.includes('s')) hh = o.h + dy;
        if (dir.includes('w')) { w = o.w - dx; x = o.x + dx; }
        if (dir.includes('n')) { hh = o.h - dy; y = o.y + dy; }
        const minH = e.shape === 'line' ? 2 : 16;
        if (w < 16) { if (dir.includes('w')) x = o.x + o.w - 16; w = 16; }
        if (hh < minH) { if (dir.includes('n')) y = o.y + o.h - minH; hh = minH; }
        if (e.type === 'image' && dir.length === 2) { hh = w / ratio; if (dir.includes('n')) y = o.y + o.h - hh; }
        Object.assign(e, { x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(hh) });
      }
      this.place(e);
    };
    const up = () => {
      window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up);
      if (moved) this.commit();
      else if (!dir && was && e.type !== 'image') this.startEdit(e.id);
    };
    window.addEventListener('pointermove', mv); window.addEventListener('pointerup', up); window.addEventListener('pointercancel', up);
  }

  // ---------- Texte ----------
  startEdit(id) {
    const e = this.slide.els.find(x => x.id === id);
    if (!e || e.type === 'image' || this.editing === id) return;
    this.stopEdit();
    this.sel = id; this.editing = id; this.drawSel();
    const body = this.node(id).querySelector('.el-body');
    body.contentEditable = 'true';
    this.node(id).classList.add('editing');
    body.focus();
    const r = document.createRange(); r.selectNodeContents(body); r.collapse(false);
    const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    this.range = r;
    this.ctx.updateRibbon();
  }
  commitText() {
    if (!this.editing) return false;
    const e = this.slide.els.find(x => x.id === this.editing), n = this.node(this.editing);
    if (!e || !n) return false;
    const body = n.querySelector('.el-body');
    let html = body.innerHTML;
    if (!body.textContent.trim() && !body.querySelector('img')) html = '';
    if (html === (e.html || '')) return false;
    this.pushUndo(); e.html = html;
    return true;
  }
  stopEdit() {
    if (!this.editing) return;
    const changed = this.commitText(), n = this.node(this.editing);
    if (n) { const body = n.querySelector('.el-body'); body.contentEditable = 'false'; if (!this.slide.els.find(x => x.id === this.editing).html) body.innerHTML = ''; n.classList.remove('editing'); }
    this.editing = null; this.range = null;
    getSelection().removeAllRanges();
    if (changed) this.commit();
  }
  focusText() {
    const n = this.node(this.editing).querySelector('.el-body');
    if (document.activeElement !== n) n.focus({ preventScroll: true });
    const s = getSelection();
    if (this.range && !(s.rangeCount && n.contains(s.anchorNode))) { s.removeAllRanges(); s.addRange(this.range); }
  }
  // Mise en forme : sur la sélection de texte en cours d'édition, sinon sur l'objet entier.
  fmt(prop, val) {
    const e = this.selEl;
    if (!e || e.type === 'image') return toast('Sélectionnez une zone de texte ou une forme');
    const cmd = { bold: 'bold', italic: 'italic', underline: 'underline', color: 'foreColor' }[prop];
    if (this.editing && cmd && this.range && !this.range.collapsed) {
      this.focusText();
      document.execCommand('styleWithCSS', false, false);
      document.execCommand(cmd, false, val);
      return this.ctx.changed();
    }
    this.pushUndo();
    e[prop] = val === undefined ? !e[prop] : val;
    const n = this.node(e.id).querySelector('.el-body');
    bodyStyle(n, e, this.theme);
    n.parentNode.style.justifyContent = n.style.justifyContent;
    if (prop === 'fill') this.node(e.id).querySelector('.shape-bg').style.background = val;
    this.commit();
  }
  list(cmd) {
    const e = this.selEl;
    if (!e || e.type === 'image') return toast('Sélectionnez une zone de texte');
    if (!this.editing) { this.startEdit(e.id); const r = document.createRange(); r.selectNodeContents(this.node(e.id).querySelector('.el-body')); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
    else this.focusText();
    document.execCommand(cmd);
    this.ctx.changed();
  }
  val(prop) { const e = this.selEl; return e ? e[prop] : undefined; }

  // ---------- Clavier ----------
  onKey(e) {
    if (e.target === this.notes) return;
    const mod = e.ctrlKey || e.metaKey, k = e.key, lk = k.toLowerCase();
    if (this.editing) { if (k === 'Escape') { e.preventDefault(); this.stopEdit(); this.el.focus({ preventScroll: true }); } return; }
    const el = this.selEl;
    if (mod && lk === 'z') { e.preventDefault(); return e.shiftKey ? this.restore(this.redoStack, this.undoStack) : this.restore(this.undoStack, this.redoStack); }
    if (mod && lk === 'y') { e.preventDefault(); return this.restore(this.redoStack, this.undoStack); }
    if (mod && lk === 'd') { e.preventDefault(); return el ? this.dupEl() : this.dupSlide(); }
    if (mod && lk === 'c' && el) { this.clipEl = JSON.stringify(el); return; }
    if (mod && lk === 'v' && this.clipEl) { e.preventDefault(); return this.addEl({ ...JSON.parse(this.clipEl), x: undefined, y: undefined }, JSON.parse(this.clipEl)); }
    if (mod) return;
    if (k === 'F5') { e.preventDefault(); return this.present(0); }
    if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); return el ? this.delEl() : null; }
    const arrows = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[k];
    if (arrows) {
      e.preventDefault();
      if (el) { this.pushUndo(); const step = e.shiftKey ? 10 : 2; el.x += arrows[0] * step; el.y += arrows[1] * step; this.place(el); this.commit(); }
      else this.go(this.cur + (arrows[0] + arrows[1]));
    } else if (k === 'PageDown') this.go(this.cur + 1);
    else if (k === 'PageUp') this.go(this.cur - 1);
    else if (k === 'Enter' && el && el.type !== 'image') { e.preventDefault(); this.startEdit(el.id); }
    else if (k === 'Escape') this.select(null);
  }

  // ---------- Diapositives et objets ----------
  addSlide(layout) { this.stopEdit(); this.pushUndo(); this.d.slides.splice(this.cur + 1, 0, makeSlide(layout)); this.cur++; this.sel = null; this.render(); this.ctx.changed(); }
  dupSlide() { this.stopEdit(); this.pushUndo(); const c = JSON.parse(JSON.stringify(this.slide)); c.id = uid(); c.els.forEach(e => { e.id = uid(); }); this.d.slides.splice(this.cur + 1, 0, c); this.cur++; this.render(); this.ctx.changed(); }
  delSlide() { this.stopEdit(); this.pushUndo(); if (this.d.slides.length === 1) this.d.slides[0] = makeSlide('blank'); else this.d.slides.splice(this.cur, 1); this.cur = Math.min(this.cur, this.d.slides.length - 1); this.sel = null; this.render(); this.ctx.changed(); }
  moveSlide(d) { const j = this.cur + d; if (j < 0 || j >= this.d.slides.length) return; this.stopEdit(); this.pushUndo(); const [s] = this.d.slides.splice(this.cur, 1); this.d.slides.splice(j, 0, s); this.cur = j; this.render(); this.ctx.changed(); }
  addEl(o, from) {
    this.stopEdit(); this.pushUndo();
    const e = { ...o, id: uid() };
    if (from) { e.x = from.x + 20; e.y = from.y + 20; }
    if (e.x == null) e.x = Math.round((960 - e.w) / 2);
    if (e.y == null) e.y = Math.round((540 - e.h) / 2);
    this.slide.els.push(e); this.sel = e.id;
    this.renderStage(); this.commit();
    return e;
  }
  dupEl() { const e = this.selEl; if (e) this.addEl(JSON.parse(JSON.stringify(e)), e); }
  delEl() { const e = this.selEl; if (!e) return toast('Aucun objet sélectionné'); this.stopEdit(); this.pushUndo(); this.slide.els.splice(this.slide.els.indexOf(e), 1); this.sel = null; this.renderStage(); this.commit(); }
  order(front) { const e = this.selEl; if (!e) return toast('Aucun objet sélectionné'); this.stopEdit(); this.pushUndo(); const a = this.slide.els; a.splice(a.indexOf(e), 1); front ? a.push(e) : a.unshift(e); this.renderStage(); this.commit(); }
  addText() { const e = this.addEl(T({ w: 400, h: 80, size: 20, ph: PH_B })); this.startEdit(e.id); }
  addShape(shape) { this.addEl({ type: 'shape', shape, html: '', w: shape === 'line' ? 320 : 220, h: shape === 'line' ? 4 : 140, size: 18, align: 'center', valign: 'middle', fill: this.theme.accent }); }
  placeImage(im) { const k = Math.min(1, 560 / im.w, 380 / im.h); this.addEl({ type: 'image', src: im.src, w: Math.round(im.w * k), h: Math.round(im.h * k) }); }
  async addImage() { const f = await pickFile('image/*'); if (!f) return; try { this.placeImage(await imageToDataURL(f)); } catch (e) { toast(e.message); } }
  pasteShared() { const im = this.ctx.shared.image; if (!im) return toast('Aucune image copiée : dans un classeur, menu ⋯ d\'un graphique ▸ Copier comme image'); this.placeImage(im); }
  setTheme(k) { this.stopEdit(); this.pushUndo(); this.d.theme = k; this.render(); this.ctx.changed(); }
  setBg(color, all) { this.stopEdit(); this.pushUndo(); (all ? this.d.slides : [this.slide]).forEach(s => { if (color) s.bg = color; else delete s.bg; }); this.render(); this.ctx.changed(); }
  setTrans(v, all) { (all ? this.d.slides : [this.slide]).forEach(s => { s.trans = v; }); this.ctx.changed(); this.ctx.updateRibbon(); if (all) toast('Transition appliquée à toutes les diapositives'); }

  // ---------- Diaporama ----------
  present(from) {
    this.stopEdit();
    const slides = this.d.slides, th = this.theme;
    let i = Math.max(0, Math.min(from, slides.length - 1)), x0 = null;
    const stage = h('div', { class: 'show-stage' }), count = h('div', { class: 'show-count' });
    const ov = h('div', { class: 'show', tabIndex: 0 }, stage, count, h('button', { class: 'show-x', title: 'Quitter (Échap)', onclick: e => { e.stopPropagation(); exit(); } }, '✕'));
    const draw = () => {
      if (i >= slides.length) { stage.replaceChildren(h('div', { class: 'show-end' }, 'Fin du diaporama — touchez pour quitter')); count.textContent = ''; return; }
      const sc = Math.min(innerWidth / 960, innerHeight / 540), n = slideNode(slides[i], th, false);
      n.style.transform = `scale(${sc})`;
      stage.replaceChildren(h('div', { class: 'show-box anim-' + (slides[i].trans || 'none'), style: { width: 960 * sc + 'px', height: 540 * sc + 'px' } }, n));
      count.textContent = `${i + 1} / ${slides.length}`;
    };
    const next = () => { if (i >= slides.length) return exit(); i++; draw(); };
    const prev = () => { if (i > 0) { i--; draw(); } };
    const key = e => {
      if (['ArrowRight', 'ArrowDown', ' ', 'Enter', 'PageDown'].includes(e.key)) { e.preventDefault(); next(); }
      else if (['ArrowLeft', 'ArrowUp', 'Backspace', 'PageUp'].includes(e.key)) { e.preventDefault(); prev(); }
      else if (e.key === 'Escape') exit();
      e.stopPropagation();
    };
    const fs = () => { if (!document.fullscreenElement && wasFs) exit(); };
    let wasFs = false, done = false;
    const exit = () => {
      if (done) return; done = true;
      window.removeEventListener('resize', draw); document.removeEventListener('fullscreenchange', fs);
      if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
      ov.remove();
      this.go(Math.min(i, slides.length - 1));
      this.el.focus({ preventScroll: true });
    };
    ov.addEventListener('keydown', key);
    ov.addEventListener('pointerdown', e => { x0 = e.clientX; });
    ov.addEventListener('pointerup', e => {
      if (x0 == null || e.target.closest('.show-x')) return;
      const dx = e.clientX - x0; x0 = null;
      if (Math.abs(dx) > 50) dx < 0 ? next() : prev();
      else e.clientX < innerWidth / 4 ? prev() : next();
    });
    window.addEventListener('resize', draw);
    document.addEventListener('fullscreenchange', fs);
    document.body.append(ov);
    ov.focus();
    if (ov.requestFullscreen) ov.requestFullscreen().then(() => { wasFs = true; draw(); }).catch(() => {});
    draw();
  }

  // ---------- Fichier ----------
  print() {
    this.stopEdit();
    const th = this.theme;
    this.ctx.print(h('div', null, this.d.slides.map(s => h('div', { class: 'print-slide' }, slideNode(s, th, false)))), '@page{size:254mm 142.875mm;margin:0}');
  }
  async exportPptx() {
    this.stopEdit();
    await loadScript(LIBS.pptxgen);
    const P = new window.PptxGenJS(), th = this.theme, c = v => hex(v) || '000000';
    P.layout = 'LAYOUT_16x9';
    P.title = this.file.name;
    const geo = { rect: 'rect', round: 'roundRect', ellipse: 'ellipse', triangle: 'triangle', arrow: 'rightArrow', line: 'rect' };
    const tmp = document.createElement('div');
    for (const sl of this.d.slides) {
      const s = P.addSlide();
      s.background = { color: c(sl.bg || th.bg) };
      for (const e of sl.els) {
        const box = { x: e.x / 96, y: e.y / 96, w: e.w / 96, h: e.h / 96 };
        if (e.type === 'image') { s.addImage({ data: e.src, ...box }); continue; }
        const color = c(e.color || (e.type === 'shape' ? '#ffffff' : e.role === 'title' ? th.title : th.text));
        tmp.innerHTML = e.html || '';
        const paras = [];
        const gather = (node, bullet) => {
          let buf = [];
          const flush = () => { if (buf.length) { paras.push({ nodes: buf, bullet }); buf = []; } };
          for (const k of node.childNodes) {
            if (k.nodeType === 1 && /^(DIV|P|UL|OL|LI|H[1-6]|BLOCKQUOTE)$/.test(k.tagName)) {
              flush();
              if (k.tagName === 'UL' || k.tagName === 'OL') { for (const li of k.children) gather(li, k.tagName === 'OL' ? { type: 'number' } : true); }
              else gather(k, bullet);
            } else buf.push(k);
          }
          flush();
        };
        gather(tmp, false);
        const runs = [];
        paras.forEach((p, pi) => {
          const rs = inlineRuns(p.nodes).filter(r => !r.img);
          if (!rs.length) rs.push({ text: '' });
          rs.forEach((r, ri) => {
            const f = r.f || {}, o = {};
            if (f.b) o.bold = true;
            if (f.i) o.italic = true;
            if (f.u) o.underline = { style: 'sng' };
            if (f.color) o.color = f.color;
            if (f.size) o.fontSize = f.size;
            if (f.font) o.fontFace = f.font;
            if (ri === 0 && p.bullet) o.bullet = p.bullet;
            if (r.br || (ri === rs.length - 1 && pi < paras.length - 1)) o.breakLine = true;
            runs.push({ text: r.br ? '' : r.text, options: o });
          });
        });
        const opt = {
          ...box, fontSize: e.size || 18, bold: !!e.bold, italic: !!e.italic, color, align: e.align || 'left', valign: e.valign || 'top',
          fontFace: e.font || 'Calibri', margin: 4, fit: 'shrink',
        };
        if (e.underline) opt.underline = { style: 'sng' };
        if (e.type === 'shape') { opt.shape = geo[e.shape] || 'rect'; opt.fill = { color: c(e.fill || th.accent) }; }
        s.addText(runs.length ? runs : [{ text: '', options: {} }], opt);
      }
      if (sl.notes) s.addNotes(sl.notes);
    }
    const blob = await P.write({ outputType: 'blob' });
    download(blob, this.file.name + '.pptx');
  }

  ribbon() {
    const B = (html, title, on, active) => ({ t: 'btn', html, title, on, active });
    const big = (html, title, on) => ({ t: 'btn', big: true, html, title, on });
    const pick = (list, on) => e => menu(e.currentTarget, list.map(([v, label]) => ({ label, on: () => on(v) })));
    return [
      { name: 'Fichier', groups: [
        { label: 'Fichier', items: [B(ic('pencil', 'Renommer'), 'Renommer la présentation', () => this.ctx.rename()), B(ic('print', 'Imprimer / PDF'), 'Une diapositive par page', () => this.print())] },
        { label: 'Exporter', items: [B(ic('download', 'PowerPoint (.pptx)'), 'Exporter au format PowerPoint', () => this.exportPptx().catch(e => toast(e.message)))] },
      ] },
      { name: 'Accueil', groups: [
        { label: 'Historique', items: [B(ic('undo'), 'Annuler (Ctrl+Z)', () => this.restore(this.undoStack, this.redoStack)), B(ic('redo'), 'Rétablir (Ctrl+Y)', () => this.restore(this.redoStack, this.undoStack))] },
        { label: 'Diapositives', items: [
          big(ic('plus', 'Nouvelle'), 'Nouvelle diapositive (choisir la disposition)', pick(LAYOUTS, v => this.addSlide(v))),
          B(ic('copy', 'Dupliquer'), 'Dupliquer la diapositive', () => this.dupSlide()), B(ic('trash', 'Supprimer'), 'Supprimer la diapositive', () => this.delSlide()),
          B(ic('up', 'Monter'), 'Déplacer la diapositive vers le haut', () => this.moveSlide(-1)), B(ic('down', 'Descendre'), 'Déplacer la diapositive vers le bas', () => this.moveSlide(1)),
        ] },
        { label: 'Police', items: [
          { t: 'sel', title: 'Police', width: 128, opts: FONTS.map(f => [f, f || 'Police du thème']), value: () => this.val('font') || '', on: v => this.fmt('font', v) },
          { t: 'sel', title: 'Taille', width: 58, opts: PTS.map(String), value: () => this.val('size') != null ? String(this.val('size')) : null, on: v => this.fmt('size', +v) },
          B('<b>G</b>', 'Gras', () => this.fmt('bold'), () => this.val('bold')), B('<i>I</i>', 'Italique', () => this.fmt('italic'), () => this.val('italic')),
          B('<u>S</u>', 'Souligné', () => this.fmt('underline'), () => this.val('underline')),
          { t: 'color', html: 'A', title: 'Couleur du texte', value: '#c00000', on: v => this.fmt('color', v) },
        ] },
        { label: 'Paragraphe', items: [
          B(ic('alignLeft'), 'Aligner à gauche', () => this.fmt('align', 'left'), () => this.val('align') === 'left'), B(ic('alignCenter'), 'Centrer', () => this.fmt('align', 'center'), () => this.val('align') === 'center'),
          B(ic('alignRight'), 'Aligner à droite', () => this.fmt('align', 'right'), () => this.val('align') === 'right'), B(ic('bullets'), 'Liste à puces', () => this.list('insertUnorderedList')),
          B(ic('top'), 'Aligner en haut', () => this.fmt('valign', 'top'), () => this.val('valign') === 'top'), B(ic('middle'), 'Centrer verticalement', () => this.fmt('valign', 'middle'), () => this.val('valign') === 'middle'),
          B(ic('bottom'), 'Aligner en bas', () => this.fmt('valign', 'bottom'), () => this.val('valign') === 'bottom'), B(ic('numbers'), 'Liste numérotée', () => this.list('insertOrderedList')),
        ] },
        { label: 'Objet', items: [
          B(ic('front', 'Premier plan'), 'Mettre au premier plan', () => this.order(true)), B(ic('back', 'Arrière-plan'), 'Mettre à l\'arrière-plan', () => this.order(false)),
          B(ic('copy', 'Dupliquer'), 'Dupliquer l\'objet (Ctrl+D)', () => this.selEl ? this.dupEl() : toast('Aucun objet sélectionné')), B(ic('trash', 'Supprimer'), 'Supprimer l\'objet (Suppr)', () => this.delEl()),
          { t: 'color', html: ic('bucket'), title: 'Couleur de remplissage de la forme', value: '#2b7de9', on: v => { const e = this.selEl; if (e && e.type === 'shape') this.fmt('fill', v); else toast('Sélectionnez une forme'); } },
        ] },
      ] },
      { name: 'Insertion', groups: [
        { label: 'Texte', items: [big(ic('textBox', 'Zone de texte'), 'Insérer une zone de texte', () => this.addText())] },
        { label: 'Images', items: [big(ic('image', 'Image'), 'Insérer une image', () => this.addImage()), big(ic('chartBar', 'Image copiée'), 'Coller le graphique copié depuis un classeur', () => this.pasteShared())] },
        { label: 'Illustrations', items: [big(ic('shapes', 'Formes'), 'Insérer une forme', pick(SHAPES, v => this.addShape(v)))] },
      ] },
      { name: 'Création', groups: [
        { label: 'Thèmes', items: Object.entries(THEMES).map(([k, t]) => ({ t: 'btn', big: true, title: 'Thème ' + t.name, html: `<span class="swatch" style="background:${t.bg};color:${t.title};border-bottom:5px solid ${t.accent}">Aa</span>${t.name}`, on: () => this.setTheme(k), active: () => this.d.theme === k })) },
        { label: 'Arrière-plan', items: [
          { t: 'color', html: ic('bucket'), title: 'Couleur de fond de cette diapositive', value: '#ffffff', on: v => this.setBg(v, false) },
          B('Partout', 'Appliquer le fond de cette diapositive à toutes', () => this.setBg(this.slide.bg || null, true)),
          B('Fond du thème', 'Revenir au fond du thème', () => this.setBg(null, false)),
        ] },
      ] },
      { name: 'Transitions', groups: [
        { label: 'Transition vers cette diapositive', items: [
          ...[['none', 'Aucune'], ['fade', 'Fondu'], ['slide', 'Glissement'], ['zoom', 'Zoom']].map(([v, l]) => ({ t: 'btn', big: true, html: l, title: 'Transition : ' + l, on: () => this.setTrans(v, false), active: () => (this.slide.trans || 'none') === v })),
          B('Appliquer partout', 'Appliquer cette transition à toutes les diapositives', () => this.setTrans(this.slide.trans || 'none', true)),
        ] },
      ] },
      { name: 'Diaporama', groups: [
        { label: 'Démarrer', items: [
          big(ic('play', 'Depuis le début'), 'Lancer le diaporama (F5)', () => this.present(0)),
          big(ic('playFrom', 'Diapositive actuelle'), 'Lancer depuis cette diapositive', () => this.present(this.cur)),
        ] },
      ] },
    ];
  }
}
