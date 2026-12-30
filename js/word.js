// Sous-app « Document » : traitement de texte.

import { ic, h, dialog, download, toast, esc, pickFile, imageToDataURL } from './ui.js';
import { exportDocx } from './docx-io.js';

export const newDoc = () => ({ html: '<p><br></p>', page: { size: 'A4', landscape: false, margin: 'normal' }, footer: { pageNum: false, text: '' } });

const SIZES = { A4: [794, 1123], Letter: [816, 1056], A5: [559, 794] };
const SIZE_MM = { A4: '210mm 297mm', Letter: '216mm 279mm', A5: '148mm 210mm' };
const MARGINS = { normal: 96, narrow: 48, wide: 144 };
const FONTS = ['Aptos', 'Calibri', 'Arial', 'Helvetica', 'Times New Roman', 'Georgia', 'Verdana', 'Garamond', 'Courier New'];
const PTS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];
const STYLES = [['p', 'Normal'], ['title', 'Titre'], ['subtitle', 'Sous-titre'], ['h1', 'Titre 1'], ['h2', 'Titre 2'], ['h3', 'Titre 3'], ['quote', 'Citation'], ['code', 'Code']];

export class WordEditor {
  constructor(file, ctx) {
    this.file = file; this.ctx = ctx;
    this.d = Object.assign(newDoc(), file.data);
    this.d.page = Object.assign(newDoc().page, this.d.page);
    this.d.footer = Object.assign(newDoc().footer, this.d.footer);
    this.page = h('div', { class: 'page', contentEditable: 'true', spellcheck: true, lang: 'fr' });
    this.page.innerHTML = this.d.html || '<p><br></p>';
    this.findBar = h('div', { class: 'findbar', style: { display: 'none' } });
    this.el = h('div', { class: 'word-wrap' }, this.findBar, h('div', { class: 'word-scroll' }, this.page));
    this.applyPage();
    this.page.addEventListener('input', () => { this.fixEmpty(); this.ctx.changed(); this.status(); });
    this.page.addEventListener('click', e => this.pickImg(e.target.tagName === 'IMG' ? e.target : null));
    this.page.addEventListener('keydown', e => {
      const mod = e.ctrlKey || e.metaKey, k = e.key.toLowerCase();
      if (mod && k === 'f') { e.preventDefault(); this.find(); }
      if (mod && k === 's') { e.preventDefault(); toast('Enregistrement automatique actif'); }
      if (e.key === 'Tab' && !mod) {
        e.preventDefault();
        if (this.inList()) document.execCommand(e.shiftKey ? 'outdent' : 'indent');
        else if (!e.shiftKey) document.execCommand('insertText', false, '\u00a0\u00a0\u00a0\u00a0');
      }
    });
    this.page.addEventListener('paste', e => this.onPaste(e));
    this.onSel = () => {
      const s = getSelection();
      if (s.rangeCount && this.page.contains(s.anchorNode)) { this.range = s.getRangeAt(0).cloneRange(); this.ctx.updateRibbon(); }
    };
    document.addEventListener('selectionchange', this.onSel);
    try { document.execCommand('defaultParagraphSeparator', false, 'p'); } catch { /* ancien navigateur */ }
    this.status();
  }

  destroy() { document.removeEventListener('selectionchange', this.onSel); }
  onShow() { this.status(); }
  serialize() {
    const sel = this.page.querySelector('.img-sel');
    if (sel) sel.classList.remove('img-sel');
    this.d.html = this.page.innerHTML.replace(/ class=""/g, '');
    if (sel) sel.classList.add('img-sel');
    return this.d;
  }
  fixEmpty() { if (!this.page.firstChild) this.page.innerHTML = '<p><br></p>'; }
  status() {
    const t = this.page.innerText || '', words = (t.match(/[\p{L}\p{N}][\p{L}\p{N}'’-]*/gu) || []).length;
    this.ctx.setStatus(`${words} mot${words > 1 ? 's' : ''} · ${t.replace(/\s/g, '').length} caractères`);
  }
  applyPage() {
    const p = this.d.page;
    let [w, hh] = SIZES[p.size] || SIZES.A4;
    if (p.landscape) [w, hh] = [hh, w];
    this.dims = { w, h: hh, margin: MARGINS[p.margin] || 96 };
    Object.assign(this.page.style, { width: w + 'px', minHeight: hh + 'px', padding: this.dims.margin + 'px' });
  }

  // ---------- Sélection et commandes ----------
  focus() {
    if (document.activeElement !== this.page) this.page.focus({ preventScroll: true });
    const s = getSelection();
    if (this.range && !(s.rangeCount && this.page.contains(s.anchorNode))) { s.removeAllRanges(); s.addRange(this.range); }
  }
  exec(cmd, val) {
    this.focus();
    document.execCommand('styleWithCSS', false, cmd === 'hiliteColor' || cmd === 'backColor');
    document.execCommand(cmd, false, val);
    this.after();
  }
  after() { this.fixEmpty(); this.ctx.changed(); this.ctx.updateRibbon(); this.status(); }
  state(cmd) { try { return document.queryCommandState(cmd); } catch { return false; } }
  node() { const s = getSelection(); let n = s.rangeCount && this.page.contains(s.anchorNode) ? s.anchorNode : this.range && this.range.startContainer; if (n && n.nodeType === 3) n = n.parentNode; return n && this.page.contains(n) ? n : null; }
  blockOf(n) { while (n && n !== this.page && n.parentNode !== this.page && n.tagName !== 'LI' && n.tagName !== 'TD' && n.tagName !== 'TH') n = n.parentNode; return n && n !== this.page ? n : null; }
  topBlock(n) { while (n && n.parentNode !== this.page) n = n.parentNode; return n; }
  cell() { const n = this.node(); return n && n.closest('td,th'); }
  inList() { const n = this.node(); return n && n.closest('li'); }
  blocks() {
    const out = [], r = this.range;
    if (!r) return out;
    for (const el of this.page.querySelectorAll('p,h1,h2,h3,h4,li,blockquote,pre,td,th,div')) {
      if (el.closest('.toc') || el.classList.contains('page-break')) continue;
      if (r.intersectsNode(el) && ![...el.children].some(c => /^(P|H[1-6]|UL|OL|TABLE|BLOCKQUOTE|PRE|DIV)$/.test(c.tagName))) out.push(el);
    }
    return out;
  }

  setSize(pt) {
    this.focus();
    document.execCommand('styleWithCSS', false, false);
    document.execCommand('fontSize', false, '7');
    this.page.querySelectorAll('font[size="7"]').forEach(f => { f.removeAttribute('size'); f.style.fontSize = pt + 'pt'; });
    this.after();
  }
  curSize() { const n = this.node(); return n ? String(Math.round(parseFloat(getComputedStyle(n).fontSize) * 0.75)) : null; }
  curFont() { const n = this.node(); if (!n) return null; const f = getComputedStyle(n).fontFamily.split(',')[0].replace(/["']/g, '').trim(); return FONTS.find(x => x.toLowerCase() === f.toLowerCase()) || null; }
  curStyle() {
    const b = this.topBlock(this.node());
    if (!b) return null;
    const t = b.tagName;
    if (t === 'P' || t === 'DIV') return b.classList.contains('title') ? 'title' : b.classList.contains('subtitle') ? 'subtitle' : 'p';
    if (t === 'BLOCKQUOTE') return b.classList.contains('quote') ? 'quote' : 'p';
    return { H1: 'h1', H2: 'h2', H3: 'h3', PRE: 'code' }[t] || null;
  }
  setStyle(v) {
    this.focus();
    const tag = { p: 'P', title: 'P', subtitle: 'P', h1: 'H1', h2: 'H2', h3: 'H3', quote: 'BLOCKQUOTE', code: 'PRE' }[v];
    document.execCommand('formatBlock', false, '<' + tag + '>');
    const b = this.topBlock(this.node());
    if (b && b.classList) {
      b.classList.remove('title', 'subtitle', 'quote');
      if (v === 'title' || v === 'subtitle' || v === 'quote') b.classList.add(v);
      if (!b.className) b.removeAttribute('class');
    }
    this.after();
  }
  setLine(v) { this.blocks().forEach(b => { b.style.lineHeight = v; }); this.after(); }
  curLine() { const b = this.blockOf(this.node()); return b && b.style.lineHeight ? String(parseFloat(b.style.lineHeight)) : null; }
  insertHTML(html) { this.focus(); document.execCommand('insertHTML', false, html); this.after(); }

  // ---------- Insertion ----------
  async insertTable() {
    const v = await dialog({ title: 'Insérer un tableau', fields: [{ name: 'r', label: 'Lignes', type: 'number', value: 3, min: 1, max: 50 }, { name: 'c', label: 'Colonnes', type: 'number', value: 3, min: 1, max: 12 }] });
    if (!v) return;
    const r = Math.max(1, Math.min(50, v.r | 0)), c = Math.max(1, Math.min(12, v.c | 0));
    this.insertHTML('<table><tbody>' + ('<tr>' + '<td><br></td>'.repeat(c) + '</tr>').repeat(r) + '</tbody></table><p><br></p>');
  }
  tableOp(op) {
    const td = this.cell();
    if (!td) return toast('Placez le curseur dans un tableau');
    const tr = td.parentNode, table = td.closest('table'), i = td.cellIndex;
    if (op === 'row+') { const n = tr.cloneNode(true); [...n.cells].forEach(c => { c.innerHTML = '<br>'; }); tr.after(n); }
    else if (op === 'col+') for (const row of table.rows) { const n = document.createElement(row.cells[i] ? row.cells[i].tagName : 'td'); n.innerHTML = '<br>'; (row.cells[i] || row.lastElementChild).after(n); }
    else if (op === 'row-') { if (table.rows.length > 1) tr.remove(); else table.remove(); }
    else if (op === 'col-') { if (tr.cells.length > 1) { for (const row of table.rows) if (row.cells[i]) row.cells[i].remove(); } else table.remove(); }
    else table.remove();
    this.after();
  }
  async insertImage() {
    const f = await pickFile('image/*');
    if (!f) return;
    try { const im = await imageToDataURL(f); this.insertHTML(`<img src="${im.src}" style="width:${Math.min(100, Math.round(im.w / (this.dims.w - 2 * this.dims.margin) * 100))}%">`); }
    catch (e) { toast(e.message); }
  }
  onPaste(e) {
    const f = [...(e.clipboardData.files || [])].find(x => x.type.startsWith('image/'));
    if (!f) return;
    e.preventDefault();
    imageToDataURL(f).then(im => this.insertHTML(`<img src="${im.src}">`));
  }
  pasteShared() {
    const im = this.ctx.shared.image;
    if (!im) return toast('Aucune image copiée : dans un classeur, menu ⋯ d\'un graphique ▸ Copier comme image');
    this.insertHTML(`<p style="text-align:center"><img src="${im.src}" style="width:70%"></p><p><br></p>`);
  }
  async insertLink() {
    const sel = this.range && !this.range.collapsed ? this.range.toString() : '';
    const v = await dialog({ title: 'Insérer un lien', fields: [{ name: 'text', label: 'Texte affiché', value: sel }, { name: 'url', label: 'Adresse', value: 'https://' }] });
    if (!v || !v.url.trim()) return;
    let url = v.url.trim();
    if (!/^(https?:|mailto:)/i.test(url)) url = 'https://' + url;
    this.insertHTML(`<a href="${esc(url)}">${esc(v.text || url)}</a>`);
  }
  toc() {
    const heads = [...this.page.querySelectorAll('h1,h2,h3')].filter(x => x.textContent.trim());
    if (!heads.length) return toast('Aucun titre trouvé : appliquez les styles Titre 1, 2 ou 3');
    const html = '<div class="toc" contenteditable="false"><div class="toc-title">Sommaire</div>' + heads.map((hd, i) => {
      hd.id ||= 'titre-' + Date.now().toString(36) + i;
      return `<div class="toc-${hd.tagName.toLowerCase()}"><a href="#${hd.id}">${esc(hd.textContent.trim())}</a></div>`;
    }).join('') + '</div>';
    const old = this.page.querySelector('.toc');
    if (old) { old.outerHTML = html; this.after(); toast('Sommaire mis à jour'); }
    else this.insertHTML(html + '<p><br></p>');
  }
  pickImg(img) {
    const old = this.page.querySelector('.img-sel');
    if (old && old !== img) { old.classList.remove('img-sel'); if (!old.className) old.removeAttribute('class'); }
    this.img = img;
    if (img) { img.classList.add('img-sel'); toast('Image sélectionnée : onglet Insertion ▸ Image pour la taille et l\'alignement', 1800); }
  }
  imgOp(prop, v) {
    const img = this.img && this.page.contains(this.img) ? this.img : null;
    if (!img) return toast('Cliquez d\'abord sur une image');
    if (prop === 'w') { img.style.width = v + '%'; img.style.height = 'auto'; img.removeAttribute('width'); img.removeAttribute('height'); }
    else Object.assign(img.style, { display: 'block', marginLeft: v === 'left' ? '0' : 'auto', marginRight: v === 'right' ? '0' : 'auto' });
    this.after();
  }

  // ---------- Rechercher / remplacer ----------
  find() {
    if (this.findBar.style.display !== 'none') { this.findBar.style.display = 'none'; return; }
    const q = h('input', { placeholder: 'Rechercher', value: this.range ? this.range.toString().slice(0, 60) : '' }), r = h('input', { placeholder: 'Remplacer par' });
    const next = () => {
      if (!q.value) return;
      const s = getSelection();
      if (!s.rangeCount || !this.page.contains(s.anchorNode)) { s.removeAllRanges(); const rg = document.createRange(); rg.selectNodeContents(this.page); rg.collapse(true); s.addRange(rg); }
      if (!window.find(q.value, false, false, true) || !this.page.contains(getSelection().anchorNode)) toast('Aucun autre résultat');
    };
    const all = () => {
      if (!q.value) return;
      const w = document.createTreeWalker(this.page, NodeFilter.SHOW_TEXT), low = q.value.toLowerCase();
      let n, count = 0;
      const nodes = [];
      while ((n = w.nextNode())) nodes.push(n);
      for (const t of nodes) {
        const src = t.nodeValue, l = src.toLowerCase();
        let i = 0, j, out = '';
        while ((j = l.indexOf(low, i)) >= 0) { out += src.slice(i, j) + r.value; i = j + low.length; count++; }
        if (i) t.nodeValue = out + src.slice(i);
      }
      toast(count + ' remplacement' + (count > 1 ? 's' : ''));
      if (count) this.after();
    };
    q.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); next(); } if (e.key === 'Escape') this.find(); });
    this.findBar.replaceChildren(q, h('button', { class: 'btn', onclick: next }, 'Suivant'), r, h('button', { class: 'btn', onclick: all }, 'Remplacer tout'), h('button', { class: 'btn', onclick: () => this.find() }, '✕'));
    this.findBar.style.display = 'flex';
    q.focus(); q.select();
  }

  // ---------- Fichier ----------
  async exportDocx() {
    try {
      this.pickImg(null);
      const blob = await exportDocx(this.page, { ...this.dims, landscape: this.d.page.landscape, footer: this.d.footer });
      download(blob, this.file.name + '.docx');
    } catch (e) { toast(e.message); }
  }
  print() {
    this.pickImg(null);
    const clone = h('div', { class: 'page print', html: this.page.innerHTML }), p = this.d.page, m = (this.dims.margin / 96 * 25.4).toFixed(1), ft = this.d.footer;
    const foot = ft.pageNum || ft.text ? `@bottom-center{content:"${(ft.text || '').replace(/["\\]/g, '')}${ft.text && ft.pageNum ? ' — ' : ''}"${ft.pageNum ? ' counter(page)' : ''};font:9pt Helvetica,Arial,sans-serif;color:#555}` : '';
    this.ctx.print(clone, `@page{size:${SIZE_MM[p.size] || SIZE_MM.A4} ${p.landscape ? 'landscape' : 'portrait'};margin:${m}mm;${foot}}`);
  }
  exportHtml() {
    const html = `<!doctype html><html lang="fr"><head><meta charset="utf-8"><title>${esc(this.file.name)}</title><style>body{font:11pt/1.35 Calibri,Helvetica,Arial,sans-serif;max-width:${this.dims.w - 2 * this.dims.margin}px;margin:40px auto;padding:0 16px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #999;padding:4px 6px}img{max-width:100%}</style></head><body>${this.serialize().html}</body></html>`;
    download(new Blob([html], { type: 'text/html' }), this.file.name + '.html');
  }
  async footerDialog() {
    const v = await dialog({ title: 'Pied de page', text: 'Visible à l\'export Word et à l\'impression / PDF.', fields: [{ name: 'text', label: 'Texte', value: this.d.footer.text }, { name: 'pageNum', label: 'Numéros de page', type: 'checkbox', value: this.d.footer.pageNum }] });
    if (!v) return;
    this.d.footer = v; this.ctx.changed(); this.ctx.updateRibbon();
  }
  setPage(k, v) { this.d.page[k] = v; this.applyPage(); this.ctx.changed(); this.ctx.updateRibbon(); }

  ribbon() {
    const B = (html, title, on, active) => ({ t: 'btn', html, title, on, active });
    const C = (html, title, cmd, val) => B(html, title, () => this.exec(cmd, val), () => this.state(cmd));
    return [
      { name: 'Fichier', groups: [
        { label: 'Fichier', items: [B(ic('pencil', 'Renommer'), 'Renommer le document', () => this.ctx.rename()), B(ic('print', 'Imprimer / PDF'), 'Imprimer ou enregistrer en PDF', () => this.print())] },
        { label: 'Exporter', items: [
          B(ic('download', 'Word (.docx)'), 'Exporter au format Word', () => this.exportDocx()), B('Page web (.html)', 'Exporter en HTML', () => this.exportHtml()),
          B('Texte (.txt)', 'Exporter en texte brut', () => download(new Blob([this.page.innerText], { type: 'text/plain' }), this.file.name + '.txt')),
        ] },
      ] },
      { name: 'Accueil', groups: [
        { label: 'Historique', items: [B(ic('undo'), 'Annuler (Ctrl+Z)', () => this.exec('undo')), B(ic('redo'), 'Rétablir (Ctrl+Y)', () => this.exec('redo'))] },
        { label: 'Styles', items: [{ t: 'sel', title: 'Style de paragraphe', width: 118, opts: STYLES, value: () => this.curStyle(), on: v => this.setStyle(v) },
          B(ic('clearFormat', 'Effacer la mise en forme'), 'Supprimer la mise en forme du texte sélectionné', () => this.exec('removeFormat'))] },
        { label: 'Police', items: [
          { t: 'sel', title: 'Police', width: 132, opts: FONTS, value: () => this.curFont(), on: v => this.exec('fontName', v) },
          { t: 'sel', title: 'Taille', width: 58, opts: PTS.map(String), value: () => this.curSize(), on: v => this.setSize(v) },
          C('<b>G</b>', 'Gras (Ctrl+B)', 'bold'), C('<i>I</i>', 'Italique (Ctrl+I)', 'italic'),
          C('<u>S</u>', 'Souligné (Ctrl+U)', 'underline'), C('<s>abc</s>', 'Barré', 'strikeThrough'),
          C('x<sub>2</sub>', 'Indice', 'subscript'), C('x<sup>2</sup>', 'Exposant', 'superscript'),
          { t: 'color', html: 'A', title: 'Couleur du texte', value: '#c00000', on: v => this.exec('foreColor', v) },
          { t: 'color', html: ic('highlighter'), title: 'Surlignage', value: '#ffff00', on: v => this.exec('hiliteColor', v) },
        ] },
        { label: 'Paragraphe', items: [
          C(ic('bullets'), 'Liste à puces', 'insertUnorderedList'), C(ic('numbers'), 'Liste numérotée', 'insertOrderedList'),
          B(ic('outdent'), 'Diminuer le retrait', () => this.exec('outdent')), B(ic('indent'), 'Augmenter le retrait', () => this.exec('indent')),
          C(ic('alignLeft'), 'Aligner à gauche', 'justifyLeft'), C(ic('alignCenter'), 'Centrer', 'justifyCenter'),
          C(ic('alignRight'), 'Aligner à droite', 'justifyRight'), C(ic('justify'), 'Justifier', 'justifyFull'),
          { t: 'sel', title: 'Interligne', width: 64, opts: [['1', '1,0'], ['1.15', '1,15'], ['1.5', '1,5'], ['2', '2,0']], value: () => this.curLine(), on: v => this.setLine(v) },
        ] },
      ] },
      { name: 'Insertion', groups: [
        { label: 'Pages', items: [B(ic('pageBreak', 'Saut de page'), 'Insérer un saut de page', () => this.insertHTML('<div class="page-break" contenteditable="false"></div><p><br></p>')), B(ic('hr', 'Ligne'), 'Ligne horizontale', () => this.exec('insertHorizontalRule'))] },
        { label: 'Tableau', items: [
          B(ic('table', 'Tableau'), 'Insérer un tableau', () => this.insertTable()), B(ic('trash', 'Supprimer'), 'Supprimer le tableau', () => this.tableOp('del')),
          B('＋ Ligne', 'Ajouter une ligne en dessous', () => this.tableOp('row+')), B('− Ligne', 'Supprimer la ligne', () => this.tableOp('row-')),
          B('＋ Colonne', 'Ajouter une colonne à droite', () => this.tableOp('col+')), B('− Colonne', 'Supprimer la colonne', () => this.tableOp('col-')),
        ] },
        { label: 'Image', items: [
          B(ic('image', 'Image'), 'Insérer une image', () => this.insertImage()), B(ic('chartBar', 'Image copiée'), 'Coller le graphique copié depuis un classeur', () => this.pasteShared()),
          B('25 %', 'Largeur 25 %', () => this.imgOp('w', 25)), B('50 %', 'Largeur 50 %', () => this.imgOp('w', 50)),
          B('75 %', 'Largeur 75 %', () => this.imgOp('w', 75)), B('100 %', 'Pleine largeur', () => this.imgOp('w', 100)),
          B(ic('alignLeft'), 'Image à gauche', () => this.imgOp('a', 'left')), B(ic('alignCenter'), 'Image centrée', () => this.imgOp('a', 'center')), B(ic('alignRight'), 'Image à droite', () => this.imgOp('a', 'right')),
        ] },
        { label: 'Liens et champs', items: [
          B(ic('link', 'Lien'), 'Insérer un lien', () => this.insertLink()), B(ic('toc', 'Sommaire'), 'Insérer ou mettre à jour le sommaire', () => this.toc()),
          B(ic('calendar', 'Date'), 'Insérer la date du jour', () => this.insertHTML(esc(new Date().toLocaleDateString('fr-FR', { day: 'numeric', month: 'long', year: 'numeric' })))),
        ] },
      ] },
      { name: 'Mise en page', groups: [
        { label: 'Page', items: [
          { t: 'sel', title: 'Format', width: 84, opts: [['A4', 'A4'], ['Letter', 'Letter'], ['A5', 'A5']], value: () => this.d.page.size, on: v => this.setPage('size', v) },
          { t: 'sel', title: 'Orientation', width: 96, opts: [['p', 'Portrait'], ['l', 'Paysage']], value: () => this.d.page.landscape ? 'l' : 'p', on: v => this.setPage('landscape', v === 'l') },
          { t: 'sel', title: 'Marges', width: 124, opts: [['normal', 'Marges normales'], ['narrow', 'Marges étroites'], ['wide', 'Marges larges']], value: () => this.d.page.margin, on: v => this.setPage('margin', v) },
          B(ic('footer', 'Pied de page'), 'Texte et numéros de page', () => this.footerDialog(), () => this.d.footer.pageNum || !!this.d.footer.text),
        ] },
      ] },
      { name: 'Révision', groups: [
        { label: 'Outils', items: [
          B(ic('search', 'Rechercher / remplacer'), 'Rechercher et remplacer (Ctrl+F)', () => this.find()),
          B(ic('spell', 'Orthographe'), 'Activer ou désactiver le correcteur du navigateur', () => { this.page.spellcheck = !this.page.spellcheck; this.ctx.updateRibbon(); toast(this.page.spellcheck ? 'Correcteur activé' : 'Correcteur désactivé'); }, () => this.page.spellcheck),
        ] },
      ] },
    ];
  }
}
