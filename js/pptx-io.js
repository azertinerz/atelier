// Import .pptx -> données de présentation (textes, images, formes simples, fonds unis, notes).

import { loadScript, LIBS, uid, esc } from './ui.js';

const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml', webp: 'image/webp', bmp: 'image/bmp' };
const tags = (n, name) => n ? [...n.getElementsByTagName(name)] : [];
const tag = (n, name) => n ? n.getElementsByTagName(name)[0] || null : null;
const kid = (n, name) => n ? [...n.children].find(c => c.tagName === name) || null : null;

function resolve(dir, target) {
  if (target[0] === '/') return target.slice(1);
  const parts = dir.split('/');
  for (const p of target.split('/')) { if (p === '..') parts.pop(); else if (p !== '.') parts.push(p); }
  return parts.join('/');
}

export async function importPptx(file) {
  await loadScript(LIBS.jszip);
  const zip = await window.JSZip.loadAsync(await file.arrayBuffer());
  const xmlCache = {};
  const xml = async p => {
    if (!(p in xmlCache)) { const f = zip.file(p); xmlCache[p] = f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; }
    return xmlCache[p];
  };
  const rels = async p => {
    const i = p.lastIndexOf('/'), dir = p.slice(0, i), d = await xml(`${dir}/_rels/${p.slice(i + 1)}.rels`), m = {};
    for (const r of tags(d, 'Relationship')) m[r.getAttribute('Id')] = { target: r.getAttribute('TargetMode') === 'External' ? null : resolve(dir, r.getAttribute('Target')), type: r.getAttribute('Type') || '' };
    return m;
  };
  const byType = (m, suffix) => { const r = Object.values(m).find(x => x.type.endsWith(suffix)); return r ? r.target : null; };

  const pres = await xml('ppt/presentation.xml');
  if (!pres) throw new Error('Fichier PowerPoint illisible');
  const presRels = await rels('ppt/presentation.xml');
  const sz = tag(pres, 'p:sldSz'), CX = +(sz && sz.getAttribute('cx')) || 12192000, CY = +(sz && sz.getAttribute('cy')) || 6858000;
  const k = Math.min(960 / CX, 540 / CY), ox = (960 - CX * k) / 2, oy = (540 - CY * k) / 2;
  const slides = [];

  for (const id of tags(pres, 'p:sldId')) {
    const rel = presRels[id.getAttribute('r:id')];
    if (!rel || !rel.target) continue;
    const doc = await xml(rel.target);
    if (!doc) continue;
    const sr = await rels(rel.target), layoutPath = byType(sr, '/slideLayout');
    const layout = layoutPath ? await xml(layoutPath) : null;
    const masterPath = layoutPath ? byType(await rels(layoutPath), '/slideMaster') : null;
    const master = masterPath ? await xml(masterPath) : null;

    const phXfrm = ph => {
      const type = ph.getAttribute('type') || 'body', idx = ph.getAttribute('idx');
      const find = (d, test) => { for (const sp of tags(d, 'p:sp')) { const p2 = tag(sp, 'p:ph'); if (p2 && test(p2)) { const x = tag(tag(sp, 'p:spPr'), 'a:xfrm'); if (x) return x; } } return null; };
      const base = type === 'ctrTitle' ? 'title' : type === 'subTitle' ? 'body' : type;
      return (idx != null && find(layout, p => p.getAttribute('idx') === idx)) || find(layout, p => (p.getAttribute('type') || 'body') === type)
        || find(master, p => (p.getAttribute('type') || 'body') === base);
    };
    const rect = x => {
      const off = tag(x, 'a:off'), ext = tag(x, 'a:ext');
      if (!off || !ext) return null;
      return { x: Math.round(+off.getAttribute('x') * k + ox), y: Math.round(+off.getAttribute('y') * k + oy), w: Math.max(8, Math.round(+ext.getAttribute('cx') * k)), h: Math.max(4, Math.round(+ext.getAttribute('cy') * k)) };
    };
    const solid = n => { const f = kid(n, 'a:solidFill'), c = f && tag(f, 'a:srgbClr'); return c ? '#' + c.getAttribute('val') : null; };

    const slide = { id: uid(), layout: 'blank', els: [], notes: '', trans: 'none' };
    const bg = tag(doc, 'p:bgPr'), bgc = bg && solid(bg);
    if (bgc) slide.bg = bgc;

    const walk = async tree => {
      for (const n of tree.children) {
        if (n.tagName === 'p:grpSp') { await walk(n); continue; }
        if (n.tagName === 'p:pic') {
          const blip = tag(n, 'a:blip'), r = blip && sr[blip.getAttribute('r:embed')], box = rect(tag(tag(n, 'p:spPr'), 'a:xfrm'));
          const f = r && r.target && zip.file(r.target), ext = r && r.target ? r.target.split('.').pop().toLowerCase() : '';
          if (f && box && MIME[ext]) slide.els.push({ id: uid(), type: 'image', src: `data:${MIME[ext]};base64,${await f.async('base64')}`, ...box });
          continue;
        }
        if (n.tagName !== 'p:sp' && n.tagName !== 'p:cxnSp') continue;
        const spPr = kid(n, 'p:spPr'), ph = tag(kid(n, 'p:nvSpPr'), 'p:ph'), phType = ph ? ph.getAttribute('type') || 'body' : null;
        if (phType && ['dt', 'ftr', 'sldNum', 'hdr'].includes(phType)) continue;
        const box = rect(tag(spPr, 'a:xfrm')) || (ph && rect(phXfrm(ph)));
        let size = null, align = null, html = '';
        for (const p of tags(kid(n, 'p:txBody'), 'a:p')) {
          const pPr = kid(p, 'a:pPr'), al = pPr && pPr.getAttribute('algn');
          if (al && !align) align = { ctr: 'center', r: 'right', just: 'left', l: 'left' }[al] || null;
          let line = '';
          for (const r of p.children) {
            if (r.tagName === 'a:br') { line += '<br>'; continue; }
            if (r.tagName !== 'a:r' && r.tagName !== 'a:fld') continue;
            const rPr = kid(r, 'a:rPr');
            let t = esc(tags(r, 'a:t').map(x => x.textContent).join(''));
            if (!t) continue;
            if (rPr) {
              const s = +rPr.getAttribute('sz');
              if (s && !size) size = s / 100;
              const col = solid(rPr);
              if (col) t = `<font color="${col}">${t}</font>`;
              if (rPr.getAttribute('b') === '1') t = `<b>${t}</b>`;
              if (rPr.getAttribute('i') === '1') t = `<i>${t}</i>`;
              if ((rPr.getAttribute('u') || 'none') !== 'none') t = `<u>${t}</u>`;
            }
            line += t;
          }
          const bu = pPr && (kid(pPr, 'a:buChar') ? 'ul' : kid(pPr, 'a:buAutoNum') ? 'ol' : null);
          if (bu && line) html = html.endsWith(`</${bu}>`) ? html.slice(0, -5) + `<li>${line}</li></${bu}>` : html + `<${bu}><li>${line}</li></${bu}>`;
          else html += `<div>${line || '<br>'}</div>`;
        }
        const hasText = /[^<>\s]/.test(html.replace(/<[^>]+>/g, ''));
        const geom = tag(spPr, 'a:prstGeom'), prst = geom ? geom.getAttribute('prst') : null, fill = spPr && solid(spPr);
        const shape = { ellipse: 'ellipse', roundRect: 'round', triangle: 'triangle', rightArrow: 'arrow', line: 'line', straightConnector1: 'line' }[prst] || 'rect';
        const isShape = !ph && (fill || (prst && prst !== 'rect') || n.tagName === 'p:cxnSp');
        if (!box || (!hasText && !isShape)) continue;
        const isTitle = phType === 'title' || phType === 'ctrTitle';
        const e = {
          id: uid(), type: isShape ? 'shape' : 'text', ...box, html: hasText ? html : '',
          size: Math.round((size || (phType === 'ctrTitle' ? 44 : isTitle ? 36 : phType === 'subTitle' ? 24 : ph ? 22 : 18)) * (k * 12700) * 0.75),
          align: align || (phType === 'ctrTitle' || phType === 'subTitle' || isShape ? 'center' : 'left'),
          valign: isShape || isTitle ? 'middle' : 'top',
        };
        e.size = Math.max(8, Math.min(96, e.size));
        if (isTitle) { e.role = 'title'; e.bold = true; }
        if (isShape) { e.shape = shape; e.fill = fill || '#7f8c9b'; if (shape === 'line') e.h = Math.max(3, Math.min(e.h, 6)); }
        slide.els.push(e);
      }
    };
    const tree = tag(doc, 'p:spTree');
    if (tree) await walk(tree);

    const notesPath = byType(sr, '/notesSlide'), notes = notesPath ? await xml(notesPath) : null;
    if (notes) {
      slide.notes = tags(notes, 'p:sp').filter(sp => { const p = tag(sp, 'p:ph'); return p && p.getAttribute('type') === 'body'; })
        .map(sp => tags(sp, 'a:p').map(p => tags(p, 'a:t').map(t => t.textContent).join('')).join('\n')).join('\n').trim();
    }
    slides.push(slide);
  }
  if (!slides.length) throw new Error('Aucune diapositive trouvée dans ce fichier');
  return { theme: 'clair', slides };
}
