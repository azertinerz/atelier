// Import (.docx -> HTML via Mammoth) et export (HTML -> .docx, écrit ici en Open XML).

import { loadScript, LIBS } from './ui.js';

const X = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

let cvs;
// Couleur CSS quelconque -> 'RRGGBB' (ou null si transparente / invalide)
export function hex(color) {
  if (!color || color === 'transparent' || color === 'inherit') return null;
  cvs ||= document.createElement('canvas').getContext('2d');
  cvs.fillStyle = '#010203';
  cvs.fillStyle = color;
  const v = cvs.fillStyle;
  if (v === '#010203' && !/^#?010203$/i.test(color.trim())) return null;
  if (v[0] === '#') return v.slice(1).toUpperCase();
  const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?/.exec(v);
  if (!m || (m[4] !== undefined && +m[4] === 0)) return null;
  return [m[1], m[2], m[3]].map(n => (+n).toString(16).padStart(2, '0')).join('').toUpperCase();
}
function toPt(v) {
  const m = /^([\d.]+)(pt|px|em|rem)?$/.exec(String(v).trim());
  if (!m) return null;
  const n = parseFloat(m[1]);
  return m[2] === 'pt' ? n : m[2] === 'px' ? n * 0.75 : m[2] ? n * 11 : null;
}
const firstFont = f => f.split(',')[0].replace(/["']/g, '').trim();

function fmtOf(el, f) {
  f = { ...f };
  const t = el.tagName, st = el.style;
  if (t === 'B' || t === 'STRONG') f.b = true;
  if (t === 'I' || t === 'EM') f.i = true;
  if (t === 'U') f.u = true;
  if (t === 'S' || t === 'STRIKE' || t === 'DEL') f.s = true;
  if (t === 'SUB') f.sub = true;
  if (t === 'SUP') f.sup = true;
  if (t === 'CODE') f.font = 'Courier New';
  if (t === 'A' && el.getAttribute('href')) f.link = el.getAttribute('href');
  if (t === 'FONT') {
    if (el.getAttribute('color')) f.color = hex(el.getAttribute('color'));
    if (el.getAttribute('face')) f.font = firstFont(el.getAttribute('face'));
  }
  if (st) {
    if (st.fontWeight) f.b = st.fontWeight === 'bold' || +st.fontWeight >= 600;
    if (st.fontStyle) f.i = st.fontStyle === 'italic';
    const td = st.textDecorationLine || st.textDecoration || '';
    if (td.includes('underline')) f.u = true;
    if (td.includes('line-through')) f.s = true;
    if (st.color) f.color = hex(st.color);
    if (st.backgroundColor) f.hl = hex(st.backgroundColor);
    if (st.fontSize && toPt(st.fontSize)) f.size = toPt(st.fontSize);
    if (st.fontFamily) f.font = firstFont(st.fontFamily);
    if (st.verticalAlign === 'sub') f.sub = true;
    if (st.verticalAlign === 'super') f.sup = true;
  }
  return f;
}

// Aplati des nœuds en segments : { text, f } | { br, f } | { img, f }
export function inlineRuns(nodes, base = {}, pre = false) {
  const out = [];
  const walk = (n, f) => {
    if (n.nodeType === 3) {
      let t = n.nodeValue;
      if (pre) {
        t.split('\n').forEach((part, i) => { if (i) out.push({ br: true, f }); if (part) out.push({ text: part, f }); });
        return;
      }
      t = t.replace(/[ \t\r\n]+/g, ' ');
      if (t) out.push({ text: t, f });
    } else if (n.nodeType === 1) {
      if (n.tagName === 'BR') out.push({ br: true, f });
      else if (n.tagName === 'IMG') out.push({ img: n, f });
      else { const nf = fmtOf(n, f); for (const k of n.childNodes) walk(k, nf); }
    }
  };
  for (const n of nodes) walk(n, base);
  // Nettoyage : espaces de début/fin et saut de ligne final (ajouté par le navigateur)
  while (out.length && out[out.length - 1].br) out.pop();
  if (!pre) {
    if (out.length && out[0].text) out[0] = { ...out[0], text: out[0].text.replace(/^ /, '') };
    const l = out.length - 1;
    if (l >= 0 && out[l].text) out[l] = { ...out[l], text: out[l].text.replace(/ $/, '') };
  }
  return out.filter(r => r.br || r.img || r.text);
}

const BLOCK = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'LI', 'TABLE', 'BLOCKQUOTE', 'PRE', 'HR', 'NAV', 'SECTION', 'ARTICLE', 'FIGURE', 'HEADER', 'FOOTER']);
const STYLE = { H1: 'Heading1', H2: 'Heading2', H3: 'Heading3', H4: 'Heading3', H5: 'Heading3', H6: 'Heading3', PRE: 'Code' };

// HTML -> liste de blocs { kind:'p'|'tbl'|'pb', ... }
function collect(container, out, ctx, state) {
  let buf = [];
  const flush = () => {
    if (!buf.length) return;
    if (buf.some(n => n.nodeType === 1 || n.nodeValue.trim())) out.push(para(container, buf, ctx));
    buf = [];
  };
  for (const n of container.childNodes) {
    if (n.nodeType === 1 && BLOCK.has(n.tagName)) { flush(); block(n, out, ctx, state); }
    else if (n.nodeType === 1 || n.nodeType === 3) buf.push(n);
  }
  flush();
}
function para(el, nodes, ctx) {
  const st = el.style || {}, cls = el.classList || { contains: () => false };
  const p = { kind: 'p', nodes, pre: el.tagName === 'PRE', list: ctx.list, indent: ctx.indent || 0, style: ctx.style || STYLE[el.tagName] || null };
  if (cls.contains('title')) p.style = 'Title';
  if (cls.contains('subtitle')) p.style = 'Subtitle';
  if (cls.contains('toc-title')) p.style = 'Heading2';
  if (cls.contains('toc-h2')) p.indent = 1;
  if (cls.contains('toc-h3')) p.indent = 2;
  const al = st.textAlign || (el.getAttribute && el.getAttribute('align')) || ctx.align;
  if (al) p.align = { left: 'left', center: 'center', right: 'right', justify: 'both' }[al];
  if (st.lineHeight && !isNaN(parseFloat(st.lineHeight))) p.line = parseFloat(st.lineHeight);
  const only = nodes.length === 1 && nodes[0].tagName === 'IMG' ? nodes[0] : null;
  if (only && only.style.display === 'block') p.align = only.style.marginLeft === 'auto' ? (only.style.marginRight === 'auto' ? 'center' : 'right') : p.align;
  if (ctx.list) ctx.list = { ...ctx.list, cont: true };
  return p;
}
function block(n, out, ctx, state) {
  const t = n.tagName;
  if (t === 'HR') return out.push({ kind: 'p', nodes: [], rule: true });
  if (n.classList.contains('page-break')) return out.push({ kind: 'pb' });
  if (t === 'UL' || t === 'OL') {
    const level = ctx.list ? ctx.list.level + 1 : 0;
    const numId = t === 'OL' ? state.newNum() : 1;
    for (const li of n.children) {
      if (li.tagName !== 'LI') { block(li, out, ctx, state); continue; }
      collect(li, out, { ...ctx, list: { level, numId } }, state);
    }
    return;
  }
  if (t === 'TABLE') {
    const rows = [];
    for (const tr of n.querySelectorAll('tr')) {
      if (tr.closest('table') !== n) continue;
      const cells = [];
      for (const td of tr.children) {
        const blocks = [];
        collect(td, blocks, { align: td.style.textAlign || undefined }, state);
        cells.push({ blocks, span: td.colSpan || 1, head: td.tagName === 'TH', bg: hex(td.style.backgroundColor) });
      }
      if (cells.length) rows.push(cells);
    }
    if (rows.length) out.push({ kind: 'tbl', rows });
    return;
  }
  if (t === 'BLOCKQUOTE') {
    const sub = n.classList.contains('quote') ? { ...ctx, style: 'Quote' } : { ...ctx, indent: (ctx.indent || 0) + 1 };
    return collect(n, out, sub, state);
  }
  const hasBlocks = [...n.children].some(c => BLOCK.has(c.tagName));
  if (hasBlocks) return collect(n, out, { ...ctx, align: n.style.textAlign || ctx.align }, state);
  const p = para(n, [...n.childNodes], ctx);
  if (n.id) p.id = n.id;
  out.push(p);
}

// ---- Sérialisation Open XML ----
function runXml(r, state) {
  const f = r.f || {};
  if (r.img) return imageXml(r.img, state);
  let pr = '';
  if (f.font) pr += `<w:rFonts w:ascii="${X(f.font)}" w:hAnsi="${X(f.font)}" w:cs="${X(f.font)}"/>`;
  if (f.b) pr += '<w:b/>';
  if (f.i) pr += '<w:i/>';
  if (f.s) pr += '<w:strike/>';
  if (f.color || f.link) pr += `<w:color w:val="${f.color || '0563C1'}"/>`;
  if (f.size) pr += `<w:sz w:val="${Math.round(f.size * 2)}"/><w:szCs w:val="${Math.round(f.size * 2)}"/>`;
  if (f.u || f.link) pr += '<w:u w:val="single"/>';
  if (f.hl) pr += `<w:shd w:val="clear" w:color="auto" w:fill="${f.hl}"/>`;
  if (f.sub || f.sup) pr += `<w:vertAlign w:val="${f.sub ? 'subscript' : 'superscript'}"/>`;
  const body = r.br ? '<w:br/>' : `<w:t xml:space="preserve">${X(r.text)}</w:t>`;
  const run = `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}${body}</w:r>`;
  if (f.link && /^(https?:|mailto:)/i.test(f.link)) return `<w:hyperlink r:id="${state.rel('http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', f.link, true)}">${run}</w:hyperlink>`;
  return run;
}
function imageXml(img, state) {
  const m = /^data:image\/(png|jpe?g|gif);base64,(.+)$/i.exec(img.getAttribute('src') || '');
  if (!m) return '';
  const ext = m[1].toLowerCase().replace('jpg', 'jpeg'), n = ++state.imgN, name = `image${n}.${ext}`;
  state.media.push({ name, b64: m[2] });
  let w = img.width || img.naturalWidth || 300, hh = img.height || img.naturalHeight || 200;
  if (w > state.maxW) { hh = hh * state.maxW / w; w = state.maxW; }
  const cx = Math.round(w * 9525), cy = Math.round(hh * 9525);
  const rid = state.rel('http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', 'media/' + name);
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${n}" name="Image ${n}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${n}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}
function blockXml(b, state) {
  if (b.kind === 'pb') return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  if (b.kind === 'tbl') {
    const cols = Math.max(...b.rows.map(r => r.reduce((s, c) => s + c.span, 0))), cw = Math.floor(state.maxW * 15 / cols);
    const bd = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(s => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="999999"/>`).join('');
    let x = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>${bd}</w:tblBorders></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${cw}"/>`.repeat(cols)}</w:tblGrid>`;
    for (const row of b.rows) {
      x += '<w:tr>';
      for (const c of row) {
        const inner = c.blocks.map(k => { if (c.head && k.kind === 'p') k.bold = true; return blockXml(k, state); }).join('');
        x += `<w:tc><w:tcPr><w:tcW w:w="${cw * c.span}" w:type="dxa"/>${c.span > 1 ? `<w:gridSpan w:val="${c.span}"/>` : ''}${c.bg ? `<w:shd w:val="clear" w:color="auto" w:fill="${c.bg}"/>` : ''}</w:tcPr>${inner && !inner.endsWith('</w:tbl>') ? inner : inner + '<w:p/>'}</w:tc>`;
      }
      x += '</w:tr>';
    }
    return x + '</w:tbl>';
  }
  let pr = '';
  if (b.style) pr += `<w:pStyle w:val="${b.style}"/>`;
  if (b.rule) pr += '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="808080"/></w:pBdr>';
  if (b.list && !b.list.cont) pr += `<w:numPr><w:ilvl w:val="${Math.min(8, b.list.level)}"/><w:numId w:val="${b.list.numId}"/></w:numPr>`;
  if (b.line) pr += `<w:spacing w:line="${Math.round(b.line * 240)}" w:lineRule="auto"/>`;
  const ind = (b.indent || 0) * 720 + (b.list && b.list.cont ? (b.list.level + 1) * 720 : 0);
  if (ind) pr += `<w:ind w:left="${ind}"/>`;
  if (b.align) pr += `<w:jc w:val="${b.align}"/>`;
  const runs = inlineRuns(b.nodes || [], b.bold ? { b: true } : {}, b.pre).map(r => runXml(r, state)).join('');
  return `<w:p>${pr ? `<w:pPr>${pr}</w:pPr>` : ''}${runs}</w:p>`;
}

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const pStyle = (id, name, ppr, rpr, extra = '') => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>${extra}<w:pPr>${ppr}</w:pPr><w:rPr>${rpr}</w:rPr></w:style>`;
const STYLES = `${HEAD}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Aptos" w:hAnsi="Aptos" w:cs="Aptos" w:eastAsia="Aptos"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="fr-FR"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`
  + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
  + pStyle('Title', 'Title', '<w:spacing w:after="80" w:line="240" w:lineRule="auto"/>', '<w:sz w:val="56"/><w:szCs w:val="56"/>', '<w:qFormat/>')
  + pStyle('Subtitle', 'Subtitle', '<w:spacing w:after="240"/>', '<w:color w:val="595959"/><w:sz w:val="28"/><w:szCs w:val="28"/>', '<w:qFormat/>')
  + pStyle('Heading1', 'heading 1', '<w:keepNext/><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/>', '<w:color w:val="0F4761"/><w:sz w:val="40"/><w:szCs w:val="40"/>', '<w:qFormat/>')
  + pStyle('Heading2', 'heading 2', '<w:keepNext/><w:spacing w:before="280" w:after="100"/><w:outlineLvl w:val="1"/>', '<w:color w:val="0F4761"/><w:sz w:val="32"/><w:szCs w:val="32"/>', '<w:qFormat/>')
  + pStyle('Heading3', 'heading 3', '<w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="2"/>', '<w:color w:val="0F4761"/><w:sz w:val="26"/><w:szCs w:val="26"/>', '<w:qFormat/>')
  + pStyle('Quote', 'Quote', '<w:spacing w:before="160"/><w:ind w:left="720" w:right="720"/>', '<w:i/><w:color w:val="404040"/>', '<w:qFormat/>')
  + pStyle('Code', 'Code', '<w:shd w:val="clear" w:color="auto" w:fill="F5F5F5"/>', '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:sz w:val="20"/><w:szCs w:val="20"/>')
  + '</w:styles>';

function numbering(count) {
  const lvl = (i, fmt, text, font) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr>${font ? `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr>` : ''}</w:lvl>`;
  let x = `${HEAD}<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>`;
  for (let i = 0; i < 9; i++) x += i % 3 === 0 ? lvl(i, 'bullet', '\uF0B7', 'Symbol') : i % 3 === 1 ? lvl(i, 'bullet', 'o', 'Courier New') : lvl(i, 'bullet', '\uF0A7', 'Wingdings');
  x += '</w:abstractNum><w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>';
  for (let i = 0; i < 9; i++) x += lvl(i, ['decimal', 'lowerLetter', 'lowerRoman'][i % 3], `%${i + 1}.`);
  x += '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
  for (let n = 2; n <= count; n++) x += `<w:num w:numId="${n}"><w:abstractNumId w:val="1"/>${Array.from({ length: 9 }, (_, i) => `<w:lvlOverride w:ilvl="${i}"><w:startOverride w:val="1"/></w:lvlOverride>`).join('')}</w:num>`;
  return x + '</w:numbering>';
}

// root : élément du DOM (visible) contenant le document. opts : { w, h, margin (px), landscape, footer:{pageNum,text} }
export async function exportDocx(root, opts) {
  await loadScript(LIBS.jszip);
  const rels = [], media = [];
  let numCount = 1;
  const state = {
    media, imgN: 0, maxW: opts.w - 2 * opts.margin,
    newNum: () => ++numCount,
    rel: (type, target, external) => { rels.push({ type, target, external }); return 'rId' + (rels.length + 10); },
  };
  const blocks = [];
  collect(root, blocks, {}, state);
  const body = blocks.map(b => blockXml(b, state)).join('');
  const tw = n => Math.round(n * 15);
  const footer = opts.footer && (opts.footer.pageNum || opts.footer.text);
  const sect = `<w:sectPr>${footer ? '<w:footerReference w:type="default" r:id="rId3"/>' : ''}<w:pgSz w:w="${tw(opts.w)}" w:h="${tw(opts.h)}"${opts.landscape ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${tw(opts.margin)}" w:right="${tw(opts.margin)}" w:bottom="${tw(opts.margin)}" w:left="${tw(opts.margin)}" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`;
  const zip = new window.JSZip();
  const types = ['png', 'jpeg', 'gif'].map(e => `<Default Extension="${e}" ContentType="image/${e}"/>`).join('');
  zip.file('[Content_Types].xml', `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${types}<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>${footer ? '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' : ''}</Types>`);
  zip.file('_rels/.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/document.xml', `${HEAD}<w:document ${NS}><w:body>${body}${sect}</w:body></w:document>`);
  zip.file('word/styles.xml', STYLES);
  zip.file('word/numbering.xml', numbering(numCount));
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  zip.file('word/_rels/document.xml.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}styles" Target="styles.xml"/><Relationship Id="rId2" Type="${R}numbering" Target="numbering.xml"/>${footer ? `<Relationship Id="rId3" Type="${R}footer" Target="footer1.xml"/>` : ''}${rels.map((r, i) => `<Relationship Id="rId${i + 11}" Type="${r.type}" Target="${X(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`);
  if (footer) {
    const txt = opts.footer.text ? `<w:r><w:t xml:space="preserve">${X(opts.footer.text)}${opts.footer.pageNum ? ' — ' : ''}</w:t></w:r>` : '';
    const pn = opts.footer.pageNum ? '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' : '';
    zip.file('word/footer1.xml', `${HEAD}<w:ftr ${NS}><w:p><w:pPr><w:jc w:val="center"/></w:pPr>${txt}${pn}</w:p></w:ftr>`);
  }
  for (const m of media) zip.file('word/media/' + m.name, m.b64, { base64: true });
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}

export async function importDocx(file) {
  await loadScript(LIBS.mammoth);
  const res = await window.mammoth.convertToHtml({ arrayBuffer: await file.arrayBuffer() }, {
    styleMap: [
      "p[style-name='Title'] => p.title:fresh", "p[style-name='Titre'] => p.title:fresh",
      "p[style-name='Subtitle'] => p.subtitle:fresh", "p[style-name='Sous-titre'] => p.subtitle:fresh",
      "p[style-name='Quote'] => blockquote.quote:fresh", "p[style-name='Citation'] => blockquote.quote:fresh",
    ],
  });
  return res.value || '<p><br></p>';
}
