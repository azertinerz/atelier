// Coquille de l'application : projets, onglets, ruban, sauvegarde, synchronisation.

import { ic, h, toast, dialog, confirmBox, pickFile, download, renderRibbon, menu, uid, esc } from './ui.js';
import * as store from './store.js';
import { syncAll, markDeleted, checkRepo } from './sync.js';
import { WordEditor, newDoc } from './word.js';
import { SlidesEditor, newPres } from './slides.js';
import { SheetEditor, newBook, importXlsx } from './sheet.js';
import { importDocx } from './docx-io.js';
import { importPptx } from './pptx-io.js';

const TYPES = {
  doc: { label: 'Document', badge: 'T', color: '#185abd', make: newDoc, Editor: WordEditor, base: 'Document' },
  slides: { label: 'Présentation', badge: 'P', color: '#c43e1c', make: newPres, Editor: SlidesEditor, base: 'Présentation' },
  sheet: { label: 'Classeur', badge: 'C', color: '#107c41', make: newBook, Editor: SheetEditor, base: 'Classeur' },
};
const HOME_COLOR = '#5856d6';

const S = {
  projects: new Map(), view: null, // view = id du projet affiché dans l'accueil, ou null
  tabs: [], active: -1,            // tabs = [{ pid, fid }], active = -1 pour l'accueil
  editors: new Map(), ribbonTab: new Map(), shared: {},
  dirty: new Set(), saveTimer: 0, syncTimer: 0, syncing: false, updateRibbon: null,
};

const $ = {};
window.atelier = S; // accès console pour le débogage
function shell() {
  $.title = h('div', { class: 'tb-title' });
  $.syncTxt = h('span');
  $.sync = h('button', { class: 'tb-btn', title: 'Synchronisation GitHub', onclick: syncSettings }, h('i', { html: ic('cloud') }), $.syncTxt);
  $.save = h('span', { class: 'tb-save' });
  $.tabs = h('div', { class: 'tabsbar' });
  $.ribbon = h('div', { id: 'ribbon' });
  $.work = h('div', { id: 'workspace' });
  $.status = h('div', { class: 'sb-left' });
  $.home = h('div', { class: 'home-scroll' });
  $.work.append($.home);
  document.getElementById('app').append(
    h('header', { class: 'titlebar glass' }, h('div', { class: 'tb-logo' }, h('i', { class: 'tb-mark' }), h('span', null, 'Atelier')), $.tabs, $.save, $.sync),
    $.ribbon, $.work,
    h('footer', { class: 'statusbar' }, $.status, h('div', { class: 'sb-right' }, 'Enregistrement automatique')));
}

const proj = id => S.projects.get(id);
const fileOf = t => { const p = proj(t.pid); return p ? p.files.find(f => f.id === t.fid) : null; };
const fmtDate = ts => new Date(ts).toLocaleDateString('fr-FR', { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' });

// ---------- Sauvegarde ----------
function touch(p) { p.modified = Date.now(); }
async function persist(p) { await store.saveProject(p); scheduleSync(); }
function flush() {
  clearTimeout(S.saveTimer);
  const pids = new Set();
  for (const fid of S.dirty) {
    const ed = S.editors.get(fid), t = S.tabs.find(x => x.fid === fid), f = t && fileOf(t);
    if (!ed || !f) continue;
    f.data = ed.serialize(); f.modified = Date.now();
    touch(proj(t.pid)); pids.add(t.pid);
  }
  S.dirty.clear();
  const all = [...pids].map(id => store.saveProject(proj(id)));
  if (all.length) { Promise.all(all).then(() => { $.save.textContent = 'Enregistré'; scheduleSync(); }, () => { $.save.textContent = 'Échec de l\'enregistrement'; }); }
}
function changed(fid) {
  S.dirty.add(fid);
  $.save.textContent = 'Enregistrement…';
  clearTimeout(S.saveTimer);
  S.saveTimer = setTimeout(flush, 700);
}
function saveSession() { store.setSetting('session', { tabs: S.tabs, active: S.active, view: S.view }); }

// ---------- Synchronisation ----------
function scheduleSync(delay = 6000) { clearTimeout(S.syncTimer); S.syncTimer = setTimeout(() => runSync(false), delay); }
async function runSync(loud) {
  if (S.syncing) return;
  if (!navigator.onLine) { $.syncTxt.textContent = 'hors ligne'; if (loud) toast('Hors ligne : la synchronisation reprendra à la reconnexion'); return; }
  S.syncing = true;
  flush();
  try {
    $.syncTxt.textContent = '…';
    const res = await syncAll({
      all: () => [...S.projects.values()],
      put: async p => { S.projects.set(p.id, p); await store.saveProject(p); },
      remove: async id => { S.projects.delete(id); await store.deleteProject(id); },
    });
    if (res.skipped) { $.syncTxt.textContent = 'à configurer'; if (loud) syncSettings(); }
    else {
      $.syncTxt.textContent = '✓'; $.sync.title = 'Synchronisé à ' + new Date().toLocaleTimeString('fr-FR');
      if (res.changed.length) reloadAfterSync(res.changed);
      if (loud) toast('Synchronisation terminée');
    }
  } catch (e) {
    $.syncTxt.textContent = '!'; $.sync.title = e.message;
    if (loud) toast('Synchronisation impossible : ' + e.message, 5000);
  }
  S.syncing = false;
}
function reloadAfterSync(ids) {
  const cur = S.active >= 0 ? S.tabs[S.active] : null;
  for (const t of [...S.tabs]) {
    if (!ids.includes(t.pid)) continue;
    const ed = S.editors.get(t.fid);
    if (ed) { ed.destroy(); ed.el.remove(); S.editors.delete(t.fid); }
    if (!fileOf(t)) S.tabs.splice(S.tabs.indexOf(t), 1);
  }
  if (S.view && !proj(S.view)) S.view = null;
  S.active = cur ? S.tabs.indexOf(cur) : -1;
  render();
  toast('Projets mis à jour depuis un autre appareil');
}
async function syncSettings() {
  const cfg = (await store.getSetting('github')) || { owner: '', repo: '', token: '' };
  const v = await dialog({
    title: 'Synchronisation GitHub',
    text: 'Vos projets sont enregistrés dans un dépôt GitHub <b>privé</b> pour être disponibles sur tous vos appareils.<br><br>'
      + 'Créez un jeton sur GitHub ▸ Settings ▸ Developer settings ▸ <b>Fine-grained tokens</b>, limité à ce seul dépôt, avec la permission <b>Contents : Read and write</b>. '
      + 'Le jeton reste sur cet appareil.',
    fields: [
      { name: 'owner', label: 'Compte GitHub', value: cfg.owner, placeholder: 'votre-identifiant' },
      { name: 'repo', label: 'Dépôt privé de données', value: cfg.repo, placeholder: 'atelier-donnees' },
      { name: 'token', label: 'Jeton d\'accès', type: 'password', value: cfg.token, placeholder: 'github_pat_…' },
    ],
    ok: 'Enregistrer et synchroniser',
  });
  if (!v) return;
  const next = { owner: v.owner.trim(), repo: v.repo.trim(), token: v.token.trim() };
  if (!next.owner || !next.repo || !next.token) { await store.setSetting('github', null); $.syncTxt.textContent = 'à configurer'; return toast('Synchronisation désactivée'); }
  try { await checkRepo(next); } catch (e) { return toast(e.message, 5000); }
  await store.setSetting('github', next);
  runSync(true);
}

// ---------- Projets et fichiers ----------
function uniqueName(p, base) {
  const names = new Set(p.files.map(f => f.name));
  if (!names.has(base)) return base;
  let i = 2;
  while (names.has(`${base} ${i}`)) i++;
  return `${base} ${i}`;
}
async function newProject() {
  const v = await dialog({ title: 'Nouveau projet', fields: [{ name: 'name', label: 'Nom du projet', value: 'Nouveau projet', placeholder: 'Rapport de stage' }], ok: 'Créer' });
  if (!v) return;
  const p = { id: uid(), name: v.name.trim() || 'Sans titre', created: Date.now(), modified: Date.now(), files: [] };
  S.projects.set(p.id, p); await persist(p);
  S.view = p.id; S.active = -1; render();
}
async function addFile(p, type, name, data) {
  const f = { id: uid(), type, name: uniqueName(p, name || TYPES[type].base), modified: Date.now(), data: data || TYPES[type].make() };
  p.files.push(f); touch(p); await persist(p);
  openFile(p.id, f.id);
}
async function importInto(p) {
  const file = await pickFile('.docx,.pptx,.xlsx,.xls,.csv,.txt,.html,.htm');
  if (!file) return null;
  const ext = file.name.split('.').pop().toLowerCase(), name = file.name.replace(/\.[^.]+$/, '');
  toast('Import en cours…', 8000);
  try {
    let type, data;
    if (ext === 'docx') { type = 'doc'; data = { ...newDoc(), html: await importDocx(file) }; }
    else if (ext === 'txt') { type = 'doc'; data = { ...newDoc(), html: (await file.text()).split(/\r?\n/).map(l => `<p>${esc(l) || '<br>'}</p>`).join('') }; }
    else if (ext === 'html' || ext === 'htm') {
      type = 'doc';
      const d = new DOMParser().parseFromString(await file.text(), 'text/html');
      d.querySelectorAll('script,style,link,meta,iframe,object,embed').forEach(x => x.remove());
      d.querySelectorAll('*').forEach(x => [...x.attributes].forEach(a => { if (/^on/i.test(a.name) || /^\s*javascript:/i.test(a.value)) x.removeAttribute(a.name); }));
      data = { ...newDoc(), html: d.body.innerHTML || '<p><br></p>' };
    }
    else if (ext === 'pptx') { type = 'slides'; data = await importPptx(file); }
    else if (['xlsx', 'xls', 'csv'].includes(ext)) { type = 'sheet'; data = await importXlsx(file); }
    else throw new Error('Format non pris en charge : .' + ext);
    if (!p) { p = { id: uid(), name, created: Date.now(), modified: Date.now(), files: [] }; S.projects.set(p.id, p); S.view = p.id; }
    await addFile(p, type, name, data);
    toast('Fichier importé');
  } catch (e) { toast('Import impossible : ' + e.message, 5000); }
}
async function renameFile(pid, fid) {
  const p = proj(pid), f = p.files.find(x => x.id === fid);
  const v = await dialog({ title: 'Renommer', fields: [{ name: 'name', label: 'Nom', value: f.name }] });
  if (!v || !v.name.trim()) return;
  f.name = v.name.trim().replace(/[\\/:*?"<>|]/g, '-'); touch(p); await persist(p); render();
}
async function deleteFile(p, f) {
  if (!await confirmBox('Supprimer « ' + f.name + ' » ?', 'Cette action est définitive.', 'Supprimer')) return;
  const i = S.tabs.findIndex(t => t.fid === f.id);
  if (i >= 0) closeTab(i, true);
  p.files.splice(p.files.indexOf(f), 1); touch(p); await persist(p); render();
}
async function deleteProject(p) {
  if (!await confirmBox('Supprimer le projet « ' + p.name + ' » ?', `Ses ${p.files.length} fichier(s) seront supprimés sur tous vos appareils.`, 'Supprimer')) return;
  for (let i = S.tabs.length - 1; i >= 0; i--) if (S.tabs[i].pid === p.id) closeTab(i, true);
  S.projects.delete(p.id); await store.deleteProject(p.id); await markDeleted(p.id);
  if (S.view === p.id) S.view = null;
  scheduleSync(); render();
}
function exportProject(p) {
  flush();
  const { synced, ...clean } = p;
  download(new Blob([JSON.stringify(clean)], { type: 'application/json' }), p.name + '.atelier.json');
}
async function importProject() {
  const file = await pickFile('.json');
  if (!file) return;
  try {
    const p = JSON.parse(await file.text());
    if (!p || !Array.isArray(p.files) || !p.files.every(f => TYPES[f.type] && f.data)) throw new Error('fichier non reconnu');
    p.id = uid(); p.files.forEach(f => { f.id = uid(); }); p.modified = Date.now(); p.name = String(p.name || 'Projet importé');
    S.projects.set(p.id, p); await persist(p); S.view = p.id; render();
  } catch (e) { toast('Import impossible : ' + e.message); }
}

// ---------- Onglets ----------
function openFile(pid, fid) {
  let i = S.tabs.findIndex(t => t.fid === fid);
  if (i < 0) { S.tabs.push({ pid, fid }); i = S.tabs.length - 1; }
  S.active = i; render();
}
function closeTab(i, silent) {
  flush();
  const t = S.tabs[i], ed = S.editors.get(t.fid);
  if (ed) { ed.destroy(); ed.el.remove(); S.editors.delete(t.fid); }
  S.tabs.splice(i, 1);
  if (S.active === i) S.active = Math.min(i, S.tabs.length - 1);
  else if (S.active > i) S.active--;
  if (!silent) render();
}
function editorFor(t) {
  let ed = S.editors.get(t.fid);
  if (ed) return ed;
  const f = fileOf(t);
  const ctx = {
    shared: S.shared,
    changed: () => changed(f.id),
    updateRibbon: () => { clearTimeout(ctx.rt); ctx.rt = setTimeout(() => { if (S.updateRibbon && S.tabs[S.active] && S.tabs[S.active].fid === f.id) S.updateRibbon(); }, 80); },
    setStatus: txt => { if (S.tabs[S.active] && S.tabs[S.active].fid === f.id) $.status.textContent = txt; },
    rename: () => renameFile(t.pid, t.fid),
    print: printNode,
  };
  ed = new TYPES[f.type].Editor(f, ctx);
  ed.el.classList.add('editor');
  S.editors.set(t.fid, ed);
  $.work.append(ed.el);
  return ed;
}
function printNode(node, css) {
  const root = h('div', { id: 'print-root' }, node), st = h('style', null, css || '');
  document.body.append(root); document.head.append(st);
  document.body.classList.add('printing');
  const done = () => { root.remove(); st.remove(); document.body.classList.remove('printing'); window.removeEventListener('afterprint', done); };
  window.addEventListener('afterprint', done);
  setTimeout(() => { window.print(); setTimeout(() => document.addEventListener('pointerdown', done, { once: true }), 500); }, 80);
}

// ---------- Rendu ----------
function render() {
  // nettoyage des onglets orphelins
  for (let i = S.tabs.length - 1; i >= 0; i--) if (!fileOf(S.tabs[i])) { const ed = S.editors.get(S.tabs[i].fid); if (ed) { ed.destroy(); ed.el.remove(); S.editors.delete(S.tabs[i].fid); } S.tabs.splice(i, 1); if (S.active >= i) S.active--; }
  if (S.active >= S.tabs.length) S.active = S.tabs.length - 1;
  const t = S.active >= 0 ? S.tabs[S.active] : null, f = t && fileOf(t);

  $.tabs.replaceChildren(
    h('button', { class: 'tab tab-home' + (!t ? ' on' : ''), onclick: () => { S.active = -1; render(); } }, h('i', { class: 'tab-ic', html: ic('home') }), h('span', null, 'Projets')),
    ...S.tabs.map((tb, i) => {
      const ff = fileOf(tb), ty = TYPES[ff.type];
      return h('div', { class: 'tab' + (i === S.active ? ' on' : ''), title: proj(tb.pid).name + ' ▸ ' + ff.name, onclick: () => { S.active = i; render(); } },
        h('i', { class: 'badge', style: { background: ty.color } }, ty.badge), h('span', null, ff.name),
        h('button', { class: 'tab-x', title: 'Fermer', onclick: e => { e.stopPropagation(); closeTab(i); } }, '×'));
    }));
  const on = $.tabs.querySelector('.tab.on');
  if (on && on.scrollIntoView) on.scrollIntoView({ block: 'nearest', inline: 'nearest' });

  for (const [fid, ed] of S.editors) ed.el.style.display = t && fid === t.fid ? '' : 'none';
  $.home.style.display = t ? 'none' : '';
  document.documentElement.style.setProperty('--accent', f ? TYPES[f.type].color : HOME_COLOR);

  if (f) {
    const ed = editorFor(t);
    ed.el.style.display = '';
    $.title.textContent = proj(t.pid).name + ' ▸ ' + f.name;
    document.title = f.name + ' — Atelier';
    $.ribbon.style.display = '';
    drawRibbon(t, ed);
    if (ed.onShow) ed.onShow();
  } else {
    $.title.textContent = S.view && proj(S.view) ? proj(S.view).name : 'Tous les projets';
    document.title = 'Atelier';
    $.ribbon.style.display = 'none'; S.updateRibbon = null;
    $.status.textContent = `${S.projects.size} projet${S.projects.size > 1 ? 's' : ''}`;
    renderHome();
  }
  saveSession();
}
function drawRibbon(t, ed) {
  const tabs = ed.ribbon();
  let idx = S.ribbonTab.get(t.fid);
  if (idx == null) idx = 1;
  S.updateRibbon = renderRibbon($.ribbon, tabs, Math.min(idx, tabs.length - 1), i => { S.ribbonTab.set(t.fid, i); drawRibbon(t, ed); });
}

function renderHome() {
  const p = S.view && proj(S.view);
  if (p) return renderProject(p);
  const list = [...S.projects.values()].sort((a, b) => b.modified - a.modified);
  $.home.replaceChildren(h('div', { class: 'home' },
    h('h1', null, 'Atelier'),
    h('p', { class: 'lead' }, 'Documents, présentations et classeurs réunis par projet, sur tous vos appareils.'),
    h('div', { class: 'actions' },
      h('button', { class: 'btn primary', onclick: newProject }, '＋ Nouveau projet'),
      h('button', { class: 'btn', onclick: () => importInto(null) }, 'Ouvrir un fichier Office…'),
      h('button', { class: 'btn', onclick: importProject }, 'Importer un projet (.json)'),
      h('button', { class: 'btn', onclick: () => runSync(true) }, 'Synchroniser')),
    list.length ? h('div', { class: 'cards' }, list.map(pr => h('div', { class: 'card', onclick: () => { S.view = pr.id; render(); } },
      h('div', { class: 'card-top' }, h('b', null, pr.name),
        h('button', { class: 'more', title: 'Options', onclick: e => { e.stopPropagation(); projectMenu(e.currentTarget, pr); } }, '⋯')),
      h('div', { class: 'card-files' }, pr.files.length ? pr.files.slice(0, 6).map(f => h('i', { class: 'badge', style: { background: TYPES[f.type].color }, title: f.name }, TYPES[f.type].badge)) : h('span', { class: 'muted' }, 'Projet vide')),
      h('div', { class: 'muted' }, `${pr.files.length} fichier${pr.files.length > 1 ? 's' : ''} · ${fmtDate(pr.modified)}`))))
      : h('div', { class: 'empty' }, 'Aucun projet pour l\'instant. Créez-en un pour y ranger, par exemple, un rapport de stage et son diaporama.')));
}
function projectMenu(anchor, p) {
  menu(anchor, [
    { label: 'Renommer', on: async () => { const v = await dialog({ title: 'Renommer le projet', fields: [{ name: 'name', label: 'Nom', value: p.name }] }); if (v && v.name.trim()) { p.name = v.name.trim(); touch(p); await persist(p); render(); } } },
    { label: 'Exporter le projet (.json)', on: () => exportProject(p) },
    { label: 'Supprimer', danger: true, on: () => deleteProject(p) },
  ]);
}
function renderProject(p) {
  const files = [...p.files].sort((a, b) => (b.modified || 0) - (a.modified || 0));
  $.home.replaceChildren(h('div', { class: 'home' },
    h('button', { class: 'back', onclick: () => { S.view = null; render(); } }, '‹ Tous les projets'),
    h('div', { class: 'proj-head' }, h('h1', null, p.name), h('button', { class: 'more', title: 'Options du projet', onclick: e => projectMenu(e.currentTarget, p) }, '⋯')),
    h('div', { class: 'new-row' },
      Object.entries(TYPES).map(([k, ty]) => h('button', { class: 'new-file', onclick: () => addFile(p, k) },
        h('i', { class: 'badge big', style: { background: ty.color } }, ty.badge), h('span', null, h('b', null, 'Nouveau ' + ty.label.toLowerCase().replace('présentation', 'diaporama')), h('small', null, { doc: 'Texte, rapport, lettre', slides: 'Présentation en diapositives', sheet: 'Tableau, calculs, graphiques' }[k])))),
      h('button', { class: 'new-file', onclick: () => importInto(p) }, h('i', { class: 'badge big', style: { background: '#8e8e93' } }, '↥'), h('span', null, h('b', null, 'Importer'), h('small', null, '.docx, .pptx, .xlsx, .csv')))),
    files.length ? h('div', { class: 'files' }, files.map(f => h('div', { class: 'file', onclick: () => openFile(p.id, f.id) },
      h('i', { class: 'badge', style: { background: TYPES[f.type].color } }, TYPES[f.type].badge),
      h('div', { class: 'file-name' }, h('b', null, f.name), h('small', null, `${TYPES[f.type].label} · ${fmtDate(f.modified || p.modified)}`)),
      h('button', { class: 'more', title: 'Options', onclick: e => { e.stopPropagation(); menu(e.currentTarget, [
        { label: 'Ouvrir', on: () => openFile(p.id, f.id) },
        { label: 'Renommer', on: () => renameFile(p.id, f.id) },
        { label: 'Dupliquer', on: async () => { flush(); const c = JSON.parse(JSON.stringify(f)); c.id = uid(); c.name = uniqueName(p, f.name + ' (copie)'); c.modified = Date.now(); p.files.push(c); touch(p); await persist(p); render(); } },
        { label: 'Supprimer', danger: true, on: () => deleteFile(p, f) },
      ]); } }, '⋯'))))
      : h('div', { class: 'empty' }, 'Ce projet est vide. Créez un document, un diaporama ou un classeur : chacun s\'ouvre dans son propre onglet.')));
}

// ---------- Démarrage ----------
async function start() {
  shell();
  for (const p of await store.listProjects()) S.projects.set(p.id, p);
  const ses = await store.getSetting('session');
  if (ses) { S.tabs = (ses.tabs || []).filter(t => fileOf(t)); S.active = Math.min(ses.active ?? -1, S.tabs.length - 1); S.view = ses.view && proj(ses.view) ? ses.view : null; }
  render();
  window.addEventListener('pagehide', flush);
  document.addEventListener('visibilitychange', () => { if (document.hidden) flush(); else scheduleSync(1500); });
  window.addEventListener('online', () => runSync(false));
  window.addEventListener('beforeprint', flush);
  const cfg = await store.getSetting('github');
  $.syncTxt.textContent = cfg && cfg.token ? '' : 'à configurer';
  if (cfg && cfg.token) runSync(false);
  if ('serviceWorker' in navigator && !['localhost', '127.0.0.1'].includes(location.hostname)) navigator.serviceWorker.register('./sw.js').catch(() => {});
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
}
start().catch(e => { document.getElementById('app').append(h('pre', { style: { padding: '20px', color: '#a00' } }, 'Erreur au démarrage : ' + e.message)); });
