// Synchronisation des projets avec un dépôt GitHub privé (API Contents).
// Chaque projet est stocké dans projects/<id>.json. La version la plus récente l'emporte.

import * as store from './store.js';

const API = 'https://api.github.com';

function call(cfg, path, opts = {}) {
  return fetch(API + path, {
    method: opts.method || 'GET',
    cache: 'no-store',
    body: opts.body ? JSON.stringify(opts.body) : undefined,
    headers: {
      Authorization: 'Bearer ' + cfg.token,
      Accept: opts.raw ? 'application/vnd.github.raw+json' : 'application/vnd.github+json',
      'X-GitHub-Api-Version': '2022-11-28',
      ...(opts.body ? { 'Content-Type': 'application/json' } : {}),
    },
  });
}

function b64(str) {
  const bytes = new TextEncoder().encode(str);
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}

export async function checkRepo(cfg) {
  const r = await call(cfg, `/repos/${cfg.owner}/${cfg.repo}`);
  if (r.status === 401) throw new Error('Jeton refusé par GitHub.');
  if (!r.ok) throw new Error('Dépôt introuvable ou jeton sans accès à ce dépôt.');
  const j = await r.json();
  if (!j.permissions || !j.permissions.push) throw new Error('Le jeton n\'a pas le droit d\'écriture (Contents : Read and write).');
  return j;
}

// io = { all(): Project[], put(p), remove(id) } — fourni par l'application (objets en mémoire).
export async function syncAll(io) {
  const cfg = await store.getSetting('github');
  if (!cfg || !cfg.token) return { skipped: true };
  const base = `/repos/${cfg.owner}/${cfg.repo}/contents/projects`;
  const meta = (await store.getSetting('syncMeta')) || { shas: {}, deleted: [] };

  const lr = await call(cfg, base);
  let remote = [];
  if (lr.status === 200) remote = (await lr.json()).filter(f => f.type === 'file' && f.name.endsWith('.json'));
  else if (lr.status === 404) await checkRepo(cfg); // dépôt vide : normal ; sinon erreur explicite
  else if (lr.status === 401) throw new Error('Jeton refusé par GitHub.');
  else throw new Error('GitHub a répondu ' + lr.status);
  const remoteMap = new Map(remote.map(f => [f.name.slice(0, -5), f.sha]));
  const changed = [];

  // 1. Suppressions locales à répercuter
  for (const id of [...meta.deleted]) {
    if (remoteMap.has(id)) {
      const d = await call(cfg, `${base}/${id}.json`, { method: 'DELETE', body: { message: 'Suppression du projet ' + id, sha: remoteMap.get(id) } });
      if (!d.ok && d.status !== 404) continue;
      remoteMap.delete(id);
    }
    meta.deleted = meta.deleted.filter(x => x !== id);
    delete meta.shas[id];
  }

  // 2. Nouveautés distantes
  for (const [id, sha] of remoteMap) {
    const local = io.all().find(p => p.id === id);
    if (local && meta.shas[id] === sha) continue;
    const rr = await call(cfg, `${base}/${id}.json`, { raw: true });
    if (!rr.ok) continue;
    let rp;
    try { rp = await rr.json(); } catch { continue; }
    if (!rp || rp.id !== id || !Array.isArray(rp.files)) continue;
    meta.shas[id] = sha;
    if (!local || (rp.modified || 0) > (local.modified || 0)) {
      rp.synced = rp.modified;
      await io.put(rp);
      changed.push(id);
    } else if (rp.modified === local.modified) {
      local.synced = local.modified;
    } else {
      local.synced = 0; // la version locale est plus récente : elle sera envoyée
    }
  }

  // 3. Suppressions distantes
  for (const p of [...io.all()]) {
    if (!remoteMap.has(p.id) && meta.shas[p.id] && p.synced === p.modified) {
      await io.remove(p.id);
      delete meta.shas[p.id];
      changed.push(p.id);
    }
  }

  // 4. Envoi des projets modifiés localement
  for (const p of [...io.all()]) {
    if (p.synced === p.modified && remoteMap.has(p.id)) continue;
    const stamp = p.modified;
    const { synced, ...clean } = p;
    const body = { message: 'Mise à jour : ' + p.name, content: b64(JSON.stringify(clean)) };
    if (remoteMap.has(p.id)) body.sha = remoteMap.get(p.id);
    const pr = await call(cfg, `${base}/${p.id}.json`, { method: 'PUT', body });
    if (pr.ok) {
      const j = await pr.json();
      meta.shas[p.id] = j.content.sha;
      remoteMap.set(p.id, j.content.sha);
      if (p.modified === stamp) { p.synced = stamp; await store.saveProject(p); }
    } else if (pr.status === 409 || pr.status === 422) {
      delete meta.shas[p.id]; // conflit : résolu à la prochaine synchronisation
    } else {
      throw new Error('Envoi refusé par GitHub (' + pr.status + ')');
    }
  }

  await store.setSetting('syncMeta', meta);
  return { changed };
}

export async function markDeleted(id) {
  const meta = (await store.getSetting('syncMeta')) || { shas: {}, deleted: [] };
  if (!meta.deleted.includes(id)) meta.deleted.push(id);
  await store.setSetting('syncMeta', meta);
}
