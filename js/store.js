// Stockage local (IndexedDB) : projets et réglages.

let dbp;
function db() {
  if (!dbp) dbp = new Promise((res, rej) => {
    const rq = indexedDB.open('atelier', 1);
    rq.onupgradeneeded = () => {
      rq.result.createObjectStore('projects', { keyPath: 'id' });
      rq.result.createObjectStore('settings');
    };
    rq.onsuccess = () => res(rq.result);
    rq.onerror = () => rej(rq.error);
  });
  return dbp;
}

async function tx(store, mode, fn) {
  const d = await db();
  return new Promise((res, rej) => {
    const t = d.transaction(store, mode);
    const rq = fn(t.objectStore(store));
    t.oncomplete = () => res(rq && rq.result);
    t.onerror = t.onabort = () => rej(t.error);
  });
}

export const listProjects = () => tx('projects', 'readonly', s => s.getAll());
export const saveProject = p => tx('projects', 'readwrite', s => s.put(p));
export const deleteProject = id => tx('projects', 'readwrite', s => s.delete(id));
export const getSetting = k => tx('settings', 'readonly', s => s.get(k));
export const setSetting = (k, v) => tx('settings', 'readwrite', s => s.put(v, k));
