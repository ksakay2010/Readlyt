/* js/cache.js: local-only recent-files cache backed by IndexedDB.
   Nothing here touches the network. Quota errors are handled by evicting the
   least-recently-opened copies first, and only metadata is kept if that fails. */

const CACHE = (() => {
  const DB_NAME = 'docviewer-local';
  const DB_VERSION = 1;
  const MAX_BLOB_BYTES = 12 * 1024 * 1024;    // don't cache single files bigger than this
  const MAX_CACHE_BYTES = 120 * 1024 * 1024;  // total budget for cached file bytes
  const MAX_RECENTS = 20;

  let dbPromise = null;

  function db() {
    if (!dbPromise) {
      dbPromise = new Promise((resolve, reject) => {
        if (!('indexedDB' in window)) return reject(new Error('IndexedDB unavailable'));
        const req = indexedDB.open(DB_NAME, DB_VERSION);
        req.onupgradeneeded = () => {
          const d = req.result;
          if (!d.objectStoreNames.contains('meta')) d.createObjectStore('meta', { keyPath: 'id' });
          if (!d.objectStoreNames.contains('blobs')) d.createObjectStore('blobs', { keyPath: 'id' });
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => { dbPromise = null; reject(req.error); };
      });
    }
    return dbPromise;
  }

  /** Run one request inside its own transaction and resolve with the request result. */
  function run(storeName, mode, fn) {
    return db().then(d => new Promise((resolve, reject) => {
      const t = d.transaction(storeName, mode);
      const req = fn(t.objectStore(storeName));
      let result;
      if (req) req.onsuccess = () => { result = req.result; };
      t.oncomplete = () => resolve(result);
      t.onerror = () => reject(t.error || new Error('IndexedDB error'));
      t.onabort = () => reject(t.error || new Error('Transaction aborted'));
    }));
  }

  const isQuota = e => !!e && (e.name === 'QuotaExceededError' || e.code === 22);
  const idFor = f => `${f.name}|${f.size}|${f.lastModified}`;

  const allMeta = async () => (await run('meta', 'readonly', s => s.getAll())) || [];
  const getMeta = id => run('meta', 'readonly', s => s.get(id));
  const putMeta = m => run('meta', 'readwrite', s => s.put(m));

  async function dropBlob(id) {
    await run('blobs', 'readwrite', s => s.delete(id));
    const m = await getMeta(id);
    if (m) { m.cached = false; await putMeta(m); }
  }

  /** Free least-recently-opened cached blobs until `need` more bytes fit the budget. */
  async function makeRoom(exceptId, need) {
    const metas = (await allMeta())
      .filter(m => m.cached && m.id !== exceptId)
      .sort((a, b) => a.lastOpened - b.lastOpened);
    let total = metas.reduce((s, m) => s + m.size, 0);
    while (metas.length && total + need > MAX_CACHE_BYTES) {
      const m = metas.shift();
      await dropBlob(m.id);
      total -= m.size;
    }
  }

  /** Free exactly one cached blob (used when the browser reports quota exhaustion). */
  async function evictOne(exceptId) {
    const metas = (await allMeta())
      .filter(m => m.cached && m.id !== exceptId)
      .sort((a, b) => a.lastOpened - b.lastOpened);
    if (!metas.length) return false;
    await dropBlob(metas[0].id);
    return true;
  }

  async function pruneRecents() {
    const all = await list();
    for (const m of all.slice(MAX_RECENTS)) await remove(m.id);
  }

  /** Save a successfully opened file. Returns { cached, reason }. */
  async function remember(file, kind) {
    const id = idFor(file);
    const meta = { id, name: file.name, kind, size: file.size, lastOpened: Date.now(), cached: false };
    let reason = null;

    if (file.size > MAX_BLOB_BYTES) {
      reason = 'too-large';
    } else {
      await makeRoom(id, file.size);
      try {
        await run('blobs', 'readwrite', s => s.put({ id, blob: file }));
        meta.cached = true;
      } catch (e) {
        if (!isQuota(e)) throw e;
        // Device storage is tight: free older copies one at a time and retry.
        while (!meta.cached && (await evictOne(id))) {
          try {
            await run('blobs', 'readwrite', s => s.put({ id, blob: file }));
            meta.cached = true;
          } catch (err) {
            if (!isQuota(err)) throw err;
          }
        }
        if (!meta.cached) reason = 'quota';
      }
    }

    await putMeta(meta);
    await pruneRecents();
    return { cached: meta.cached, reason };
  }

  /** Load a cached file. Returns { meta, blob } or null. */
  async function open(id) {
    const meta = await getMeta(id);
    if (!meta) return null;
    const rec = await run('blobs', 'readonly', s => s.get(id));
    if (!rec || !rec.blob) {
      if (meta.cached) { meta.cached = false; await putMeta(meta); }
      return null;
    }
    meta.lastOpened = Date.now();
    await putMeta(meta);
    return { meta, blob: rec.blob };
  }

  async function list() {
    return (await allMeta()).sort((a, b) => b.lastOpened - a.lastOpened);
  }

  async function remove(id) {
    await run('blobs', 'readwrite', s => s.delete(id));
    await run('meta', 'readwrite', s => s.delete(id));
  }

  async function clear() {
    await run('blobs', 'readwrite', s => s.clear());
    await run('meta', 'readwrite', s => s.clear());
  }

  async function usage() {
    if (navigator.storage && navigator.storage.estimate) {
      const e = await navigator.storage.estimate();
      return { used: e.usage || 0, quota: e.quota || 0 };
    }
    return null;
  }

  return { idFor, remember, open, list, remove, clear, usage, MAX_BLOB_BYTES, MAX_CACHE_BYTES, MAX_RECENTS };
})();
