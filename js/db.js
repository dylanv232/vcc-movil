// Almacenamiento local (IndexedDB). Todo funciona sin internet.
window.VCCDB = (() => {
  const NAME = 'vcc-movil';
  const VERSION = 2;
  let dbPromise = null;

  function open() {
    if (dbPromise) return dbPromise;
    dbPromise = new Promise((resolve, reject) => {
      const req = indexedDB.open(NAME, VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains('registros')) db.createObjectStore('registros', { keyPath: 'id' });
        if (!db.objectStoreNames.contains('vco_registros')) db.createObjectStore('vco_registros', { keyPath: 'id' });
        if (!db.objectStoreNames.contains('personal')) db.createObjectStore('personal', { keyPath: 'id' });
        if (!db.objectStoreNames.contains('config')) db.createObjectStore('config', { keyPath: 'key' });
        if (!db.objectStoreNames.contains('art_catalog')) db.createObjectStore('art_catalog', { keyPath: 'id' });
        if (!db.objectStoreNames.contains('actividades_catalog')) db.createObjectStore('actividades_catalog', { keyPath: 'id' });
        if (!db.objectStoreNames.contains('procedimientos_catalog')) db.createObjectStore('procedimientos_catalog', { keyPath: 'id' });
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
    return dbPromise;
  }

  async function tx(store, mode, fn) {
    const db = await open();
    return new Promise((resolve, reject) => {
      const t = db.transaction(store, mode);
      const s = t.objectStore(store);
      let result;
      try { result = fn(s); } catch (e) { reject(e); return; }
      t.oncomplete = () => resolve(result && result.result !== undefined ? result.result : result);
      t.onerror = () => reject(t.error);
    });
  }

  const api = {
    async get(store, key) { const db = await open(); return new Promise((res, rej) => {
      const r = db.transaction(store, 'readonly').objectStore(store).get(key);
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    }); },
    async all(store) { const db = await open(); return new Promise((res, rej) => {
      const r = db.transaction(store, 'readonly').objectStore(store).getAll();
      r.onsuccess = () => res(r.result || []); r.onerror = () => rej(r.error);
    }); },
    async put(store, value) { return tx(store, 'readwrite', s => s.put(value)); },
    async del(store, key) { return tx(store, 'readwrite', s => s.delete(key)); },
    async clear(store) { return tx(store, 'readwrite', s => s.clear()); },
    async cfg(key, value) {
      if (value === undefined) { const r = await api.get('config', key); return r ? r.value : null; }
      return api.put('config', { key, value });
    }
  };
  return api;
})();
