/* Lokale opslag op het toestel (IndexedDB). Er gaat niets over het netwerk. */
(function (global) {
  'use strict';
  const DB = 'lifetracker';
  const STORE = 'bestand';
  function open() {
    return new Promise((res, rej) => {
      const req = indexedDB.open(DB, 1);
      req.onupgradeneeded = () => req.result.createObjectStore(STORE);
      req.onsuccess = () => res(req.result);
      req.onerror = () => rej(req.error);
    });
  }
  async function tx(mode, fn) {
    const db = await open();
    return new Promise((res, rej) => {
      const t = db.transaction(STORE, mode);
      const r = fn(t.objectStore(STORE));
      t.oncomplete = () => res(r && r.result);
      t.onerror = () => rej(t.error);
    });
  }
  global.LTStore = {
    get: (key) => tx('readonly', (s) => s.get(key)),
    set: (key, val) => tx('readwrite', (s) => s.put(val, key)),
    del: (key) => tx('readwrite', (s) => s.delete(key)),
  };
})(window);
