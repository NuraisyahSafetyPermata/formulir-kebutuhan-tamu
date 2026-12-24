/**
 * Persistent local storage using IndexedDB with automatic localStorage fallback.
 * Stores all scanned guest requirement forms & thumbnails locally in the browser.
 */
(function (global) {
  const FKT = (global.FKT = global.FKT || {});

  const DB_NAME = 'FKT_ZhiXing_DB';
  const DB_VERSION = 1;
  const STORE_NAME = 'forms';
  const LS_KEY = 'fkt_forms_fallback_v1';
  const SETTINGS_KEY = 'fkt_settings_v1';

  let dbInstance = null;
  let useLocalStorageFallback = false;

  function openDB() {
    if (useLocalStorageFallback) return Promise.resolve(null);
    if (dbInstance) return Promise.resolve(dbInstance);

    return new Promise(function (resolve) {
      if (!global.indexedDB) {
        useLocalStorageFallback = true;
        resolve(null);
        return;
      }
      try {
        const req = global.indexedDB.open(DB_NAME, DB_VERSION);
        req.onupgradeneeded = function (event) {
          const db = event.target.result;
          if (!db.objectStoreNames.contains(STORE_NAME)) {
            const store = db.createObjectStore(STORE_NAME, { keyPath: 'id' });
            store.createIndex('created_at', 'created_at', { unique: false });
          }
        };
        req.onsuccess = function (event) {
          dbInstance = event.target.result;
          resolve(dbInstance);
        };
        req.onerror = function () {
          useLocalStorageFallback = true;
          resolve(null);
        };
      } catch (e) {
        useLocalStorageFallback = true;
        resolve(null);
      }
    });
  }

  function lsReadAll() {
    try {
      const raw = global.localStorage.getItem(LS_KEY);
      if (!raw) return [];
      const arr = JSON.parse(raw);
      return Array.isArray(arr) ? arr : [];
    } catch (e) {
      return [];
    }
  }

  function lsWriteAll(records) {
    try {
      global.localStorage.setItem(LS_KEY, JSON.stringify(records));
    } catch (e) {
      // If quota exceeded due to thumbnails, strip thumbnails and retry
      const slim = records.map(function (r) {
        return Object.assign({}, r, { thumbnail_data_url: '' });
      });
      global.localStorage.setItem(LS_KEY, JSON.stringify(slim));
    }
  }

  FKT.DB = {
    getAll: async function () {
      const db = await openDB();
      if (!db) {
        return lsReadAll().sort(function (a, b) {
          return (b.created_at || '').localeCompare(a.created_at || '');
        });
      }
      return new Promise(function (resolve, reject) {
        const tx = db.transaction(STORE_NAME, 'readonly');
        const store = tx.objectStore(STORE_NAME);
        const req = store.getAll();
        req.onsuccess = function () {
          const list = (req.result || []).sort(function (a, b) {
            return (b.created_at || '').localeCompare(a.created_at || '');
          });
          resolve(list);
        };
        req.onerror = function () {
          reject(req.error);
        };
      });
    },

    save: async function (record) {
      const normalized = FKT.normalizeRecord(record, record);
      normalized.updated_at = new Date().toISOString();
      if (!normalized.created_at) normalized.created_at = normalized.updated_at;

      const db = await openDB();
      if (!db) {
        const all = lsReadAll();
        const idx = all.findIndex(function (r) {
          return r.id === normalized.id;
        });
        if (idx >= 0) all[idx] = normalized;
        else all.unshift(normalized);
        lsWriteAll(all);
        return normalized;
      }

      return new Promise(function (resolve, reject) {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        tx.objectStore(STORE_NAME).put(normalized);
        tx.oncomplete = function () {
          resolve(normalized);
        };
        tx.onerror = function () {
          reject(tx.error);
        };
      });
    },

    saveMany: async function (records) {
      const results = [];
      for (let i = 0; i < records.length; i++) {
        results.push(await this.save(records[i]));
      }
      return results;
    },

    delete: async function (id) {
      const db = await openDB();
      if (!db) {
        const all = lsReadAll().filter(function (r) {
          return r.id !== id;
        });
        lsWriteAll(all);
        return;
      }
      return new Promise(function (resolve, reject) {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        tx.objectStore(STORE_NAME).delete(id);
        tx.oncomplete = function () {
          resolve();
        };
        tx.onerror = function () {
          reject(tx.error);
        };
      });
    },

    deleteMany: async function (ids) {
      for (let i = 0; i < ids.length; i++) {
        await this.delete(ids[i]);
      }
    },

    clearAll: async function () {
      const db = await openDB();
      if (!db) {
        lsWriteAll([]);
        return;
      }
      return new Promise(function (resolve, reject) {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        tx.objectStore(STORE_NAME).clear();
        tx.oncomplete = function () {
          resolve();
        };
        tx.onerror = function () {
          reject(tx.error);
        };
      });
    },

    getSettings: function () {
      try {
        const raw = global.localStorage.getItem(SETTINGS_KEY);
        const parsed = raw ? JSON.parse(raw) : {};
        return {
          apiKey: parsed.apiKey || '',
          model: !parsed.model || /^gemini-(2\.|1\.)/.test(parsed.model) ? FKT.DEFAULT_MODEL : parsed.model,
          sheetsUrl: parsed.sheetsUrl || '',
          sheetsName: parsed.sheetsName || 'Kebutuhan Tamu',
          autoSyncSheets: parsed.autoSyncSheets !== false,
        };
      } catch (e) {
        return {
          apiKey: '',
          model: FKT.DEFAULT_MODEL,
          sheetsUrl: '',
          sheetsName: 'Kebutuhan Tamu',
          autoSyncSheets: true,
        };
      }
    },

    saveSettings: function (settings) {
      try {
        global.localStorage.setItem(
          SETTINGS_KEY,
          JSON.stringify({
            apiKey: (settings.apiKey || '').trim(),
            model: settings.model || FKT.DEFAULT_MODEL,
            sheetsUrl: (settings.sheetsUrl || '').trim(),
            sheetsName: (settings.sheetsName || 'Kebutuhan Tamu').trim(),
            autoSyncSheets: settings.autoSyncSheets !== false,
          })
        );
      } catch (e) {
        // ignore
      }
    },
  };
})(window);
