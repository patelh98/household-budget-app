// The whole app state is one record in IndexedDB.
import { newState } from './model.js';

const open = () => new Promise((resolve, reject) => {
  const req = indexedDB.open('household-budget', 1);
  req.onupgradeneeded = () => req.result.createObjectStore('kv');
  req.onsuccess = () => resolve(req.result);
  req.onerror = () => reject(req.error);
});

let db;
export async function load() {
  db = await open();
  const saved = await new Promise((resolve, reject) => {
    const req = db.transaction('kv').objectStore('kv').get('state');
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
  return { ...newState(), ...saved };
}

export const save = state => new Promise((resolve, reject) => {
  const tx = db.transaction('kv', 'readwrite');
  tx.objectStore('kv').put(state, 'state');
  tx.oncomplete = () => resolve();
  tx.onerror = tx.onabort = () => reject(tx.error);
});
