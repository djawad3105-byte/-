import { SavedSignature, StoredDocument } from '../types/document';

const DB_NAME = 'mostanadati_studio_db';
const DB_VERSION = 1;
const STORE_DOCS = 'documents';
const STORE_SIGS = 'signatures';

function openDB(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_DOCS)) {
        const docStore = db.createObjectStore(STORE_DOCS, { keyPath: 'id' });
        docStore.createIndex('updatedAt', 'updatedAt', { unique: false });
      }
      if (!db.objectStoreNames.contains(STORE_SIGS)) {
        db.createObjectStore(STORE_SIGS, { keyPath: 'id' });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

export async function getAllDocuments(): Promise<StoredDocument[]> {
  try {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_DOCS, 'readonly');
      const store = tx.objectStore(STORE_DOCS);
      const req = store.getAll();
      req.onsuccess = () => {
        const docs = (req.result as StoredDocument[]) || [];
        docs.sort((a, b) => b.updatedAt - a.updatedAt);
        resolve(docs);
      };
      req.onerror = () => reject(req.error);
    });
  } catch {
    return [];
  }
}

export async function saveDocument(doc: StoredDocument): Promise<void> {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_DOCS, 'readwrite');
    tx.objectStore(STORE_DOCS).put(doc);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function deleteDocumentById(id: string): Promise<void> {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_DOCS, 'readwrite');
    tx.objectStore(STORE_DOCS).delete(id);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function getAllSignatures(): Promise<SavedSignature[]> {
  try {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_SIGS, 'readonly');
      const req = tx.objectStore(STORE_SIGS).getAll();
      req.onsuccess = () => {
        const sigs = (req.result as SavedSignature[]) || [];
        sigs.sort((a, b) => b.createdAt - a.createdAt);
        resolve(sigs);
      };
      req.onerror = () => reject(req.error);
    });
  } catch {
    return [];
  }
}

export async function saveSignatureItem(sig: SavedSignature): Promise<void> {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_SIGS, 'readwrite');
    tx.objectStore(STORE_SIGS).put(sig);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function deleteSignatureById(id: string): Promise<void> {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_SIGS, 'readwrite');
    tx.objectStore(STORE_SIGS).delete(id);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export function getSeedFlag(): boolean {
  try {
    return localStorage.getItem('mostanadati_seeded_v1') === 'true';
  } catch {
    return false;
  }
}

export function setSeedFlag(): void {
  try {
    localStorage.setItem('mostanadati_seeded_v1', 'true');
  } catch {
    // ignore storage errors
  }
}

export function getStoredTheme(): 'light' | 'dark' {
  try {
    const val = localStorage.getItem('mostanadati_theme');
    if (val === 'dark' || val === 'light') return val;
    return 'dark';
  } catch {
    return 'dark';
  }
}

export function setStoredTheme(theme: 'light' | 'dark'): void {
  try {
    localStorage.setItem('mostanadati_theme', theme);
  } catch {
    // ignore
  }
}
