import { openDB, type DBSchema, type IDBPDatabase } from 'idb';
import type { WorkbookData } from '../engine/workbook';
import type { SaveFormat } from '../io/formats';

export interface DocMeta {
  id: string;
  title: string;
  updatedAt: number;
  /** Archivo del disco asociado (solo en navegadores con File System Access). */
  handle?: FileSystemFileHandle;
  format?: SaveFormat;
  /** Hay cambios que no se guardaron en el archivo del disco. */
  unsaved?: boolean;
}

interface Schema extends DBSchema {
  docs: { key: string; value: DocMeta; indexes: { updatedAt: number } };
  docData: { key: string; value: { id: string; data: WorkbookData } };
  kv: { key: string; value: unknown };
}

let dbPromise: Promise<IDBPDatabase<Schema>> | null = null;

function db() {
  dbPromise ??= openDB<Schema>('webcalc', 1, {
    upgrade(d) {
      const docs = d.createObjectStore('docs', { keyPath: 'id' });
      docs.createIndex('updatedAt', 'updatedAt');
      d.createObjectStore('docData', { keyPath: 'id' });
      d.createObjectStore('kv');
    },
  });
  return dbPromise;
}

export const newDocId = () => `d${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;

export async function saveDoc(meta: DocMeta, data: WorkbookData): Promise<void> {
  const d = await db();
  const tx = d.transaction(['docs', 'docData'], 'readwrite');
  await Promise.all([tx.objectStore('docs').put(meta), tx.objectStore('docData').put({ id: meta.id, data }), tx.done]);
}

export async function updateDocMeta(meta: DocMeta): Promise<void> {
  await (await db()).put('docs', meta);
}

export async function loadDoc(id: string): Promise<{ meta: DocMeta; data: WorkbookData } | null> {
  const d = await db();
  const [meta, data] = await Promise.all([d.get('docs', id), d.get('docData', id)]);
  return meta && data ? { meta, data: data.data } : null;
}

export async function listDocs(): Promise<DocMeta[]> {
  const all = await (await db()).getAllFromIndex('docs', 'updatedAt');
  return all.reverse();
}

export async function deleteDoc(id: string): Promise<void> {
  const d = await db();
  const tx = d.transaction(['docs', 'docData'], 'readwrite');
  await Promise.all([tx.objectStore('docs').delete(id), tx.objectStore('docData').delete(id), tx.done]);
}

/** Conserva los `keep` documentos más recientes. */
export async function pruneDocs(keep = 30): Promise<void> {
  const docs = await listDocs();
  await Promise.all(docs.slice(keep).map((d) => deleteDoc(d.id)));
}

export async function getKv<T>(key: string): Promise<T | undefined> {
  return (await (await db()).get('kv', key)) as T | undefined;
}

export async function setKv(key: string, value: unknown): Promise<void> {
  await (await db()).put('kv', value, key);
}
