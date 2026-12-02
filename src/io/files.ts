import { OPEN_EXTENSIONS, SAVE_FORMATS, formatFromName, type SaveFormat } from './formats';

export interface OpenedFile {
  name: string;
  buffer: ArrayBuffer;
  handle?: FileSystemFileHandle;
}

export const hasFileSystemAccess = (): boolean => typeof window !== 'undefined' && typeof window.showOpenFilePicker === 'function';

const OPEN_TYPES: FilePickerAcceptType[] = [
  {
    description: 'Hojas de cálculo',
    accept: {
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx', '.xlsm'],
      'application/vnd.oasis.opendocument.spreadsheet': ['.ods', '.fods'],
      'application/vnd.ms-excel': ['.xls', '.xlsb'],
      'text/csv': ['.csv', '.tsv', '.txt'],
    },
  },
];

function isAbort(e: unknown): boolean {
  return e instanceof DOMException && e.name === 'AbortError';
}

function pickWithInput(): Promise<OpenedFile | null> {
  return new Promise((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = OPEN_EXTENSIONS.join(',');
    input.style.display = 'none';
    document.body.appendChild(input);
    input.addEventListener('change', async () => {
      const file = input.files?.[0];
      input.remove();
      resolve(file ? { name: file.name, buffer: await file.arrayBuffer() } : null);
    });
    input.addEventListener('cancel', () => {
      input.remove();
      resolve(null);
    });
    input.click();
  });
}

export async function openFileDialog(): Promise<OpenedFile | null> {
  if (!hasFileSystemAccess()) return pickWithInput();
  try {
    const [handle] = await window.showOpenFilePicker!({ types: OPEN_TYPES, id: 'webcalc-open' });
    return await readHandle(handle);
  } catch (e) {
    if (isAbort(e)) return null;
    throw e;
  }
}

export async function readHandle(handle: FileSystemFileHandle): Promise<OpenedFile> {
  const file = await handle.getFile();
  return { name: file.name, buffer: await file.arrayBuffer(), handle };
}

export async function ensurePermission(handle: FileSystemFileHandle, mode: 'read' | 'readwrite'): Promise<boolean> {
  if (!handle.queryPermission) return true;
  if ((await handle.queryPermission({ mode })) === 'granted') return true;
  return (await handle.requestPermission?.({ mode })) === 'granted';
}

export async function writeHandle(handle: FileSystemFileHandle, buffer: ArrayBuffer): Promise<void> {
  if (!(await ensurePermission(handle, 'readwrite'))) throw new Error('No hay permiso para escribir el archivo.');
  const writable = await handle.createWritable();
  await writable.write(buffer);
  await writable.close();
}

/** Pide al usuario dónde guardar. Devuelve el archivo elegido y su formato según la extensión. */
export async function saveAsDialog(
  suggestedName: string,
  preferred: SaveFormat,
): Promise<{ handle: FileSystemFileHandle; format: SaveFormat } | null> {
  const order: SaveFormat[] = [preferred, ...(['xlsx', 'ods', 'csv'] as SaveFormat[]).filter((f) => f !== preferred)];
  try {
    const handle = await window.showSaveFilePicker!({
      suggestedName,
      id: 'webcalc-save',
      excludeAcceptAllOption: true,
      types: order.map((f) => ({ description: SAVE_FORMATS[f].label, accept: { [SAVE_FORMATS[f].mime]: [SAVE_FORMATS[f].ext] } })),
    });
    return { handle, format: formatFromName(handle.name) ?? preferred };
  } catch (e) {
    if (isAbort(e)) return null;
    throw e;
  }
}

export function downloadFile(name: string, buffer: ArrayBuffer, mime: string) {
  const url = URL.createObjectURL(new Blob([buffer], { type: mime }));
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10_000);
}

export const baseName = (name: string): string => name.replace(/\.[^.]+$/, '');
