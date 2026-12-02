import { useCallback, useEffect, useRef, useState, useSyncExternalStore } from 'react';
import { isFullColumns, isFullRows, rangeCols, rangeRows } from './engine/address';
import { MAX_COLS, MAX_ROWS } from './engine/types';
import { Workbook } from './engine/workbook';
import { hasUnsavedChanges } from './engine/lifecycle';
import { ValidationError } from './engine/validation';
import { DuplicatesDialog, FilterDialog, SortDialog, ValidationAlert, ValidationDialog } from './ui/DataDialogs';
import { Grid, type GridHandle, type GridMenuRequest } from './grid/Grid';
import { SAVE_FORMATS, formatFromName, readWorkbookFile, writeWorkbookFile, type SaveFormat } from './io/formats';
import { baseName, downloadFile, hasFileSystemAccess, openFileDialog, readHandle, saveAsDialog, writeHandle, ensurePermission } from './io/files';
import {ChartsDialog,PivotDialog} from './ui/AnalyticsDialogs';
import {PrintDialog} from './ui/PrintDialog';
import { deleteDoc, listDocs, loadDoc, newDocId, pruneDocs, saveDoc, type DocMeta } from './storage/db';
import {
  AboutDialog,
  CondFormatDialog,
  ConfirmDialog,
  FindDialog,
  NamesDialog,
  PromptDialog,
  RecentDialog,
  SaveAsDialog,
  ShortcutsDialog,
} from './ui/Dialogs';
import { FormulaBar } from './ui/FormulaBar';
import { MenuList, Modal, sep, type MenuItem } from './ui/Menu';
import { MenuBar, type TopMenu } from './ui/MenuBar';
import { SheetTabs } from './ui/SheetTabs';
import { StatusBar } from './ui/StatusBar';
import { Toolbar } from './ui/Toolbar';
import { applyTheme, GRID_THEMES, loadTheme, type ThemeName } from './ui/theme';
import { isStandalone } from './ui/install';
import { InstallDialog } from './ui/InstallDialog';
import { InstallNotice } from './ui/InstallNotice';
import { useAutomaticUpdates } from './ui/useAutomaticUpdates';
import { consumeInstallPrompt, installCompleted, pendingInstallPrompt, type NativeInstallPrompt } from './ui/nativeInstall';
import { SHARE_ERRORS, takeSharedFiles } from './storage/shareInbox';
import { SharedFilesDialog } from './ui/SharedFilesDialog';

type DialogState =
  | { kind: 'prompt'; title: string; label: string; initial: string; hint?: string; onSubmit: (v: string) => void }
  | { kind: 'confirm'; title: string; message: string; confirmLabel: string; danger?: boolean; onConfirm: () => void }
  | { kind: 'saveAs' }
  | { kind: 'cond' }
  | { kind: 'names' }
  | { kind: 'recent'; docs: DocMeta[] }
  | { kind: 'find' }
  | { kind: 'shortcuts' }
  | { kind: 'about' }
  | { kind: 'install' }
  | { kind: 'sort' | 'validation' | 'duplicates' }
  | { kind: 'filter'; col: number }
  | { kind: 'invalid'; error: ValidationError }
  | { kind: 'discard'; answer: (discard: boolean) => void }
  | { kind: 'sharedFiles' }
  | { kind: 'charts'; create: boolean }
  | { kind: 'pivot' }
  | { kind: 'print'; all: boolean }
  | null;

interface Toast {
  id: number;
  text: string;
  kind: 'info' | 'error';
}

const noopSubscribe = () => () => undefined;
let toastSeq = 0;

export default function App() {
  const [wb, setWb] = useState<Workbook | null>(null);
  const [doc, setDoc] = useState<DocMeta | null>(null);
  const [diskVersion, setDiskVersion] = useState(0);
  const [zoom, setZoom] = useState(1);
  const [dialog, setDialog] = useState<DialogState>(null);
  const [ctxMenu, setCtxMenu] = useState<GridMenuRequest | null>(null);
  const [toasts, setToasts] = useState<Toast[]>([]);
  const [saveState, setSaveState] = useState('Planilla nueva');
  const [saving,setSaving]=useState(false);
  const [opening,setOpening]=useState(false);
  const [pickingFile,setPickingFile]=useState(false);
  const [sharedFiles,setSharedFiles]=useState<File[]>([]);
  const receivedShares=useRef(new Set<string>());
  const startup=useRef(false);
  const [installEvt, setInstallEvt] = useState<NativeInstallPrompt | null>(pendingInstallPrompt);
  const [installed, setInstalled] = useState(() => isStandalone() || installCompleted());
  const [dragOver, setDragOver] = useState(false);
  const [theme, setTheme] = useState<ThemeName>(loadTheme);
  const gridRef = useRef<GridHandle>(null);
  const wbRef = useRef<Workbook | null>(null);
  const docRef = useRef<DocMeta | null>(null);
  const diskRef = useRef(0);
  const savingRef=useRef(false);

  wbRef.current = wb;
  docRef.current = doc;
  diskRef.current = diskVersion;
  (window as unknown as { __zcalc?: Workbook | null }).__zcalc = wb;

  const version = useSyncExternalStore(wb?.subscribe ?? noopSubscribe, () => wb?.version ?? 0);

  const dirty=hasUnsavedChanges(wb,diskVersion);
  const {updateReady,restarting}=useAutomaticUpdates(!!wb && !dirty && !wb.edit && !saving && !opening && !pickingFile && !dialog);

  const notify = useCallback((text: string, kind: Toast['kind'] = 'info') => {
    const id = ++toastSeq;
    setToasts((t) => [...t.slice(-3), { id, text, kind }]);
    window.setTimeout(() => setToasts((t) => t.filter((x) => x.id !== id)), kind === 'error' ? 7000 : 4500);
  }, []);

  // No persistir borradores: cerrar/reabrir siempre inicia una planilla limpia.
  useEffect(() => {
    if(!dirty && !saving) return;
    const onUnload = (e: BeforeUnloadEvent) => {
      if (hasUnsavedChanges(wbRef.current,diskRef.current) || saving) {
        e.preventDefault();
        e.returnValue='';
      }
    };
    window.addEventListener('beforeunload', onUnload);
    return () => window.removeEventListener('beforeunload', onUnload);
  }, [dirty,saving]);

  // ---------- Cambiar de documento ----------

  const switchTo = useCallback(
    async (next: Workbook, meta: DocMeta, disk: number, persist: boolean) => {
      if(savingRef.current) { next.destroy(); notify('Esperá a que termine de guardarse el archivo.'); return false; }
      if(hasUnsavedChanges(wbRef.current,diskRef.current)) {
        const discard=await new Promise<boolean>(answer=>setDialog({kind:'discard',answer}));
        if(!discard) { next.destroy(); return false; }
      }
      const old = wbRef.current;
      wbRef.current = next;
      docRef.current = meta;
      diskRef.current = disk;
      setWb(next);
      setDoc(meta);
      setDiskVersion(disk);
      setSaveState(meta.format ? 'Archivo abierto' : 'Planilla nueva');
      if (persist) {
        await saveDoc(meta, next.toData()).catch(console.error);
        void pruneDocs().catch(console.error);
      }
      if (old && old !== next) window.setTimeout(() => old.destroy(), 1000);
      window.setTimeout(() => gridRef.current?.focus(), 0);
      return true;
    },
    [notify],
  );

  const newDocument = useCallback(async () => {
    const meta: DocMeta = { id: newDocId(), title: 'Libro sin título', updatedAt: Date.now() };
    await switchTo(Workbook.empty(), meta, 0, false);
  }, [switchTo]);

  const openBuffer = useCallback(
    async (name: string, buffer: ArrayBuffer, handle?: FileSystemFileHandle) => {
      setOpening(true);
      setSaveState(`Abriendo ${name}…`);
      try {
        const data = await readWorkbookFile(name, buffer);
        const next = Workbook.fromData(data);
        const fmt = formatFromName(name);
        const meta: DocMeta = { id: newDocId(), title: baseName(name), updatedAt: Date.now(), handle: fmt ? handle : undefined, format: fmt ?? undefined };
        const opened=await switchTo(next, meta, 0, true);
        if(!opened) return false;
        for(const warning of data.warnings ?? []) notify(warning);
        if (!fmt) notify('Archivo importado. Al guardar se creará un archivo nuevo (.xlsx, .ods o .csv).');
        return true;
      } catch (e) {
        console.error(e);
        setSaveState('');
        notify(`No se pudo abrir "${name}": ${(e as Error).message}`, 'error');
        return false;
      } finally {setOpening(false);}
    },
    [switchTo, notify],
  );

  const receiveShare=useCallback(async(target:string)=>{
    const url=new URL(target,window.location.href);
    const base=new URL(import.meta.env.BASE_URL,window.location.origin);
    if(url.origin!==base.origin || url.pathname!==base.pathname) return;
    const id=url.searchParams.get('share');
    const error=url.searchParams.get('share-error');
    if(!id && !error) return;
    const key=id ?? `error:${error}`;
    if(receivedShares.current.has(key)) return;
    receivedShares.current.add(key);
    const current=new URL(window.location.href);
    if(current.searchParams.get('share')===id || current.searchParams.get('share-error')===error) {
      current.searchParams.delete('share');
      current.searchParams.delete('share-error');
      history.replaceState(history.state,'',current);
    }
    if(error) {notify(SHARE_ERRORS[error] ?? SHARE_ERRORS.storage,'error');return;}
    setOpening(true);
    try {
      const files=await takeSharedFiles(id!);
      if(!files?.length) {notify(SHARE_ERRORS.expired,'error');return;}
      // No restaurar el último libro: este envío es una solicitud explícita del usuario.
      if(files.length===1 && !hasUnsavedChanges(wbRef.current,diskRef.current) && !savingRef.current) {
        const file=files[0];
        if(await openBuffer(file.name,await file.arrayBuffer())) return;
      }
      setSharedFiles(previous=>[...previous,...files]);
      setDialog({kind:'sharedFiles'});
    } catch {notify(SHARE_ERRORS.storage,'error');}
    finally {setOpening(false);}
  },[notify,openBuffer]);

  const openHandle = useCallback(
    async (handle: FileSystemFileHandle) => {
      try {
        if (!(await ensurePermission(handle, 'read'))) return;
        const f = await readHandle(handle);
        await openBuffer(f.name, f.buffer, f.handle);
      } catch (e) {
        notify(`No se pudo abrir el archivo: ${(e as Error).message}`, 'error');
      }
    },
    [openBuffer, notify],
  );

  // Arranque limpio. Solo se abre un archivo si el sistema lo entrega expresamente.
  useEffect(() => {
    if(startup.current) return;
    startup.current=true;
    (async () => {
      setOpening(true);
      await newDocument();
      await receiveShare(window.location.href);
      setOpening(false);
      window.launchQueue?.setConsumer((params) => {
        const h = params.files[0];
        if (h) void openHandle(h);
        else if(params.targetURL) void receiveShare(params.targetURL);
      });
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Instalación como aplicación
  useEffect(() => {
    const onPrompt = (e: Event) => {
      e.preventDefault();
      setInstallEvt(e as NativeInstallPrompt);
    };
    const onInstalled = () => {
      setInstallEvt(null);
      setInstalled(true);
      notify('ZCalc quedó instalada como aplicación.');
    };
    window.addEventListener('beforeinstallprompt', onPrompt);
    window.addEventListener('appinstalled', onInstalled);
    // Cubre también un evento que llegue entre el primer render y este efecto.
    setInstallEvt(pendingInstallPrompt());
    if(installCompleted()) setInstalled(true);
    const modes = [window.matchMedia('(display-mode: standalone)'), window.matchMedia('(display-mode: window-controls-overlay)')];
    const onModeChange = () => setInstalled(isStandalone());
    modes.forEach(mode => mode.addEventListener('change', onModeChange));
    return () => {
      window.removeEventListener('beforeinstallprompt', onPrompt);
      window.removeEventListener('appinstalled', onInstalled);
      modes.forEach(mode => mode.removeEventListener('change', onModeChange));
    };
  }, [notify]);

  useEffect(() => applyTheme(theme), [theme]);
  const toggleTheme = useCallback(() => {
    setTheme((t) => (t === 'dark' ? 'light' : 'dark'));
    window.setTimeout(() => gridRef.current?.focus(), 0);
  }, []);

  useEffect(() => {
    if (doc) document.title = `${dirty ? '• ' : ''}${doc.title} — ZCalc`;
  }, [doc, dirty]);

  // ---------- Guardar ----------

  const warnFormat = useCallback(
    (format: SaveFormat) => {
      const w = wbRef.current!;
      if (format === 'csv' && w.sheets.length > 1) notify(`El CSV contiene solo la hoja activa ("${w.meta.name}").`);
      if (format === 'ods') notify('En .ods se guardan datos, fórmulas, formatos de número, combinaciones y tamaños. Colores, fuentes y bordes se conservan solo en .xlsx.');
      if(format!=='xlsx' && w.sheets.some(s=>s.charts.length || s.pivot))
        notify('Los gráficos y la configuración de tablas dinámicas se conservan solo en .xlsx. En otros formatos se guardan las celdas de resultados.');
    },
    [notify],
  );

  const writeTo = useCallback(
    async (handle: FileSystemFileHandle, format: SaveFormat) => {
      if(savingRef.current) return;
      const w = wbRef.current!;
      if (w.edit) w.commitEdit('none');
      const v = w.docVersion;
      const meta: DocMeta = { ...docRef.current!, handle, format, title: baseName(handle.name), updatedAt: Date.now(), unsaved: false };
      const snapshot=w.toData();
      savingRef.current=true;
      setSaving(true);
      try {
        setSaveState('Guardando…');
        const buf = await writeWorkbookFile(w, format);
        await writeHandle(handle, buf);
        await saveDoc(meta,snapshot).catch(()=>notify('Archivo guardado. No se pudo actualizar la lista de recientes.','error'));
        diskRef.current = v;
        setDiskVersion(v);
        docRef.current = meta;
        setDoc(meta);
        setSaveState(`Guardado en ${handle.name}`);
        warnFormat(format);
      } finally { savingRef.current=false; setSaving(false); }
    },
    [warnFormat,notify],
  );

  const saveAs = useCallback(async () => {
    const d = docRef.current!;
    const format = d.format ?? 'xlsx';
    if (!hasFileSystemAccess() || typeof window.showSaveFilePicker!=='function') {
      setDialog({ kind: 'saveAs' });
      return;
    }
    setPickingFile(true);
    try {
      const r = await saveAsDialog(`${d.title}${SAVE_FORMATS[format].ext}`, format);
      if (r) await writeTo(r.handle, r.format);
    } catch (e) {
      setSaveState('');
      notify(`No se pudo guardar: ${(e as Error).message}`, 'error');
    } finally {setPickingFile(false);}
  }, [writeTo, notify]);

  const save = useCallback(async () => {
    const d = docRef.current!;
    if (d.handle && d.format) {
      try {
        await writeTo(d.handle, d.format);
      } catch (e) {
        setSaveState('');
        notify(`No se pudo guardar: ${(e as Error).message}`, 'error');
      }
    } else await saveAs();
  }, [writeTo, saveAs, notify]);

  const downloadAs = useCallback(
    async (name: string, format: SaveFormat) => {
      if(savingRef.current) return;
      const w = wbRef.current!;
      try {
        if (w.edit) w.commitEdit('none');
        const v=w.docVersion;
        const snapshot=w.toData();
        const file = name.toLowerCase().endsWith(SAVE_FORMATS[format].ext) ? name : `${name}${SAVE_FORMATS[format].ext}`;
        const meta: DocMeta = { ...docRef.current!, handle:undefined, title: baseName(file), format, updatedAt: Date.now(), unsaved: false };
        savingRef.current=true;
        setSaving(true);
        setSaveState('Preparando descarga…');
        const buf = await writeWorkbookFile(w, format);
        downloadFile(file, buf, SAVE_FORMATS[format].mime);
        await saveDoc(meta,snapshot).catch(()=>notify('Descarga preparada. No se pudo actualizar la lista de recientes.','error'));
        diskRef.current = v;
        setDiskVersion(v);
        docRef.current = meta;
        setDoc(meta);
        setSaveState(`Descargado ${file}`);
        warnFormat(format);
      } catch(error) {
        if(error instanceof ValidationError) setDialog({kind:'invalid',error});
        else notify(`No se pudo guardar: ${(error as Error).message}`,'error');
        setSaveState('Sin guardar');
      } finally { savingRef.current=false; setSaving(false); }
    },
    [warnFormat,notify],
  );

  // ---------- Acciones ----------

  const act = useCallback(
    (fn: () => void) => {
      const w = wbRef.current;
      if (!w) return;
      try {
        if (w.edit) w.commitEdit('none');
        fn();
      } catch (e) {
        if (e instanceof ValidationError) setDialog({ kind: 'invalid', error: e });
        else notify((e as Error).message, 'error');
      }
      gridRef.current?.focus();
    },
    [notify],
  );

  const run = useCallback(
    (cmd: string) => {
      const w = wbRef.current;
      if (!w) return;
      const sel = w.selection.range;
      const rowsSel = isFullColumns(sel) ? 1 : Math.min(rangeRows(sel), 10_000);
      const colsSel = isFullRows(sel) ? 1 : Math.min(rangeCols(sel), 1_000);
      const askDeleteSheet = (index: number) =>
        setDialog({
          kind: 'confirm',
          title: 'Eliminar hoja',
          message: `¿Eliminar la hoja "${w.sheets[index].name}"? Podés deshacerlo con Ctrl+Z.`,
          confirmLabel: 'Eliminar',
          danger: true,
          onConfirm: () => act(() => w.removeSheet(index)),
        });
      switch (cmd) {
        case 'new':
          void newDocument();
          break;
        case 'open':
          void (async () => {
            setPickingFile(true);
            try {
              const f = await openFileDialog();
              if (f) await openBuffer(f.name, f.buffer, f.handle);
            } catch (e) {
              notify((e as Error).message, 'error');
            } finally {setPickingFile(false);}
          })();
          break;
        case 'recent':
          void listDocs().then(docs=>setDialog({kind:'recent',docs}));
          break;
        case 'sharedFiles':
          setDialog({kind:'sharedFiles'});
          break;
        case 'save':
          void save();
          break;
        case 'saveAs':
          void saveAs();
          break;
        case 'print':
        case 'printAll':
          act(() => setDialog({kind:'print',all:cmd==='printAll'}));
          break;
        case 'chart':
        case 'charts':
          act(()=>setDialog({kind:'charts',create:cmd==='chart'}));
          break;
        case 'pivot':
          act(()=>setDialog({kind:'pivot'}));
          break;
        case 'refreshPivot':
          setDialog({kind:'confirm',title:'Actualizar tabla dinámica',
            message:'Se reemplazarán las celdas y el formato de esta hoja de resumen con los datos actuales del origen. Podés deshacerlo.',
            confirmLabel:'Actualizar resumen',onConfirm:()=>act(()=>{w.refreshPivot();notify('Tabla dinámica actualizada.');})});
          break;
        case 'undo':
          act(() => w.undo());
          break;
        case 'redo':
          act(() => w.redo());
          break;
        case 'cut':
        case 'copy':
          act(() => {
            const { text, html } = w.copy(cmd === 'cut');
            const item = typeof ClipboardItem !== 'undefined'
              ? new ClipboardItem({ 'text/plain': new Blob([text], { type: 'text/plain' }), 'text/html': new Blob([html], { type: 'text/html' }) })
              : null;
            (item ? navigator.clipboard.write([item]) : navigator.clipboard.writeText(text)).catch(() =>
              notify('El navegador no permitió acceder al portapapeles; usá Ctrl+C.', 'error'),
            );
          });
          break;
        case 'paste':
        case 'pasteValues':
          navigator.clipboard
            .readText()
            .then((t) => act(() => w.paste(t, cmd === 'pasteValues')))
            .catch(() => notify('El navegador no permitió leer el portapapeles; usá Ctrl+V.', 'error'));
          break;
        case 'clearContents':
          act(() => w.clearContents());
          break;
        case 'clearFormats':
          act(() => w.clearFormats());
          break;
        case 'clearAll':
          act(() => w.clearAll());
          break;
        case 'fillDown':
          act(() => w.fillDown());
          break;
        case 'fillRight':
          act(() => w.fillRight());
          break;
        case 'find':
          setDialog({ kind: 'find' });
          break;
        case 'sort':
        case 'validation':
        case 'duplicates':
          act(() => setDialog({ kind: cmd }));
          break;
        case 'filter':
          act(() => w.toggleFilter());
          break;
        case 'clearFilters':
          act(() => w.clearFilterCriteria());
          break;
        case 'reapplyFilter':
          act(() => w.reapplyFilter());
          break;
        case 'hideRows':
        case 'showRows':
        case 'hideCols':
        case 'showCols': {
          const rows = cmd.endsWith('Rows');
          act(() => w.setHidden(rows ? 'row' : 'col', rows ? sel.r1 : sel.c1, rows ? sel.r2 : sel.c2, cmd.startsWith('hide')));
          break;
        }
        case 'insertRowsAbove':
          act(() => w.insert('row', sel.r1, rowsSel));
          break;
        case 'insertRowsBelow':
          act(() => w.insert('row', Math.min(MAX_ROWS - 1, sel.r2 + 1), rowsSel));
          break;
        case 'insertColsLeft':
          act(() => w.insert('col', sel.c1, colsSel));
          break;
        case 'insertColsRight':
          act(() => w.insert('col', Math.min(MAX_COLS - 1, sel.c2 + 1), colsSel));
          break;
        case 'deleteRows':
          act(() => w.remove('row', sel.r1, isFullColumns(sel) ? MAX_ROWS : rangeRows(sel)));
          break;
        case 'deleteCols':
          act(() => w.remove('col', sel.c1, isFullRows(sel) ? MAX_COLS : rangeCols(sel)));
          break;
        case 'insertSheet':
          act(() => w.addSheet());
          break;
        case 'duplicateSheet':
          act(() => w.duplicateSheet());
          break;
        case 'deleteSheet':
          askDeleteSheet(w.active);
          break;
        case 'renameSheet':
          setDialog({ kind: 'prompt', title: 'Cambiar nombre de hoja', label: 'Nombre', initial: w.meta.name, onSubmit: (v) => act(() => w.renameSheet(w.active, v)) });
          break;
        case 'merge':
          if (w.mergeLosesData()) {
            setDialog({
              kind: 'confirm',
              title: 'Combinar celdas',
              message: 'Al combinar se conserva solo el valor de la celda superior izquierda; los demás se descartan.',
              confirmLabel: 'Combinar',
              onConfirm: () => act(() => w.mergeCells()),
            });
          } else act(() => w.mergeCells());
          break;
        case 'unmerge':
          act(() => w.unmergeCells());
          break;
        case 'freeze': {
          const { row, col } = w.selection.active;
          if (row === 0 && col === 0) notify('Seleccioná la celda debajo y a la derecha de lo que querés inmovilizar.');
          else act(() => w.setFreeze(row, col));
          break;
        }
        case 'freezeTopRow':
          act(() => w.setFreeze(1, 0));
          break;
        case 'freezeFirstCol':
          act(() => w.setFreeze(0, 1));
          break;
        case 'unfreeze':
          act(() => w.setFreeze(0, 0));
          break;
        case 'condFormat':
          setDialog({ kind: 'cond' });
          break;
        case 'names':
          setDialog({ kind: 'names' });
          break;
        case 'colWidth':
        case 'rowHeight': {
          const isCol = cmd === 'colWidth';
          const cur = isCol ? (w.meta.colWidths.get(sel.c1) ?? 90) : (w.meta.rowHeights.get(sel.r1) ?? 22);
          setDialog({
            kind: 'prompt',
            title: isCol ? 'Ancho de columna' : 'Alto de fila',
            label: 'Tamaño en píxeles',
            initial: String(cur),
            onSubmit: (v) => {
              const n = Number(v.replace(',', '.'));
              if (!Number.isFinite(n) || n <= 0 || n > 2000) {
                notify('Ingresá un número entre 1 y 2000.', 'error');
                return;
              }
              const idx: number[] = [];
              const [a, b] = isCol ? [sel.c1, isFullRows(sel) ? Math.max(sel.c1, w.usedSize().cols - 1) : sel.c2] : [sel.r1, isFullColumns(sel) ? Math.max(sel.r1, w.usedSize().rows - 1) : sel.r2];
              for (let i = a; i <= b; i++) idx.push(i);
              act(() => w.setSizes(isCol ? 'col' : 'row', idx, n));
            },
          });
          break;
        }
        case 'autofitCols':
        case 'autofitRows': {
          const isCol = cmd === 'autofitCols';
          const used = w.usedSize();
          const [a, b] = isCol ? [sel.c1, Math.min(sel.c2, Math.max(sel.c1, used.cols - 1))] : [sel.r1, Math.min(sel.r2, Math.max(sel.r1, used.rows - 1))];
          const idx: number[] = [];
          for (let i = a; i <= b; i++) idx.push(i);
          act(() => gridRef.current?.autofit(isCol ? 'col' : 'row', idx));
          break;
        }
        case 'toggleGrid':
          act(() => w.toggleGrid());
          break;
        case 'zoomIn':
          setZoom((z) => Math.min(2, Math.round((z + 0.1) * 10) / 10));
          break;
        case 'zoomOut':
          setZoom((z) => Math.max(0.5, Math.round((z - 0.1) * 10) / 10));
          break;
        case 'zoomReset':
          setZoom(1);
          break;
        case 'autoSum':
          act(() => {
            const f = w.autoSum();
            if (f) w.beginEdit({ text: f, mode: 'enter', caret: f.endsWith('()') ? f.length - 1 : f.length });
          });
          break;
        case 'customFormat':
          setDialog({
            kind: 'prompt',
            title: 'Formato de número personalizado',
            label: 'Código de formato',
            initial: w.styleAt(w.selection.active.row, w.selection.active.col).numFmt ?? 'General',
            hint: 'Ejemplos: 0.000 · #,##0 · "$"#,##0.00;[Red]-"$"#,##0.00 · dd/mm/yyyy hh:mm · 0.0%',
            onSubmit: (v) => act(() => w.setNumFmt(v.trim() || 'General')),
          });
          break;
        case 'goto':
          setDialog({
            kind: 'prompt',
            title: 'Ir a',
            label: 'Referencia o nombre',
            initial: '',
            hint: 'Por ejemplo B20, Hoja2!A1:C10 o un nombre definido.',
            onSubmit: (v) =>
              act(() => {
                const r = w.parseRefWithSheet(v);
                if (!r) throw new Error('Referencia no válida.');
                w.setActiveSheet(r.sheet);
                w.selectRange(r.range);
              }),
          });
          break;
        case 'shortcuts':
          setDialog({ kind: 'shortcuts' });
          break;
        case 'about':
          setDialog({ kind: 'about' });
          break;
        case 'install': {
          const event=pendingInstallPrompt() ?? installEvt;
          if (event) {
            consumeInstallPrompt(event);
            setInstallEvt(null);
            setDialog(null);
            const failed=() => {
              notify('No se pudo abrir el instalador del navegador. Podés seguir los pasos indicados.', 'error');
              setDialog({ kind: 'install' });
            };
            // Sin await previo: conservar la activación del toque/clic del usuario.
            try { void event.prompt().catch(failed); } catch { failed(); }
          } else setDialog({ kind: 'install' });
          break;
        }
        case 'bold':
        case 'italic':
        case 'underline':
        case 'strike':
        case 'wrap':
          act(() => w.toggleStyle(cmd));
          break;
        case 'nextSheet':
          act(() => w.setActiveSheet(Math.min(w.sheets.length - 1, w.active + 1)));
          break;
        case 'prevSheet':
          act(() => w.setActiveSheet(Math.max(0, w.active - 1)));
          break;
      }
    },
    [act, newDocument, openBuffer, notify, save, saveAs, installEvt],
  );

  // ---------- Atajos ----------

  const onShortcut = useCallback(
    (e: KeyboardEvent | React.KeyboardEvent): boolean => {
      const ctrl = e.ctrlKey || e.metaKey;
      const k = e.key.toLowerCase();
      if(!ctrl && !e.altKey && e.key==='F11') {run(e.shiftKey?'insertSheet':'charts');return true;}
      if(!ctrl && e.altKey && e.key==='F1') {run('chart');return true;}
      if (e.altKey && !ctrl && (e.key === '=' || e.code === 'Equal')) {
        run('autoSum');
        return true;
      }
      if (!ctrl || e.altKey) return false;
      if (e.shiftKey && k === 'l') { run('filter'); return true; }
      const map: Record<string, string> = {
        s: e.shiftKey ? 'saveAs' : 'save',
        o: 'open',
        p: 'print',
        f: 'find',
        h: 'find',
        g: 'goto',
        z: e.shiftKey ? 'redo' : 'undo',
        y: 'redo',
        b: 'bold',
        i: 'italic',
        u: 'underline',
        '5': 'strike',
        '1': 'customFormat',
        pagedown: 'nextSheet',
        pageup: 'prevSheet',
      };
      const cmd = map[k];
      if (!cmd) return false;
      run(cmd);
      return true;
    },
    [run],
  );

  // Atajos de archivo también fuera de la grilla (por ejemplo, desde la barra de fórmulas).
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.defaultPrevented) return;
      const ctrl = e.ctrlKey || e.metaKey;
      const k = e.key.toLowerCase();
      if (ctrl && !e.altKey && ['s', 'o', 'p'].includes(k)) {
        e.preventDefault();
        run(k === 's' ? (e.shiftKey ? 'saveAs' : 'save') : k === 'o' ? 'open' : 'print');
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [run]);

  // Arrastrar y soltar archivos
  const onDrop = async (e: React.DragEvent) => {
    e.preventDefault();
    setDragOver(false);
    const item = e.dataTransfer.items?.[0] as (DataTransferItem & { getAsFileSystemHandle?: () => Promise<FileSystemHandle | null> }) | undefined;
    if (item?.getAsFileSystemHandle) {
      const h = await item.getAsFileSystemHandle();
      if (h && h.kind === 'file') {
        await openHandle(h as FileSystemFileHandle);
        return;
      }
    }
    const file = e.dataTransfer.files?.[0];
    if (file) await openBuffer(file.name, await file.arrayBuffer());
  };

  if (!wb || !doc) {
    return (
      <div className="loading" role="status">
        Cargando ZCalc…
      </div>
    );
  }

  // ---------- Menús ----------

  const menus: TopMenu[] = [
    {
      label: 'Archivo',
      items: [
        { label: 'Nuevo', onSelect: () => run('new') },
        { label: 'Abrir…', shortcut: 'Ctrl+O', onSelect: () => run('open') },
        { label: 'Recientes…', onSelect: () => run('recent') },
        ...(sharedFiles.length ? [{label:`Archivos compartidos (${sharedFiles.length})…`,onSelect:()=>run('sharedFiles')}] : []),
        sep,
        { label: 'Guardar', shortcut: 'Ctrl+S', onSelect: () => run('save') },
        { label: 'Guardar como…', shortcut: 'Ctrl+Mayús+S', onSelect: () => run('saveAs') },
        sep,
        { label: 'Imprimir / Exportar PDF (hoja activa)…', shortcut: 'Ctrl+P', onSelect: () => run('print') },
        { label: 'Imprimir / Exportar PDF (todas las hojas)…', onSelect: () => run('printAll') },
        ...(!installed ? [sep, { label: 'Instalar ZCalc como aplicación', onSelect: () => run('install') }] : []),
      ],
    },
    {
      label: 'Editar',
      items: [
        { label: wb.undoLabel ? `Deshacer: ${wb.undoLabel}` : 'Deshacer', shortcut: 'Ctrl+Z', disabled: !wb.canUndo, onSelect: () => run('undo') },
        { label: wb.redoLabel ? `Rehacer: ${wb.redoLabel}` : 'Rehacer', shortcut: 'Ctrl+Y', disabled: !wb.canRedo, onSelect: () => run('redo') },
        sep,
        { label: 'Cortar', shortcut: 'Ctrl+X', onSelect: () => run('cut') },
        { label: 'Copiar', shortcut: 'Ctrl+C', onSelect: () => run('copy') },
        { label: 'Pegar', shortcut: 'Ctrl+V', onSelect: () => run('paste') },
        { label: 'Pegar solo valores', onSelect: () => run('pasteValues') },
        sep,
        { label: 'Rellenar hacia abajo', shortcut: 'Ctrl+D', onSelect: () => run('fillDown') },
        { label: 'Rellenar a la derecha', shortcut: 'Ctrl+R', onSelect: () => run('fillRight') },
        {
          label: 'Borrar',
          submenu: [
            { label: 'Contenido', shortcut: 'Supr', onSelect: () => run('clearContents') },
            { label: 'Formato', onSelect: () => run('clearFormats') },
            { label: 'Todo', onSelect: () => run('clearAll') },
          ],
        },
        sep,
        { label: 'Buscar y reemplazar…', shortcut: 'Ctrl+F', onSelect: () => run('find') },
        { label: 'Ir a…', shortcut: 'Ctrl+G', onSelect: () => run('goto') },
      ],
    },
    {
      label: 'Ver',
      items: [
        { label: 'Inmovilizar en la celda activa', onSelect: () => run('freeze') },
        { label: 'Inmovilizar fila superior', onSelect: () => run('freezeTopRow') },
        { label: 'Inmovilizar primera columna', onSelect: () => run('freezeFirstCol') },
        { label: 'Movilizar paneles', disabled: !wb.meta.freeze.rows && !wb.meta.freeze.cols, onSelect: () => run('unfreeze') },
        sep,
        { label: 'Líneas de cuadrícula', checked: wb.meta.showGrid, onSelect: () => run('toggleGrid') },
        { label: 'Modo oscuro', checked: theme === 'dark', onSelect: toggleTheme },
        sep,
        { label: 'Acercar', onSelect: () => run('zoomIn') },
        { label: 'Alejar', onSelect: () => run('zoomOut') },
        { label: 'Zoom 100%', onSelect: () => run('zoomReset') },
      ],
    },
    {
      label: 'Insertar',
      items: [
        { label: 'Filas arriba', onSelect: () => run('insertRowsAbove') },
        { label: 'Filas abajo', onSelect: () => run('insertRowsBelow') },
        { label: 'Columnas a la izquierda', onSelect: () => run('insertColsLeft') },
        { label: 'Columnas a la derecha', onSelect: () => run('insertColsRight') },
        sep,
        { label: 'Hoja nueva', onSelect: () => run('insertSheet') },
        { label: 'Autosuma', shortcut: 'Alt+=', onSelect: () => run('autoSum') },
        { label: 'Nombre definido…', onSelect: () => run('names') },
        sep,
        { label: 'Gráfico…', shortcut:'Alt+F1', onSelect:()=>run('chart') },
        { label: 'Ver gráficos de la hoja…', shortcut:'F11', onSelect:()=>run('charts') },
        { label: 'Tabla dinámica…', onSelect:()=>run('pivot') },
      ],
    },
    {
      label: 'Formato',
      items: [
        { label: 'Negrita', shortcut: 'Ctrl+B', onSelect: () => run('bold') },
        { label: 'Cursiva', shortcut: 'Ctrl+I', onSelect: () => run('italic') },
        { label: 'Subrayado', shortcut: 'Ctrl+U', onSelect: () => run('underline') },
        { label: 'Tachado', shortcut: 'Ctrl+5', onSelect: () => run('strike') },
        { label: 'Ajustar texto', onSelect: () => run('wrap') },
        sep,
        { label: 'Combinar celdas', onSelect: () => run('merge') },
        { label: 'Separar celdas', disabled: !wb.canUnmerge(), onSelect: () => run('unmerge') },
        sep,
        { label: 'Formato de número personalizado…', onSelect: () => run('customFormat') },
        { label: 'Formato condicional…', onSelect: () => run('condFormat') },
        sep,
        { label: 'Ancho de columna…', onSelect: () => run('colWidth') },
        { label: 'Autoajustar ancho de columna', onSelect: () => run('autofitCols') },
        { label: 'Alto de fila…', onSelect: () => run('rowHeight') },
        { label: 'Autoajustar alto de fila', onSelect: () => run('autofitRows') },
        sep,
        { label: 'Borrar formato', onSelect: () => run('clearFormats') },
      ],
    },
    {
      label: 'Datos',
      items: [
        {label:wb.meta.pivot?'Editar tabla dinámica…':'Crear tabla dinámica…',onSelect:()=>run('pivot')},
        {label:'Actualizar tabla dinámica',disabled:!wb.meta.pivot,onSelect:()=>run('refreshPivot')},
        sep,
        { label: 'Ordenar…', onSelect: () => run('sort') },
        { label: 'Filtro', checked: !!wb.meta.filter, onSelect: () => run('filter') },
        { label: 'Borrar filtros', disabled: !wb.meta.filter, onSelect: () => run('clearFilters') },
        { label: 'Volver a aplicar filtro', disabled: !wb.meta.filter, onSelect: () => run('reapplyFilter') },
        sep,
        { label: 'Validación de datos…', onSelect: () => run('validation') },
        { label: 'Quitar duplicados…', onSelect: () => run('duplicates') },
        sep,
        { label: 'Ocultar filas', onSelect: () => run('hideRows') },
        { label: 'Mostrar filas seleccionadas', onSelect: () => run('showRows') },
        { label: 'Ocultar columnas', onSelect: () => run('hideCols') },
        { label: 'Mostrar columnas seleccionadas', onSelect: () => run('showCols') },
      ],
    },
    {
      label: 'Hoja',
      items: [
        { label: 'Insertar hoja', onSelect: () => run('insertSheet') },
        { label: 'Duplicar hoja', onSelect: () => run('duplicateSheet') },
        { label: 'Cambiar nombre…', onSelect: () => run('renameSheet') },
        { label: 'Eliminar hoja', disabled: wb.sheets.length <= 1, onSelect: () => run('deleteSheet') },
        sep,
        { label: 'Eliminar filas', onSelect: () => run('deleteRows') },
        { label: 'Eliminar columnas', onSelect: () => run('deleteCols') },
      ],
    },
    {
      label: 'Ayuda',
      items: [
        { label: 'Atajos de teclado', onSelect: () => run('shortcuts') },
        { label: 'Acerca de ZCalc', onSelect: () => run('about') },
      ],
    },
  ];

  const contextItems = (kind: GridMenuRequest['kind']): MenuItem[] => {
    const common: MenuItem[] = [
      { label: 'Cortar', shortcut: 'Ctrl+X', onSelect: () => run('cut') },
      { label: 'Copiar', shortcut: 'Ctrl+C', onSelect: () => run('copy') },
      { label: 'Pegar', shortcut: 'Ctrl+V', onSelect: () => run('paste') },
      { label: 'Pegar solo valores', onSelect: () => run('pasteValues') },
      sep,
    ];
    if (kind === 'col') {
      return [
        ...common,
        { label: 'Insertar columnas a la izquierda', onSelect: () => run('insertColsLeft') },
        { label: 'Insertar columnas a la derecha', onSelect: () => run('insertColsRight') },
        { label: 'Eliminar columnas', onSelect: () => run('deleteCols') },
        { label: 'Borrar contenido', onSelect: () => run('clearContents') },
        sep,
        { label: 'Ancho de columna…', onSelect: () => run('colWidth') },
        { label: 'Autoajustar ancho', onSelect: () => run('autofitCols') },
      ];
    }
    if (kind === 'row') {
      return [
        ...common,
        { label: 'Insertar filas arriba', onSelect: () => run('insertRowsAbove') },
        { label: 'Insertar filas abajo', onSelect: () => run('insertRowsBelow') },
        { label: 'Eliminar filas', onSelect: () => run('deleteRows') },
        { label: 'Borrar contenido', onSelect: () => run('clearContents') },
        sep,
        { label: 'Alto de fila…', onSelect: () => run('rowHeight') },
        { label: 'Autoajustar alto', onSelect: () => run('autofitRows') },
      ];
    }
    return [
      ...common,
      { label: 'Insertar filas arriba', onSelect: () => run('insertRowsAbove') },
      { label: 'Insertar columnas a la izquierda', onSelect: () => run('insertColsLeft') },
      { label: 'Eliminar filas', onSelect: () => run('deleteRows') },
      { label: 'Eliminar columnas', onSelect: () => run('deleteCols') },
      sep,
      { label: 'Borrar contenido', shortcut: 'Supr', onSelect: () => run('clearContents') },
      { label: 'Borrar formato', onSelect: () => run('clearFormats') },
      sep,
      { label: wb.canUnmerge() ? 'Separar celdas' : 'Combinar celdas', onSelect: () => run(wb.canUnmerge() ? 'unmerge' : 'merge') },
      { label: 'Formato condicional…', onSelect: () => run('condFormat') },
      { label: 'Definir nombre…', onSelect: () => run('names') },
    ];
  };

  const closeDialog = () => {
    if(dialog?.kind==='discard') dialog.answer(false);
    setDialog(null);
    window.setTimeout(() => gridRef.current?.focus(), 0);
  };

  return (
    <div
      className={`app${dragOver ? ' drag-over' : ''}`}
      onDragOver={(e) => {
        if (e.dataTransfer.types.includes('Files')) {
          e.preventDefault();
          setDragOver(true);
        }
      }}
      onDragLeave={(e) => {
        if (e.currentTarget === e.target) setDragOver(false);
      }}
      onDrop={(e) => void onDrop(e)}
    >
      <MenuBar menus={menus} title={doc.title} dirty={dirty} dark={theme === 'dark'} onToggleDark={toggleTheme}
        showInstall={!installed} onInstall={() => run('install')} />
      <Toolbar wb={wb} run={run} act={act} showInstall={!installed} />
      {!installed && <InstallNotice onInstall={() => run('install')} canPrompt={!!installEvt} />}
      <FormulaBar wb={wb} onDone={() => gridRef.current?.focus()} onError={(m) => notify(m, 'error')}
        onInvalid={(error) => setDialog({kind:'invalid', error})} />
      <Grid
        ref={gridRef}
        wb={wb}
        version={version}
        zoom={zoom}
        onZoom={setZoom}
        onMenu={setCtxMenu}
        onShortcut={onShortcut}
        onError={(m) => notify(m, 'error')}
        theme={GRID_THEMES[theme]}
        onFilter={(col) => act(() => setDialog({ kind: 'filter', col }))}
        onInvalid={(error) => setDialog({ kind: 'invalid', error })}
      />
      <SheetTabs
        wb={wb}
        act={act}
        onDelete={(i) =>
          setDialog({
            kind: 'confirm',
            title: 'Eliminar hoja',
            message: `¿Eliminar la hoja "${wb.sheets[i].name}"? Podés deshacerlo con Ctrl+Z.`,
            confirmLabel: 'Eliminar',
            danger: true,
            onConfirm: () => act(() => wb.removeSheet(i)),
          })
        }
      />
      <StatusBar wb={wb} zoom={zoom} onZoom={setZoom}
        saveState={saving ? saveState : dirty ? 'Cambios sin guardar' : saveState} />

      {ctxMenu && <MenuList items={contextItems(ctxMenu.kind)} x={ctxMenu.x} y={ctxMenu.y} onClose={() => setCtxMenu(null)} className="context" />}
      {ctxMenu && <div className="ctx-catcher" onMouseDown={() => setCtxMenu(null)} onContextMenu={(e) => { e.preventDefault(); setCtxMenu(null); }} />}

      {dialog?.kind === 'prompt' && <PromptDialog {...dialog} onClose={closeDialog} />}
      {dialog?.kind === 'confirm' && <ConfirmDialog {...dialog} onClose={closeDialog} />}
      {dialog?.kind === 'discard' && <Modal title="Cambios sin guardar" onClose={closeDialog} footer={<>
        <button type="button" onClick={closeDialog}>Cancelar</button>
        <button type="button" className="primary danger" onClick={()=>{
          dialog.answer(true);
          setDialog(null);
        }}>Descartar y continuar</button>
      </>}>
        <p>Los cambios no guardados se perderán. ¿Querés continuar?</p>
        <p className="hint">Guardá el archivo antes de cerrar. Al abrir ZCalc nuevamente, la planilla estará vacía.</p>
      </Modal>}
      {dialog?.kind==='sharedFiles' && <SharedFilesDialog files={sharedFiles} onClose={closeDialog}
        onDiscard={()=>{setSharedFiles([]);closeDialog();}}
        onOpen={file=>{
          setDialog(null);
          void file.arrayBuffer().then(buffer=>openBuffer(file.name,buffer)).then(opened=>{
            if(opened) setSharedFiles(files=>files.filter(item=>item!==file));
          }).catch(()=>notify('No se pudo leer el archivo compartido.','error'));
        }} />}
      {dialog?.kind === 'saveAs' && <SaveAsDialog initialName={doc.title} initialFormat={doc.format ?? 'xlsx'} onSave={(n, f) => void downloadAs(n, f)} onClose={closeDialog} />}
      {dialog?.kind === 'cond' && <CondFormatDialog wb={wb} act={act} onClose={closeDialog} />}
      {dialog?.kind === 'names' && <NamesDialog wb={wb} act={act} onClose={closeDialog} />}
      {dialog?.kind === 'find' && <FindDialog wb={wb} act={act} onClose={closeDialog} />}
      {dialog?.kind === 'shortcuts' && <ShortcutsDialog onClose={closeDialog} />}
      {dialog?.kind === 'about' && <AboutDialog onClose={closeDialog} />}
      {dialog?.kind==='charts' && <ChartsDialog wb={wb} create={dialog.create} onClose={closeDialog} />}
      {dialog?.kind==='pivot' && <PivotDialog wb={wb} onClose={closeDialog} />}
      {dialog?.kind==='print' && <PrintDialog wb={wb} title={doc.title} allSheets={dialog.all} onClose={closeDialog} />}
      {dialog?.kind === 'install' && <InstallDialog onClose={closeDialog} canPrompt={!!installEvt} onInstall={() => run('install')} />}
      {dialog?.kind === 'sort' && <SortDialog wb={wb} onClose={closeDialog} />}
      {dialog?.kind === 'filter' && wb.meta.filter && <FilterDialog key={`${wb.meta.hfId}-${dialog.col}`} wb={wb} col={dialog.col} onClose={closeDialog} />}
      {dialog?.kind === 'validation' && <ValidationDialog wb={wb} onClose={closeDialog} />}
      {dialog?.kind === 'duplicates' && <DuplicatesDialog wb={wb} onClose={closeDialog} onResult={(n) => notify(`Se quitaron ${n} filas duplicadas.`)} />}
      {dialog?.kind === 'invalid' && <ValidationAlert error={dialog.error} onClose={closeDialog} onAccept={() => {
        wb.commitEdit(dialog.error.dir, dialog.error.fill, true);
        closeDialog();
      }} />}
      {dialog?.kind === 'recent' && (
        <RecentDialog
          docs={dialog.docs}
          currentId={doc.id}
          onClose={closeDialog}
          onOpen={async (id) => {
            if (id === doc.id) return;
            const loaded = await loadDoc(id);
            if (!loaded) return notify('No se encontró el documento.', 'error');
            await switchTo(Workbook.fromData(loaded.data), loaded.meta, loaded.meta.unsaved ? -1 : 0, false);
          }}
          onDelete={async (id) => {
            await deleteDoc(id);
            setDialog({ kind: 'recent', docs: await listDocs() });
          }}
        />
      )}

      {updateReady && (
        <div className="update-banner" role="status" aria-label="Actualización automática">
          {restarting ? 'Actualizando ZCalc…' : dirty || wb.edit || saving
            ? 'Actualización lista. Se aplicará automáticamente al guardar tus cambios o en la próxima apertura.'
            : 'Actualizando ZCalc automáticamente…'}
        </div>
      )}
      <div className="toasts" aria-live="polite">
        {toasts.map((t) => (
          <div key={t.id} className={`toast ${t.kind}`}>
            {t.text}
          </div>
        ))}
      </div>
      {dragOver && <div className="drop-hint">Soltá el archivo para abrirlo</div>}
    </div>
  );
}
