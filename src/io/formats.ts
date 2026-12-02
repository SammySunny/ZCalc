import type { Workbook, WorkbookData } from '../engine/workbook';

export type SaveFormat = 'xlsx' | 'ods' | 'csv';

export const SAVE_FORMATS: Record<SaveFormat, { label: string; mime: string; ext: string }> = {
  xlsx: { label: 'Libro de Excel (.xlsx)', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', ext: '.xlsx' },
  ods: { label: 'Hoja de cálculo OpenDocument (.ods)', mime: 'application/vnd.oasis.opendocument.spreadsheet', ext: '.ods' },
  csv: { label: 'CSV UTF-8, solo la hoja activa (.csv)', mime: 'text/csv', ext: '.csv' },
};

export const OPEN_EXTENSIONS = ['.xlsx', '.xlsm', '.ods', '.csv', '.tsv', '.txt', '.xls', '.xlsb', '.fods'];

export const extOf = (name: string): string => (/\.[^.]+$/.exec(name.toLowerCase())?.[0] ?? '');

export function formatFromName(name: string): SaveFormat | null {
  const ext = extOf(name);
  if (ext === '.xlsx' || ext === '.xlsm') return 'xlsx';
  if (ext === '.ods') return 'ods';
  if (ext === '.csv') return 'csv';
  return null;
}

export async function readWorkbookFile(name: string, buffer: ArrayBuffer): Promise<WorkbookData> {
  const ext = extOf(name);
  if (ext === '.xlsx' || ext === '.xlsm') {
    const { importXlsx } = await import('./xlsx');
    try {
      return await importXlsx(buffer);
    } catch {
      const { importWithSheetJS } = await import('./sheetjs');
      return importWithSheetJS(buffer);
    }
  }
  if (ext === '.csv' || ext === '.tsv' || ext === '.txt') {
    const { importCsv } = await import('./sheetjs');
    return importCsv(buffer, name);
  }
  const { importWithSheetJS } = await import('./sheetjs');
  return importWithSheetJS(buffer);
}

export async function writeWorkbookFile(wb: Workbook, format: SaveFormat): Promise<ArrayBuffer> {
  if (format === 'xlsx') {
    const { exportXlsx } = await import('./xlsx');
    return exportXlsx(wb);
  }
  const mod = await import('./sheetjs');
  return format === 'ods' ? mod.exportOds(wb) : mod.exportCsv(wb);
}
