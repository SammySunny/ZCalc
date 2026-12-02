import type { Workbook } from './workbook';

/** Incluye lo escrito en el editor aunque todavía no se haya confirmado con Enter. */
export function hasUnsavedChanges(wb: Workbook | null, savedVersion: number): boolean {
  if(!wb) return false;
  if(wb.docVersion!==savedVersion) return true;
  const edit=wb.edit;
  return !!edit && edit.text!==wb.getEditText(edit.row,edit.col);
}
