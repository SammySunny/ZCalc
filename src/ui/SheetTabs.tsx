import { useState } from 'react';
import type { Workbook } from '../engine/workbook';
import { Icons } from './icons';
import { MenuList, type MenuItem } from './Menu';

interface Props {
  wb: Workbook;
  act: (fn: () => void) => void;
  onDelete: (index: number) => void;
}

export function SheetTabs({ wb, act, onDelete }: Props) {
  const [renaming, setRenaming] = useState<number | null>(null);
  const [menu, setMenu] = useState<{ x: number; y: number; index: number } | null>(null);
  const [dragFrom, setDragFrom] = useState<number | null>(null);

  const items = (index: number): MenuItem[] => [
    { label: 'Insertar hoja', onSelect: () => act(() => wb.addSheet(undefined, index + 1)) },
    { label: 'Duplicar', onSelect: () => act(() => wb.duplicateSheet(index)) },
    { label: 'Cambiar nombre', onSelect: () => setRenaming(index) },
    { label: 'Eliminar', disabled: wb.sheets.length <= 1, onSelect: () => onDelete(index) },
    { separator: true },
    { label: 'Mover a la izquierda', disabled: index === 0, onSelect: () => act(() => wb.moveSheet(index, index - 1)) },
    { label: 'Mover a la derecha', disabled: index === wb.sheets.length - 1, onSelect: () => act(() => wb.moveSheet(index, index + 1)) },
  ];

  return (
    <div className="sheet-tabs" role="tablist" aria-label="Hojas">
      <button type="button" className="tab-add" title="Insertar hoja" aria-label="Insertar hoja" data-testid="add-sheet" onClick={() => act(() => wb.addSheet())}>
        {Icons.plus}
      </button>
      <div className="tabs-scroll">
        {wb.sheets.map((s, i) =>
          renaming === i ? (
            <input
              key={s.hfId}
              className="tab-rename"
              aria-label="Nuevo nombre de hoja"
              defaultValue={s.name}
              autoFocus
              onFocus={(e) => e.currentTarget.select()}
              onBlur={(e) => {
                const v = e.currentTarget.value;
                setRenaming(null);
                act(() => wb.renameSheet(i, v));
              }}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  e.preventDefault();
                  e.currentTarget.blur();
                }
                if (e.key === 'Escape') {
                  e.preventDefault();
                  setRenaming(null);
                }
              }}
            />
          ) : (
            <button
              type="button"
              role="tab"
              aria-selected={i === wb.active}
              key={s.hfId}
              className={`tab${i === wb.active ? ' active' : ''}${dragFrom !== null && dragFrom !== i ? ' drop' : ''}`}
              draggable
              onDragStart={() => setDragFrom(i)}
              onDragEnd={() => setDragFrom(null)}
              onDragOver={(e) => e.preventDefault()}
              onDrop={(e) => {
                e.preventDefault();
                if (dragFrom !== null && dragFrom !== i) act(() => wb.moveSheet(dragFrom, i));
                setDragFrom(null);
              }}
              onClick={() => act(() => wb.setActiveSheet(i))}
              onDoubleClick={() => setRenaming(i)}
              onContextMenu={(e) => {
                e.preventDefault();
                act(() => wb.setActiveSheet(i));
                setMenu({ x: e.clientX, y: e.clientY, index: i });
              }}
            >
              {s.name}
            </button>
          ),
        )}
      </div>
      {menu && <MenuList items={items(menu.index)} x={menu.x} y={menu.y} onClose={() => setMenu(null)} />}
    </div>
  );
}
