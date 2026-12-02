import { useEffect, useLayoutEffect, useRef, useState, type ReactNode } from 'react';

export interface MenuItem {
  label?: string;
  shortcut?: string;
  disabled?: boolean;
  checked?: boolean;
  onSelect?: () => void;
  submenu?: MenuItem[];
  separator?: boolean;
}

export const sep: MenuItem = { separator: true };

interface MenuListProps {
  items: MenuItem[];
  onClose: () => void;
  x: number;
  y: number;
  className?: string;
}

/** Lista de menú flotante con submenús; se reubica para no salir de la ventana. */
export function MenuList({ items, onClose, x, y, className }: MenuListProps) {
  const ref = useRef<HTMLUListElement>(null);
  const [pos, setPos] = useState({ x, y });
  const [open, setOpen] = useState<number | null>(null);
  const [subPos, setSubPos] = useState({ x: 0, y: 0 });

  useLayoutEffect(() => {
    const el = ref.current;
    if (!el) return;
    const r = el.getBoundingClientRect();
    setPos({
      x: Math.max(4, Math.min(x, window.innerWidth - r.width - 4)),
      y: Math.max(4, Math.min(y, window.innerHeight - r.height - 4)),
    });
  }, [x, y]);

  return (
    <>
      <ul className={`menu-list ${className ?? ''}`} ref={ref} style={{ left: pos.x, top: pos.y }} role="menu">
        {items.map((it, i) =>
          it.separator ? (
            <li key={i} className="menu-sep" role="separator" />
          ) : (
            <li
              key={i}
              role="menuitem"
              aria-disabled={it.disabled}
              className={`menu-item${it.disabled ? ' disabled' : ''}${open === i ? ' open' : ''}`}
              onMouseEnter={(e) => {
                if (it.submenu) {
                  const r = e.currentTarget.getBoundingClientRect();
                  setSubPos({ x: r.right - 2, y: r.top - 4 });
                  setOpen(i);
                } else setOpen(null);
              }}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                if (it.disabled || it.submenu) return;
                onClose();
                it.onSelect?.();
              }}
            >
              <span className="menu-check">{it.checked ? '✓' : ''}</span>
              <span className="menu-label">{it.label}</span>
              <span className="menu-shortcut">{it.submenu ? '›' : it.shortcut}</span>
            </li>
          ),
        )}
      </ul>
      {open !== null && items[open]?.submenu && (
        <MenuList items={items[open].submenu!} onClose={onClose} x={subPos.x} y={subPos.y} />
      )}
    </>
  );
}

/** Cierra al hacer clic fuera o al presionar Escape. */
export function useDismiss(active: boolean, onClose: () => void, refs: Array<React.RefObject<HTMLElement | null>>) {
  useEffect(() => {
    if (!active) return;
    const down = (e: MouseEvent) => {
      const t = e.target as Node;
      if (refs.some((r) => r.current?.contains(t))) return;
      if ((t as HTMLElement).closest?.('.menu-list')) return;
      onClose();
    };
    const key = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('mousedown', down, true);
    window.addEventListener('keydown', key, true);
    window.addEventListener('blur', onClose);
    return () => {
      window.removeEventListener('mousedown', down, true);
      window.removeEventListener('keydown', key, true);
      window.removeEventListener('blur', onClose);
    };
  }, [active, onClose, refs]);
}

interface DropdownProps {
  label: ReactNode;
  title: string;
  items?: MenuItem[];
  children?: (close: () => void) => ReactNode;
  className?: string;
  testId?: string;
}

/** Botón de barra con un menú o panel desplegable. */
export function Dropdown({ label, title, items, children, className, testId }: DropdownProps) {
  const [open, setOpen] = useState(false);
  const btn = useRef<HTMLButtonElement>(null);
  const panel = useRef<HTMLDivElement>(null);
  const close = () => setOpen(false);
  const refs = useRef([btn, panel]).current;
  useDismiss(open, close, refs);
  const rect = btn.current?.getBoundingClientRect();
  return (
    <>
      <button
        ref={btn}
        type="button"
        className={`tb-btn dropdown ${className ?? ''}${open ? ' pressed' : ''}`}
        title={title}
        aria-label={title}
        aria-haspopup="true"
        aria-expanded={open}
        data-testid={testId}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => setOpen((o) => !o)}
      >
        {label}
      </button>
      {open && rect && items && <MenuList items={items} onClose={close} x={rect.left} y={rect.bottom + 2} />}
      {open && rect && children && (
        <div className="popover" ref={panel} style={{ left: Math.min(rect.left, window.innerWidth - 260), top: rect.bottom + 2 }}>
          {children(close)}
        </div>
      )}
    </>
  );
}

const PALETTE = [
  ['#000000', '#434343', '#666666', '#999999', '#b7b7b7', '#cccccc', '#d9d9d9', '#efefef', '#f3f3f3', '#ffffff'],
  ['#980000', '#ff0000', '#ff9900', '#ffff00', '#00ff00', '#00ffff', '#4a86e8', '#0000ff', '#9900ff', '#ff00ff'],
  ['#e6b8af', '#f4cccc', '#fce5cd', '#fff2cc', '#d9ead3', '#d0e0e3', '#c9daf8', '#cfe2f3', '#d9d2e9', '#ead1dc'],
  ['#dd7e6b', '#ea9999', '#f9cb9c', '#ffe599', '#b6d7a8', '#a2c4c9', '#a4c2f4', '#9fc5e8', '#b4a7d6', '#d5a6bd'],
  ['#cc4125', '#e06666', '#f6b26b', '#ffd966', '#93c47d', '#76a5af', '#6d9eeb', '#6fa8dc', '#8e7cc3', '#c27ba0'],
  ['#a61c00', '#cc0000', '#e69138', '#f1c232', '#6aa84f', '#45818e', '#3c78d8', '#3d85c6', '#674ea7', '#a64d79'],
  ['#5b0f00', '#660000', '#783f04', '#7f6000', '#274e13', '#0c343d', '#1c4587', '#073763', '#20124d', '#4c1130'],
];

export function ColorPalette({ onPick, noneLabel }: { onPick: (c: string | undefined) => void; noneLabel: string }) {
  return (
    <div className="palette">
      <button type="button" className="palette-none" onClick={() => onPick(undefined)}>
        {noneLabel}
      </button>
      {PALETTE.map((row, i) => (
        <div className="palette-row" key={i}>
          {row.map((c) => (
            <button type="button" key={c} className="swatch" style={{ background: c }} title={c} aria-label={c} onClick={() => onPick(c)} />
          ))}
        </div>
      ))}
      <label className="palette-custom">
        Personalizado…
        <input type="color" onChange={(e) => onPick(e.currentTarget.value)} />
      </label>
    </div>
  );
}

interface ModalProps {
  title: string;
  onClose: () => void;
  children: ReactNode;
  footer?: ReactNode;
  wide?: boolean;
}

export function Modal({ title, onClose, children, footer, wide }: ModalProps) {
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const prev = document.activeElement as HTMLElement | null;
    const first = ref.current?.querySelector<HTMLElement>('input, select, textarea, button.primary');
    (first ?? ref.current)?.focus();
    if (first instanceof HTMLInputElement) first.select();
    return () => prev?.focus?.();
  }, []);
  return (
    <div
      className="modal-backdrop"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        className={`modal${wide ? ' wide' : ''}`}
        role="dialog"
        aria-modal="true"
        aria-label={title}
        ref={ref}
        tabIndex={-1}
        onKeyDown={(e) => {
          if (e.key === 'Escape') {
            e.stopPropagation();
            onClose();
          }
        }}
      >
        <header>
          <h2>{title}</h2>
          <button type="button" className="modal-x" aria-label="Cerrar" onClick={onClose}>
            ×
          </button>
        </header>
        <div className="modal-body">{children}</div>
        {footer && <footer>{footer}</footer>}
      </div>
    </div>
  );
}
