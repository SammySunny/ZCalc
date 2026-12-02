import { useRef, useState } from 'react';
import { MenuList, useDismiss, type MenuItem } from './Menu';

export interface TopMenu {
  label: string;
  items: MenuItem[];
}

export function MenuBar({ menus, title, dirty }: { menus: TopMenu[]; title: string; dirty: boolean }) {
  const [open, setOpen] = useState<number | null>(null);
  const [pos, setPos] = useState({ x: 0, y: 0 });
  const barRef = useRef<HTMLDivElement>(null);
  const refs = useRef([barRef]).current;
  const close = () => setOpen(null);
  useDismiss(open !== null, close, refs);

  const show = (i: number, el: HTMLElement) => {
    const r = el.getBoundingClientRect();
    setPos({ x: r.left, y: r.bottom });
    setOpen(i);
  };

  return (
    <div className="menu-bar" ref={barRef}>
      <span className="app-logo" aria-hidden="true">
        <img src={`${import.meta.env.BASE_URL}favicon.svg`} alt="" width="20" height="20" />
      </span>
      <nav role="menubar" aria-label="Menú principal">
        {menus.map((m, i) => (
          <button
            key={m.label}
            type="button"
            role="menuitem"
            className={`menu-top${open === i ? ' open' : ''}`}
            onMouseDown={(e) => {
              e.preventDefault();
              if (open === i) close();
              else show(i, e.currentTarget);
            }}
            onMouseEnter={(e) => {
              if (open !== null && open !== i) show(i, e.currentTarget);
            }}
          >
            {m.label}
          </button>
        ))}
      </nav>
      <span className="doc-title" data-testid="doc-title">
        {title}
        {dirty && <span className="dirty-dot" title="Hay cambios sin guardar en el archivo"> •</span>}
      </span>
      {open !== null && <MenuList items={menus[open].items} x={pos.x} y={pos.y} onClose={close} />}
    </div>
  );
}
