import { useEffect, useRef, useState } from 'react';
import { MenuList, Modal, useDismiss, type MenuItem } from './Menu';
import { Icons } from './icons';

export interface TopMenu {
  label: string;
  items: MenuItem[];
}

interface Props {
  menus: TopMenu[];
  title: string;
  dirty: boolean;
  dark: boolean;
  onToggleDark: () => void;
  showInstall: boolean;
  onInstall: () => void;
}

function MobileMenuItems({ items, onClose }: { items: MenuItem[]; onClose: () => void }) {
  return <div className="mobile-menu-items">{items.map((item,i) => item.separator
    ? <hr key={i} />
    : item.submenu ? <details key={i}>
      <summary>{item.label}</summary>
      <MobileMenuItems items={item.submenu} onClose={onClose} />
    </details> : <button key={i} type="button" disabled={item.disabled} onClick={() => {
      onClose();
      item.onSelect?.();
    }}>
      <span>{item.checked ? '✓ ' : ''}{item.label}</span>
    </button>)}</div>;
}

export function MenuBar({ menus, title, dirty, dark, onToggleDark, showInstall, onInstall }: Props) {
  const [open, setOpen] = useState<number | null>(null);
  const [mobileOpen, setMobileOpen] = useState(false);
  const mobileHistory=useRef<{token:string;closing:boolean} | null>(null);
  const [pos, setPos] = useState({ x: 0, y: 0 });
  const barRef = useRef<HTMLDivElement>(null);
  const refs = useRef([barRef]).current;
  const close = () => setOpen(null);
  useDismiss(open !== null, close, refs);
  const closeMobile=() => {
    setMobileOpen(false);
    const entry=mobileHistory.current;
    if(!entry || entry.closing) return;
    if(history.state?.zcalcMobileMenu===entry.token) {
      entry.closing=true;
      // Retirar la entrada propia también al cerrar con X, Escape, una acción o rotación.
      history.back();
    } else mobileHistory.current=null;
  };
  const openMobile=() => {
    if(mobileHistory.current) return;
    const token=crypto.randomUUID();
    history.pushState({...history.state,zcalcMobileMenu:token},'',window.location.href);
    mobileHistory.current={token,closing:false};
    setMobileOpen(true);
  };
  useEffect(()=>{
    const onBack=()=>{
      const entry=mobileHistory.current;
      if(!entry || history.state?.zcalcMobileMenu===entry.token) return;
      mobileHistory.current=null;
      setMobileOpen(false);
    };
    window.addEventListener('popstate',onBack);
    return ()=>window.removeEventListener('popstate',onBack);
  },[]);
  useEffect(() => {
    const media=window.matchMedia('(max-width: 760px)');
    const onChange=() => { setOpen(null); closeMobile(); };
    media.addEventListener('change',onChange);
    return () => media.removeEventListener('change',onChange);
  },[]);

  const show = (i: number, el: HTMLElement) => {
    const r = el.getBoundingClientRect();
    setPos({ x: r.left, y: r.bottom });
    setOpen(i);
  };

  return (
    <div className="menu-bar" ref={barRef}>
      <button type="button" className="mobile-menu-toggle" aria-label="Abrir menú principal"
        aria-haspopup="dialog" aria-expanded={mobileOpen} onClick={openMobile}>
        <svg viewBox="0 0 24 24" width="24" height="24" aria-hidden="true">
          <path d="M4 6h16M4 12h16M4 18h16" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" />
        </svg>
      </button>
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
      <button
        type="button"
        role="switch"
        aria-checked={dark}
        aria-label="Modo oscuro"
        className="theme-toggle"
        title={dark ? 'Desactivar modo oscuro' : 'Activar modo oscuro'}
        data-testid="theme-toggle"
        onMouseDown={(e) => e.preventDefault()}
        onClick={onToggleDark}
      >
        <span className="track" aria-hidden="true">
          <span className="knob" />
        </span>
        <span className="theme-toggle-label">Modo oscuro</span>
      </button>
      {showInstall && <button type="button" className="mobile-install-button"
        aria-label="Instalar ZCalc como aplicación" onClick={onInstall}>
        {Icons.install}<span>Instalar</span>
      </button>}
      {open !== null && <MenuList items={menus[open].items} x={pos.x} y={pos.y} onClose={close} />}
      {mobileOpen && <Modal title="Menú de ZCalc" onClose={closeMobile}>
        <nav className="mobile-menu-nav" aria-label="Acciones de ZCalc">
          {menus.map(menu => <details key={menu.label}>
            <summary>{menu.label}</summary>
            <MobileMenuItems items={menu.items} onClose={closeMobile} />
          </details>)}
        </nav>
      </Modal>}
    </div>
  );
}
