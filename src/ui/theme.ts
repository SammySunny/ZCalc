export type ThemeName = 'light' | 'dark';

/** Colores que usa la grilla dibujada en Canvas. */
export interface GridTheme {
  bg: string;
  grid: string;
  text: string;
  accent: string;
  selFill: string;
  headerBg: string;
  headerText: string;
  headerLine: string;
  headerSelBg: string;
  headerSelText: string;
  headerFullBg: string;
  headerFullText: string;
  freezeLine: string;
  fillPreview: string;
  /** Color con el que se dibujan los bordes "automáticos" (negros). */
  autoBorder: string;
  dark: boolean;
}

export const GRID_THEMES: Record<ThemeName, GridTheme> = {
  light: {
    bg: '#ffffff',
    grid: '#e2e3e3',
    text: '#000000',
    accent: '#1e6b45',
    selFill: 'rgba(30, 107, 69, 0.12)',
    headerBg: '#f8f9fa',
    headerText: '#444746',
    headerLine: '#c4c7c5',
    headerSelBg: '#d3e8dc',
    headerSelText: '#1e6b45',
    headerFullBg: '#1e6b45',
    headerFullText: '#ffffff',
    freezeLine: '#b0b4b8',
    fillPreview: '#5f6368',
    autoBorder: '#000000',
    dark: false,
  },
  dark: {
    bg: '#000000',
    grid: 'rgba(0, 255, 188, 0.16)',
    text: '#e8e8e8',
    accent: '#00FFBC',
    selFill: 'rgba(0, 255, 188, 0.14)',
    headerBg: '#000000',
    headerText: '#9fb8b0',
    headerLine: 'rgba(0, 255, 188, 0.45)',
    headerSelBg: 'rgba(0, 255, 188, 0.18)',
    headerSelText: '#00FFBC',
    headerFullBg: '#00FFBC',
    headerFullText: '#000000',
    freezeLine: '#00FFBC',
    fillPreview: '#00FFBC',
    autoBorder: '#00FFBC',
    dark: true,
  },
};

const STORAGE_KEY = 'zcalc-theme';

export function loadTheme(): ThemeName {
  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved === 'light' || saved === 'dark') return saved;
  } catch {
    /* sin acceso a localStorage */
  }
  return window.matchMedia?.('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
}

export function applyTheme(theme: ThemeName) {
  document.documentElement.dataset.theme = theme;
  document.querySelector('meta[name="theme-color"]')?.setAttribute('content', theme === 'dark' ? '#000000' : '#1e6b45');
  try {
    localStorage.setItem(STORAGE_KEY, theme);
  } catch {
    /* sin acceso a localStorage */
  }
}

const isBlack = (c: string | undefined) => !c || /^#0{6}$/i.test(c) || /^#000$/.test(c);

function luminance(hex: string): number {
  const m = /^#?([0-9a-f]{6})$/i.exec(hex);
  if (!m) return 1;
  const n = parseInt(m[1], 16);
  const ch = (v: number) => {
    const s = v / 255;
    return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
  };
  return 0.2126 * ch((n >> 16) & 255) + 0.7152 * ch((n >> 8) & 255) + 0.0722 * ch(n & 255);
}

/** Color de texto efectivo: el negro "automático" se adapta al tema y al relleno de la celda. */
export function textColor(t: GridTheme, color: string | undefined, fill: string | undefined): string {
  if (!isBlack(color)) return color!;
  if (fill) return luminance(fill) > 0.35 ? '#000000' : '#f2f2f2';
  return t.text;
}

/** Color de borde efectivo: en modo oscuro los bordes negros se dibujan con el color de acento. */
export function borderColor(t: GridTheme, color: string): string {
  return t.dark && isBlack(color) ? t.autoBorder : color;
}
