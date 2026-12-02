import type { ReactNode } from 'react';

const svg = (children: ReactNode) => (
  <svg viewBox="0 0 20 20" width="18" height="18" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
    {children}
  </svg>
);

export const Icons = {
  undo: svg(<path d="M7 4 3 8l4 4M3.5 8H12a4.5 4.5 0 0 1 0 9H8" />),
  redo: svg(<path d="m13 4 4 4-4 4M16.5 8H8a4.5 4.5 0 0 0 0 9h4" />),
  print: svg(
    <>
      <path d="M5 8V3h10v5M5 14H3V8h14v6h-2" />
      <path d="M5 11h10v6H5z" />
    </>,
  ),
  save: svg(
    <>
      <path d="M4 3h10l3 3v11H4z" />
      <path d="M7 3v4h6V3M7 17v-5h7v5" />
    </>,
  ),
  open: svg(<path d="M3 16V5h5l2 2h7v2M3 16l2.5-7H18l-2.5 7z" />),
  alignLeft: svg(<path d="M3 5h14M3 9h9M3 13h14M3 17h9" />),
  alignCenter: svg(<path d="M3 5h14M5.5 9h9M3 13h14M5.5 17h9" />),
  alignRight: svg(<path d="M3 5h14M8 9h9M3 13h14M8 17h9" />),
  vTop: svg(<path d="M3 3h14M10 17V7M6.5 10.5 10 7l3.5 3.5" />),
  vMiddle: svg(<path d="M3 10h14M10 2v5M7.5 4.5 10 7l2.5-2.5M10 18v-5M7.5 15.5 10 13l2.5 2.5" />),
  vBottom: svg(<path d="M3 17h14M10 3v10M6.5 9.5 10 13l3.5-3.5" />),
  wrap: svg(<path d="M3 5h14M3 10h11a3 3 0 0 1 0 6h-4M12 14l-2 2 2 2M3 15h4" />),
  merge: svg(
    <>
      <path d="M2.5 4h15v12h-15z" />
      <path d="M5 10h10M7 8l-2 2 2 2M13 8l2 2-2 2" />
    </>,
  ),
  borders: svg(
    <>
      <path d="M3 3h14v14H3z" />
      <path d="M10 3v14M3 10h14" strokeDasharray="1.5 2" />
    </>,
  ),
  fill: svg(
    <>
      <path d="m4 9 6-6 6 6-6 6z" />
      <path d="M16.5 12.5s1.5 2 1.5 3a1.5 1.5 0 0 1-3 0c0-1 1.5-3 1.5-3z" />
    </>,
  ),
  freeze: svg(
    <>
      <path d="M3 3h14v14H3z" />
      <path d="M3 8h14M8 3v14" strokeWidth="2.4" />
    </>,
  ),
  cond: svg(
    <>
      <path d="M3 3h14v14H3z" />
      <path d="M3 8h14M3 13h14M8 3v14" />
      <path d="M9 9h7v3H9z" fill="currentColor" stroke="none" />
    </>,
  ),
  sum: <span className="glyph">Σ</span>,
  chevron: (
    <svg viewBox="0 0 10 10" width="9" height="9" aria-hidden="true">
      <path d="M2 3.5 5 6.5 8 3.5" fill="none" stroke="currentColor" strokeWidth="1.4" />
    </svg>
  ),
  plus: svg(<path d="M10 4v12M4 10h12" />),
  install: svg(<path d="M10 3v9M6.5 8.5 10 12l3.5-3.5M4 14v3h12v-3" />),
};
