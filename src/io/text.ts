/** ¿HyperFormula interpretaría este texto como algo distinto de texto? Entonces se protege con apóstrofo. */
export function protectText(s: string): string {
  if (/^[=']/.test(s)) return `'${s}`;
  const t = s.trim();
  if (/^[+-]?[$€]?\s?[+-]?(\d+([.,]\d*)?|\.\d+)(e[+-]?\d+)?\s?%?$/i.test(t)) return `'${s}`;
  if (/^(true|false)$/i.test(t)) return `'${s}`;
  if (/^\d{1,4}[/-]\d{1,2}([/-]\d{1,4})?$/.test(t) || /^\d{1,2}:\d{2}/.test(t)) return `'${s}`;
  if (/^#[A-Z/0!?]+[!?A]?$/.test(t)) return `'${s}`;
  return s;
}
