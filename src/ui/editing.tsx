import { useEffect, useRef } from 'react';
import { findReferences, functionPrefixAt } from '../engine/formula';
import { FUNCTION_HELP, matchFunctions } from './functions';

/** F4: alterna A1 → $A$1 → A$1 → $A1 → A1 en la referencia bajo el cursor. */
export function toggleAbsolute(text: string, caret: number): { text: string; caret: number } | null {
  const ref = findReferences(text).find((r) => caret >= r.start && caret <= r.end);
  if (!ref) return null;
  const local = ref.text.includes('!') ? ref.text.slice(ref.text.lastIndexOf('!') + 1) : ref.text;
  const prefix = ref.text.slice(0, ref.text.length - local.length);
  const cycle = (part: string) => {
    const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(part);
    if (!m) return part;
    const state = (m[1] ? 2 : 0) + (m[3] ? 1 : 0);
    const next = { 0: 3, 3: 1, 1: 2, 2: 0 }[state] ?? 0;
    return `${next & 2 ? '$' : ''}${m[2]}${next & 1 ? '$' : ''}${m[4]}`;
  };
  const replaced = prefix + local.split(':').map(cycle).join(':');
  return {
    text: text.slice(0, ref.start) + replaced + text.slice(ref.end),
    caret: ref.start + replaced.length,
  };
}

export function autocompleteState(text: string, caret: number): { prefix: string; start: number; items: string[] } | null {
  const p = functionPrefixAt(text, caret);
  if (!p) return null;
  const items = matchFunctions(p.prefix);
  if (!items.length || (items.length === 1 && items[0] === p.prefix)) return null;
  return { ...p, items };
}

export function applyAutocomplete(text: string, caret: number, start: number, name: string): { text: string; caret: number } {
  const after = text.slice(caret);
  const insert = after.startsWith('(') ? name : `${name}(`;
  return { text: text.slice(0, start) + insert + after, caret: start + insert.length + (after.startsWith('(') ? 1 : 0) };
}

/** Si el cursor está dentro de los argumentos de una función, devuelve su nombre. */
export function functionAtCaret(text: string, caret: number): string | null {
  if (!text.startsWith('=')) return null;
  let depth = 0;
  const before = text.slice(0, caret).replace(/"(?:[^"]|"")*"?/g, (m) => ' '.repeat(m.length));
  for (let i = before.length - 1; i >= 0; i--) {
    const ch = before[i];
    if (ch === ')') depth++;
    else if (ch === '(') {
      if (depth === 0) {
        const m = /([A-Za-z][A-Za-z0-9._]*)$/.exec(before.slice(0, i));
        return m ? m[1].toUpperCase() : null;
      }
      depth--;
    }
  }
  return null;
}

interface AutocompleteProps {
  items: string[];
  index: number;
  x: number;
  y: number;
  onPick: (name: string) => void;
  fixed?: boolean;
}

export function FunctionList({ items, index, x, y, onPick, fixed }: AutocompleteProps) {
  const listRef = useRef<HTMLUListElement>(null);
  useEffect(() => {
    listRef.current?.children[index]?.scrollIntoView({ block: 'nearest' });
  }, [index]);
  return (
    <ul className={`fn-list${fixed ? ' fixed' : ''}`} style={{ left: x, top: y }} ref={listRef} role="listbox">
      {items.map((name, i) => (
        <li
          key={name}
          role="option"
          aria-selected={i === index}
          className={i === index ? 'active' : ''}
          onMouseDown={(e) => {
            e.preventDefault();
            onPick(name);
          }}
        >
          <b>{name}</b>
          {FUNCTION_HELP[name] && <span>{FUNCTION_HELP[name][1]}</span>}
        </li>
      ))}
    </ul>
  );
}

export function FunctionHint({ name, x, y, fixed }: { name: string; x: number; y: number; fixed?: boolean }) {
  const help = FUNCTION_HELP[name];
  if (!help) return null;
  return (
    <div className={`fn-hint${fixed ? ' fixed' : ''}`} style={{ left: x, top: y }}>
      <code>{help[0]}</code>
      <span>{help[1]}</span>
    </div>
  );
}
