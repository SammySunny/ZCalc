import { useLayoutEffect, useRef, useState } from 'react';
import { cellName, rangeName } from '../engine/address';
import { mergeAt } from '../engine/sheetMeta';
import { ValidationError } from '../engine/validation';
import type { Workbook } from '../engine/workbook';
import { applyAutocomplete, autocompleteState, functionAtCaret, FunctionHint, FunctionList, toggleAbsolute } from './editing';

interface Props {
  wb: Workbook;
  onDone: () => void;
  onError: (msg: string) => void;
  onInvalid: (error: ValidationError) => void;
}

export function FormulaBar({ wb, onDone, onError, onInvalid }: Props) {
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const [nameText, setNameText] = useState<string | null>(null);
  const [acIndex, setAcIndex] = useState(0);
  const [dismissed, setDismissed] = useState<string | null>(null);
  const sel = wb.selection;
  const edit = wb.edit;
  const merged = mergeAt(wb.meta, sel.active.row, sel.active.col);
  const singleArea = merged ? merged.r1 === sel.range.r1 && merged.r2 === sel.range.r2 && merged.c1 === sel.range.c1 && merged.c2 === sel.range.c2 : sel.range.r1 === sel.range.r2 && sel.range.c1 === sel.range.c2;
  const boxValue = singleArea ? cellName(sel.active.row, sel.active.col) : rangeName(sel.range);
  const value = edit ? edit.text : wb.getEditText(sel.active.row, sel.active.col);
  const barEditing = edit?.origin === 'bar';

  useLayoutEffect(() => {
    const el = inputRef.current;
    if (!el || !barEditing || !edit) return;
    if (document.activeElement === el && (el.selectionStart !== edit.caret || el.selectionEnd !== edit.caret)) el.setSelectionRange(edit.caret, edit.caret);
  }, [barEditing, edit]);

  const ac = barEditing && edit && edit.text.startsWith('=') ? autocompleteState(edit.text, edit.caret) : null;
  const acVisible = ac && dismissed !== `${edit?.text}|${edit?.caret}`;
  const hint = barEditing && edit && edit.text.startsWith('=') && !acVisible ? functionAtCaret(edit.text, edit.caret) : null;

  const commit = (dir: 'down' | 'right' | 'left' | 'up' | 'none', fill = false) => {
    try {
      wb.commitEdit(dir, fill);
    } catch (err) {
      if (err instanceof ValidationError) { onInvalid(err); return; }
      onError((err as Error).message);
      wb.cancelEdit();
    }
    onDone();
  };

  const goTo = (text: string) => {
    const t = text.trim();
    if (!t) return;
    const ref = wb.parseRefWithSheet(t);
    if (ref) {
      wb.setActiveSheet(ref.sheet);
      wb.selectRange(ref.range);
      return;
    }
    try {
      wb.defineName(t);
    } catch (err) {
      onError((err as Error).message);
    }
  };

  const rect = inputRef.current?.getBoundingClientRect();

  return (
    <div className="formula-bar">
      <input
        className="name-box"
        aria-label="Cuadro de nombres"
        data-testid="name-box"
        value={nameText ?? boxValue}
        onFocus={(e) => {
          setNameText(boxValue);
          e.currentTarget.select();
        }}
        onChange={(e) => setNameText(e.currentTarget.value)}
        onBlur={() => setNameText(null)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault();
            goTo(e.currentTarget.value);
            setNameText(null);
            onDone();
          } else if (e.key === 'Escape') {
            setNameText(null);
            onDone();
          }
        }}
        list="defined-names"
      />
      <datalist id="defined-names">
        {wb.listNames().map((n) => (
          <option key={n.name} value={n.name} />
        ))}
      </datalist>
      <button
        type="button"
        className="fx-btn"
        title="Insertar función"
        aria-label="Insertar función"
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!wb.edit) wb.beginEdit({ text: '=', mode: 'edit', origin: 'bar' });
          else if (!wb.edit.text.startsWith('=')) wb.updateEdit({ text: `=${wb.edit.text}`, caret: wb.edit.text.length + 1 });
          wb.updateEdit({ origin: 'bar' });
          inputRef.current?.focus();
        }}
      >
        <i>fx</i>
      </button>
      <textarea
        ref={inputRef}
        className="formula-input"
        aria-label="Barra de fórmulas"
        data-testid="formula-input"
        rows={1}
        spellCheck={false}
        value={value}
        onFocus={(e) => {
          if (!wb.edit) {
            wb.beginEdit({ mode: 'edit', origin: 'bar', caret: e.currentTarget.selectionStart });
          } else if (wb.edit.origin !== 'bar') {
            wb.updateEdit({ origin: 'bar', mode: 'edit' });
          }
        }}
        onChange={(e) => {
          const t = e.currentTarget;
          if (!wb.edit) wb.beginEdit({ text: t.value, mode: 'edit', origin: 'bar', caret: t.selectionStart });
          else wb.updateEdit({ text: t.value, caret: t.selectionStart, point: null, origin: 'bar' });
          setAcIndex(0);
        }}
        onSelect={(e) => {
          const s = e.currentTarget.selectionStart;
          if (wb.edit && wb.edit.caret !== s && wb.edit.text === e.currentTarget.value) wb.updateEdit({ caret: s, point: null });
        }}
        onKeyDown={(e) => {
          const ed = wb.edit;
          if (!ed) return;
          if (acVisible && ac) {
            if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
              e.preventDefault();
              setAcIndex((i) => (i + (e.key === 'ArrowDown' ? 1 : -1) + ac.items.length) % ac.items.length);
              return;
            }
            if (e.key === 'Tab' || (e.key === 'Enter' && !e.altKey && !e.ctrlKey && !e.shiftKey)) {
              e.preventDefault();
              const r = applyAutocomplete(ed.text, ed.caret, ac.start, ac.items[Math.min(acIndex, ac.items.length - 1)]);
              wb.updateEdit({ text: r.text, caret: r.caret, point: null });
              return;
            }
            if (e.key === 'Escape') {
              e.preventDefault();
              setDismissed(`${ed.text}|${ed.caret}`);
              return;
            }
          }
          if (e.key === 'Enter' && e.altKey) {
            e.preventDefault();
            const s = e.currentTarget.selectionStart;
            wb.updateEdit({ text: ed.text.slice(0, s) + '\n' + ed.text.slice(e.currentTarget.selectionEnd), caret: s + 1 });
          } else if (e.key === 'Enter') {
            e.preventDefault();
            commit(e.shiftKey ? 'up' : 'down', e.ctrlKey);
          } else if (e.key === 'Tab') {
            e.preventDefault();
            commit(e.shiftKey ? 'left' : 'right');
          } else if (e.key === 'Escape') {
            e.preventDefault();
            wb.cancelEdit();
            onDone();
          } else if (e.key === 'F4') {
            e.preventDefault();
            const r = toggleAbsolute(ed.text, e.currentTarget.selectionStart);
            if (r) wb.updateEdit({ text: r.text, caret: r.caret, point: null });
          }
        }}
      />
      {acVisible && ac && rect && (
        <FunctionList
          items={ac.items}
          index={Math.min(acIndex, ac.items.length - 1)}
          x={rect.left}
          y={rect.bottom + 2}
          fixed
          onPick={(name) => {
            const ed = wb.edit;
            if (!ed) return;
            const r = applyAutocomplete(ed.text, ed.caret, ac.start, name);
            wb.updateEdit({ text: r.text, caret: r.caret, point: null });
            inputRef.current?.focus();
          }}
        />
      )}
      {hint && rect && <FunctionHint name={hint} x={rect.left} y={rect.bottom + 2} fixed />}
    </div>
  );
}
