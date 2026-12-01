import React, { memo, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import type { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { menuKeyAction, stepIndex } from './menuKeys';
import { MAX_NAME_ROWS, emptyForm, formOf, nameRows, removeName, saveName, visibleRows, type NameForm, type NameRow, type SaveTarget } from './nameManager';

export interface NameManagerModalProps {
  workbook: WorkbookImpl;
  /** A reference (the selection) the dialog opens a new name for; without it the dialog opens on the list. */
  initialReference?: string;
  /** No name can be added, changed or deleted. */
  readOnly?: boolean;
  onClose: () => void;
}

/** The filter box is shown from this many names (a short list needs none). */
const FILTER_FROM = 8;

interface FormState {
  target: SaveTarget;
  values: NameForm;
  error?: string;
  field?: 'name' | 'refersTo' | 'scope';
}

/**
 * The name manager: the list of defined names (name, what it refers to, scope), and a form to add, change and delete one. Everything works from the
 * keyboard: the list is a listbox (arrows, Home and End move, Enter changes the name, Delete deletes it), the form is submitted with Enter and left
 * with Escape (Escape on the list closes the dialog), and Tab stays inside the dialog. What a save and a delete do is in `nameManager.ts`.
 */
export const NameManagerModal = memo(function NameManagerModal({ workbook, initialReference, readOnly = false, onClose }: NameManagerModalProps) {
  const [selected, setSelected] = useState(0);
  const [form, setForm] = useState<FormState | undefined>(
    initialReference !== undefined && !readOnly ? { target: { kind: 'add' }, values: emptyForm(initialReference) } : undefined
  );
  const dialogRef = useRef<HTMLDivElement>(null);
  const listRef = useRef<HTMLDivElement>(null);
  const nameInputRef = useRef<HTMLInputElement>(null);
  const refersInputRef = useRef<HTMLInputElement>(null);

  const [filter, setFilter] = useState('');

  // (the rows are made again only when a name changes here (a save, a delete), never on a keystroke in the form or the filter: with 20,000 names,
  // rendering every definition's text again is what a keystroke must not cost; and the page holds at most MAX_NAME_ROWS rows, the filter narrows them)
  const [allRows, setAllRows] = useState(() => nameRows(workbook));
  const shown = useMemo(() => visibleRows(allRows, filter), [allRows, filter]);
  const rows = shown.rows;
  const current: NameRow | undefined = rows[Math.min(selected, rows.length - 1)];

  // focus: the name of a new name, the definition of an edited one, else the list
  const formKind = form?.target.kind;
  // (a layout effect: the element that had the focus is gone when the form closes, and the next key must already reach the dialog)
  useLayoutEffect(() => {
    const target = formKind === undefined ? listRef.current : formKind === 'add' ? nameInputRef.current : refersInputRef.current;
    target?.focus();
  }, [formKind]);

  const openAdd = useCallback(() => {
    if (!readOnly) setForm({ target: { kind: 'add' }, values: emptyForm(initialReference ?? '') });
  }, [readOnly, initialReference]);
  const openEdit = useCallback(() => {
    if (!readOnly && current) setForm({ target: { kind: 'edit', row: current }, values: formOf(current) });
  }, [readOnly, current]);
  const remove = useCallback(() => {
    if (readOnly || !current) return;
    removeName(workbook, current);
    setSelected((i) => Math.max(0, Math.min(i, rows.length - 2)));
    setAllRows(nameRows(workbook));
    setTimeout(() => listRef.current?.focus(), 0);
  }, [readOnly, current, workbook, rows]);

  const submit = useCallback(
    (e: { preventDefault: () => void }) => {
      e.preventDefault();
      // (only the form's own submit gets here, so there is a form)
      const open = form as FormState;
      const result = saveName(workbook, open.target, open.values);
      if (!result.ok) {
        setForm({ ...open, error: result.error, field: result.field });
        return;
      }
      const scopeId = open.target.kind === 'add' ? open.values.scope : open.target.row.scopeId ?? '';
      const isSaved = (r: NameRow): boolean => r.name === result.name && (r.scopeId ?? '') === scopeId;
      // the saved name is shown selected: under the filter when it matches, else without it (and when it is past the rows shown, the filter is its name)
      const all = nameRows(workbook);
      let next = filter;
      let at = visibleRows(all, next).rows.findIndex(isSaved);
      if (at < 0) {
        next = '';
        at = visibleRows(all, next).rows.findIndex(isSaved);
      }
      if (at < 0) {
        next = result.name;
        at = visibleRows(all, next).rows.findIndex(isSaved);
      }
      setFilter(next);
      setSelected(Math.max(0, at));
      setForm(undefined);
      setAllRows(all);
    },
    [form, workbook, filter]
  );

  const onListKeyDown = (e: React.KeyboardEvent) => {
    const action = menuKeyAction(e.key);
    if (action === 'next' || action === 'prev' || action === 'first' || action === 'last') {
      e.preventDefault();
      setSelected(stepIndex(action, current ? rows.indexOf(current) : -1, rows.length));
    } else if (action === 'activate' && e.key === 'Enter') {
      e.preventDefault();
      openEdit();
    } else if (e.key === 'Delete') {
      e.preventDefault();
      remove();
    }
  };

  // Escape leaves the form, or closes the dialog. It is taken at the document, in the capture phase, while the dialog is open, not only on the dialog:
  // the grid gives the canvas the focus again in a frame after an edit commit or a change of the active cell, so after a fast Enter and Ctrl+F3 the
  // focus can be pulled out of the dialog, and an Escape on the dialog's own keydown would then go to the grid with the dialog still open.
  // (the latest handler is in a ref: the listener is added once and removed when the dialog closes)
  const escapeRef = useRef<() => void>(() => {});
  escapeRef.current = () => {
    if (form) setForm(undefined);
    else onClose();
  };
  useEffect(() => {
    const onDocumentKeyDown = (e: KeyboardEvent) => {
      if (e.key !== 'Escape') return;
      e.preventDefault();
      e.stopPropagation();
      escapeRef.current();
    };
    document.addEventListener('keydown', onDocumentKeyDown, true);
    return () => document.removeEventListener('keydown', onDocumentKeyDown, true);
  }, []);

  // Tab goes round inside the dialog
  const onDialogKeyDown = (e: React.KeyboardEvent) => {
    // the dialog owns the keyboard: the grid's shortcuts (Delete, Ctrl+Z...) behind it must not see these keys
    e.stopPropagation();
    if (e.key === 'Tab') {
      const items = Array.from(dialogRef.current?.querySelectorAll<HTMLElement>('button:not(:disabled), input, select, [tabindex="0"]') ?? []);
      const at = items.indexOf(document.activeElement as HTMLElement);
      if (items.length > 0 && ((e.shiftKey && at <= 0) || (!e.shiftKey && at === items.length - 1))) {
        e.preventDefault();
        items[e.shiftKey ? items.length - 1 : 0].focus();
      }
    }
  };

  const set = (patch: Partial<NameForm>) => form && setForm({ ...form, values: { ...form.values, ...patch }, error: undefined, field: undefined });
  const sheets = Array.from(workbook.sheets.values());
  const editing = form?.target.kind === 'edit' ? form.target.row : undefined;

  return (
    <div style={backdropStyle} onClick={onClose}>
      <div
        ref={dialogRef}
        role="dialog"
        aria-modal="true"
        aria-labelledby="name-manager-title"
        data-testid="name-manager"
        style={dialogStyle}
        onClick={(e) => e.stopPropagation()}
        onKeyDown={onDialogKeyDown}
      >
        <h2 id="name-manager-title" style={titleStyle}>
          Name manager
        </h2>
        {(allRows.length > FILTER_FROM || filter !== '') && (
          <input
            type="search"
            data-testid="name-filter"
            aria-label="Filter the names"
            placeholder="Filter by name, definition or sheet"
            value={filter}
            onChange={(e) => {
              setFilter(e.target.value);
              setSelected(0);
            }}
            style={{ ...inputStyle, marginBottom: 8 }}
          />
        )}
        <div
          ref={listRef}
          role="listbox"
          aria-label="Defined names"
          aria-activedescendant={current ? `name-row-${rows.indexOf(current)}` : undefined}
          tabIndex={0}
          data-testid="name-manager-list"
          style={listStyle}
          onKeyDown={onListKeyDown}
        >
          {rows.length === 0 && <div style={emptyStyle}>{allRows.length === 0 ? 'No names yet.' : 'No name matches the filter.'}</div>}
          {rows.map((row, i) => (
            <div
              key={row.key}
              id={`name-row-${i}`}
              role="option"
              aria-selected={row === current}
              data-testid="name-row"
              data-name={row.name}
              style={{ ...rowStyle, ...(row === current ? rowSelectedStyle : {}) }}
              onClick={() => setSelected(i)}
              onDoubleClick={() => {
                setSelected(i);
                if (!readOnly) setForm({ target: { kind: 'edit', row }, values: formOf(row) });
              }}
            >
              <span style={{ ...cellStyle, fontWeight: 600 }}>{row.name}</span>
              <span style={{ ...cellStyle, flex: 2, fontFamily: 'ui-monospace, monospace' }}>{row.refersTo}</span>
              <span style={cellStyle}>{row.scopeLabel}</span>
              {!row.evaluable && (
                <span style={noteStyle} title="Kept as text and written back as it is: the editor cannot calculate this definition (a relative reference such as A1, a table reference, a syntax it does not know). A formula that uses it keeps its saved value.">
                  not calculated
                </span>
              )}
            </div>
          ))}
        </div>
        {(shown.total > rows.length || filter !== '') && (
          <div role="status" data-testid="name-count" style={emptyStyle}>
            {shown.total > rows.length ? `Showing the first ${MAX_NAME_ROWS} of ${shown.total.toLocaleString('en-US')} names: type in the filter to narrow the list.` : `${shown.total.toLocaleString('en-US')} of ${allRows.length.toLocaleString('en-US')} names.`}
          </div>
        )}

        {form ? (
          <form onSubmit={submit} style={formStyle} aria-label={form.target.kind === 'add' ? 'New name' : 'Edit name'}>
            <label style={labelStyle}>
              Name
              <input
                ref={nameInputRef}
                type="text"
                data-testid="name-input"
                value={form.values.name}
                readOnly={!!editing?.builtin}
                aria-invalid={form.field === 'name' ? true : undefined}
                aria-describedby={form.error ? 'name-manager-error' : undefined}
                onChange={(e) => set({ name: e.target.value })}
                style={inputStyle}
              />
            </label>
            <label style={labelStyle}>
              Scope
              <select
                data-testid="name-scope"
                value={form.values.scope}
                disabled={form.target.kind === 'edit'}
                onChange={(e) => set({ scope: e.target.value })}
                style={inputStyle}
              >
                <option value="">Workbook</option>
                {sheets.map((sheet) => (
                  <option key={sheet.id} value={sheet.id}>
                    {sheet.name}
                  </option>
                ))}
              </select>
            </label>
            <label style={labelStyle}>
              Refers to
              <input
                ref={refersInputRef}
                type="text"
                data-testid="name-refers-to"
                value={form.values.refersTo}
                aria-invalid={form.field === 'refersTo' ? true : undefined}
                aria-describedby={form.error ? 'name-manager-error' : undefined}
                onChange={(e) => set({ refersTo: e.target.value })}
                placeholder="Sheet1!$A$1:$B$3, 0.05 or a formula"
                style={{ ...inputStyle, fontFamily: 'ui-monospace, monospace' }}
              />
            </label>
            <label style={labelStyle}>
              Comment
              <input type="text" data-testid="name-comment" value={form.values.comment} maxLength={255} onChange={(e) => set({ comment: e.target.value })} style={inputStyle} />
            </label>
            {form.error && (
              <div id="name-manager-error" role="alert" data-testid="name-error" style={errorStyle}>
                {form.error}
              </div>
            )}
            <div style={buttonRowStyle}>
              <button type="submit" data-testid="name-save" style={primaryButtonStyle}>
                Save
              </button>
              <button type="button" data-testid="name-cancel" onClick={() => setForm(undefined)} style={buttonStyle}>
                Cancel
              </button>
            </div>
          </form>
        ) : (
          <div style={buttonRowStyle}>
            <button type="button" data-testid="name-new" disabled={readOnly} onClick={openAdd} style={buttonStyle}>
              New…
            </button>
            <button type="button" data-testid="name-edit" disabled={readOnly || !current} onClick={openEdit} style={buttonStyle}>
              Edit…
            </button>
            <button type="button" data-testid="name-delete" disabled={readOnly || !current} onClick={remove} style={buttonStyle}>
              Delete
            </button>
            <span style={{ flex: 1 }} />
            <button type="button" data-testid="name-close" onClick={onClose} style={primaryButtonStyle}>
              Close
            </button>
          </div>
        )}
      </div>
    </div>
  );
});

const backdropStyle: React.CSSProperties = {
  position: 'fixed',
  inset: 0,
  backgroundColor: 'rgba(0, 0, 0, 0.5)',
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'center',
  zIndex: 10000,
};
const dialogStyle: React.CSSProperties = {
  backgroundColor: '#ffffff',
  borderRadius: '8px',
  boxShadow: '0 4px 16px rgba(0, 0, 0, 0.2)',
  padding: '20px 24px',
  width: 620,
  maxWidth: '92vw',
  fontFamily: 'inherit',
};
const titleStyle: React.CSSProperties = { margin: '0 0 12px 0', fontSize: '18px', fontWeight: 500, color: '#202124' };
const listStyle: React.CSSProperties = { border: '1px solid #e8eaed', borderRadius: '4px', height: 180, overflowY: 'auto', marginBottom: 12 };
const emptyStyle: React.CSSProperties = { padding: 12, color: '#5f6368', fontSize: 13 };
const rowStyle: React.CSSProperties = { display: 'flex', gap: 8, padding: '6px 10px', fontSize: 13, color: '#202124', cursor: 'default', alignItems: 'center' };
const rowSelectedStyle: React.CSSProperties = { backgroundColor: '#e8f0fe', outline: '1px solid #1a73e8' };
const cellStyle: React.CSSProperties = { flex: 1, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' };
const noteStyle: React.CSSProperties = { fontSize: 11, color: '#92400e', backgroundColor: '#fef3c7', border: '1px solid #b45309', borderRadius: 999, padding: '0 6px' };
const formStyle: React.CSSProperties = { display: 'grid', gap: 8 };
const labelStyle: React.CSSProperties = { display: 'grid', gap: 4, fontSize: 13, color: '#5f6368', fontWeight: 500 };
const inputStyle: React.CSSProperties = { padding: '6px 10px', border: '1px solid #e8eaed', borderRadius: 4, fontSize: 14, boxSizing: 'border-box', width: '100%' };
const errorStyle: React.CSSProperties = { color: '#b91c1c', fontSize: 13 };
const buttonRowStyle: React.CSSProperties = { display: 'flex', gap: 8, marginTop: 4 };
const buttonStyle: React.CSSProperties = { padding: '7px 14px', border: '1px solid #e8eaed', borderRadius: 4, backgroundColor: '#ffffff', color: '#202124', cursor: 'pointer', fontSize: 13 };
const primaryButtonStyle: React.CSSProperties = { ...buttonStyle, backgroundColor: '#1a73e8', color: '#ffffff', borderColor: '#1a73e8' };
