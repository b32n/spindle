import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { NotesFormatBar } from './NotesFormatBar';

jest.mock('./notes-edit', () => ({
  runOnView: jest.fn((ref: { current: unknown }, fn: (v: unknown) => void, e: { preventDefault(): void }) => { e.preventDefault(); if (ref.current) fn(ref.current); }),
  toggleNotesMark: jest.fn(),
  toggleList: jest.fn(),
}));
import { toggleList, toggleNotesMark } from './notes-edit';

const buttons = (el: React.ReactElement): Array<React.ReactElement<{ 'aria-label': string; onMouseDown: (e: { preventDefault(): void }) => void; onClick: (e: { preventDefault(): void; detail: number }) => void }>> => {
  const out: Array<React.ReactElement<{ 'aria-label': string; onMouseDown: (e: { preventDefault(): void }) => void; onClick: (e: { preventDefault(): void; detail: number }) => void }>> = [];
  const walk = (n: React.ReactNode) => {
    if (!React.isValidElement(n)) return;
    const p = n.props as { children?: React.ReactNode; onMouseDown?: unknown };
    if (n.type === 'button') out.push(n as never);
    React.Children.forEach(p.children, walk);
  };
  walk(el);
  return out;
};

describe('NotesFormatBar', () => {
  it('renders a named toolbar with the five buttons', () => {
    const html = renderToStaticMarkup(<NotesFormatBar viewRef={{ current: null }} />);
    expect(html).toContain('role="toolbar"');
    for (const l of ['Bold notes text', 'Italic notes text', 'Underline notes text', 'Bulleted notes list', 'Numbered notes list']) expect(html).toContain(`aria-label="${l}"`);
  });

  it('each button acts on the mounted view on mousedown without taking focus', () => {
    const view = { v: 1 };
    const bs = buttons(NotesFormatBar({ viewRef: { current: view as never } }));
    expect(bs).toHaveLength(5);
    const e = { preventDefault: jest.fn() };
    bs.forEach((b) => b.props.onMouseDown(e));
    expect(e.preventDefault).toHaveBeenCalledTimes(5);
    expect(toggleNotesMark).toHaveBeenNthCalledWith(1, view, 'bold');
    expect(toggleNotesMark).toHaveBeenNthCalledWith(2, view, 'italic');
    expect(toggleNotesMark).toHaveBeenNthCalledWith(3, view, 'underline');
    expect(toggleList).toHaveBeenNthCalledWith(1, view, 'bullet');
    expect(toggleList).toHaveBeenNthCalledWith(2, view, 'number');
  });

  it('a pointerless click (screen reader, keyboard) acts too, while a pointer click leaves it to mousedown', () => {
    const view = { v: 1 };
    const bs = buttons(NotesFormatBar({ viewRef: { current: view as never } }));
    jest.clearAllMocks();
    const synth = { preventDefault: jest.fn(), detail: 0 };
    bs.forEach((b) => b.props.onClick(synth));
    expect(synth.preventDefault).toHaveBeenCalledTimes(5);
    expect(toggleNotesMark).toHaveBeenCalledTimes(3);
    expect(toggleList).toHaveBeenCalledTimes(2);
    jest.clearAllMocks();
    bs.forEach((b) => b.props.onClick({ preventDefault: jest.fn(), detail: 1 }));
    expect(toggleNotesMark).not.toHaveBeenCalled();
    expect(toggleList).not.toHaveBeenCalled();
  });
});
