import { isStruck, isUnderlined, selectedFormatOf, styleShortcut, toggleStrikethrough, toggleUnderline, withBackgroundColor } from './styleToggles';

describe('underline and strike toggles', () => {
  it('toggles an underline alone on and off, clearing its variant', () => {
    expect(toggleUnderline({ bold: true })).toEqual({ bold: true, textDecoration: 'underline' });
    expect(toggleUnderline({ textDecoration: 'underline' })).toEqual({ textDecoration: 'none' });
    expect(toggleUnderline({ textDecoration: 'underline', underlineKind: 'double' })).toEqual({ textDecoration: 'none' });
  });

  it('turning a double underline off and on gives a single one', () => {
    const off = toggleUnderline({ textDecoration: 'underline', underlineKind: 'doubleAccounting' });
    expect(toggleUnderline(off)).toEqual({ textDecoration: 'underline' });
  });

  it('toggles a strike alone on and off', () => {
    expect(toggleStrikethrough({})).toEqual({ textDecoration: 'line-through' });
    expect(toggleStrikethrough({ textDecoration: 'line-through' })).toEqual({ textDecoration: 'none' });
    expect(toggleStrikethrough({ strikethrough: true })).toEqual({ textDecoration: 'none' });
  });

  it('removes the strike of an imported underline plus strike, and keeps the underline and its variant', () => {
    const imported = { textDecoration: 'underline' as const, underlineKind: 'double' as const, strikethrough: true };
    expect(isUnderlined(imported)).toBe(true);
    expect(isStruck(imported)).toBe(true);
    const noStrike = toggleStrikethrough(imported);
    expect(noStrike).toEqual({ textDecoration: 'underline', underlineKind: 'double' });
    expect(isStruck(noStrike)).toBe(false);
    expect(toggleStrikethrough(noStrike)).toEqual(imported);
  });

  it('removes the underline of an imported underline plus strike and keeps the strike', () => {
    const imported = { textDecoration: 'underline' as const, underlineKind: 'double' as const, strikethrough: true };
    const noUnderline = toggleUnderline(imported);
    expect(noUnderline).toEqual({ textDecoration: 'line-through' });
    expect(isStruck(noUnderline)).toBe(true);
    expect(isUnderlined(noUnderline)).toBe(false);
  });

  it('adds an underline to a struck cell and a strike to an underlined one without losing the other', () => {
    expect(toggleUnderline({ textDecoration: 'line-through' })).toEqual({ textDecoration: 'underline', strikethrough: true });
    expect(toggleStrikethrough({ textDecoration: 'underline' })).toEqual({ textDecoration: 'underline', strikethrough: true });
  });

  it('reads an undefined style as plain', () => {
    expect(isUnderlined(undefined)).toBe(false);
    expect(isStruck(undefined)).toBe(false);
  });
});

describe('withBackgroundColor', () => {
  it('sets the colour and drops the pattern and its colour', () => {
    expect(withBackgroundColor({ bold: true, fillPattern: 'darkGray', patternColor: '#112233', backgroundColor: '#ffffff' }, '#ff0000')).toEqual({ bold: true, backgroundColor: '#ff0000' });
  });
  it('removing the fill drops the pattern too', () => {
    const next = withBackgroundColor({ fillPattern: 'darkGray', patternColor: '#112233' }, undefined);
    expect(next.fillPattern).toBeUndefined();
    expect(next.patternColor).toBeUndefined();
    expect(next.backgroundColor).toBeUndefined();
  });
});

describe('styleShortcut', () => {
  it('toggles bold, italic and underline, and is nothing for another key', () => {
    expect(styleShortcut('b')!({})).toEqual({ bold: true });
    expect(styleShortcut('b')!({ bold: true })).toEqual({ bold: false });
    expect(styleShortcut('i')!({ bold: true })).toEqual({ bold: true, italic: true });
    expect(styleShortcut('i')!({ italic: true })).toEqual({ italic: false });
    expect(styleShortcut('u')!({})).toEqual({ textDecoration: 'underline' });
    expect(styleShortcut('u')!({ textDecoration: 'underline', strikethrough: undefined })).toEqual({ textDecoration: 'none' });
    expect(styleShortcut('x')).toBeUndefined();
    expect(styleShortcut('')).toBeUndefined();
  });
});

describe('selectedFormatOf', () => {
  const styles = { get: (id: string) => (id === 's1' ? { bold: true, italic: true, textDecoration: 'underline' as const, strikethrough: true, fontFamily: 'Arial', fontSize: 12, fontColor: '#111111', backgroundColor: '#222222', textAlign: 'center' as const, verticalAlign: 'top' as const, textWrap: true, textRotation: 30 } : undefined) };
  const formats = { get: (id: string) => (id === 'f1' ? { type: 'currency' as const } : undefined) };

  it('gives every field of the cell\'s style, its number format type and its link', () => {
    expect(selectedFormatOf({ value: 1, styleId: 's1', formatId: 'f1', hyperlink: 'https://x' } as never, styles, formats)).toEqual({
      bold: true, italic: true, underline: true, strikethrough: true, fontFamily: 'Arial', fontSize: 12, fontColor: '#111111', backgroundColor: '#222222',
      align: 'center', verticalAlign: 'top', textWrap: true, textRotation: 30, format: 'currency', hyperlink: 'https://x',
    });
  });

  it('gives a plain text cell for no cell, and for ids the pools do not hold', () => {
    const plain = { bold: undefined, italic: undefined, underline: false, strikethrough: false, fontFamily: undefined, fontSize: undefined, fontColor: undefined, backgroundColor: undefined, align: undefined, verticalAlign: undefined, textWrap: undefined, textRotation: undefined, hyperlink: undefined };
    expect(selectedFormatOf(undefined, styles, formats)).toEqual({ ...plain, format: 'text' });
    expect(selectedFormatOf({ value: 1 } as never, styles, formats)).toEqual({ ...plain, format: 'text' });
    expect(selectedFormatOf({ value: 1, styleId: 'gone', formatId: 'gone' } as never, styles, formats)).toEqual({ ...plain, format: undefined });
  });
});
