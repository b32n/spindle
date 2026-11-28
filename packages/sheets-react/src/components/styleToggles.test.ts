import { isStruck, isUnderlined, toggleStrikethrough, toggleUnderline, withBackgroundColor } from './styleToggles';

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
