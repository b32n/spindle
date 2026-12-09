import type { CellStyle } from './types';
import { cfStyleOf, CF_BAR, CF_BOLD, CF_BORDER_BOTTOM, CF_BORDER_LEFT, CF_BORDER_RIGHT, CF_BORDER_TOP, CF_DECORATION, CF_FILL, CF_FONT_COLOR, CF_ICON, CF_ITALIC, CF_NUMBER_FORMAT, overlayCfStyle, prepareCfFormat, takeCfGroups } from './cf-style';

// What a differential format does to a cell's style: the fields it sets in the editor's vocabulary, the groups two rules compete for, and the overlay over a cell's own style.

describe('prepareCfFormat', () => {
  it('makes the editor style of a format and the groups it sets', () => {
    const p = prepareCfFormat({ bold: false, italic: true, fontColor: '#112233', backgroundColor: '#ffeeaa' });
    expect(p.style).toEqual({ bold: false, italic: true, fontColor: '#112233', backgroundColor: '#ffeeaa' });
    expect(p.mask).toBe(CF_BOLD | CF_ITALIC | CF_FONT_COLOR | CF_FILL);
    expect(p.format).toBeUndefined();
  });

  it('maps the underline, its kind and the strike-through to the editor decoration, whichever way they are set', () => {
    expect(prepareCfFormat({ underline: true }).style).toEqual({ textDecoration: 'underline', strikethrough: false });
    expect(prepareCfFormat({ underline: true, strikethrough: false }).style).toEqual({ textDecoration: 'underline', strikethrough: false });
    expect(prepareCfFormat({ underline: true, underlineKind: 'double', strikethrough: true }).style).toEqual({ textDecoration: 'underline', underlineKind: 'double', strikethrough: true });
    expect(prepareCfFormat({ strikethrough: true }).style).toEqual({ textDecoration: 'line-through' });
    expect(prepareCfFormat({ underline: false, strikethrough: true }).style).toEqual({ textDecoration: 'line-through' });
    // (switched off: the underline goes, with the strike-through; or only the strike-through goes)
    expect(prepareCfFormat({ underline: false }).style).toEqual({ textDecoration: 'none', strikethrough: false });
    expect(prepareCfFormat({ strikethrough: false }).style).toEqual({ strikethrough: false });
    expect(prepareCfFormat({ underline: true }).mask).toBe(CF_DECORATION);
  });

  it('maps a pattern with its colour (a pattern needs both colours of the model) and a background alone', () => {
    expect(prepareCfFormat({ fillPattern: 'darkGrid', patternColor: '#010203', backgroundColor: '#040506' }).style).toEqual({ fillPattern: 'darkGrid', patternColor: '#010203', backgroundColor: '#040506' });
    expect(prepareCfFormat({ fillPattern: 'darkGrid' }).style).toEqual({});
    expect(prepareCfFormat({ fillPattern: 'darkGrid' }).mask).toBe(0);
    expect(prepareCfFormat({ fillPattern: 'darkGrid', patternColor: '#010203' }).mask).toBe(CF_FILL);
  });

  it('maps the borders to the shorthand of a cell (black when the format has no colour) and keeps the kind a shorthand does not say', () => {
    const p = prepareCfFormat({ borderTop: { style: 'thin', color: '#ff0000' }, borderRight: { style: 'dashed' }, borderBottom: { style: 'hair' }, borderLeft: { style: 'double', color: '#00ff00' } });
    expect(p.style).toEqual({
      borderTop: '1px solid #ff0000',
      borderRight: '1px dashed #000000',
      borderBottom: '1px dotted #000000',
      borderBottomKind: 'hair',
      borderLeft: '3px double #00ff00',
    });
    expect(p.mask).toBe(CF_BORDER_TOP | CF_BORDER_RIGHT | CF_BORDER_BOTTOM | CF_BORDER_LEFT);
  });

  it('makes the number format of a code with the function a file import uses for a cell, and replaces nothing when there is none', () => {
    const p = prepareCfFormat({ numberFormat: '0.00%' });
    expect(p.format).toEqual({ type: 'percentage', decimalPlaces: 2 });
    expect(p.mask).toBe(CF_NUMBER_FORMAT);
    expect(prepareCfFormat({ numberFormat: '[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy' }).format).toMatchObject({ type: 'custom' });
    expect(prepareCfFormat({}).mask).toBe(0);
  });
});

describe('takeCfGroups', () => {
  it('copies the groups no rule of a higher priority has taken, and says which it copied', () => {
    const a = prepareCfFormat({ bold: true, fontColor: '#111111', backgroundColor: '#222222' });
    const into: Partial<CellStyle> = {};
    const first = takeCfGroups(into, a, 0);
    expect(first).toBe(CF_BOLD | CF_FONT_COLOR | CF_FILL);
    const b = prepareCfFormat({ bold: false, italic: true, fontColor: '#999999', borderTop: { style: 'thin' } });
    const second = takeCfGroups(into, b, first);
    expect(second).toBe(CF_ITALIC | CF_BORDER_TOP);
    expect(into).toEqual({ bold: true, fontColor: '#111111', backgroundColor: '#222222', italic: true, borderTop: '1px solid #000000' });
  });

  it('the groups of the data bar and the icon are bits of their own', () => {
    expect(CF_BAR & (CF_ICON | CF_NUMBER_FORMAT | CF_FILL)).toBe(0);
    expect(CF_ICON & (CF_NUMBER_FORMAT | CF_FILL)).toBe(0);
  });
});

describe('overlayCfStyle', () => {
  it('lays the fields of a rule over the cell’s own style into an object it reuses (every field written, none deleted: the object keeps one shape)', () => {
    const out: CellStyle = { bold: true, fontFamily: 'left over' };
    const base: CellStyle = { italic: true, fontColor: '#000000', backgroundColor: '#ffffff' };
    expect(overlayCfStyle(out, base, { fontColor: '#ff0000', bold: true })).toBe(out);
    expect(out).toEqual({ italic: true, fontColor: '#ff0000', backgroundColor: '#ffffff', bold: true });
    const keys = Object.keys(out);
    expect(overlayCfStyle(out, undefined, { bold: false })).toEqual({ bold: false });
    // (nothing of the earlier call is left, and no key was added or removed: a field that neither has is undefined)
    expect(Object.keys(out)).toEqual(keys);
    expect(out.fontFamily).toBeUndefined();
    expect(Object.values(out).filter((v) => v !== undefined)).toEqual([false]);
  });

  it('a rule that sets the fill without a pattern (a solid fill) replaces the pattern of the cell’s own fill, one that sets a pattern keeps its own, and one that sets no fill leaves the cell’s', () => {
    const out: CellStyle = {};
    const patterned: CellStyle = { backgroundColor: '#eeeeee', fillPattern: 'darkGrid', patternColor: '#000000' };
    expect(overlayCfStyle(out, patterned, { backgroundColor: '#ff0000' })).toEqual({ backgroundColor: '#ff0000' });
    expect(out.fillPattern).toBeUndefined();
    expect(out.patternColor).toBeUndefined();
    expect(overlayCfStyle(out, patterned, { backgroundColor: '#ff0000', fillPattern: 'lightGrid', patternColor: '#00ff00' })).toEqual({ backgroundColor: '#ff0000', fillPattern: 'lightGrid', patternColor: '#00ff00' });
    expect(overlayCfStyle(out, patterned, { bold: true })).toEqual({ ...patterned, bold: true });
    // (the pattern of a rule alone, with no colour behind it, is the rule's pattern over the cell's colour)
    expect(overlayCfStyle(out, patterned, { fillPattern: 'lightUp', patternColor: '#0000ff' })).toEqual({ backgroundColor: '#eeeeee', fillPattern: 'lightUp', patternColor: '#0000ff' });
  });

  it('a rule that only switches the strike-through off leaves a cell that was struck through with none, and leaves an underline alone', () => {
    const out: CellStyle = {};
    expect(overlayCfStyle(out, { textDecoration: 'line-through' }, { strikethrough: false })).toEqual({ textDecoration: 'none', strikethrough: false });
    expect(overlayCfStyle(out, { textDecoration: 'underline' }, { strikethrough: false })).toEqual({ textDecoration: 'underline', strikethrough: false });
    expect(overlayCfStyle(out, { textDecoration: 'line-through' }, { strikethrough: false, textDecoration: 'underline' })).toEqual({ textDecoration: 'underline', strikethrough: false });
  });
});

describe('cfStyleOf', () => {
  it('is the cell’s own style when the conditional format sets no style and no fill (nothing is written)', () => {
    const own: CellStyle = { bold: true };
    const out: CellStyle = { italic: true };
    expect(cfStyleOf(out, own, {})).toBe(own);
    expect(cfStyleOf(out, undefined, {})).toBeUndefined();
    expect(out).toEqual({ italic: true });
  });

  it('lays the rule’s style over the cell’s into the object it is given', () => {
    const out: CellStyle = {};
    expect(cfStyleOf(out, { bold: true, fontColor: '#000000' }, { style: { fontColor: '#ff0000' } })).toBe(out);
    expect(out).toEqual({ bold: true, fontColor: '#ff0000' });
  });

  it('a colour scale’s colour is the background, flat: the pattern of the cell’s own fill is not under it', () => {
    const out: CellStyle = {};
    cfStyleOf(out, { backgroundColor: '#eeeeee', fillPattern: 'darkGrid', patternColor: '#000000', bold: true }, { fill: '#123456' });
    expect(out).toEqual({ backgroundColor: '#123456', bold: true });
    cfStyleOf(out, undefined, { fill: '#654321', style: { italic: true } });
    expect(out).toEqual({ backgroundColor: '#654321', italic: true });
  });
});
