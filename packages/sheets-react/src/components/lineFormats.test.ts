import { lineFormatsByIndex } from './lineFormats';

const styles = { get: (id: string) => (id === 's1' ? { bold: true } : undefined) };
const formats = { get: (id: string) => (id === 'f1' ? { type: 'currency' as const } : undefined) };
const indexes = new Map([['a', 0], ['b', 4]]);
const indexOf = (id: string) => indexes.get(id);

describe('lineFormatsByIndex', () => {
  it('is nothing for no formats', () => {
    expect(lineFormatsByIndex(undefined, indexOf, styles, formats)).toBeUndefined();
    expect(lineFormatsByIndex(new Map(), indexOf, styles, formats)).toBeUndefined();
  });

  it('maps the ids to indexes with the style and the number format they name', () => {
    const out = lineFormatsByIndex(new Map([['a', { styleId: 's1', formatId: 'f1' }], ['b', { styleId: 's1' }]]), indexOf, styles, formats);
    expect([...out!]).toEqual([[0, { style: { bold: true }, format: { type: 'currency' } }], [4, { style: { bold: true }, format: undefined }]]);
  });

  it('leaves out a line that is gone and gives none for an id the pools do not hold', () => {
    const out = lineFormatsByIndex(new Map([['gone', { styleId: 's1' }], ['a', { styleId: 'old', formatId: 'old' }], ['b', { formatId: 'f1' }]]), indexOf, styles, formats);
    expect([...out!]).toEqual([[0, { style: undefined, format: undefined }], [4, { style: undefined, format: { type: 'currency' } }]]);
  });

  it('is an empty map when every line is gone', () => {
    expect(lineFormatsByIndex(new Map([['gone', { styleId: 's1' }]]), indexOf, styles, formats)?.size).toBe(0);
  });
});
