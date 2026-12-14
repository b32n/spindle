/**
 * The vocabulary of the harness's own packages (`safety.ts`, `probe-budgets.ts`): namespaces, the content types part and a relationships part,
 * as text. Nothing here imports an importer, so a probe is not built by the code it judges.
 */
export const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
export const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const NS_OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
export const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const NS_PRES = 'http://schemas.openxmlformats.org/presentationml/2006/main';
export const NS_DRAW = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const NS_WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export const content = (overrides: Array<[string, string]>): string =>
  `${XML}<Types xmlns="${NS_CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides
    .map(([part, type]) => `<Override PartName="/${part}" ContentType="${type}"/>`)
    .join('')}</Types>`;

export const rels = (items: Array<[string, string, string]>): string =>
  `${XML}<Relationships xmlns="${NS_REL}">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${NS_OD}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
