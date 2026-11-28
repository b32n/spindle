import type { LineFormat } from './types';

/** The longest style, format or line id a column or row format may hold (ids the editor makes are 12 to 20 characters). */
export const MAX_LINE_ID_LENGTH = 64;

/** Whether `k` can be an id of a column or a row: a bounded string that is no key which poisons a plain object. */
export function isLineId(k: unknown): k is string {
  return typeof k === 'string' && k.length > 0 && k.length <= MAX_LINE_ID_LENGTH && k !== '__proto__' && k !== 'constructor' && k !== 'prototype';
}

/**
 * The column or row format a value stands for, with nothing but a string `styleId` and a string `formatId` (each bounded), or `undefined`
 * when there is none. A value comes from a collaborator, a file or a saved document and a cell typed into a formatted line starts with
 * this format: no other field (a link, a formula, a value) ever gets through.
 */
export function sanitizeLineFormat(value: unknown): LineFormat | undefined {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return undefined;
  const { styleId, formatId } = value as { styleId?: unknown; formatId?: unknown };
  const out: LineFormat = {};
  if (typeof styleId === 'string' && styleId.length > 0 && styleId.length <= MAX_LINE_ID_LENGTH) out.styleId = styleId;
  if (typeof formatId === 'string' && formatId.length > 0 && formatId.length <= MAX_LINE_ID_LENGTH) out.formatId = formatId;
  return out.styleId !== undefined || out.formatId !== undefined ? out : undefined;
}
