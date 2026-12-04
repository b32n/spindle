import type { SpreadsheetLink } from './export/xlsx/types';

// ---------------------------------------------------------------------------
// Which hyperlinks the editor accepts (S10, decision SD12): an external address with the scheme `http`, `https`, `mailto` or `tel`, and an
// internal `location` (a cell, a range or a name of the workbook). Anything else (`javascript:`, `vbscript:`, `data:`, `file:`, a relative
// path, a scheme dressed up with blanks, control characters or percent escapes, or a blank inside an http or https address) is never a link: the cell keeps its text and the target is not
// kept. The test is strict on purpose (the address must START with an allowed scheme as written, after the blanks at its ends) rather than a
// list of bad schemes, so a trick nobody thought of is refused too. Reader and writer use these functions, so what the reader lets in is what the
// writer writes and nothing else. One normalisation: a plain space in a `mailto:` or `tel:` address (a phone number as typed) is kept as `%20`, reported as
// `xlsx.links.addressEncoded` (`approximated`); Excel itself was not run on such a target (D8).
// ---------------------------------------------------------------------------

/** Longest address Excel accepts for a link (2,084 characters including the terminator). */
export const MAX_URL_CHARS = 2083;
/** Longest `location` and tooltip (Excel's own limits: 255). */
export const MAX_LOCATION_CHARS = 255;
export const MAX_TOOLTIP_CHARS = 255;

const ALLOWED = /^(?:https?|mailto|tel):/i;
/** Control characters, no-break and other unusual spaces, zero-width and direction marks: none belongs in an address (a browser drops some of them, which is how `java\tscript:` works). */
// eslint-disable-next-line no-control-regex
const HIDDEN = /[\x00-\x1f\x7f-\x9f\xa0\u{1680}\u{180e}\u{2000}-\u{200f}\u{2028}-\u{202f}\u{205f}-\u{2064}\u{2066}-\u{206f}\u{3000}\u{feff}\u{fff9}-\u{fffb}]/u;
/** The schemes whose address is not a path, so that a plain space in it is written as `%20` (a phone number as typed, a mail subject): `mailto:` and `tel:` only. A plain space is the only blank `HIDDEN` leaves: every other whitespace character (tab, line break, no-break, ideographic) is refused there; in an http or https address a plain space is refused too (`https://a b`). */
const SPACED = /^(?:mailto|tel):/i;
/** An http or https address with an empty authority (`https://`, `https:///x`, `http://?q`), or a mail or phone address that starts with a blank. */
const NO_TARGET = /^(?:https?:\/\/(?:[/?#]|$)|(?:mailto|tel): )/i;
/** The same, without the tab and the line breaks a tooltip may have. */
// eslint-disable-next-line no-control-regex
const HIDDEN_IN_TEXT = /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\xa0\u{1680}\u{180e}\u{2000}-\u{200f}\u{2028}-\u{202f}\u{205f}-\u{2064}\u{2066}-\u{206f}\u{3000}\u{feff}\u{fff9}-\u{fffb}]/gu;

/** Why an address is refused: `empty`, `long` (over {@link MAX_URL_CHARS}), `hidden` (a control, invisible or whitespace character inside the address) or `scheme` (anything but an allowed scheme, a relative path included). */
export type LinkRefusal = 'empty' | 'long' | 'hidden' | 'scheme';

/** `encoded` is set when plain spaces of a `mailto:` or `tel:` address were written as `%20` (so `url` differs from the text checked beyond its trimmed ends). */
export type AddressCheck = { ok: true; url: string; encoded?: true } | { ok: false; reason: LinkRefusal };

/** Whether an external address may be a link; `url` is the address without the blanks at its ends. Never throws; the text may be of any length (only its first characters are looked at beyond the limit). */
export function checkLinkAddress(raw: unknown): AddressCheck {
  if (typeof raw !== 'string') return { ok: false, reason: 'empty' };
  // (a text far over the limit is not copied by `trim`)
  if (raw.length > MAX_URL_CHARS + 64) return { ok: false, reason: 'long' };
  const url = raw.trim();
  if (url.length === 0) return { ok: false, reason: 'empty' };
  if (url.length > MAX_URL_CHARS) return { ok: false, reason: 'long' };
  if (HIDDEN.test(url)) return { ok: false, reason: 'hidden' };
  const spaced = url.includes(' ');
  // (a plain space is encoded in a mail or phone address only: no browser reads an http address with a blank in it the same way)
  if (spaced && !SPACED.test(url)) return { ok: false, reason: 'hidden' };
  const scheme = ALLOWED.exec(url);
  if (scheme === null || url.length === scheme[0].length) return { ok: false, reason: 'scheme' };
  // (no host after `http://`, no blank right after `mailto:` or `tel:`: nothing to open)
  if (NO_TARGET.test(url)) return { ok: false, reason: 'scheme' };
  if (!spaced) return { ok: true, url };
  const encoded = url.split(' ').join('%20');
  return encoded.length > MAX_URL_CHARS ? { ok: false, reason: 'long' } : { ok: true, url: encoded, encoded: true };
}

/** A `location` (a cell, a range or a name, as in a formula): bounded text without control characters, or `undefined`. It is resolved when the link is followed, not here (the sheet may be renamed or the name added later). */
export function cleanLocation(raw: unknown): string | undefined {
  if (typeof raw !== 'string' || raw.length > MAX_LOCATION_CHARS + 64) return undefined;
  const location = raw.trim();
  return location.length === 0 || location.length > MAX_LOCATION_CHARS || HIDDEN.test(location) ? undefined : location;
}

/** A tooltip as plain text: at most {@link MAX_TOOLTIP_CHARS} characters, invisible and control characters taken out (tabs and line breaks stay); `undefined` when nothing is left. */
export function cleanTooltip(raw: unknown): string | undefined {
  if (typeof raw !== 'string') return undefined;
  const cut = raw.length > MAX_TOOLTIP_CHARS * 2 ? raw.slice(0, MAX_TOOLTIP_CHARS * 2) : raw;
  const text = cut.replace(HIDDEN_IN_TEXT, '').trim();
  if (text.length === 0) return undefined;
  const bounded = text.length > MAX_TOOLTIP_CHARS ? text.slice(0, MAX_TOOLTIP_CHARS).replace(/[\uD800-\uDBFF]$/, '') : text;
  // (a copy: a slice of a long text keeps all of it alive)
  return `\0${bounded}`.slice(1);
}

export type LinkRead =
  | { kind: 'link'; link: string | SpreadsheetLink }
  /** The link is not kept; `reason` says why (for the report). */
  | { kind: 'refused'; reason: LinkRefusal }
  | { kind: 'none' };

/**
 * What a `<hyperlink>` of the file is as a link of the editor. `target` is the relationship's address (external), `location` the place
 * inside the workbook. With both (an address with a fragment) the location becomes the fragment of an `http`/`https` address that has none.
 * A plain address with no tooltip is the string itself; anything else is an object.
 */
export function readLinkTarget(target: string | undefined, location: string | undefined, tooltip: string | undefined): LinkRead {
  const tip = cleanTooltip(tooltip);
  const place = cleanLocation(location);
  if (target !== undefined) {
    const checked = checkLinkAddress(target);
    if (!checked.ok) return { kind: 'refused', reason: checked.reason };
    let url = checked.url;
    if (place !== undefined && !url.includes('#') && /^https?:/i.test(url) && url.length + place.length < MAX_URL_CHARS) url = `${url}#${place}`;
    return { kind: 'link', link: tip === undefined ? url : { url, tooltip: tip } };
  }
  if (place === undefined) return location === undefined ? { kind: 'none' } : { kind: 'refused', reason: 'hidden' };
  return { kind: 'link', link: tip === undefined ? { location: place } : { location: place, tooltip: tip } };
}

/** A link as the writer writes it, or `undefined` for anything that is not a valid link (a hostile value from a peer included): the checks above, again. */
export function writableLink(value: unknown): { url?: string; location?: string; tooltip?: string } | undefined {
  if (typeof value === 'string') {
    const checked = checkLinkAddress(value);
    return checked.ok ? { url: checked.url } : undefined;
  }
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return undefined;
  const { url, location, tooltip } = value as { url?: unknown; location?: unknown; tooltip?: unknown };
  const tip = cleanTooltip(tooltip);
  if (url !== undefined) {
    const checked = checkLinkAddress(url);
    return checked.ok ? { url: checked.url, ...(tip === undefined ? {} : { tooltip: tip }) } : undefined;
  }
  const place = cleanLocation(location);
  return place === undefined ? undefined : { location: place, ...(tip === undefined ? {} : { tooltip: tip }) };
}
