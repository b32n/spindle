// The link rules live in `shared` (the editor applies them too); the reader and the writer use them from here.
export {
  MAX_LOCATION_CHARS,
  MAX_TOOLTIP_CHARS,
  MAX_URL_CHARS,
  checkLinkAddress,
  cleanLocation,
  cleanTooltip,
  readLinkTarget,
  writableLink,
} from '@b32nio/spindle-shared';
export type { AddressCheck, LinkRead, LinkRefusal } from '@b32nio/spindle-shared';
