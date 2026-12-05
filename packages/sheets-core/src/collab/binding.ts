// Bridge a workbook's Y.Doc to the library's opaque CollabProvider transport.
//
// Same wire-level shape as docs:
//   'doc'        — y-protocols/sync messages (state vector exchange + updates)
//   'awareness'  — y-protocols/awareness encoded updates
//
// Outbound flow:
//   ydoc.on('update', origin=null)  → writeUpdate → provider.send('doc', …)
//   awareness.on('update')          → encodeAwarenessUpdate → provider.send('awareness', …)
//
// Inbound flow:
//   provider.onMessage('doc')        → readSyncMessage(…, origin=provider)
//                                     → ydoc.on('update', origin=provider)
//                                     → reload workbook from serialized Y.Doc
//   provider.onMessage('awareness')  → applyAwarenessUpdate
//
// v1 strategy for syncing remote changes back into WorkbookImpl: when a
// remote update lands, re-serialize the whole Y.Doc to WorkbookData and
// call workbook._reloadFromCollab(data). It's O(workbook size) per remote
// update but simple and correct. Granular Y.Map.observe per type is a
// future optimization for very large sheets.

import * as Y from 'yjs';
import {
  Awareness,
  applyAwarenessUpdate,
  encodeAwarenessUpdate,
  removeAwarenessStates,
} from 'y-protocols/awareness';
import * as syncProtocol from 'y-protocols/sync';
import * as encoding from 'lib0/encoding';
import * as decoding from 'lib0/decoding';
import { IndexeddbPersistence } from 'y-indexeddb';
import type { CollabIdentity, CollabProvider } from '@b32nio/spindle-shared';
import { connectAbortable, createAttachAbortError } from '@b32nio/spindle-shared';
import { createOpaqueStore, readOpaqueParts } from '@b32nio/spindle-shared/opaque';
import { MAX_OPAQUE_PART_BYTES, MAX_OPAQUE_TOTAL_BYTES } from '../opaque';

import {
  COLLAB_SCHEMA_VERSION,
  assertSchemaVersion,
  getWorkbookYTypes,
  clearStaleGenerations,
  readGeneration,
  hydrateYDocFromData,
  readSchemaVersion,
  stampSchemaVersion,
  dropOrphanNameKeys,
  dropOrphanThreadKeys,
  serializeYDocToData,
} from './y-schema';
import type { WorkbookData } from '../types';
import type { WorkbookImpl } from '../workbook';

// The initial seed is written under this origin so the UndoManager (which
// tracks null/undefined origins) never makes seeding the document undoable.
export const SEED_ORIGIN = Symbol('spindle-sheets-seed');

export interface CollabHandle {
  ydoc: Y.Doc;
  awareness: Awareness;
  identity: CollabIdentity;
  /**
   * Y.UndoManager tracking all local writes on the workbook's Y types.
   * WorkbookImpl.undo/redo route through this when collab is attached,
   * so undo produces inverse Y operations that broadcast to peers
   * instead of the snapshot-based path that bypasses the mirror.
   */
  undoManager: Y.UndoManager;
  detach(): void;
}

export interface AttachCollabOptions {
  /**
   * Optional roomId override. Defaults to the workbook's id once the Y.Doc
   * is hydrated.
   */
  roomId?: string;
  /**
   * When set, the Y.Doc is mirrored to IndexedDB under this key. Edits
   * survive a page refresh / offline period: on the next attach the Y.Doc
   * is restored from IndexedDB BEFORE deciding whether to hydrate from the
   * workbook's data. Browser-only — leave unset for server-side rendering.
   */
  persistenceKey?: string;
  /**
   * Aborts an in-flight attach: it tears down everything it set up, never seeds
   * the room, and rejects with an `AbortError`. The core classes pass one so that
   * `detachCollab()` cancels a pending `attachCollab()`.
   */
  signal?: AbortSignal;
}

/**
 * Hydrate a Y.Doc from the workbook's current data, attach it to the
 * provider, and return a live handle. The provider must NOT be connected
 * yet — attachCollabToWorkbook calls provider.connect(roomId) as the final
 * step so subscriptions are all in place before any inbound payload
 * arrives.
 */
export async function attachCollabToWorkbook(
  initialData: WorkbookData,
  workbook: WorkbookImpl,
  provider: CollabProvider,
  identity: CollabIdentity,
  options: AttachCollabOptions = {},
): Promise<CollabHandle> {
  const ydoc = new Y.Doc();

  // Optional IndexedDB persistence. Restore any prior local state FIRST,
  // then only hydrate from initialData if the doc came back empty —
  // otherwise we'd stack a duplicate copy on top of the restored one.
  let persistence: IndexeddbPersistence | undefined;
  if (options.persistenceKey) {
    persistence = new IndexeddbPersistence(options.persistenceKey, ydoc);
    await persistence.whenSynced;
    if (options.signal?.aborted) {
      void persistence.destroy();
      ydoc.destroy();
      throw createAttachAbortError();
    }
  }
  // Only locally-restored content might be missing from the relay and need
  // re-contributing; a joiner's replay and a creator's seed already reach it,
  // so gating the re-push here keeps the relay's log from bloating per attach.
  const restoredWithContent = getWorkbookYTypes(ydoc).sheetIds.length > 0;

  const awareness = new Awareness(ydoc);
  awareness.setLocalStateField('user', {
    userId: identity.userId,
    name: identity.displayName,
    color: identity.color,
  });

  // Track every local write on the workbook's top-level Y types so undo
  // works through Y operations (which broadcast) instead of the snapshot
  // path on WorkbookImpl (which bypasses the mirror). Descendants of these
  // types — per-sheet cells/rowOrder/etc. — are tracked transitively.
  let yTypes = getWorkbookYTypes(ydoc);
  const undoManager = new Y.UndoManager(
    [yTypes.meta, yTypes.stylePool, yTypes.formatPool, yTypes.sheetIds, yTypes.sheets, yTypes.names],
    { trackedOrigins: new Set([null, undefined]), captureTimeout: 500 },
  );

  const roomId = options.roomId ?? initialData.id;

  // True until connect() has replayed the room and its schema version has been checked. A room written by a newer
  // client is refused, so its replayed state must not be loaded into the local workbook on the way.
  let verifyingRoom = true;

  // --- Outbound + remote-reload dispatcher ---------------------------------

  const onDocUpdate = (update: Uint8Array, origin: unknown): void => {
    // origin === provider     → remote bytes applied via syncProtocol
    // origin === undoManager  → our undo/redo applied an inverse op
    // origin === null/undef   → local mutation (mirror calls, etc.)
    const isRemote = origin === provider;
    const isOurUndo = origin === undoManager;

    if (!isRemote) {
      // Anything we generated locally (direct write or undo) needs to go
      // out on the wire so peers see it.
      const encoder = encoding.createEncoder();
      syncProtocol.writeUpdate(encoder, update);
      provider.send('doc', encoding.toUint8Array(encoder));
    }
    if (isRemote && verifyingRoom && readSchemaVersion(ydoc) > COLLAB_SCHEMA_VERSION) return;
    if (isRemote || isOurUndo) {
      // Y.Doc has new state that the workbook's internal Maps don't reflect
      // yet — remote came in via the network, or our undo just rewrote Y.
      // Reload via the dedicated entrypoint (suspends history + mirror).
      // activeSheetId is passed from the LOCAL workbook so a peer's sheet
      // switch never drags this user onto a different sheet.
      const newData = serializeYDocToData(
        ydoc,
        workbook.getSelection(),
        workbook.activeSheetId,
      );
      workbook._reloadFromCollab(newData);
    }
  };
  ydoc.on('update', onDocUpdate);

  const onAwarenessUpdate = (
    changes: { added: number[]; updated: number[]; removed: number[] },
    origin: unknown,
  ): void => {
    if (origin === provider) return;
    const changedClients = changes.added.concat(changes.updated, changes.removed);
    if (changedClients.length === 0) return;
    const payload = encodeAwarenessUpdate(awareness, changedClients);
    provider.send('awareness', payload);
  };
  awareness.on('update', onAwarenessUpdate);

  // --- Inbound -------------------------------------------------------------

  const unsubDoc = provider.onMessage('doc', (payload: Uint8Array) => {
    const decoder = decoding.createDecoder(payload);
    const reply = encoding.createEncoder();
    syncProtocol.readSyncMessage(decoder, reply, ydoc, provider);
    if (encoding.length(reply) > 0) {
      provider.send('doc', encoding.toUint8Array(reply));
    }
  });

  const unsubAwareness = provider.onMessage('awareness', (payload: Uint8Array) => {
    applyAwarenessUpdate(awareness, payload, provider);
  });

  // --- Connect + seed ------------------------------------------------------

  // connect() replays the room's existing state before it resolves, so by the
  // time it returns the Y.Doc already reflects whatever the room holds. Seed
  // from initialData only if it's still empty — i.e. we're the room's creator.
  // A joiner (or a reconnecting peer whose state was restored) seeds nothing,
  // which is what prevents duplicated content. The seed runs under SEED_ORIGIN
  // so it lands on the wire (via onDocUpdate) but stays out of the undo stack.
  try {
    await connectAbortable(provider, roomId, options.signal);
    // The room (or the state restored from persistence) may have been written by a newer client whose keys this one
    // would silently drop. Refuse before seeding or editing anything.
    assertSchemaVersion(ydoc);
    verifyingRoom = false;
  } catch (err) {
    // Aborted (or failed) before we seeded anything: leave no listeners, socket or doc behind.
    ydoc.off('update', onDocUpdate);
    awareness.off('update', onAwarenessUpdate);
    unsubDoc();
    unsubAwareness();
    undoManager.destroy();
    awareness.destroy();
    provider.disconnect();
    void persistence?.destroy();
    ydoc.destroy();
    throw err;
  }

  // Seed only if never seeded (persistent marker) AND still empty, so a joiner
  // to an emptied room doesn't resurrect it and a restored doc isn't re-seeded.
  // Runs under SEED_ORIGIN so the seed stays out of the undo stack.
  const seedMeta = ydoc.getMap('__spindle');
  if (seedMeta.get('seeded') !== true && getWorkbookYTypes(ydoc).sheetIds.length === 0) {
    ydoc.transact(() => {
      hydrateYDocFromData(ydoc, initialData);
      seedMeta.set('seeded', true);
    }, SEED_ORIGIN);
  }

  // This client writes schema-3 constructs (column/row formats, style fields): from now on the room is a v3 room, so a v2
  // client is refused on its next join. Idempotent (a seeded room already says 3); under SEED_ORIGIN, out of the undo stack.
  if (readSchemaVersion(ydoc) < COLLAB_SCHEMA_VERSION && getWorkbookYTypes(ydoc).sheetIds.length > 0) {
    ydoc.transact(() => stampSchemaVersion(ydoc), SEED_ORIGIN);
  }
  // Names and threads of a sheet that was deleted while another peer added one to it are removed (nobody reads them; out of the undo stack)
  if (getWorkbookYTypes(ydoc).sheetIds.length > 0) {
    ydoc.transact(() => {
      dropOrphanNameKeys(ydoc, new Set(getWorkbookYTypes(ydoc).sheetIds.toArray()));
      dropOrphanThreadKeys(ydoc);
    }, SEED_ORIGIN);
  }

  // Contribute locally-restored state so a relay that never saw it gets it.
  // Idempotent (Yjs dedupes).
  if (restoredWithContent && getWorkbookYTypes(ydoc).sheetIds.length > 0) {
    const stateEncoder = encoding.createEncoder();
    syncProtocol.writeUpdate(stateEncoder, Y.encodeStateAsUpdate(ydoc));
    provider.send('doc', encoding.toUint8Array(stateEncoder));
  }

  // The kept parts of the room (schema 7) are verified against their hashes before the workbook holds them: a peer's data is untrusted. One store
  // serves the attachment (it holds what was verified, and refuses what is over the caps), so each part is hashed once; only the parts the workbook
  // has not been given are handed over. A host without SubtleCrypto (plain http) cannot verify them: it joins without the parts (the export says so).
  // (a room that was replaced before this peer joined: its content is in the roots of its generation, which the replay has just brought)
  if (readGeneration(ydoc) !== undefined) {
    yTypes = getWorkbookYTypes(ydoc);
    undoManager.addToScope([yTypes.meta, yTypes.stylePool, yTypes.formatPool, yTypes.sheetIds, yTypes.sheets, yTypes.names]);
  }
  const newPartStore = (): ReturnType<typeof createOpaqueStore> => createOpaqueStore({ maxPartBytes: MAX_OPAQUE_PART_BYTES, maxTotalBytes: MAX_OPAQUE_TOTAL_BYTES });
  let partStore = newPartStore();
  const given = new Set<string>(workbook.opaqueParts.keys());
  let detached = false;
  const loadParts = async (): Promise<void> => {
    if (yTypes.opaqueParts.size === 0) return;
    const store = partStore;
    await readOpaqueParts(yTypes.opaqueParts, store);
    // (a replacement of the room's content started a new store meanwhile: what this one read is the old content's)
    if (store !== partStore) return;
    const fresh = [];
    for (const part of store.list().filter((p) => !given.has(p.hash))) {
      given.add(part.hash);
      fresh.push(part);
    }
    if (fresh.length > 0 && !detached) workbook._applyRemoteOpaqueParts(fresh);
  };
  const reloadParts = (): void => void loadParts().catch(() => undefined);
  const onOpaqueParts = (event: Y.YMapEvent<Uint8Array>, transaction: Y.Transaction): void => {
    // (parts a peer added; what this client wrote needs no verifying)
    if (transaction.local) return;
    // A peer removed parts (a cleanup of the room): they leave the store and the workbook, so what is counted against the caps is what the room holds now
    if ([...event.changes.keys.values()].some((change) => change.action === 'delete')) {
      partStore = newPartStore();
      for (const hash of [...given]) if (!yTypes.opaqueParts.has(hash)) given.delete(hash);
      workbook._retainOpaqueParts(given);
    }
    reloadParts();
  };
  yTypes.opaqueParts.observe(onOpaqueParts);
  // A file opened into the room (by this peer or another) replaced the room's content: a new generation, new roots. What follows them: the undo scope (the stack
  // was cleared by the opener; this peer's own history is of content nobody reads), the kept parts of the new content (a new store, so the old content's parts do not count
  // against the caps), and the clearing of the roots of the old ones.
  const onGeneration = (event: Y.YMapEvent<unknown>): void => {
    if (!event.keysChanged.has('generation')) return;
    yTypes.opaqueParts.unobserve(onOpaqueParts);
    yTypes = getWorkbookYTypes(ydoc);
    yTypes.opaqueParts.observe(onOpaqueParts);
    undoManager.addToScope([yTypes.meta, yTypes.stylePool, yTypes.formatPool, yTypes.sheetIds, yTypes.sheets, yTypes.names]);
    undoManager.clear();
    partStore = newPartStore();
    // (the opener's workbook already holds the parts it wrote; a peer's keeps only the ones the new content has)
    if (event.transaction.local) for (const hash of workbook.opaqueParts.keys()) given.add(hash);
    for (const hash of [...given]) if (!yTypes.opaqueParts.has(hash)) given.delete(hash);
    if (!event.transaction.local) workbook._retainOpaqueParts(given);
    reloadParts();
    // (after this transaction: the stale roots are emptied by every peer that sees the switch, the same deletes)
    if (!detached) queueMicrotask(() => (detached ? undefined : clearStaleGenerations(ydoc)));
  };
  const baseMeta = ydoc.getMap<unknown>('meta');
  baseMeta.observe(onGeneration);
  reloadParts();

  // Broadcast presence, and re-broadcast on reconnect so a blip doesn't drop
  // our cursor for peers.
  const sendAwareness = (): void =>
    provider.send('awareness', encodeAwarenessUpdate(awareness, [ydoc.clientID]));
  sendAwareness();
  const unsubStatus = provider.onStatusChange?.((status) => {
    if (status === 'connected') sendAwareness();
  });

  // --- Teardown -----------------------------------------------------------

  const detach = (): void => {
    detached = true;
    yTypes.opaqueParts.unobserve(onOpaqueParts);
    baseMeta.unobserve(onGeneration);
    removeAwarenessStates(awareness, [ydoc.clientID], 'detach');
    ydoc.off('update', onDocUpdate);
    awareness.off('update', onAwarenessUpdate);
    unsubStatus?.();
    unsubDoc();
    unsubAwareness();
    undoManager.destroy();
    awareness.destroy();
    provider.disconnect();
    void persistence?.destroy();
    ydoc.destroy();
  };

  return { ydoc, awareness, identity, undoManager, detach };
}
