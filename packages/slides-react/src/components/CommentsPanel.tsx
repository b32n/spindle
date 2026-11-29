// CommentsPanel — a side panel listing comment threads. Threads whose element
// still exists are grouped by slide; threads whose element was deleted appear
// under "No longer attached" (kept, never silently dropped). Clicking a thread
// selects its element and switches to its slide. New comments attach to the
// single selected element.

import React, { useState } from 'react';
import { X, Check, CornerUpLeft, Trash2 } from 'lucide-react';
import type { DeckImpl, SlidesCommentThread } from '@b32nio/spindle-slides-core';
import { useDeck, useSelection, useActiveSlideId, useSlideIds } from '../hooks';
import { useComments } from '../hooks/useComments';

function initials(name: string): string {
  return name.split(/\s+/).map((p) => p[0]).slice(0, 2).join('').toUpperCase();
}

/** "Mar 3, 2025, 10:15 AM" in the viewer's locale; the raw text of a time that does not parse. */
export function formatCommentTime(iso: string): string {
  const d = new Date(iso);
  return Number.isNaN(d.getTime()) ? iso : d.toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' });
}

/** A thread's comments oldest first (the root, then replies in the order they were made; equal times keep their order). */
export function commentsInOrder(thread: SlidesCommentThread): SlidesCommentThread['comments'] {
  // Comments with a parseable time are ordered by it (ties keep the given order) within the slots they already hold; one with an
  // unparseable time stays where it was given, so the result is one consistent order.
  const timed = thread.comments.map((c, i) => ({ c, i, t: Date.parse(c.createdAt) })).filter((x) => !Number.isNaN(x.t));
  const sorted = [...timed].sort((a, b) => a.t - b.t || a.i - b.i);
  const out = [...thread.comments];
  timed.forEach((slot, k) => { out[slot.i] = sorted[k].c; });
  return out;
}

/** Go to a thread's slide, selecting its element when it has one (a slide-level thread has an empty element id). */
export function showThread(deck: Pick<DeckImpl, 'getElement' | 'getSlide' | 'setActiveSlide' | 'setSelection'>, t: SlidesCommentThread): void {
  if (t.anchor.elementId === '') {
    if (deck.getSlide(t.anchor.slideId)) deck.setActiveSlide(t.anchor.slideId);
  } else if (deck.getElement(t.anchor.elementId)) {
    deck.setActiveSlide(t.anchor.slideId);
    deck.setSelection({ slideId: t.anchor.slideId, elementIds: [t.anchor.elementId] });
  }
}

function ThreadCard({ thread, orphaned, onSelect }: { thread: SlidesCommentThread; orphaned: boolean; onSelect: () => void }): React.ReactElement {
  const c = useComments();
  const [reply, setReply] = useState('');

  return (
    <div
      onClick={onSelect}
      style={{ border: '1px solid #e2e4e8', borderRadius: 8, padding: 10, marginBottom: 10, background: thread.status === 'resolved' ? '#f4f6f8' : '#fff', cursor: 'pointer', opacity: orphaned ? 0.75 : 1 }}
    >
      {thread.status === 'resolved' && (
        <div style={{ fontSize: 11, fontWeight: 600, color: '#15803d', marginBottom: 6 }}>Resolved</div>
      )}
      {commentsInOrder(thread).map((comment) => (
        <div key={comment.id} style={{ display: 'flex', gap: 8, marginBottom: 8 }}>
          <div style={{ flex: 'none', width: 24, height: 24, borderRadius: '50%', background: '#2d7ff9', color: '#fff', fontSize: 10, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
            {comment.authorInitials || initials(comment.authorName)}
          </div>
          <div style={{ flex: 1, minWidth: 0 }}>
            <div style={{ fontSize: 12, fontWeight: 600, color: '#2b3440' }}>
              {comment.authorName}{' '}
              <time dateTime={comment.createdAt} style={{ fontWeight: 400, color: '#5b6472' }}>{formatCommentTime(comment.createdAt)}</time>
              {comment.editedAt && <span style={{ fontWeight: 400, color: '#5b6472' }}> (edited)</span>}
            </div>
            <div style={{ fontSize: 13, color: '#3e4c59', whiteSpace: 'pre-wrap', wordBreak: 'break-word' }}>{comment.body}</div>
          </div>
        </div>
      ))}
      <div style={{ display: 'flex', gap: 6, alignItems: 'center', marginTop: 6 }} onClick={(e) => e.stopPropagation()}>
        <input
          value={reply}
          onChange={(e) => setReply(e.target.value)}
          onKeyDown={(e) => { if (e.key === 'Enter' && reply.trim()) { c.addReply(thread.id, reply.trim()); setReply(''); } }}
          placeholder="Reply…"
          style={{ flex: 1, minWidth: 0, border: '1px solid #e2e4e8', borderRadius: 5, padding: '5px 8px', fontSize: 12 }}
        />
        <button title="Reply" onClick={() => { if (reply.trim()) { c.addReply(thread.id, reply.trim()); setReply(''); } }} style={iconBtn}><CornerUpLeft size={13} /></button>
        <button title={thread.status === 'resolved' ? 'Reopen' : 'Resolve'} onClick={() => (thread.status === 'resolved' ? c.reopen(thread.id) : c.resolve(thread.id))} style={iconBtn}><Check size={13} color={thread.status === 'resolved' ? '#16a34a' : '#3e4c59'} /></button>
        <button title="Delete thread" onClick={() => c.deleteThread(thread.id)} style={iconBtn}><Trash2 size={13} /></button>
      </div>
    </div>
  );
}

const iconBtn: React.CSSProperties = { display: 'inline-flex', alignItems: 'center', justifyContent: 'center', width: 26, height: 26, border: '1px solid #d5d9e0', borderRadius: 5, background: '#fff', cursor: 'pointer', flex: 'none' };

export function CommentsPanel({ onClose }: { onClose: () => void }): React.ReactElement {
  const deck = useDeck();
  const c = useComments();
  const selection = useSelection();
  const activeSlideId = useActiveSlideId();
  const [draft, setDraft] = useState('');

  const selectedId = selection.elementIds.length === 1 ? selection.elementIds[0] : null;
  const slideIds = useSlideIds();
  const attached = c.threads.filter((t) => !c.isOrphaned(t.id));
  // Threads by slide in deck order, a slide's own comments (empty element id) before those on its elements.
  const bySlide = slideIds
    .map((id, i) => ({ id, number: i + 1, threads: attached.filter((t) => t.anchor.slideId === id).sort((a, b) => Number(!!a.anchor.elementId) - Number(!!b.anchor.elementId)) }))
    .filter((g) => g.threads.length > 0);
  // Attached to a slide the deck no longer lists: kept with the orphans rather than dropped.
  const orphaned = c.threads.filter((t) => c.isOrphaned(t.id) || !slideIds.includes(t.anchor.slideId));

  return (
    <aside style={{ width: 300, flex: 'none', borderLeft: '1px solid #e2e4e8', background: '#fbfcfe', display: 'flex', flexDirection: 'column', minHeight: 0 }}>
      <header style={{ display: 'flex', alignItems: 'center', padding: '10px 14px', borderBottom: '1px solid #e2e4e8' }}>
        <strong style={{ fontSize: 14 }}>Comments</strong>
        <button onClick={onClose} style={{ ...iconBtn, marginLeft: 'auto', border: 'none', background: 'transparent' }} title="Close"><X size={16} /></button>
      </header>
      <div style={{ flex: 1, overflowY: 'auto', padding: 12 }}>
        {selectedId ? (
          <div style={{ marginBottom: 14 }}>
            <textarea
              value={draft}
              onChange={(e) => setDraft(e.target.value)}
              placeholder={c.currentUser ? 'Comment on the selected element…' : 'Sign in to comment'}
              disabled={!c.currentUser}
              style={{ width: '100%', minHeight: 54, resize: 'vertical', border: '1px solid #e2e4e8', borderRadius: 6, padding: 8, fontSize: 13, fontFamily: 'inherit', boxSizing: 'border-box' }}
            />
            <button
              disabled={!draft.trim() || !c.currentUser}
              onClick={() => { c.addThread({ slideId: activeSlideId, elementId: selectedId }, draft.trim()); setDraft(''); }}
              style={{ marginTop: 6, border: 'none', background: draft.trim() && c.currentUser ? '#2d7ff9' : '#c4cad3', color: '#fff', borderRadius: 5, padding: '6px 12px', fontSize: 13, cursor: draft.trim() && c.currentUser ? 'pointer' : 'default' }}
            >
              Comment
            </button>
          </div>
        ) : (
          <p style={{ fontSize: 12, color: '#8a93a2', marginBottom: 14 }}>Select an element to add a comment.</p>
        )}

        {c.threads.length === 0 ? (
          <p style={{ fontSize: 13, color: '#8a93a2' }}>No comments yet.</p>
        ) : null}

        {bySlide.map((g) => (
          <section key={g.id} aria-label={`Slide ${g.number} comments`}>
            <div style={{ fontSize: 11, textTransform: 'uppercase', letterSpacing: 0.5, color: '#5b6472', margin: '4px 0 8px' }}>Slide {g.number}</div>
            {g.threads.map((t) => (
              <ThreadCard key={t.id} thread={t} orphaned={false} onSelect={showThread.bind(null, deck, t)} />
            ))}
          </section>
        ))}

        {orphaned.length > 0 && (
          <>
            <div style={{ fontSize: 11, textTransform: 'uppercase', letterSpacing: 0.5, color: '#8a93a2', margin: '12px 0 8px' }}>No longer attached</div>
            {orphaned.map((t) => (
              <ThreadCard key={t.id} thread={t} orphaned onSelect={() => {}} />
            ))}
          </>
        )}
      </div>
    </aside>
  );
}
