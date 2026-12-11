// Embedded in a web page instead of the Android shell: the page shows this app in an iframe on
// the same site (bem_site's persuratan viewer) and opens it as
//
//   index.html?src=<file URL>&name=<file name>[&edit][&readonly][&lang=id]
//
// The app then reads the file from `src` (whole, not in ranges: the file may come from storage
// on another origin that only allows simple GETs), and Save sends the edited file to the parent
// page with postMessage instead of to the shell. The parent answers with the result.
//
// Messages, all { type: 'officeeditor:…' } and only between this frame and its parent on the
// same origin:
//   to parent:   ready, dirty { dirty }, save { name, bytes }
//   from parent: saved { ok, error? }

import type { DocFormat, DocInfo } from './bridge';
import type { SaveResult } from './save';

const params = new URLSearchParams(location.search);
const src = params.get('src');

/** True when a web page embeds the app (and there is no Android shell). */
export const embedded = !window.OfficeBridge && !!src && window.parent !== window;

/** False when the embedding page lets the user view only (no Edit button). */
export const canEdit = !embedded || !params.has('readonly');

/** The document the embedding page asked for, or null when not embedded. */
export function embeddedDocument(): DocInfo | null {
  if (!embedded || !src) return null;
  const name = params.get('name') || src.split('/').pop() || 'document';
  const format = name.split('.').pop()!.toLowerCase() as DocFormat;
  return { name, format, mime: '', size: -1, url: src, edit: canEdit && params.has('edit') };
}

function post(message: Record<string, unknown>, transfer: Transferable[] = []): void {
  window.parent.postMessage({ ...message, type: `officeeditor:${message.type}` }, location.origin, transfer);
}

let pending: ((result: { ok: boolean; error?: string }) => void) | null = null;

if (embedded) {
  // Lets the CSS keep panels clear of the page's own Save button (style.css .web-save).
  document.documentElement.classList.add('oe-embedded');
  window.addEventListener('message', (e) => {
    if (e.origin !== location.origin || e.source !== window.parent) return;
    const data = e.data as { type?: string; ok?: boolean; error?: string };
    if (data?.type === 'officeeditor:saved' && pending) {
      const done = pending;
      pending = null;
      done({ ok: !!data.ok, error: data.error });
    }
  });
  post({ type: 'ready' });
}

export function embeddedDirty(dirty: boolean): void {
  if (embedded) post({ type: 'dirty', dirty });
}

/** Hands the edited file to the parent page and waits until it has stored it (or failed). */
export function embeddedSave(bytes: Uint8Array, name: string): Promise<SaveResult & { error?: string }> {
  if (pending) return Promise.resolve({ ok: false, mode: 'copy', cancelled: true });
  const copy = bytes.slice(); // transferred, so the editor's own bytes stay usable
  return new Promise((resolve) => {
    pending = (r) => resolve({ ok: r.ok, error: r.error, mode: 'copy', cancelled: false });
    post({ type: 'save', name, bytes: copy }, [copy.buffer]);
  });
}
