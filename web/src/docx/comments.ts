// Word comments: shown in the viewer and the editor, and changed in the editor.
//
// Reading: comments.xml holds each comment (author, date, its own paragraphs); the document marks
// what it is about with commentRangeStart / commentRangeEnd and a run holding commentReference.
// commentsExtended.xml (Word 2013+) adds replies (paraIdParent) and "resolved" (done), keyed by
// the paraId of the comment's last paragraph.
//
// Showing: docx-preview is asked to render comments, which leaves an HTML comment node where each
// range starts and ends. Its own markers (a 💬 and a hover popover, which would push text along
// and can't be hovered on a phone) are removed; the ranges are drawn with the CSS Custom
// Highlight API instead, so nothing moves. The list is a side panel; tapping a highlighted word
// opens it at that comment.
//
// Changing (editor only): a comment's text can be changed, a comment resolved or reopened (with
// its replies, as Word does), a comment deleted (with its replies, as Word does), and a new comment added on the paragraphs holding the caret or selection. The
// changes are kept as a list and written when the file is saved: the comment's own XML is
// rewritten, everything else in comments.xml and its companion parts stays as it was. Like the
// editor's other changes, the list is applied to the file as it was opened at every save.

import JSZip from 'jszip';
import { locale, t } from '../i18n';
import { overlay } from '../overlay';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const W16CID = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
const W16CEX = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const COMMENTS_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
const COMMENTS_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml';
const EXTENDED_TYPE = 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended';
const EXTENDED_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml';
/** Replace files without adding folder entries the original zip didn't have. */
const KEEP = { createFolders: false };
const AUTHOR_KEY = 'officeeditor.commentAuthor';

export interface DocxComment {
  id: string;
  author: string;
  initials: string;
  /** ISO date, or '' if the file has none. */
  date: string;
  text: string;
  /** The document text the comment is about (shortened). */
  quote: string;
  /** The comment this one answers, if it is a reply. */
  parent: string | null;
  done: boolean;
  /** Paragraph numbers (in document.xml) of a comment added in this session. */
  anchor?: { from: number; to: number };
}

interface Parts {
  comments: string | null;
  extended: string | null;
  ids: string | null;
  extensible: string | null;
}

/** The file's comments, and the changes made to them since it was opened. */
export class CommentStore {
  items: DocxComment[] = [];
  private edited = new Set<string>();
  /** Comments whose resolved state was changed (written to commentsExtended.xml). */
  private resolved = new Set<string>();
  private removed = new Set<string>();
  private nextId = 0;

  private constructor(private parts: Parts, private docPath: string) {}

  static async read(zip: JSZip, docPath: string, doc: Document): Promise<CommentStore> {
    const parts = await commentParts(zip, docPath);
    const store = new CommentStore(parts, docPath);
    const xml = parts.comments && (await zip.file(parts.comments)?.async('string'));
    if (!xml) return store;
    const comments = parse(xml);
    const extended = parts.extended && (await zip.file(parts.extended)?.async('string'));
    const ex = new Map<string, { parent: string | null; done: boolean }>();
    if (extended) {
      for (const e of parse(extended).getElementsByTagNameNS(W15, 'commentEx')) {
        ex.set(e.getAttributeNS(W15, 'paraId') ?? '', {
          parent: e.getAttributeNS(W15, 'paraIdParent') || null,
          done: e.getAttributeNS(W15, 'done') === '1',
        });
      }
    }
    const quotes = quotesOf(doc);
    const byPara = new Map<string, string>();
    const raw: { c: DocxComment; parentPara: string | null }[] = [];
    for (const c of comments.getElementsByTagNameNS(W, 'comment')) {
      const id = c.getAttributeNS(W, 'id') ?? '';
      const paras = [...c.getElementsByTagNameNS(W, 'p')];
      const last = paras[paras.length - 1]?.getAttributeNS(W14, 'paraId') ?? '';
      for (const p of paras) {
        const pid = p.getAttributeNS(W14, 'paraId');
        if (pid) byPara.set(pid, id);
      }
      const extra = ex.get(last);
      raw.push({
        c: {
          id,
          author: c.getAttributeNS(W, 'author') ?? '',
          initials: c.getAttributeNS(W, 'initials') ?? '',
          date: c.getAttributeNS(W, 'date') ?? '',
          text: paras.map(paragraphText).join('\n').trim(),
          quote: quotes.get(id) ?? '',
          parent: null,
          done: extra?.done ?? false,
        },
        parentPara: extra?.parent ?? null,
      });
      store.nextId = Math.max(store.nextId, Number(id) + 1 || 0);
    }
    for (const { c, parentPara } of raw) c.parent = parentPara ? byPara.get(parentPara) ?? null : null;
    store.items = raw.map((r) => r.c);
    return store;
  }

  /** The comments of a .docx file (for the viewer, which doesn't keep the file's XML). */
  static async fromFile(data: ArrayBuffer): Promise<CommentStore> {
    const zip = await JSZip.loadAsync(data);
    const rels = (await zip.file('_rels/.rels')?.async('string')) ?? '';
    const main = [...parse(rels).getElementsByTagNameNS(REL, 'Relationship')].find((r) => (r.getAttribute('Type') ?? '').endsWith('/officeDocument'));
    const docPath = resolve('', main?.getAttribute('Target') ?? 'word/document.xml');
    const xml = (await zip.file(docPath)?.async('string')) ?? '<x/>';
    return CommentStore.read(zip, docPath, parse(xml));
  }

  get count(): number {
    return this.items.length;
  }

  get changed(): boolean {
    return this.edited.size > 0 || this.removed.size > 0 || this.resolved.size > 0 || this.items.some((c) => c.anchor);
  }

  /** Resolves or reopens a comment and its replies (Word treats a thread as one). */
  setDone(id: string, done: boolean): void {
    for (const c of this.thread(id)) {
      if (c.done === done) continue;
      c.done = done;
      // Toggled back to how the file has it: nothing to write.
      if (this.resolved.has(c.id)) this.resolved.delete(c.id);
      else this.resolved.add(c.id);
    }
  }

  /** A comment and all the replies under it. */
  private thread(id: string): DocxComment[] {
    const ids = new Set([id]);
    for (let grew = true; grew; ) {
      grew = false;
      for (const c of this.items) if (c.parent && ids.has(c.parent) && !ids.has(c.id)) (ids.add(c.id), (grew = true));
    }
    return this.items.filter((c) => ids.has(c.id));
  }

  edit(id: string, text: string): void {
    const c = this.items.find((x) => x.id === id);
    if (!c || c.text === text) return;
    c.text = text;
    if (!c.anchor) this.edited.add(id);
  }

  /** Deletes a comment and the replies to it. */
  remove(id: string): void {
    const gone = new Set([id]);
    for (let grew = true; grew; ) {
      grew = false;
      for (const c of this.items) if (c.parent && gone.has(c.parent) && !gone.has(c.id)) (gone.add(c.id), (grew = true));
    }
    for (const c of this.items) if (gone.has(c.id) && !c.anchor) this.removed.add(c.id);
    this.items = this.items.filter((c) => !gone.has(c.id));
  }

  add(text: string, author: string, from: number, to: number, quote: string): DocxComment {
    const c: DocxComment = {
      id: String(this.nextId++),
      author,
      initials: initialsOf(author),
      date: new Date().toISOString().replace(/\.\d+Z$/, 'Z'),
      text,
      quote,
      parent: null,
      done: false,
      anchor: { from: Math.min(from, to), to: Math.max(from, to) },
    };
    this.items.push(c);
    return c;
  }

  /**
   * Writes the changes into `doc` (the document.xml being saved, after its paragraphs were
   * rewritten) and the comment parts of `out`. `paras[i]` is paragraph number i of the original,
   * as it is in `doc` now.
   */
  async write(doc: Document, out: JSZip, paras: Element[]): Promise<void> {
    if (!this.changed) return;
    let path = this.parts.comments;
    let comments = path ? parse((await out.file(path)?.async('string')) ?? '') : null;
    if (!path || !comments || comments.getElementsByTagName('parsererror').length) {
      path = await addPart(out, this.docPath, 'comments.xml', COMMENTS_TYPE, COMMENTS_MIME);
      this.parts.comments = path;
      comments = parse(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="${W}"/>`);
    }
    const root = comments.documentElement;
    const byId = new Map([...root.getElementsByTagNameNS(W, 'comment')].map((c) => [c.getAttributeNS(W, 'id') ?? '', c]));

    // Deleted: the comment, its marks in the document, and its entries in the companion parts.
    const goneParas = new Set<string>();
    for (const id of this.removed) {
      const c = byId.get(id);
      if (c) {
        for (const p of c.getElementsByTagNameNS(W, 'p')) {
          const pid = p.getAttributeNS(W14, 'paraId');
          if (pid) goneParas.add(pid);
        }
        c.remove();
      }
      for (const name of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) {
        for (const m of [...doc.getElementsByTagNameNS(W, name)]) {
          if (m.getAttributeNS(W, 'id') !== id) continue;
          const run = m.parentNode as Element;
          // A reference sits in a run of its own; drop the run if nothing else is in it.
          if (name === 'commentReference' && run.localName === 'r' && [...run.children].every((x) => x === m || x.localName === 'rPr')) run.remove();
          else m.remove();
        }
      }
    }
    if (goneParas.size) await this.dropCompanions(out, goneParas);

    for (const id of this.edited) {
      const c = byId.get(id);
      const item = this.items.find((x) => x.id === id);
      if (c && item) setCommentText(comments, c, item.text);
    }

    for (const item of this.items) {
      if (!item.anchor) continue;
      const start = paras[item.anchor.from]?.parentNode ? paras[item.anchor.from] : null;
      const end = paras[item.anchor.to]?.parentNode ? paras[item.anchor.to] : start;
      const first = start ?? end;
      if (!first || !end) continue; // its paragraphs were deleted: nothing left to comment on
      const c = comments.createElementNS(W, 'w:comment');
      c.setAttributeNS(W, 'w:id', item.id);
      c.setAttributeNS(W, 'w:author', item.author);
      c.setAttributeNS(W, 'w:date', item.date);
      if (item.initials) c.setAttributeNS(W, 'w:initials', item.initials);
      c.append(comments.createElementNS(W, 'w:p'));
      setCommentText(comments, c, item.text);
      root.append(c);

      const mark = (name: string) => {
        const m = doc.createElementNS(W, `w:${name}`);
        m.setAttributeNS(W, 'w:id', item.id);
        return m;
      };
      const pPr = [...first.children].find((x) => x.localName === 'pPr');
      first.insertBefore(mark('commentRangeStart'), pPr ? pPr.nextSibling : first.firstChild);
      const run = doc.createElementNS(W, 'w:r');
      run.append(mark('commentReference'));
      end.append(mark('commentRangeEnd'), run);
    }

    // Resolved / reopened: commentsExtended.xml, keyed by the paraId of the comment's last
    // paragraph (given one if it has none). New comments are written open, so only those
    // resolved in this session need an entry.
    const toMark = this.items.filter((c) => (c.anchor ? c.done : this.resolved.has(c.id)));
    if (toMark.length) {
      const all = new Map([...root.getElementsByTagNameNS(W, 'comment')].map((c) => [c.getAttributeNS(W, 'id') ?? '', c]));
      const used = new Set<string>();
      for (const d of [doc, comments]) for (const p of d.getElementsByTagNameNS(W, 'p')) used.add(p.getAttributeNS(W14, 'paraId') ?? '');
      let extPath = this.parts.extended;
      let ext = extPath ? parse((await out.file(extPath)?.async('string')) ?? '') : null;
      if (!extPath || !ext || ext.getElementsByTagName('parsererror').length) {
        extPath = await addPart(out, this.docPath, 'commentsExtended.xml', EXTENDED_TYPE, EXTENDED_MIME);
        this.parts.extended = extPath;
        ext = parse(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:commentsEx xmlns:w15="${W15}"/>`);
      }
      const entries = new Map([...ext.getElementsByTagNameNS(W15, 'commentEx')].map((e) => [e.getAttributeNS(W15, 'paraId') ?? '', e]));
      for (const item of toMark) {
        const paras = [...(all.get(item.id)?.getElementsByTagNameNS(W, 'p') ?? [])];
        const last = paras[paras.length - 1];
        if (!last) continue;
        let paraId = last.getAttributeNS(W14, 'paraId');
        if (!paraId) {
          paraId = newParaId(used);
          last.setAttributeNS(W14, 'w14:paraId', paraId);
        }
        let entry = entries.get(paraId);
        if (!entry) {
          entry = ext.createElementNS(W15, 'w15:commentEx');
          entry.setAttributeNS(W15, 'w15:paraId', paraId);
          ext.documentElement.append(entry);
        }
        entry.setAttributeNS(W15, 'w15:done', item.done ? '1' : '0');
      }
      out.file(extPath, new XMLSerializer().serializeToString(ext), KEEP);
    }

    out.file(path, new XMLSerializer().serializeToString(comments), KEEP);
  }

  /** Removes the entries of deleted comments (by paragraph id) from the Word 2013+ parts. */
  private async dropCompanions(out: JSZip, paraIds: Set<string>): Promise<void> {
    const edit = async (path: string | null, fn: (d: Document) => void) => {
      const xml = path && (await out.file(path)?.async('string'));
      if (!path || !xml) return;
      const d = parse(xml);
      if (d.getElementsByTagName('parsererror').length) return;
      fn(d);
      out.file(path, new XMLSerializer().serializeToString(d), KEEP);
    };
    await edit(this.parts.extended, (d) => {
      for (const e of [...d.getElementsByTagNameNS(W15, 'commentEx')]) if (paraIds.has(e.getAttributeNS(W15, 'paraId') ?? '')) e.remove();
    });
    const durable = new Set<string>();
    await edit(this.parts.ids, (d) => {
      for (const e of [...d.getElementsByTagNameNS(W16CID, 'commentId')]) {
        if (!paraIds.has(e.getAttributeNS(W16CID, 'paraId') ?? '')) continue;
        durable.add(e.getAttributeNS(W16CID, 'durableId') ?? '');
        e.remove();
      }
    });
    await edit(this.parts.extensible, (d) => {
      for (const e of [...d.getElementsByTagNameNS(W16CEX, 'commentExtensible')]) if (durable.has(e.getAttributeNS(W16CEX, 'durableId') ?? '')) e.remove();
    });
  }
}

/** The author name for new comments: from the embedding page, else the one typed last time. */
export function savedAuthor(): string {
  const fromPage = new URLSearchParams(location.search).get('author');
  if (fromPage) return fromPage;
  try {
    return localStorage.getItem(AUTHOR_KEY) ?? '';
  } catch {
    return '';
  }
}

function keepAuthor(name: string): void {
  try {
    localStorage.setItem(AUTHOR_KEY, name);
  } catch {
    // Not kept.
  }
}

// ------------------------------------------------------------------ on screen

/**
 * Removes docx-preview's own comment markers from a rendered document: they would add a 💬 to
 * the text and their popovers to the search. The HTML comment nodes marking the ranges stay.
 */
export function stripCommentMarkers(view: HTMLElement): void {
  for (const e of view.querySelectorAll('.docx-comment-ref, .docx-comment-popover')) e.remove();
  CSS.highlights?.delete('docx-comments');
}

/** Ranges of the comments in a rendered document, from the comment nodes docx-preview left. */
function rangesIn(view: HTMLElement, store: CommentStore): Map<string, Range> {
  const starts = new Map<string, Node>();
  const ranges = new Map<string, Range>();
  const walker = document.createTreeWalker(view, NodeFilter.SHOW_COMMENT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    const m = /^(start|end) of comment #(\S+)$/.exec(n.nodeValue ?? '');
    if (!m) continue;
    if (m[1] === 'start') starts.set(m[2], n);
    else if (starts.has(m[2])) {
      const r = new Range();
      r.setStartAfter(starts.get(m[2])!);
      r.setEndBefore(n);
      ranges.set(m[2], r);
    }
  }
  // Comments added in this session: their whole paragraphs.
  for (const c of store.items) {
    if (!c.anchor) continue;
    const from = view.querySelector(`p[data-p="${c.anchor.from}"]`);
    const to = view.querySelector(`p[data-p="${c.anchor.to}"]`) ?? from;
    if (!from || !to) continue;
    const r = new Range();
    r.setStartBefore(from.firstChild ?? from);
    r.setEndAfter(to.lastChild ?? to);
    ranges.set(c.id, r);
  }
  for (const id of ranges.keys()) if (!store.items.some((c) => c.id === id)) ranges.delete(id);
  return ranges;
}

/**
 * The comment list beside a rendered document. `editing`: comments can be changed, and `anchor`
 * says which paragraphs a new comment goes on (or null when the caret is in none).
 */
export class CommentsPanel {
  private el = el('aside', 'oe-comments');
  private list = el('div', 'oe-comments-list');
  private title = el('h2');
  private ranges = new Map<string, Range>();
  private active: string | null = null;
  /** The highlights this panel registered (names are page-wide; the editor's panel reuses them). */
  private marks: Highlight[] = [];

  constructor(
    private view: HTMLElement,
    private store: CommentStore,
    private editing?: {
      anchor: () => { from: number; to: number; quote: string } | null;
      changed: () => void;
    },
  ) {
    this.el.hidden = true;
    this.el.setAttribute('aria-label', t('comments_title'));
    const head = el('div', 'oe-comments-head');
    head.append(this.title);
    if (editing) head.append(textButton(t('commentAdd'), () => void this.add(), true));
    head.append(textButton(t('close'), () => this.close()));
    this.el.append(head, this.list);
    overlay().append(this.el);
    // A tap on commented text opens its comment.
    view.addEventListener('click', (e) => {
      if (this.editing && (e.target as Element).closest?.('[contenteditable="true"]')) return;
      const id = this.commentAt(e.clientX, e.clientY);
      if (id) this.open(id);
    });
    this.refresh();
  }

  get isOpen(): boolean {
    return !this.el.hidden;
  }

  /** Redraws the highlights (after the document's HTML was replaced, e.g. by undo). */
  refresh(): void {
    this.ranges = rangesIn(this.view, this.store);
    if (!CSS.highlights) return;
    const all = new Highlight(...this.ranges.values());
    CSS.highlights.set('oe-comments', all);
    this.marks = [all];
    const active = this.active && this.ranges.get(this.active);
    if (active) {
      const one = new Highlight(active);
      CSS.highlights.set('oe-comment-active', one);
      this.marks.push(one);
    } else CSS.highlights.delete('oe-comment-active');
  }

  open(id?: string): void {
    this.active = id ?? null;
    this.el.hidden = false;
    this.render();
    this.refresh();
    if (id) this.list.querySelector(`[data-id="${CSS.escape(id)}"]`)?.scrollIntoView({ block: 'nearest' });
  }

  close(): void {
    this.el.hidden = true;
    this.active = null;
    this.refresh();
  }

  /** Takes the panel and the highlights off the page (the viewer, when editing starts). */
  destroy(): void {
    this.el.remove();
    for (const name of ['oe-comments', 'oe-comment-active']) {
      const h = CSS.highlights?.get(name);
      if (h && this.marks.includes(h)) CSS.highlights.delete(name);
    }
  }

  toggle(): void {
    if (this.isOpen) this.close();
    else this.open();
  }

  private commentAt(x: number, y: number): string | null {
    const caret = document.caretRangeFromPoint?.(x, y);
    if (!caret) return null;
    for (const [id, r] of this.ranges) {
      try {
        if (r.isPointInRange(caret.startContainer, caret.startOffset)) return id;
      } catch {
        // A range whose nodes left the page.
      }
    }
    return null;
  }

  private render(): void {
    this.title.textContent = `${t('comments_title')} (${this.store.count})`;
    this.list.replaceChildren();
    if (!this.store.count) {
      const empty = el('p', 'oe-comments-empty');
      empty.textContent = t(this.editing ? 'commentsNoneEdit' : 'commentsNone');
      this.list.append(empty);
    }
    // Replies follow the comment they answer.
    const order: DocxComment[] = [];
    const place = (c: DocxComment) => {
      order.push(c);
      for (const r of this.store.items) if (r.parent === c.id) place(r);
    };
    for (const c of this.store.items) if (!c.parent || !this.store.items.some((x) => x.id === c.parent)) place(c);

    for (const c of order) {
      const item = el('div', `oe-comment${c.parent ? ' reply' : ''}${c.done ? ' done' : ''}${c.id === this.active ? ' active' : ''}`);
      item.dataset.id = c.id;
      const meta = el('div', 'oe-comment-meta');
      const who = el('strong');
      who.textContent = c.author || t('commentNoAuthor');
      meta.append(who);
      if (c.date) {
        const when = el('span');
        when.textContent = new Date(c.date).toLocaleString(locale, { dateStyle: 'medium', timeStyle: 'short' });
        meta.append(when);
      }
      if (c.done) {
        const done = el('span', 'oe-comment-badge');
        done.textContent = t('commentResolved');
        meta.append(done);
      }
      item.append(meta);
      if (c.quote && !c.parent) {
        const quote = el('blockquote');
        quote.textContent = c.quote;
        item.append(quote);
      }
      const text = el('p');
      text.textContent = c.text;
      item.append(text);
      if (this.editing) {
        const actions = el('div', 'oe-comment-actions');
        actions.append(
          // Resolving is for a whole thread, so only its first comment has the button.
          ...(c.parent ? [] : [textButton(t(c.done ? 'commentReopen' : 'commentResolve'), () => this.setDone(c, !c.done))]),
          textButton(t('commentEdit'), () => void this.edit(c)),
          textButton(t('commentDelete'), () => void this.remove(c)),
        );
        item.append(actions);
      }
      item.addEventListener('click', (e) => {
        if ((e.target as Element).closest('button')) return;
        this.active = c.id;
        for (const x of this.list.children) x.classList.toggle('active', x === item);
        this.refresh();
        this.ranges.get(c.id)?.startContainer.parentElement?.scrollIntoView({ block: 'center', behavior: 'smooth' });
      });
      this.list.append(item);
    }
  }

  private setDone(c: DocxComment, done: boolean): void {
    this.store.setDone(c.id, done);
    this.editing!.changed();
    this.render();
  }

  private async edit(c: DocxComment): Promise<void> {
    const r = await commentDialog(t('commentEdit'), c.text, null);
    if (!r) return;
    this.store.edit(c.id, r.text);
    this.editing!.changed();
    this.render();
  }

  private async remove(c: DocxComment): Promise<void> {
    const replies = this.store.items.some((x) => x.parent === c.id);
    if (!(await confirmBox(t('commentDeleteTitle'), t(replies ? 'commentDeleteReplies' : 'commentDeleteBody'), t('commentDelete')))) return;
    this.store.remove(c.id);
    if (this.active === c.id) this.active = null;
    this.editing!.changed();
    this.render();
    this.refresh();
  }

  private async add(): Promise<void> {
    const at = this.editing!.anchor();
    if (!at) return toastLike(this.el, t('commentPickText'));
    const r = await commentDialog(t('commentAdd'), '', savedAuthor());
    if (!r) return;
    if (r.author) keepAuthor(r.author);
    const c = this.store.add(r.text, r.author || savedAuthor(), at.from, at.to, at.quote);
    this.active = c.id;
    this.editing!.changed();
    this.render();
    this.refresh();
  }
}

// ------------------------------------------------------------------ dialogs (as the editor's)

function el<K extends keyof HTMLElementTagNameMap>(tag: K, className = ''): HTMLElementTagNameMap[K] {
  const e = document.createElement(tag);
  if (className) e.className = className;
  return e;
}

function textButton(label: string, onClick: () => void, primary = false): HTMLButtonElement {
  const b = el('button', primary ? 'docx-text-button primary' : 'docx-text-button');
  b.type = 'button';
  b.textContent = label;
  // Keep the editor's caret where it was.
  b.addEventListener('pointerdown', (e) => e.preventDefault());
  b.onclick = onClick;
  return b;
}

function dialog(title: string): { box: HTMLElement; actions: HTMLElement; close: () => void } {
  const scrim = el('div', 'docx-dialog-scrim');
  const box = el('div', 'docx-dialog');
  const h = el('h2');
  h.textContent = title;
  const actions = el('div', 'docx-dialog-actions');
  box.append(h, actions);
  scrim.append(box);
  overlay().append(scrim);
  return { box, actions, close: () => scrim.remove() };
}

/** Asks for a comment's text, and the author's name when `author` is given but empty. */
function commentDialog(title: string, text: string, author: string | null): Promise<{ text: string; author: string } | null> {
  return new Promise((resolve) => {
    const d = dialog(title);
    let name: HTMLInputElement | null = null;
    if (author === '') {
      name = el('input', 'oe-comment-input');
      name.placeholder = t('commentAuthor');
      name.setAttribute('aria-label', t('commentAuthor'));
      d.box.insertBefore(name, d.actions);
    }
    const area = el('textarea', 'oe-comment-input');
    area.rows = 4;
    area.value = text;
    area.placeholder = t('commentText');
    area.setAttribute('aria-label', t('commentText'));
    d.box.insertBefore(area, d.actions);
    const ok = textButton(t('ok'), () => {
      const value = area.value.trim();
      if (!value) return area.focus();
      d.close();
      resolve({ text: value, author: name?.value.trim() ?? author ?? '' });
    }, true);
    d.actions.append(textButton(t('cancel'), () => (d.close(), resolve(null))), ok);
    (name ?? area).focus();
  });
}

function confirmBox(title: string, body: string, ok: string): Promise<boolean> {
  return new Promise((resolve) => {
    const d = dialog(title);
    const p = el('p');
    p.textContent = body;
    d.box.insertBefore(p, d.actions);
    d.actions.append(textButton(t('cancel'), () => (d.close(), resolve(false))), textButton(ok, () => (d.close(), resolve(true)), true));
  });
}

function toastLike(panel: HTMLElement, text: string): void {
  const note = el('p', 'oe-comments-note');
  note.textContent = text;
  panel.querySelector('.oe-comments-note')?.remove();
  panel.insertBefore(note, panel.children[1] ?? null);
  setTimeout(() => note.remove(), 4000);
}

// ------------------------------------------------------------------ XML helpers

function parse(xml: string): Document {
  return new DOMParser().parseFromString(xml, 'application/xml');
}

function paragraphText(p: Element): string {
  let s = '';
  for (const n of p.getElementsByTagNameNS(W, '*')) {
    if (n.localName === 't') s += n.textContent ?? '';
    else if (n.localName === 'tab') s += '\t';
    else if (n.localName === 'br' || n.localName === 'cr') s += '\n';
  }
  return s;
}

/** The document text each comment range covers, shortened. */
function quotesOf(doc: Document): Map<string, string> {
  const open = new Set<string>();
  const text = new Map<string, string>();
  const walk = (node: Element) => {
    for (const c of node.children) {
      if (c.namespaceURI === W) {
        const id = c.getAttributeNS(W, 'id') ?? '';
        if (c.localName === 'commentRangeStart') (open.add(id), text.set(id, ''));
        else if (c.localName === 'commentRangeEnd') open.delete(id);
        else if (c.localName === 't') for (const o of open) text.set(o, text.get(o)! + (c.textContent ?? ''));
      }
      walk(c);
      if (c.localName === 'p') for (const o of open) text.set(o, text.get(o)! + ' ');
    }
  };
  walk(doc.documentElement);
  for (const [id, s] of text) {
    const clean = s.replace(/\s+/g, ' ').trim();
    text.set(id, clean.length > 160 ? `${clean.slice(0, 157)}…` : clean);
  }
  return text;
}

/**
 * Sets a comment's text, keeping its last paragraph (Word links replies and "resolved" to that
 * paragraph's id) and the run with its annotation mark. Lines become line breaks.
 */
function setCommentText(d: Document, comment: Element, text: string): void {
  const paras = [...comment.children].filter((x) => x.localName === 'p');
  const keep = paras[paras.length - 1] ?? comment.appendChild(d.createElementNS(W, 'w:p'));
  const markRun = [...comment.getElementsByTagNameNS(W, 'annotationRef')][0]?.parentNode as Element | undefined;
  for (const p of paras) if (p !== keep) p.remove();
  const pPr = [...keep.children].find((x) => x.localName === 'pPr');
  // The text's look: the first run with text keeps its properties.
  const textRun = [...keep.getElementsByTagNameNS(W, 't')][0]?.parentNode as Element | undefined;
  const rPr = textRun && [...textRun.children].find((x) => x.localName === 'rPr');
  keep.replaceChildren(...(pPr ? [pPr] : []));
  const mark = markRun ?? d.createElementNS(W, 'w:r');
  if (!markRun) mark.append(d.createElementNS(W, 'w:annotationRef'));
  const run = d.createElementNS(W, 'w:r');
  if (rPr) run.append(rPr);
  text.split('\n').forEach((line, i) => {
    if (i) run.append(d.createElementNS(W, 'w:br'));
    const tEl = d.createElementNS(W, 'w:t');
    tEl.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    tEl.textContent = line;
    run.append(tEl);
  });
  keep.append(mark, run);
}

function initialsOf(name: string): string {
  return name.split(/\s+/).filter(Boolean).slice(0, 3).map((w) => w[0]!.toUpperCase()).join('');
}

function relsPathOf(part: string): string {
  const slash = part.lastIndexOf('/');
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
}

function resolve(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const p of target.split('/')) {
    if (p === '..') parts.pop();
    else if (p !== '.') parts.push(p);
  }
  return parts.join('/');
}

async function commentParts(zip: JSZip, docPath: string): Promise<Parts> {
  const parts: Parts = { comments: null, extended: null, ids: null, extensible: null };
  const xml = await zip.file(relsPathOf(docPath))?.async('string');
  if (!xml) return parts;
  for (const r of parse(xml).getElementsByTagNameNS(REL, 'Relationship')) {
    const type = r.getAttribute('Type') ?? '';
    const path = resolve(docPath, r.getAttribute('Target') ?? '');
    if (type === COMMENTS_TYPE) parts.comments = path;
    else if (type.endsWith('/commentsExtended')) parts.extended = path;
    else if (type.endsWith('/commentsIds')) parts.ids = path;
    else if (type.endsWith('/commentsExtensible')) parts.extensible = path;
  }
  return parts;
}

/** A paragraph id Word accepts (8 hex digits, below 0x80000000) that isn't used yet. */
function newParaId(used: Set<string>): string {
  for (;;) {
    const id = Math.floor(Math.random() * 0x7fffffff + 1).toString(16).toUpperCase().padStart(8, '0');
    if (!used.has(id)) return (used.add(id), id);
  }
}

/** Adds a part next to the document (comments.xml, commentsExtended.xml): its relationship and content type. */
async function addPart(out: JSZip, docPath: string, file: string, type: string, mime: string): Promise<string> {
  const dir = docPath.slice(0, docPath.lastIndexOf('/') + 1);
  const path = `${dir}${file}`;
  const relsPath = relsPathOf(docPath);
  const rels = parse((await out.file(relsPath)?.async('string')) ?? `<Relationships xmlns="${REL}"/>`);
  const ids = new Set([...rels.getElementsByTagNameNS(REL, 'Relationship')].map((r) => r.getAttribute('Id')));
  let n = 1;
  while (ids.has(`rId${n}`)) n++;
  const rel = rels.createElementNS(REL, 'Relationship');
  rel.setAttribute('Id', `rId${n}`);
  rel.setAttribute('Type', type);
  rel.setAttribute('Target', file);
  rels.documentElement.append(rel);
  out.file(relsPath, new XMLSerializer().serializeToString(rels), KEEP);

  const types = parse((await out.file('[Content_Types].xml')!.async('string')));
  const override = types.createElementNS(CT, 'Override');
  override.setAttribute('PartName', `/${path}`);
  override.setAttribute('ContentType', mime);
  types.documentElement.append(override);
  out.file('[Content_Types].xml', new XMLSerializer().serializeToString(types), KEEP);
  return path;
}
