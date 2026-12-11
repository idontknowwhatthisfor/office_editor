import { Package, all, child, relOfType } from '../ooxml';

// Floating pictures that Word keeps out of the text ("In Front of Text" and "Behind Text": a
// wp:anchor with wp:wrapNone). docx-preview renders one as a 0×0 inline box at the anchor's place
// in the text, offset by the anchor's numbers but from wherever that place falls on the line: it
// reads which box the offsets count from (wp:positionH/V relativeFrom) and drops it. The picture
// still hangs from that box, so it lands in the wrong place and makes its line as tall as itself.
//
// Here the parsed drawings are matched with each part's XML in order (as charts.ts does), and the
// floating ones are marked. Once the document is laid out, each is taken out of the text and
// placed from the box Word places it from: the page, its margins, the text area, or the paragraph
// or line its anchor is in.

/** EMU per CSS px. */
const EMU = 9525;

interface Axis {
  /** wp:positionH/V relativeFrom */
  from: string;
  /** wp:align (left/center/right/inside/outside, top/center/bottom…), if no offset. */
  align: string | null;
  /** CSS px */
  offset: number;
}

interface Anchor {
  h: Axis;
  v: Axis;
  /** CSS px */
  w: number;
  h_: number;
  behind: boolean;
}

export interface Floats {
  /** Whether the document has any picture to place. */
  readonly any: boolean;
  /** Takes the floating pictures out of the layout (call before splitting into pages). */
  lift(view: HTMLElement): void;
  /**
   * Places the floating pictures. The document must be in the page, laid out and unscaled.
   * `sheet`: the editor's view, where each section is one long sheet with no page breaks.
   * Can be called again after the text has changed: each picture is placed afresh.
   */
  place(view: HTMLElement, sheet?: boolean): void;
}

const NONE: Floats = { any: false, lift() {}, place() {} };

/**
 * Marks the floating pictures in docx-preview's parsed `doc` (no public types). Run it after
 * `prepareCharts`, which replaces the class of the drawings it draws charts in.
 */
export async function prepareFloats(doc: any, data: ArrayBuffer): Promise<Floats> {
  const pkg = await Package.open(data);
  const docPath = relOfType(await pkg.rels('_rels/.rels'), '/officeDocument')?.target ?? 'word/document.xml';

  // The parts whose text docx-preview renders: the body, headers and footers.
  const parts: { path: string; root: any }[] = [];
  if (doc.documentPart?.body) parts.push({ path: doc.documentPart.path ?? docPath, root: doc.documentPart.body });
  for (const part of doc.parts ?? []) {
    const type = part?.rootElement?.type;
    if ((type === 'header' || type === 'footer') && part.path) parts.push({ path: part.path, root: part.rootElement });
  }

  const anchors: Anchor[] = [];
  for (const { path, root } of parts) {
    const xml = await pkg.xml(path).catch(() => null);
    if (!xml) continue;
    // The drawings as docx-preview meets them: it takes an mc:Fallback over its mc:Choice, and
    // never looks inside text boxes (drawings within drawings).
    const drawings = all(xml, 'drawing').filter((d) => !within(d, 'Choice') && !within(d, 'drawing'));
    if (!drawings.length) continue;
    const parsed: any[] = [];
    const visit = (el: any): void => {
      if (el.type === 'drawing') parsed.push(el);
      for (const c of el.children ?? []) visit(c);
    };
    visit(root);
    // Only trust the match if the two line up one-to-one.
    if (parsed.length !== drawings.length) continue;

    drawings.forEach((d, i) => {
      const anchor = child(d, 'anchor');
      if (!anchor || !child(anchor, 'wrapNone')) return;
      const extent = child(anchor, 'extent');
      const w = Number(extent?.getAttribute('cx') ?? 0) / EMU;
      const h = Number(extent?.getAttribute('cy') ?? 0) / EMU;
      if (!(w > 0) || !(h > 0)) return;
      const simple = isOn(anchor.getAttribute('simplePos'));
      const pos = child(anchor, 'simplePos');
      const axis = (name: string, simpleAttr: string, fromDefault: string): Axis => {
        if (simple) return { from: 'page', align: null, offset: Number(pos?.getAttribute(simpleAttr) ?? 0) / EMU };
        const p = child(anchor, name);
        const offset = child(p, 'posOffset')?.textContent?.trim();
        const align = child(p, 'align')?.textContent?.trim() || null;
        return {
          from: p?.getAttribute('relativeFrom') ?? fromDefault,
          align: offset ? null : align,
          offset: offset ? Number(offset) / EMU || 0 : 0,
        };
      };
      const index = anchors.length;
      anchors.push({
        h: axis('positionH', 'x', 'column'),
        v: axis('positionV', 'y', 'paragraph'),
        w,
        h_: h,
        behind: isOn(anchor.getAttribute('behindDoc')),
      });
      parsed[i].className = [parsed[i].className, 'oe-float', `oe-float-${index}`].filter(Boolean).join(' ');
    });
  }
  if (!anchors.length) return NONE;

  // The editor's sheet drops page breaks; mark the body paragraphs that hold one, so `sheetPage`
  // can tell where Word starts a new page.
  for (const el of doc.documentPart?.body?.children ?? []) {
    if (el?.type !== 'paragraph') continue;
    const marks = [el.className];
    if (el.pageBreakBefore) marks.push('oe-breakbefore');
    if (el.children?.some((r: any) => r?.type === 'run' && r.children?.some((c: any) => c?.type === 'break' && c.break === 'page'))) {
      marks.push('oe-pagebreak');
    }
    if (marks.length > 1) el.className = marks.filter(Boolean).join(' ');
  }

  const boxes = (view: HTMLElement) => [...view.querySelectorAll<HTMLElement>('.oe-float')].map(asSpan);
  const lift = (view: HTMLElement) => {
    for (const box of boxes(view)) box.style.display = 'none';
  };
  return {
    any: true,
    lift,
    place(view, sheet = false) {
      // Measure with every floating picture out of the text, then write, so one placement
      // can't move the next.
      lift(view);
      const placements: (() => void)[] = [];
      for (const box of boxes(view)) {
        const m = /\boe-float-(\d+)\b/.exec(box.className);
        const anchor = m ? anchors[Number(m[1])] : undefined;
        const done = anchor && placement(box, anchor, sheet);
        if (done) placements.push(done);
      }
      for (const done of placements) done();
    },
  };
}

/**
 * Works out where `box` (docx-preview's holder of a floating drawing) goes and returns the
 * change that puts it there, or null if it isn't inside a page.
 */
function placement(box: HTMLElement, anchor: Anchor, sheet: boolean): (() => void) | null {
  const page = box.closest<HTMLElement>('section.docx');
  if (!page) return null;
  const p = box.closest<HTMLElement>('p') ?? box.parentElement!;

  // The page, its text area, and the paragraph, measured with the picture out of the text.
  const style = getComputedStyle(page);
  const pr = page.getBoundingClientRect();
  const left = pr.left + page.clientLeft;
  const top = pr.top + page.clientTop;
  const width = page.clientWidth;
  const pageHeight = parseFloat(style.minHeight) || page.clientHeight;
  const pad = {
    l: parseFloat(style.paddingLeft) || 0,
    r: parseFloat(style.paddingRight) || 0,
    t: parseFloat(style.paddingTop) || 0,
    b: parseFloat(style.paddingBottom) || 0,
  };
  const para = p.getBoundingClientRect();
  // Where the anchor sits in its line: a zero-width character at its place.
  const probe = document.createElement('span');
  probe.textContent = '\u200b';
  box.before(probe);
  const at = probe.getBoundingClientRect();
  probe.remove();

  // In the editor a section is one sheet that grows with its text: a page-relative picture goes
  // where Word's page would start, worked out from where its paragraph falls on that page.
  const shift = sheet ? sheetPage(page, p, pageHeight, pad.t, pad.b) - top : 0;

  const hBox = ((): [number, number] => {
    switch (anchor.h.from) {
      case 'page': return [left, left + width];
      case 'leftMargin':
      case 'insideMargin': return [left, left + pad.l];
      case 'rightMargin':
      case 'outsideMargin': return [left + width - pad.r, left + width];
      case 'character': return [at.left, at.left];
      default: return [left + pad.l, left + width - pad.r]; // column, margin
    }
  })();
  const vBox = ((): [number, number] => {
    switch (anchor.v.from) {
      case 'page': return [top + shift, top + shift + pageHeight];
      case 'topMargin':
      case 'insideMargin': return [top + shift, top + shift + pad.t];
      case 'bottomMargin':
      case 'outsideMargin': return [top + shift + pageHeight - pad.b, top + shift + pageHeight];
      case 'margin': return [top + shift + pad.t, top + shift + pageHeight - pad.b];
      case 'line': return [at.top, at.top];
      default: return [para.top, para.top]; // paragraph
    }
  })();
  const x = position(hBox, anchor.h, anchor.w, ['left', 'inside'], ['right', 'outside']);
  const y = position(vBox, anchor.v, anchor.h_, ['top', 'inside'], ['bottom', 'outside']);

  // Placed within the paragraph when it is placed from the paragraph or line, so it moves with
  // the text (the editor; and pages split before this runs). Otherwise within the page.
  const fromText = anchor.v.from === 'paragraph' || anchor.v.from === 'line';
  if (fromText && getComputedStyle(p).position === 'static') p.style.position = 'relative';

  return () => {
    Object.assign(box.style, {
      display: 'block',
      position: 'absolute',
      width: `${anchor.w}px`,
      height: `${anchor.h_}px`,
      margin: '0',
      textIndent: '0',
      lineHeight: '0',
      // Behind the text, or in front of it. Pages are isolated (docx.css), so a picture behind
      // the text still paints over the white paper.
      zIndex: anchor.behind ? '-1' : '1',
    });
    box.dataset.float = anchor.behind ? 'behind' : 'front';
    // Offsets count from the box it is positioned in: the nearest positioned ancestor (the
    // paragraph set above, or another picture's; else the page, which docx-preview positions).
    let holder = box.parentElement;
    while (holder && holder !== page && getComputedStyle(holder).position === 'static') holder = holder.parentElement;
    holder ??= page;
    const hr = holder.getBoundingClientRect();
    box.style.left = `${x - hr.left - holder.clientLeft}px`;
    box.style.top = `${y - hr.top - holder.clientTop}px`;
  };
}

/**
 * On the editor's sheet (one long page per section, no page breaks), where the top of the page
 * holding paragraph `p` would be, in screen px. Lays the section's top-level blocks out in pages
 * of the text area's height, roughly as the viewer's `paginate` does: a block starts a new page
 * after a page break, or if not even its first line fits; a longer one runs on to the next page.
 * An estimate: Word's breaks can differ by a line or two (keep-with-next, widows aren't followed).
 */
function sheetPage(page: HTMLElement, p: HTMLElement, pageHeight: number, padTop: number, padBottom: number): number {
  const text = Math.max(1, pageHeight - padTop - padBottom);
  let block: HTMLElement = p;
  while (block.parentElement && block.parentElement !== page && block.parentElement.localName !== 'article') {
    block = block.parentElement;
  }
  const blocks = block.parentElement ? [...block.parentElement.children] as HTMLElement[] : [block];
  let used = 0;
  for (const [i, b] of blocks.entries()) {
    const r = b.getBoundingClientRect();
    if (!r.height && b !== block) continue;
    if (used > 0 && b.classList.contains('oe-breakbefore')) used = 0;
    if (used > 0 && used + firstLine(b, r.height) > text) used = 0;
    if (b === block) return r.top - padTop - used;
    // To the next block's top, so the gap between them counts.
    const next = blocks.slice(i + 1).find((n) => n.getBoundingClientRect().height);
    used += Math.max(r.height, next ? next.getBoundingClientRect().top - r.top : r.height);
    used %= text;
    if (b.classList.contains('oe-pagebreak')) used = 0;
  }
  return page.getBoundingClientRect().top + page.clientTop;
}

/** Height of a block's first line (a paragraph) or row (a table), the least that must fit. */
function firstLine(b: HTMLElement, height: number): number {
  if (b instanceof HTMLTableElement) return Math.min(height, b.rows[0]?.getBoundingClientRect().height ?? height);
  const style = getComputedStyle(b);
  const line = parseFloat(style.lineHeight) || (parseFloat(style.fontSize) || 16) * 1.2;
  return Math.min(height, line);
}

/** Start of the picture along one axis, from its box `[start, end]`. */
function position([start, end]: [number, number], axis: Axis, size: number, starts: string[], ends: string[]): number {
  if (axis.align) {
    if (axis.align === 'center') return (start + end - size) / 2;
    if (ends.includes(axis.align)) return end - size;
    if (starts.includes(axis.align)) return start;
  }
  return start + axis.offset;
}

/**
 * docx-preview holds each drawing in a div inside its paragraph. The editor's undo restores the
 * page from HTML, and the HTML parser ends a <p> at a <div>, cutting the paragraph in two. A span
 * with the div's attributes and display stays inside it; `data-holder` marks it as a drawing's
 * holder (pictures.ts). The div must be in the document, for its display.
 */
export function asSpan(div: HTMLElement): HTMLElement {
  if (div.localName === 'span') return div;
  const span = document.createElement('span');
  for (const a of div.attributes) span.setAttribute(a.name, a.value);
  if (div.isConnected && !div.style.display) span.style.display = getComputedStyle(div).display;
  span.dataset.holder = '';
  span.append(...div.childNodes);
  div.replaceWith(span);
  return span;
}

function isOn(value: string | null): boolean {
  return value === '1' || value === 'true' || value === 'on';
}

/** The nearest ancestor of `el` with this local name. */
function within(el: Element, name: string): Element | null {
  for (let p = el.parentElement; p; p = p.parentElement) if (p.localName === name) return p;
  return null;
}
