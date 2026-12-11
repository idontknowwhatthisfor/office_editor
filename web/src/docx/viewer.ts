import './fonts.css';
import './docx.css';
import { parseAsync, renderDocument } from 'docx-preview';
import JSZip from 'jszip';
import { t } from '../i18n';
import { showMessage } from '../message';
import { PageBar, THUMB_WIDTH } from '../pagebar';
import { toggleBarsOnTap, topInset } from '../immersive';
import { prepareCharts } from './charts';
import { prepareFloats, type Floats } from './floating';
import { paginate } from './paginate';
import { DocxSearch } from './search';
import { CommentsPanel, CommentStore, stripCommentMarkers } from './comments';

/** Space around the pages, in CSS px. */
export const GUTTER = 8;

/**
 * Read-only Word viewer in page layout: pages have the document's paper size, margins, fonts and
 * sizes, as in Word, and the whole page is scaled to the screen width. Pinch-zoom (the WebView's
 * own) then magnifies the page as a whole; nothing reflows. The bottom bar (page indicator,
 * thumbnails, search, edit) is the PDF viewer's.
 *
 * docx-preview turns the document's XML into styled HTML; paginate.ts then breaks it into pages.
 */
export async function openDocx(
  root: HTMLElement, data: ArrayBuffer, fileName = 'document.docx', startEditing = false,
): Promise<void> {
  const pages = await renderPages(root, data);
  if (!pages) return;
  const { view, wrapper } = pages;

  let editing = false;
  let pageBar: PageBar | undefined;
  let comments: CommentsPanel | undefined;
  const edit = async () => {
    if (editing) return;
    editing = true;
    const { startDocxEditing } = await import('./editor');
    try {
      if (!(await startDocxEditing(root, data, fileName))) editing = false;
      else {
        pageBar?.detach(); // the editor has its own toolbar
        comments?.destroy(); // and its own comment list
      }
    } catch (e) {
      console.error('could not start editing', e);
      editing = false;
    }
  };

  // Scale the pages to the screen width. A transform only scales the painted result, so the
  // layout stays exactly as paginated (CSS zoom would re-lay text out at the smaller size, where
  // pixel rounding shifts line heights). The view is given the scaled size to scroll over.
  const pageWidth = Math.max(...[...wrapper.children].map((page) => (page as HTMLElement).offsetWidth));
  wrapper.style.width = `${pageWidth}px`;
  const pagesHeight = wrapper.offsetHeight;
  wrapper.style.transformOrigin = '0 0';
  const fit = () => {
    const available = document.documentElement.clientWidth - 2 * GUTTER;
    const scale = Math.min(1, available / pageWidth);
    wrapper.style.transform = `scale(${scale})`;
    view.style.width = `${pageWidth * scale}px`;
    view.style.height = `${pagesHeight * scale}px`;
  };
  fit();
  const store = await CommentStore.fromFile(data).catch((e) => {
    console.error('could not read the comments', e);
    return null;
  });
  if (store?.count) comments = new CommentsPanel(view, store);
  pageBar = addPageBar(root, view, [...wrapper.children] as HTMLElement[], pageWidth, edit, comments && { count: store!.count, toggle: () => comments!.toggle() });
  toggleBarsOnTap(view, () => !editing && view.isConnected);
  if (startEditing) await edit();
  let width = document.documentElement.clientWidth;
  window.addEventListener('resize', () => {
    if (document.documentElement.clientWidth !== width) {
      width = document.documentElement.clientWidth;
      fit();
    }
  });
}

/**
 * "Export as PDF": the pages at their real size, one per printed sheet. Each page size the
 * document uses becomes a named @page, so a landscape section prints landscape. Returns the
 * first page's size in CSS px.
 */
export async function printDocx(root: HTMLElement, data: ArrayBuffer): Promise<{ width: number; height: number } | null> {
  const pages = await renderPages(root, data);
  if (!pages) return null;
  pages.view.classList.add('docx-print');
  const sizes = new Map<string, string>();
  const rules: string[] = [];
  for (const page of pages.wrapper.children as HTMLCollectionOf<HTMLElement>) {
    const key = `${page.offsetWidth}px ${page.offsetHeight}px`;
    let name = sizes.get(key);
    if (!name) {
      sizes.set(key, (name = `docx-page-${sizes.size}`));
      rules.push(`@page ${name} { size: ${key}; margin: 0; }`);
    }
    page.style.setProperty('page', name);
  }
  const style = document.createElement('style');
  style.textContent = rules.join('\n');
  root.append(style);
  const first = pages.wrapper.firstElementChild as HTMLElement;
  return { width: first.offsetWidth, height: first.offsetHeight };
}

/**
 * Renders the document into `root` and splits it into pages, once its fonts are loaded. Shows
 * a message and returns null if the file can't be read.
 */
async function renderPages(root: HTMLElement, data: ArrayBuffer): Promise<{ view: HTMLElement; wrapper: HTMLElement } | null> {
  const view = document.createElement('div');
  view.className = 'docx-view';
  let floats: Floats;
  try {
    // Comments are rendered only for the nodes marking their ranges (see comments.ts).
    const options = { className: 'docx', inWrapper: true, breakPages: true, useBase64URL: true, renderComments: true };
    const parsed = await parseAsync(data, options);
    markKeepWithNext(parsed, await headerRows(data));
    const drawCharts = await prepareCharts(parsed, data);
    floats = await prepareFloats(parsed, data);
    view.append(...(await renderDocument(parsed, options)));
    drawCharts(view);
    stripCommentMarkers(view);
    fixCrops(view);
    // Pictures out of the text ("In Front of Text"/"Behind Text") take no room in it: keep them
    // out of the layout while it is split into pages, then place each on its page.
    floats.lift(view);
  } catch (e) {
    console.error('docx open failed', e);
    showMessage(root, t('docxInvalid'));
    return null;
  }

  // The native shell blocks all navigation, but don't leave script or file URLs in the page.
  for (const link of view.querySelectorAll('a[href]')) {
    const href = link.getAttribute('href')!;
    if (!/^(https?:|mailto:|#)/i.test(href)) link.removeAttribute('href');
  }

  const lineHeights = scaleLineHeights(view);
  root.replaceChildren(view);
  const wrapper = view.querySelector<HTMLElement>('.docx-wrapper');
  if (!wrapper) return null;

  // Page breaks depend on line breaks, which depend on the fonts: wait for the ones in use.
  await fontsLoaded(view);
  lineHeights.measure();
  paginate(wrapper);
  numberPages(wrapper);
  floats.place(view);
  return { view, wrapper };
}

/**
 * docx-preview shows a cropped picture by clipping it and scaling it up about its centre, which
 * puts it off by the difference when the left and right (or top and bottom) crops differ.
 * Scaling about the point that stays put lines the kept part up with the picture's box.
 */
function fixCrops(view: HTMLElement): void {
  for (const img of view.querySelectorAll<HTMLImageElement>('img')) {
    const m = /rect\(([\d.]+)% ([\d.]+)% ([\d.]+)% ([\d.]+)%\)/.exec(img.style.clipPath);
    if (!m || img.style.transform.includes('rotate')) continue;
    const [top, right, bottom, left] = m.slice(1).map((v) => Number(v) / 100);
    const l = left;
    const r = 1 - right;
    const t = top;
    const b = 1 - bottom;
    const ox = l + r > 0 ? (l / (l + r)) * 100 : 50;
    const oy = t + b > 0 ? (t / (t + b)) * 100 : 50;
    img.style.transformOrigin = `${ox}% ${oy}%`;
  }
}

/** Waits for the fonts the rendered document `view` uses (it must be in the page). */
export async function fontsLoaded(view: HTMLElement): Promise<void> {
  void view.offsetHeight;
  do await document.fonts.ready;
  while (document.fonts.status === 'loading');
}

/** The PDF viewer's bottom bar, over the Word pages. */
function addPageBar(
  root: HTMLElement, view: HTMLElement, pages: HTMLElement[], pageWidth: number, edit: () => void,
  comments?: { count: number; toggle(): void },
): PageBar {
  const goToPage = (index: number) => {
    const top = pages[index].getBoundingClientRect().top;
    window.scrollBy(0, top - (window.visualViewport?.offsetTop ?? 0) - topInset() - GUTTER);
  };
  let current = 0;
  const search = new DocxSearch(pages, () => current, (state) => bar.showSearchState(state));
  const bar = new PageBar({
    pageCount: pages.length,
    aspect: (i) => pages[i].offsetWidth / pages[i].offsetHeight,
    renderThumb: async (i, frame) => {
      // A copy of the page, shrunk. It sits in a docx-view so the document's styles apply.
      const copy = pages[i].cloneNode(true) as HTMLElement;
      for (const node of copy.querySelectorAll('[id]')) node.removeAttribute('id');
      const holder = document.createElement('div');
      holder.className = 'docx-view docx-thumb';
      holder.style.width = `${pageWidth}px`;
      holder.style.transform = `scale(${THUMB_WIDTH / pageWidth})`;
      const inner = document.createElement('div');
      inner.className = 'docx-wrapper';
      inner.append(copy);
      holder.append(inner);
      frame.append(holder);
    },
    goToPage,
    find: (query) => search.find(query),
    step: (direction) => search.step(direction),
    clearSearch: () => search.clear(),
    edit,
    comments,
  });
  root.append(bar.el);

  // The page whose area covers the middle of what's on screen.
  const update = () => {
    const viewport = window.visualViewport;
    const middle = viewport ? viewport.offsetTop + viewport.height / 2 : window.innerHeight / 2;
    let lo = 0;
    let hi = pages.length - 1;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (pages[mid].getBoundingClientRect().bottom < middle) lo = mid + 1;
      else hi = mid;
    }
    current = lo;
    bar.setCurrent(lo);
  };
  let frame = 0;
  const schedule = () => {
    if (!frame) frame = requestAnimationFrame(() => {
      frame = 0;
      if (view.isConnected) update();
    });
  };
  window.addEventListener('scroll', schedule, { passive: true });
  window.visualViewport?.addEventListener('scroll', schedule);
  update();
  return bar;
}

/**
 * Word's "multiple" line spacing (1.0, 1.15, 1.5…) multiplies the font's own line height, which
 * is about 1.15 × the font size for Times New Roman or Arial. docx-preview writes it as a CSS
 * `line-height: 1.15`, which multiplies the font size, so lines come out too tight and too many
 * fit on a page. This rewrites every such line-height to be multiplied by --docx-line, and
 * `measure()` (call once fonts are loaded) sets --docx-line per paragraph from its font.
 */
export function scaleLineHeights(view: HTMLElement): { measure(): void } {
  // Only unitless values are multiples; "line-height: 14pt" is Word's exact spacing.
  const rewrite = (css: string) =>
    css.replace(/line-height:\s*([\d.]+)\s*(?=;|}|$)/g, 'line-height: calc($1 * var(--docx-line, 1.15))');
  for (const sheet of view.querySelectorAll('style')) sheet.textContent = rewrite(sheet.textContent ?? '');
  for (const styled of view.querySelectorAll<HTMLElement>('[style*="line-height"]')) {
    styled.setAttribute('style', rewrite(styled.getAttribute('style')!));
  }

  return {
    measure() {
      const probe = document.createElement('span');
      probe.textContent = 'x';
      probe.style.cssText = 'position:absolute;visibility:hidden;font-size:1000px;line-height:normal';
      view.append(probe);
      // Font and size are set on the runs (spans), not the paragraph. But a line is at least as
      // tall as the paragraph's own font needs, so a paragraph of 9pt runs would still get 12pt
      // lines. Give each paragraph its first run's font. An empty paragraph (a new document's)
      // gets what a run in it would have: the document's default font, which docx-preview sets
      // on spans only. (Read everything, then write.)
      const paragraphs = [...view.querySelectorAll<HTMLElement>('p')].map((p) => {
        let run = p.querySelector('span');
        const temporary = !run;
        if (!run) run = p.appendChild(document.createElement('span'));
        const style = getComputedStyle(run);
        const font = { p, family: style.fontFamily, size: style.fontSize };
        if (temporary) run.remove();
        return font;
      });
      const ratios = new Map<string, string>();
      for (const { p, family, size } of paragraphs) {
        p.style.fontFamily = family;
        if (size) p.style.fontSize = size;
        let ratio = ratios.get(family);
        if (!ratio) {
          probe.style.fontFamily = family;
          ratios.set(family, (ratio = String(probe.getBoundingClientRect().height / 1000)));
        }
        p.style.setProperty('--docx-line', ratio);
      }
      probe.remove();
    },
  };
}

/**
 * Headers and footers are copied to every page with the page number Word last saved in them.
 * A header/footer run that is just a number is taken to be the page-number field.
 */
function numberPages(wrapper: HTMLElement): void {
  [...wrapper.children].forEach((page, index) => {
    for (const run of page.querySelectorAll(':scope > header span, :scope > footer span')) {
      if (run.childElementCount === 0 && /^\d+$/.test(run.textContent ?? '')) {
        run.textContent = String(index + 1);
      }
    }
  });
}

/**
 * Word's "keep with next" (set on headings) and "repeat as header row" (tables) are parsed by
 * docx-preview but not rendered. Carry both into the HTML as `break-after: avoid`, which
 * paginate.ts honours. `doc` is docx-preview's
 * parsed model, which has no public types.
 */
function markKeepWithNext(doc: any, headerRow: boolean[]): void {
  const styles = new Map<string, any>((doc.stylesPart?.styles ?? []).map((style: any) => [style.id, style]));
  const styleKeeps = (id: string | undefined): boolean => {
    for (let hops = 0; id && hops < 20; hops++) {
      const style = styles.get(id);
      if (style?.paragraphProps?.keepNext !== undefined) return style.paragraphProps.keepNext;
      id = style?.basedOn;
    }
    return false;
  };
  const rows: any[] = [];
  const visit = (element: any): void => {
    if (element.type === 'row') rows.push(element);
    if (element.type === 'paragraph' && (element.keepNext ?? styleKeeps(element.styleName))) {
      element.cssStyle = { ...element.cssStyle, 'break-after': 'avoid' };
    }
    for (const child of element.children ?? []) visit(child);
  };
  if (doc.documentPart?.body) visit(doc.documentPart.body);
  // Header rows repeat on each page the table continues on, so they never end a page either.
  // Only trust the flags if they line up one-to-one with the rows docx-preview parsed.
  if (rows.length === headerRow.length) {
    rows.forEach((row, i) => {
      if (headerRow[i]) row.cssStyle = { ...row.cssStyle, 'break-after': 'avoid' };
    });
  }
}

/**
 * For every table row of the document, in order: is it a "repeat as header row"? Read from the
 * XML directly because docx-preview misreads the usual valueless `<w:tblHeader/>` as false.
 */
async function headerRows(data: ArrayBuffer): Promise<boolean[]> {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const xml = await (await JSZip.loadAsync(data)).file('word/document.xml')?.async('string');
  if (!xml) return [];
  const body = new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS(W, 'body')[0];
  if (!body) return [];
  return [...body.getElementsByTagNameNS(W, 'tr')].map((row) => {
    const flag = [...row.children]
      .find((child) => child.localName === 'trPr')
      ?.getElementsByTagNameNS(W, 'tblHeader')[0];
    const value = flag?.getAttributeNS(W, 'val');
    return !!flag && value !== '0' && value !== 'false';
  });
}
