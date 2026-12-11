# web/src/docx — Word viewer and editor

## Purpose

Shows `.docx` files in fixed page layout, as Word does, and edits them in place on the file's own
XML. Loaded as its own chunk by [`../main.ts`](../main.ts).

## Contents

| File | What it does |
| --- | --- |
| `viewer.ts` | `openDocx()`: renders with docx-preview, paginates, fixes line spacing, fills page numbers, scales pages to the screen, adds the bottom bar (drawn by the shell in the app) and a tap to hide the bars (`../immersive.ts`). `printDocx()` lays the pages out for Export as PDF. Also exports `fontsLoaded`, `scaleLineHeights`, `GUTTER` for the editor. |
| `paginate.ts` | `paginate()`: splits docx-preview's output into real pages (paragraphs between lines, tables between rows). |
| `search.ts` | `DocxSearch`: finds text and highlights it with the CSS Custom Highlight API, leaving the markup alone. |
| `floating.ts` | `prepareFloats()`: pictures out of the text ("In Front of Text" / "Behind Text", `wp:anchor` with `wp:wrapNone`). docx-preview draws them as a 0×0 inline box at the anchor's place in the text and drops which box the offsets count from (`relativeFrom`), so they land in the wrong place and make their line as tall as the picture. The parsed drawings are matched to each part's XML in order (body, headers, footers); after layout each is placed absolutely from the page, a margin, the text area, or its paragraph or line, with `wp:align` or `wp:posOffset`; behind the text with `z-index: -1` (pages are `isolation: isolate`). The viewer keeps them out of the layout while it splits pages (`lift`) and places them after (`place`); the editor places them on its long sheet, page-relative ones from where Word's page would start (`sheetPage`: the sheet's blocks laid out in pages of the text area's height, breaking at page breaks, which `prepareFloats` marks on their paragraphs since the sheet drops them; an estimate), and places them again after a pause in typing (not mid-composition) and after undo/redo. There, a picture's locked paragraph greys its other runs rather than itself, so the paragraph's opacity doesn't trap the picture in front of the text below. |
| `charts.ts` | `prepareCharts()`: matches docx-preview's empty chart boxes to the document's XML and draws the charts with [`../chart/`](../chart/README.md). |
| `editor.ts` | `startDocxEditing()`: edit mode. Text, bold/italic/underline, colours, font size, alignment, headings, lists, undo/redo, save. |
| `comments.ts` | `CommentStore` (reads comments, replies and "resolved" from `comments.xml` / `commentsExtended.xml`; edits, resolves/reopens and deletes a thread, adds on whole paragraphs; writes the changes on save) and `CommentsPanel` (the list beside the page, highlights with the CSS Custom Highlight API, tap commented text to open it). Used by the viewer (read-only) and the editor. |
| `pictures.ts` | `PictureTool`: insert, select, move, resize, crop and delete pictures. |
| `docx.css` | Overrides for docx-preview's markup, plus the editor's styles. |
| `fonts.css` | **Generated** by [`../../scripts/make-docx-fonts.mjs`](../../scripts/make-docx-fonts.mjs); do not edit. Aliases Times New Roman / Arial / Calibri to Tinos / Arimo / Carlito. |

## How it works

- **Viewing**: docx-preview only breaks pages at explicit page breaks, so `paginate.ts` does the
  rest by measuring layout. It must run with the document attached, fonts loaded and no zoom.
  Several docx-preview quirks are worked around in `viewer.ts`; read its comments before
  upgrading the library.
- **Editing** (`editor.ts`): the edit view is docx-preview's rendering on real-size paper (not
  split into pages). A copy of `document.xml` gets a bookmark before every paragraph and run so
  screen elements map back to XML. Only paragraphs the user changed are rewritten, from their
  original `pPr`/`rPr`; the rest stay byte for byte. Paragraphs holding anything but plain text
  runs are locked. Undo is a snapshot of the view's HTML, so the view must survive being parsed
  back from it: docx-preview's drawing holders (divs, which would end their `<p>`) become spans
  marked `data-holder` (`asSpan` in `floating.ts`), and the snapshot restored takes the HTML as
  the parser made it (it adds `tbody`, turns CR LF into LF), or each undo would lose a step.
- **Pictures** (`pictures.ts`): each editable picture is wrapped in `span.oe-pic` whose attributes
  hold its state (`data-cx/cy` in EMU, `data-crop`), so HTML-snapshot undo covers it. The
  selection UI lives in the overlay, in screen coordinates. On save only extents, crops and run
  positions change, and new files go into `word/media` with a relationship and content type.

## Dependencies & relationships

- Libraries: `docx-preview`, `jszip`, `@fontsource/{tinos,arimo,carlito}` (through `fonts.css`).
- Uses [`../pagebar.ts`](../pagebar.ts), [`../save.ts`](../save.ts), [`../ui.ts`](../ui.ts),
  [`../overlay.ts`](../overlay.ts), [`../ooxml.ts`](../ooxml.ts), [`../chart/`](../chart/README.md),
  [`../pdf/style.ts`](../pdf/style.ts) (settings panel), `readTheme` from
  [`../pptx/deck.ts`](../pptx/deck.ts).
- Used by: `../main.ts`, `../print.ts`. `fonts.css` is also imported by the XLSX and PPTX viewers.

## Usage notes

- Dev: `?file=/@fs/<repo>/test-files/sample.docx`; add `&edit` for edit mode, `&print` for the
  print layout.
- Check an edited file in Word with [`../../../test-files/word_to_pdf.sh`](../../../test-files/word_to_pdf.sh).
- To add a stand-in font, edit the list in `make-docx-fonts.mjs` and rerun it.

## Known limits

Carried over from the handoff notes written at release 1.1.0. Items fixed since were dropped; the rest were not each rechecked.

Design decision: a Word file must look as it does in Word, with fixed pages, no reflow, and the
whole page zooming. An earlier reflowed "reading mode" was replaced at the owner's request; don't
bring it back unasked.

Page layout:
- On the test essay 17 of 20 page breaks equalled Word's; three pages broke one or two lines
  early. Cause: Word compresses spaces in justified lines to fit another word; CSS can't.
- Not handled, and untested: footnotes at the page bottom, multi-column sections, text boxes,
  `keepLines`, a paragraph or table row taller than a page.
- Floating pictures: only "In Front of Text" / "Behind Text" (`wrapNone`) are placed where Word
  puts them (`floating.ts`). "Square", "Tight" and "Through" pictures are left to docx-preview,
  which ignores their offsets: one with `wp:align` left/right floats to that side of its
  paragraph, any other (a `posOffset` reads as align left) floats left at its anchor's place.
  "Top and Bottom" sits on its own line at the left, offsets ignored. A picture in a table cell
  is placed from the page, not the cell (`layoutInCell`). If a part's drawings don't line up
  one-to-one with docx-preview's, that part's floating pictures are left as they were.
- Page numbers are a guess: any header/footer run that is only digits is replaced with the page
  index (`numberPages` in `viewer.ts`). A year in a footer would be overwritten.
- Only Times New Roman, Arial and Calibri have stand-in fonts, Latin subsets only. Other fonts
  fall back to the system font and paginate differently.
- Links are inert. Pagination runs synchronously after render; not timed on long documents.
- docx-preview only breaks pages at explicit breaks, writes Word's line-spacing multiples as CSS
  multiples of font size, hyphenates everything, and misreads `<w:tblHeader/>`. Each has a
  workaround in `viewer.ts`.

Editor:
- The edit view is the page at paper size, scaled to the screen, but not split into pages.
- Locked (shown greyed, kept unchanged): paragraphs with links, fields (TOC, page numbers),
  comment marks, tracked changes, text boxes. The comments themselves can be changed in the
  Comments panel: a new comment covers whole paragraphs (the caret's, or the selection's first to
  last), not a part of one; replies can't be written; resolving or reopening applies to a whole
  thread (`commentsExtended.xml`, which is added if missing); comment changes aren't part of undo. Paragraphs can't be joined across table cells. A warning
  lists such content before editing.
- Not done: insert table, links, find & replace, word count. Lists are one level only; the
  heading look in the edit view is a preview.
