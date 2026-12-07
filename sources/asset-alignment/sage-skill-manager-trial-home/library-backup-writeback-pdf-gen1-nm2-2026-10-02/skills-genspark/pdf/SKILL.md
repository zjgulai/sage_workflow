---
name: pdf
description: Produce and inspect craft-grade PDFs — reports, papers, manuals, invoices, statements — by routing on input and requirement (existing Markdown via pandoc, precise layout via authored HTML/CSS rendered server-side, programmatic output via reportlab), then proving the result with a mechanical gate that reads page count, text layer, word boxes, embedded fonts and image DPI and exits non-zero on a defect. Handles CJK typography, 10+ page pagination, overflowing tables and true page-numbered contents. Trigger on "make a PDF", "turn this into a PDF", "build a report", "check this PDF", "the table breaks across pages", "the Chinese text looks wrong".
---

# PDF Production

Build a document that survives being printed, and prove it before delivery. The
production step is one server-side render; the value is in the routing decision in
front of it and the mechanical gate behind it.

Two rules run the whole skill:

1. **Produce the artifact before polishing the design.** Render end to end, read the
   PDF with tools, then improve. Every craft rule below came out of a defect observed
   in a real render, not out of taste.
2. **A document is not finished until `scripts/verify_pdf.py` exits 0.** It reads page
   count, per-page text, word bounding boxes, embedded fonts and image DPI, and it
   exits non-zero on a defect. A reader cannot see a trailing blank page or four table
   rows lost at a break. The gate can.

## When to Use

- The user wants a real document out: report, whitepaper, proposal, invoice, statement,
  manual, résumé, paper, certificate.
- Something already exists — Markdown, HTML, a data table, a docx — and it has to come
  out as a PDF that looks deliberate.
- Layout is the point: 10+ pages, a contents page with true page numbers, a table that
  will not fit on one page, headings that must not strand at a page foot.
- The document has Chinese, Japanese or Korean text and the typography has to hold up.
- A PDF already exists and the user wants it checked, or says something looks broken.
- A PDF has to be read: extract text, tables, or count pages.

## When NOT to Use

- **Slides.** Route to the `slide_*` tools (`gsk slide_generate`, `slide_export`,
  `slide_layout_check`). Do not build a deck as a landscape PDF.
- **Word output.** The user wants an editable `.docx`: route to the `docx` skill. PDF to
  Word one-off conversion is `gsk file_convert <url> -f pdf -t docx` (billed, per the
  tool's own description, unverified here).
- **Spreadsheets.** `xlsx` skill.
- **`pdf-converter`** (live sibling, MIT, 3,418 installs) owns *format shuffling*: PDF →
  Word / Excel / PNG / text and back, batch jobs, flagging scanned files for OCR. If the
  request is "convert", that is its job. Come here when the request is "make it good".
- **`pdf-form-filler`** (live sibling, MIT, 3,012 installs) owns AcroForm fields: fill
  from a data map, extract values from a completed form, stamp hundreds from a CSV. This
  skill does not touch form fields.
- **`office-to-md`** (live sibling, MIT, 3,860 installs) owns the other direction —
  Office/PDF/audio/image *into* clean Markdown via markitdown, including OCR. Use it to
  get text out for editing; use `pdftotext` here only for verification.
- **Scanned pages needing OCR.** No OCR engine is installed. Say so and route to
  `office-to-md`.
- **Editing an existing PDF's content** (rewriting a paragraph in place, redaction).
  Not possible with what is installed. Rebuild from source, or say it cannot be done.

## Inputs to Collect

One turn, three questions. Do not interrogate.

- **Source**: a file path, pasted content, or "generate it from this data". If the user
  has nothing, draft the content first and treat the PDF as the last step.
- **Paper and audience**: A4 or Letter (default A4; Letter for a US audience), and
  whether it will be printed or read on screen. Printed raises the image-DPI floor.
- **Must-haves**: page numbers, a contents page, a logo, a specific font, a language.
  Ask once. Anything unstated gets the defaults below.

## Routing

**Before authoring anything, check whether the document already exists on the platform.**
If the user is asking for a PDF *of something they already have in Genspark* — a doc a
previous task produced, a published web_doc — there is a server-side export:

```bash
gsk task artifacts <project_id>          # shows export_formats, e.g. ["docx","pdf"]
gsk task export <project_id> --format pdf
```

Measured: this reaches the server and honours the request; a run failed on
`Storage quota exceeded. Available: 0 bytes`, which is a quota condition, not an
architectural one. Do **not** re-author a document that can simply be exported. Everything
below is for documents that do not exist yet.

Route on the input and the requirement, not on a favourite library. Cheapest reachable
path first. Costs measured 2026-08-20; see `_verify/cost_table.md`.

| Input and requirement | Route | Cost | Good at | Known failure mode |
|---|---|---|---|---|
| Markdown / docx already exists, plain professional look is fine | `pandoc -s --toc -t html5 in.md -o out.html`, add `assets/report.css`, then render | billed | no hand-written HTML; Markdown stays the source of truth; TOC and footnotes for free | **`pandoc -o out.pdf` fails**: its default writer is a LaTeX engine and there is no LaTeX in the sandbox. Stop pandoc at HTML |
| Typography and layout matter (**default**) | author HTML + `assets/report.css`, then `python3 scripts/render_pdf.py doc.html -o doc.pdf` | billed | full CSS control, real vector text, working page counter, one round trip, no race | no per-section running head (`string()` unsupported); a forced break per section leaves ragged section ends |
| Long-form that must show a running head naming the current section | same, plus `--paged` (paged.js + load gate) | billed | `string-set` / `string()`, CSS margin boxes, TOC leaders | asynchronous. Needs a load gate or the PDF is silently truncated; leaves a trailing blank page; inserted 2 near-empty pages in the reference render |
| Generated from data, hundreds of rows, no network | `reportlab` (**presence unverified** — see note) | free | deterministic, exact coordinates, offline | you write the layout engine; CJK needs `pdfmetrics.registerFont` by hand or you get tofu; no CSS |
| Published Genspark `web_doc` | `gsk doc export` | — | server-side paged.js, nothing to author | **unreachable from a skill.** The authoring step `render_doc` is not a `gsk` tool. See Limitations |
| PDF in, Word out | `gsk file_convert <url> -f pdf -t docx` | 5 (documented) | one call, returns a link | one direction only |
| Read an existing PDF | `pdftotext -layout`, `pdftotext -bbox-layout`, `pdftoppm` | free | text, word boxes, page rasters for a multimodal read | no OCR; a scanned page yields nothing |

### The render host, as measured

`webpage_capture` is a Linux **HeadlessChrome/151** writing PDF through **Skia/PDF
m151**. Everything below was established by calling it, not by reading docs.

- **`@page` size and margin are honoured.** `@page{size:A4;margin:22mm 20mm}` →
  `594.96 x 841.92 pts`.
- **`@page` margin boxes are honoured, and so are `counter(page)` / `counter(pages)`
  inside them.** A running header and a `7 / 15` footer need no polyfill. Use
  `@page :first{@bottom-right{content:none}}` to keep them off the cover.
- **`string-set` / `string()` are not.** `@top-right{content:string(section-title)}`
  stays empty in flow mode and works under paged.js. That is the only reason to reach
  for the polyfill.
- **`display:table-header-group` works** — a `<thead>` repeats on every page the table
  spans. `break-inside:avoid` on `tr`, `orphans`/`widows` on `p`: all honoured.
- **`position:fixed` is a trap.** It does repeat on every page, but it is laid out
  against **each page's own page area**, so its y-coordinate is constant rather than
  drifting. The defect is that a fixed element is out of flow and occupies no space, so
  any body text reaching that band is printed through. Measured on the reference document:
  constant y on every page, overlap findings on 13 of 15 pages. Put running furniture
  in an `@page` margin box instead, never in a fixed element.
- **JavaScript executes**, including a script from a CDN — which is what makes paged.js
  possible. **But there is no console and no error surfaced anywhere.** A script with a
  syntax error returns a fully rendered, fully styled, completely inert page that looks
  fine. Run `node --check` on any script before it goes near the renderer, and write a
  sentinel into the DOM from JS so its absence in `pdftotext` output is a testable
  defect.
- **The capture prints at the window `load` event** and **fails past roughly 30 s**.
- **A failed capture is still billed.** Do not retry blindly.
- External images and stylesheets load from public URLs. A local `.html` is uploaded by
  the CLI automatically; anything it references must be a public URL or inlined.
- `webpage_capture` has no `-o`. It returns a file-wrapper URL that has to go through
  `gsk download` and then be fetched with a browser-ish `User-Agent` — a bare urllib UA
  gets **403**. `scripts/render_pdf.py` does all three steps and fails loudly.

### CJK typography

Tested per font stack: eight stacks on eight pages of one PDF, fonts read back with
`pdffonts -f N -l N`.

**There is no tofu risk on the HTML route.** The host carries the full Noto CJK set plus
WenQuanYi Zen Hei, and even a bare generic `serif` rendered correct simplified Chinese,
traditional Chinese, Japanese and Korean. State that plainly: tofu is the failure
everyone expects and it is not the one that happens here.

**The failure that does happen is a silent downgrade.** If the stack names no CJK family,
CJK characters resolve to **WenQuanYi Zen Hei** while Latin stays in Liberation
Serif/Sans. Two designs share one line, and WenQuanYi centres full-width punctuation in
its em box, so a Chinese comma opens a visible hole mid-sentence.

| `font-family` as written | Actually embedded | Embedding |
|---|---|---|
| `'Noto Sans CJK SC', sans-serif` | Noto Sans CJK SC | Type 3 |
| `'Noto Serif CJK SC', serif` | Noto Serif CJK SC | Type 3 |
| `serif` / `sans-serif`, **with `lang` set** | the matching Noto CJK face | Type 3 |
| `serif` / `sans-serif`, **no `lang`** | WenQuanYi Zen Hei + Liberation | CID TrueType |
| `'Noto Sans SC'`, `'Source Han Sans SC'` | WenQuanYi Zen Hei (**absent**, fell back) | CID TrueType |
| `'Noto Sans CJK JP' / KR / TC` | the matching Noto CJK face | Type 3 |

**The trigger is `<html lang>`, not the font stack.** A later controlled run — same
eight-page Chinese document, `lang` the only variable — showed that with
`<html lang="zh-CN">` a bare `serif` resolves correctly to Noto Serif CJK SC (identical
font objects to naming the family), and only a document with **no** language declaration
falls back to WenQuanYi Zen Hei. Naming the family works because it forces the issue, but
the root fix is one attribute. This matters on the pandoc route: `pandoc -s -t html5`
emits no `lang` by default, so that route lands on the bad condition unless you pass
`--metadata lang=zh-CN` or name the family.

Rules:

- **Name a Noto CJK family explicitly**, after the Latin family so each script picks its
  own face: `font-family:"Noto Serif","Liberation Serif","Noto Serif CJK SC",serif`.
  This is what `assets/report.css` ships.
- Use the **`CJK` names** (`Noto Sans CJK SC`), not the newer `Noto Sans SC` — the latter
  is not installed and falls back silently.
- **Accept Type 3**, and know the price — but the price is a one-off, not per page. An
  earlier version of this table quoted "51.6 vs 23.5 KB/page, 2.2×"; those numbers came
  from dividing `pdfseparate` output by the page count, and `pdfseparate` copies the
  shared font resources into **every** page it writes, so they measured the same font
  repeatedly. Measured properly on one document: the whole eight-page file is 173 KB while
  a single extracted page is 150 KB, so the Noto CJK glyph set costs roughly **148 KB
  once** and about **3 KB per additional page**. Against the WenQuanYi fallback the whole
  document is 3.6× larger, not 2.2×. Some print RIPs also raster Type 3 poorly.
  `W_TYPE3_FONT` reports it so the size is a choice, not a surprise. For a long document
  the fixed cost amortises and this is a non-issue; for a one-page memo it is most of
  the file.
- CJK paragraphs with inline Latin justify loosely. Prefer `text-align:left` for a
  CJK-dominant block.
- On the **reportlab** route none of this holds: there is no fallback chain. Measured on
  reportlab 5.0: draw CJK under `Helvetica` and it emits literal `■` boxes — real tofu,
  and the *text layer has no CJK in it*, so a codepoint-based check cannot see it
  (`E_TOFU_GLYPHS` is the one that fires). Register a face first:
  `pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))`, then `setFont` to it. That
  extracts correctly, but `pdffonts` shows `emb=no` — the Adobe standard CJK CID faces
  are not embedded, so the file only renders where the matching language pack exists
  (`W_CID_FONT_NOT_EMBEDDED`). **For CJK that leaves the machine, use the HTML route**,
  which embeds a real Noto CJK subset.

## Approach

Working dir `./pdf-<slug>/`. Everything lands on disk so the run is auditable.

1. **Route** using the table above. Say which path and why in one line.
2. **Author the source.**
   - From Markdown: `pandoc -s --toc --metadata title="…" -t html5 in.md -o doc.html`,
     then inline `assets/report.css` into a `<style>` block. Stop pandoc at HTML.
   - From scratch: copy the structure of `_verify/report_flow_final.html` — cover,
     `.toc`, one `<section>` per `<h2>`, `<figure>` for charts, `table.compact` for
     dense tables.
   - Charts: `python3 scripts/svg_chart.py bar|hbar|line --labels … --values … -o c.svg`
     and inline the SVG. Static SVG, not Chart.js: no JS race, and the labels stay real
     text so the gate can prove the chart is not a bitmap. Use `--sep '|'` when a label
     contains a comma.
   - End the document with a **tail sentinel** — a unique string in the last element,
     and check it with `--require-text-on-last-page`, not `--require-text`. The
     lenient flag searches the whole document: measured 2026-09-03, a 15-page report
     truncated to 2 pages passed it because the cover carried a copy of the same
     string in a "Document ID" line. A sentinel is only evidence of a complete render
     if it is found in the tail.
     It is the only cheap way to prove the render was not truncated.
3. **Render.** `python3 scripts/render_pdf.py doc.html -o doc.pdf`
   (add `--paged --gate-seconds 8` only if you need a per-section running head).
   It compares words in the finished PDF against words in your HTML and **exits 1
   on a shortfall** rather than reporting success on a truncated file — measured:
   a complete render of the reference document scores 1.03, the same file cut to
   two of fifteen pages scores 0.03, and the floor is 0.80. `--min-text-coverage`
   moves the floor; `--no-coverage-check` turns it off, which you should not need.
4. **Gate.** Run `verify_pdf.py` (next section). Exit 0 or fix and go back to 3.
5. **Look at the pages.** The gate rasterises every page and stops there. Read the PNGs.
   Then re-run with `--visual-verdict pass|fail --visual-note "…"` so the judgement is
   recorded in the JSON report next to the mechanical result.
6. **Page-numbered contents (two-pass — one extra render).** Render once, then
   `python3 scripts/toc_pages.py doc.pdf --anchor "s1=1. Scope" … --skip-pages 2 -o toc.json`,
   write those numbers into the existing TOC spans, render again. Filling a span that
   already exists does not reflow, so pagination holds — confirm by re-running
   `toc_pages.py` on the final PDF and diffing.
7. **Report** the path taken, page count, and every finding the gate
   raised including the ones you accepted and why.

## Verification

This is the exact command that gates the reference document in `_verify/`; it exits 0:

```bash
python3 scripts/verify_pdf.py _verify/report_flow_final.pdf \
  --expect-page-size a4 --min-pages 10 \
  --require-text-on-last-page "END-OF-DOCUMENT-SENTINEL-8F2A" \
  --row-pattern "A-[0-4][0-9]" --expect-rows 44 --table-header "Wall s" \
  --front-matter 2 --raster-dir _verify/pages_final --json _verify/verify_final.json
```

`0` clean · `1` an ERROR · `2` could not run · `3` a WARNING under `--strict`.

Severity follows the platform's own `slide_layout_check` convention. **ERROR** =
mechanically verified, fix it. **WARNING** = likely, confirm on the raster first.

| Code | Sev | Detected by |
|---|---|---|
| `E_UNREADABLE` / `E_NO_PAGES` | E | `pdfinfo` refuses the file, or 0 pages |
| `E_PAGE_COUNT` | E | count ≠ `--expect-pages` / below `--min-pages` |
| `E_PAGE_SIZE` | E | page box outside `--size-tol` of the named paper |
| `E_NO_TEXT_LAYER` | E | under 1 extractable char per page |
| `E_BLANK_PAGE` | E | 0 text chars **and** under 0.2 % ink in the raster |
| `E_TRAILING_BLANK` | E | the last page is blank (the paged.js signature) |
| `E_TEXT_AS_IMAGE` | E | over 2 % ink but under 40 chars — the text is a bitmap |
| `E_CLIPPED_TEXT` | E | a word box outside the page box (`pdftotext -bbox-layout`) |
| `E_TEXT_OVERLAP` / `W_TEXT_OVERLAP` | E/W | two text-line boxes overprinting by >50 % / 25–50 % |
| `E_MISSING_REQUIRED_TEXT` | E | a `--require-text` string is absent → truncated render |
| `E_SENTINEL_NOT_AT_END` | E | the `--require-text-on-last-page` string exists but not on the last page → the render stopped early and you matched an earlier copy |
| `E_FORBIDDEN_TEXT` | E | placeholder text shipped (substring match, see below) |
| `E_CJK_NO_FONT` | E | CJK in the text layer and **no font embedded at all** → tofu |
| `E_BAD_ARG` | E | an argument you passed was unrecognised, so the check it asked for did **not** run |
| `E_TOFU_GLYPHS` | E | a run of `■` / `□` / `�` in the text layer — glyphs the writer could not set |
| `E_FONT_NOT_EMBEDDED` | E | `pdffonts` `emb=no` on a non-standard face |
| `E_LOW_DPI_IMAGE` | E | `pdfimages -list` ppi under `--min-image-dpi` (144) |
| `E_ROW_COUNT` | E | `--row-pattern` matches ≠ `--expect-rows` — rows lost at a break |
| `W_TYPE3_FONT` | W | Type 3 embedded — correct CJK glyphs, ~148 KB one-off for the glyph set |
| `W_CJK_FALLBACK_FONT` | W | the only CJK face is WenQuanYi — the stack was downgraded |
| `W_CJK_FONT_UNRECOGNISED` | W | CJK, a font **is** embedded, but no name matches the CJK whitelist — probably fine, confirm on the raster |
| `W_BASE14_FONT` | W | an unembedded PDF standard-14 face; fine on screen, not for print |
| `W_CID_FONT_NOT_EMBEDDED` | W | a standard Adobe CJK CID face (reportlab's route), not embedded |
| `W_TABLE_HEADER_NOT_REPEATED` | W | body rows on a page without the header cell |
| `W_SHORT_PAGE` | W | under 18 % of the median char count — a break fired early |
| `W_MIXED_PAGE_SIZE` / `W_TEXT_IN_MARGIN` / `W_HIGH_DPI_IMAGE` / `W_HEAVY_FILE` | W | as named |
| `W_ENCRYPTED` / `W_RASTER_FAILED` / `W_NO_PILLOW` | W | environment, not the document |

`E_CJK_NO_FONT` and `E_TOFU_GLYPHS` are two different failures and you need both.
The HTML route fails the first way: real CJK codepoints reach the text layer with no
CJK face behind them. **reportlab fails the second way** — with no CJK font registered
it draws literal `U+25A0` boxes, so the text layer contains *no CJK at all* and the
first check is blind to it. Verified both ways against reportlab 5.0.

**The CJK font name list is a hint, not a gate.** It carries ~70 families, and the
advice below (load a woff2 via `@font-face` from a public CDN) pulls plenty that are
not on it — `Ma Shan Zheng`, `LXGW WenKai`, `MiSans`, `Noto Sans HK`. So an embedded
face under an unlisted name is a **`W_CJK_FONT_UNRECOGNISED` warning**, answered by
looking at the raster; only *nothing embedded at all* is `E_CJK_NO_FONT`. Worth knowing
because that split was written in 2026-08 and did not work: the code read a dict key
that the font parser never writes, so the downgrade branch was dead and every such
document got a hard error whose message — "no font is embedded at all" — was false.
Fixed and covered by two assertions on 2026-09-03. If you get `E_CJK_NO_FONT`, run
`pdffonts` yourself before you believe it.

Three caveats worth knowing before you trust a green run:

- `--forbid-text` is a **substring match**. A document that legitimately discusses
  placeholders trips the default list; pass `--no-default-forbidden` and name your own.
- Overlap is only detectable when the two lines have *different* baselines. Text printed
  at the exact same baseline is indistinguishable from normal flow in the text layer —
  that one needs the visual pass.
- Consecutive CJK lines legitimately overlap up to ~42 % of the line box, because the em
  box is taller than a Latin line box. The same-block overlap bar sits at 50 % for that
  reason, so a CJK overprint under half a line will not be caught mechanically.

`bash tests/smoke.sh` — offline, no platform calls, **37 assertions**. Builds nine fixtures
(`tests/make_fixtures.py`, hand-assembled PDFs, no reportlab or pypdf needed) and proves
the gate catches a trailing blank page, text clipped off **both** edges, an overprinted
line, an image-only page at 1 ppi, CJK with no embedded CJK font, and a box-glyph tofu
run with no CJK codepoints in the text layer at all — while clearing a clean file. Run
it after touching anything in `scripts/`.

Since 2026-09-03 it also holds the three regressions an adversarial review found: an
embedded-but-unlisted CJK face must **warn and exit 0** (and a genuinely unembedded one
must still error — both directions asserted, because only asserting one is how the bug
survived), a tail sentinel present but not on the last page must fail under the strict
flag while still passing under the lenient one, and a **two**-box tofu run must be
caught (a CJK table header is routinely two characters — 合計, 資産 — and the old floor
of three exited 0 on exactly that).

## Craft Rules

Each of these is a defect that actually occurred in this skill's own reference render.

- **Running furniture goes in `@page` margin boxes, never `position:fixed`.** The fixed
  running header overprinted body text on 13 of 15 pages.
- **Syntax-check every inline script** (`node --check`) and write a JS-only sentinel into
  the page. A parse error is invisible: it produced a clean-looking page and a
  confidently wrong conclusion about the renderer.
- **Never trust a chart you have not looked at.** `svg_chart.py` had the category axis
  transposed — bars packed into the left third with labels on top of each other. The
  numbers were right and the picture was wrong.
- **Size a full-page cover against the content box, not the paper.** `height:257mm`
  inside a 255mm content box spilled a near-empty page 2. `assets/report.css` uses
  `box-sizing:border-box; height:252mm`.
- **Anchor a TOC lookup on the numbered heading, not the title.** Matching `Cost` found
  the word in a table five pages early. Match `6. Cost`, and skip the front matter or
  the contents page matches everything.
- **Keep `break-inside:avoid` on `tr` and `figure`,** and expect the cost: a big
  unbreakable block pushes to the next page and leaves the current one short. That is
  correct typesetting; `W_SHORT_PAGE` tells you where to look.
- **`pdfunite` inflates the file.** Stripping one blank page grew the reference PDF from
  673 KB to 1.6 MB because the object streams get rewritten. Fix the break in CSS when
  you can; strip only when you cannot.
- ASCII hyphens only. No U+2011 or other exotic dashes.

## Output Format

```
./pdf-<slug>/
├── doc.html            # the source, restyled with report.css inlined
├── doc.pdf             # the deliverable
├── verify.json         # gate result: findings, meta, the recorded visual verdict
├── pages/page-NN.png   # every page rasterised, what the visual pass read
├── toc.json            # measured page numbers, if a contents page was built
└── charts/*.svg        # generated chart sources
```

Close with one screen: route taken and why, page count and paper, gate
result (`N ERROR, M WARNING`), each accepted warning with its reason, and anything the
user asked for that could not be done.

## Edge Cases

- **A render comes back short.** `render_pdf.py` now says so itself — `TRUNCATED: the
  pdf holds N% of the source text` and exit 1 — and the tail sentinel is missing. The
  capture printed before the page finished. On the paged route raise `--gate-seconds`;
  if it still truncates, drop to flow mode. Never ship a document whose tail sentinel is
  absent.
- **The capture returns `status: error`.** `render_pdf.py` exits non-zero rather than
  writing a partial file. You were still billed — read the message before
  retrying. Over ~30 s of page work the capture fails outright.
- **A table row splits across a page.** `tr{break-inside:avoid}` and re-render. Confirm
  with `--row-pattern` / `--expect-rows`, not by looking.
- **A table is too wide.** `E_CLIPPED_TEXT` fires. Add `table-layout:fixed`,
  `word-break:break-word`, drop a column, or turn that one page landscape — never shrink
  the type below 8pt. **Named pages work** (verified): `@page land{size:A4 landscape}`
  plus `section.land{page:land;break-before:page}` produced a `841.92 x 594.96 pts` page
  next to portrait ones. Expect `W_MIXED_PAGE_SIZE`, which is correct here.
- **The user names a font that is not on the host** (PingFang SC, Microsoft YaHei,
  Georgia, Segoe UI). It falls back silently. Either accept the substitute and say which
  one, or load a woff2 via `@font-face` from a public URL — **verified**: a
  `@fontsource` woff2 off jsDelivr came back as `Inter-Bold`, `CID TrueType`, `emb=yes`,
  subsetted. Always confirm with `pdffonts` that it actually embedded rather than
  assuming.
- **The user supplies a logo or photo.** Check `pdfimages -list` ppi. Under 144 for print
  is `E_LOW_DPI_IMAGE`: ask for a bigger source rather than upscaling.
- **A scanned PDF comes in.** `pdftotext` returns nothing and the gate says
  `E_NO_TEXT_LAYER` / `E_TEXT_AS_IMAGE`. There is no OCR here. Say so, route to
  `office-to-md`.
- **The document must be under a size limit.** `W_HEAVY_FILE` reports KB/page. Biggest
  wins in order: drop named Noto CJK for the generic fallback (2.2×), replace bitmaps
  with SVG, re-encode photos at 150 ppi.
- **`Pillow` is unimportable.** Blank-page and text-as-image checks fall back to the text
  layer and `W_NO_PILLOW` is raised. Do not read a clean run as proof.
- **The gate host is unreachable** and you need the paged route: `--gate-url` prepends
  your own URL to the built-in list. Any host that holds a connection open for a few
  seconds works. Without a gate, paged mode truncates.
- **Someone asks for LaTeX or Typst.** Neither is preinstalled. **Typst can be installed**
  and the earlier claim that it could not was never tested — measured: one `curl` of the
  release tarball (14.4 MB) plus `tar xJf` yields a working static binary needing no root
  and no dependencies, and it compiled a two-page A4 document with real math typesetting
  (`sum_(i=1)^n i = (n(n+1))/2`), CJK body text and page numbers on the first try. So:
  - For an equation-heavy paper, a venue template (IEEE and the like), BibTeX-style
    references or automatic cross-references, **fetch Typst rather than fighting HTML/CSS**.
    This route has no math typesetting worth the name and no bibliography machinery.
  - For everything else — reports, memos, résumés, anything table- and prose-shaped —
    stay on the HTML/CSS route below. It is already installed, one render per pass,
    and the verifier in this skill understands its output.
  - LaTeX is a different matter: a usable TeX distribution is gigabytes, so treat it as
    genuinely unavailable and route to Typst instead.
  - Caveat on the measurement: it was taken on macOS/arm64. Typst ships a
    `x86_64-unknown-linux-musl` static build for the sandbox and outbound network works
    there (the paged route pulls paged.js from a CDN), but **that combination has not been
    tested** — verify before promising it to a user.

## Limitations

- **`reportlab`'s presence in the sandbox was never verified.** The routing table above
  used to call it preinstalled; in fact the CJK behaviour documented here was measured in
  a throwaway virtualenv on the development machine, where the system `python3` has no
  reportlab at all. Before taking that route, run `python3 -c "import reportlab"` and fall
  back to the HTML/CSS route if it fails. The HTML route's dependencies (`gsk`, poppler,
  pandoc) **were** verified by calling them.


Stated rather than smoothed over.

- **The `web_doc` pipeline is unreachable from a skill.** `gsk doc export` and
  `gsk doc inspect` exist and are callable, and both refuse: *"`<name>.doc/index.html`
  not found in the project — write the document and publish it with `render_doc`
  first."* `render_doc` is **not** among the 324 tools `gsk list-tools` returns; the
  `doc` group contains only `export` and `inspect`. The same shape holds for decks
  (`slide_export` wants `render_slides`). These are consumer tools for artifacts the
  front-end agent authored. Re-check with
  `gsk list-tools | grep -c '"name": "render_doc"'` — currently `0`. Anchor on the
  `name` key: a bare `grep -c render_doc` returns `1` because `doc_inspect`'s own
  description says "run after render_doc". If the anchored count ever goes non-zero,
  this route becomes the best one for long paginated documents and the skill should be
  revisited.
- **The paged.js gate needs an external stalling URL.** It tries three
  (`httpbin.org`, `httpbingo.org`, `postman-echo.com`, `/delay/N` on each) and moves to
  the next on `onerror`, because a host that *answers* is what truncates a render — a
  host that hangs is doing the job. Measured from the authoring machine: 200 in 3.55 s,
  2.50 s, 2.55 s. That is redundancy, **not a guarantee**: the browser runs in the
  capture service, not here, and its reachability was never measured. If all three
  answer fast the render truncates — and the coverage check turns that into exit 1
  instead of a silent bad file. A self-contained gate (chaining requests to the page's
  own URL until pagination signalled done) was tried and **failed**: it pushed the
  capture past its ~30 s ceiling and returned `No content found`, and was billed anyway.
- **Paged mode costs pages.** On the reference document it produced 18 pages against
  flow mode's 15: one trailing blank plus two near-empty pages that paged.js inserted
  and which reappeared after the obvious break-collapsing fix. Flow mode is the default
  for that reason; paged mode is for when a per-section running head is required.
- **No math typesetting.** MathJax/KaTeX would need JS with the same race, and no LaTeX
  is installed. Simple formulae can be set as HTML/SVG; a real equation-heavy paper
  cannot be produced here.
- **No OCR**, no PDF/A validation, no digital signatures, no in-place content editing,
  no PDF merge/split beyond `pdfunite` / `pdfseparate`, no AcroForm fields
  (`pdf-form-filler`).
- **`doc_export` / `doc_inspect` / `slide_export` success-path cost is unknown**, because
  no document that satisfies them can be created from here.
- **`pypdf` is not preinstalled.** Everything here uses poppler CLIs instead; do not
  write a recipe that assumes pypdf without installing it first.

## Non-Infringement Notes

- **Upstream.** Derived from `openai/skills`, path `skills/.curated/pdf`, licensed
  **Apache-2.0** per-skill-directory. `LICENSE.txt` is kept verbatim and `NOTICE.md`
  states what was reused and what changed, as Apache-2.0 §4 requires.
- **`gsk webpage_capture`, `doc_export`, `doc_inspect`, `file_convert`** are platform
  tools called through their documented CLI. The user supplies no key and this skill
  ships none. Responses are stored in the user's own working dir.
- **paged.js** (0.4.3, MIT, `pagedjs/pagedjs`) is loaded from jsDelivr at render time on
  the opt-in `--paged` route. No source is vendored or modified. The route works without
  it; nothing is bundled.
- **pandoc** (GPL-2.0-or-later) and **poppler-utils** (GPL-2.0) are invoked as separate
  executables via `subprocess` — the standard aggregation boundary, no linking, no code
  copied. **reportlab** (BSD-3) and **Pillow** (HPND/MIT-CMU) are imported only where
  named. All are preinstalled in the sandbox; nothing is redistributed.
- **Fonts.** Noto (SIL OFL 1.1), Liberation (SIL OFL 1.1), DejaVu (Bitstream Vera),
  WenQuanYi Zen Hei (GPL-2.0 with font exception) live on the render host and are
  referenced by name in CSS. No font file is bundled, copied, or subset by this skill;
  the renderer embeds subsets into the output PDF, which every one of those licences
  permits for document embedding.
- **All code in `scripts/` and `tests/` is written from scratch**, stdlib-only Python
  plus poppler CLIs, plus `Pillow` in one degradable place. `tests/make_fixtures.py`
  assembles its PDFs by hand rather than depending on a PDF library.
- **No GENSPARK ADAPTER block, deliberately.** That block exists to redirect a skill away
  from `export *_API_KEY=…` and SDK installs toward `gsk`. This skill asks for no
  credentials, installs nothing, and already calls `gsk` as its primary path, so the
  block would add noise and no instruction. Registry agrees:
  `adapter_status=no_deps`, `adapter_decision=skip`.
- No prompt, template, routing table, planner, or copy is taken from Manus
  `typst-pdf-maker`, Prince, WeasyPrint, Pandoc's templates, Overleaf, or any commercial
  document product. The defect-severity vocabulary (`ERROR` = mechanically verified,
  `WARNING` = likely) is adopted from the platform's own `slide_layout_check`, which is
  a convention, not content.
