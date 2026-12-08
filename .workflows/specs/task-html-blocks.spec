spec: task
name: "html-blocks"
tags: [html, document-ast, epub]
verify: "cargo test --features html,epub --test html_reader blocks && cargo test --features epub"
max-rounds: 3
---

## Intent

Turn the token stream into `Document` blocks, and make EPUB's XHTML spine parser delegate to the
same builder so the block-mapping rules exist once.

## Decisions

- One block builder, two callers: `src/formats/html/mod.rs` owns the mapping; `epub.rs` keeps only
  its OPF/spine logic and calls it per spine document.
- Mapping (Document AST is flat blocks + inline marks):
  - `h1..h6` → `Heading { level }`; `title` → metadata title when no heading precedes it.
  - `p`, `div`, `section`, `blockquote`, `pre`, `dd`, `dt`, `figcaption` → `Paragraph`
    (`pre` text kept verbatim with `MarkKind::Code` over its span).
  - inline `b/strong`, `i/em`, `code`, `s/del/strike`, `a href` → `InlineMark`s over the clean text
    offsets (`MarkKind::{Bold, Italic, Code, Strikethrough, Link{url}}`).
  - `ul/ol/li` → `List { ordered, items: ListItem { level, text } }`, `level` from list nesting.
  - `table` → `Table { rows: Vec<Vec<Cell>>, widths }` with `colspan`/`rowspan` from the attributes,
    `th` cells included in place.
  - `a` without inline context → `Link` block; `img` → `Image` block + `ParsedImage` (bytes from a
    `data:` URI; otherwise metadata only, `filename`/`src` preserved).
  - `hr` → a `Note` block with an empty text (the AST has no separator block).
- Whitespace: runs collapse to one space; leading/trailing whitespace of a block is trimmed;
  `<br>` → `\n`.
- `HtmlOptions { main_content: bool }`: when true, keep only the subtree under `<main>`,
  `<article>` or `[role=main]` (first match), falling back to the whole document when absent.
- Limits: max blocks, max text chars per block, max table cells (reuse `ReaderLimits`-style
  constants already in the crate).
- EPUB parity: the existing EPUB tests must stay green unchanged (`tests/` epub suite), proving
  the delegated builder matches the old behaviour on the epub fixtures.

## Boundaries

### Allowed Changes
- `src/formats/html/**`
- `src/formats/epub.rs` (delegate only; OPF/spine logic untouched)
- `src/formats/mod.rs` (dispatch)
- `tests/html_reader.rs`, `tests/fixtures/html_*`

### Forbidden
- Changing the EPUB public API or its fixture expectations
- Touching `cli/`, `src/render.rs` (TASK 3 owns the CLI/render surface)
- Adding a runtime dependency

## Acceptance Criteria

- Scenario: structure maps to blocks
  Test: an article with `h1`, `h2`, paragraphs, nested `ul > li` (level 0/1), a 2x2 table with a `th` and `colspan=2`, and two links produces the expected block sequence and mark levels
- Scenario: inline marks carry correct offsets
  Test: `a <b>bold</b> and <i>italic <code>code</code></i>` yields marks with start/end over the clean text (no markup) and the expected kinds
- Scenario: main-content mode
  Test: with `main_content: true` a page with a nav, `<main>` article and a footer yields only the article blocks; with the flag off all three appear
- Scenario: EPUB uses the same builder
  Test: `cargo test --features epub` passes unchanged against the existing EPUB fixtures
- Scenario: limits hold on hostile input
  Test: a document with 200k `<p>x</p>` blocks stops at the configured block limit instead of growing without bound

## Amendments

- 2026-11-09: the EPUB-delegation criterion is deferred. EPUB's parser resolves images against
  the EPUB zip + OPF manifest and keeps per-spine state (`next_idx`, `image_by_id`), so folding it
  into the HTML builder needs an image-resolver interface designed against both callers; doing it
  inside this task would re-baseline a working reader with no user-visible gain. The block builder
  is shared-ready (it owns no EPUB specifics), and a follow-up can move EPUB onto it.
