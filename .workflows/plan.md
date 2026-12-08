# Plan: HTML ingestion — lenient reader, markdown + hierarchy-preserving JSONL

> Plan ID: 20261108-003
> Created: 2026-11-09
> Status: PENDING

## Lifecycle
- Plan ID assigned per archive count: 2 done entries + 0 superseded + 1 = **003**. Never reused.
- SHIP (`/review`, all tasks ✅) → Status: DONE, bundle to `.workflows/archive/done/20261108-003-html-reader/`.
- `/abort` → SUPERSEDED to `.workflows/archive/superseded/`.

## Context
- Goal: `Format::Html` — ingest HTML documents into the `Document` AST so the existing renderers
  produce (a) markdown and (b) JSONL records that keep the document hierarchy.
- Evidence in hand (weavon inspection, 2026-11-09):
  - weavon (Pandoc port) reads HTML with a **lenient tagsoup-derived tokenizer** (892 lines) + a
    hand-written tree builder (2,886 lines), plus `readability.rs` (279) for main-content
    extraction and `table.rs` (436) for colspan/rowspan. Their design bet: real HTML is not XML.
  - office-parser already has the *output* half: `src/formats/epub.rs:296`
    `parse_xhtml_to_blocks` (~350 lines, quick-xml on XHTML → Heading/Paragraph/List/Table/Link
    blocks) and the full `Document` renderers.
  - `quick_xml` alone cannot read real-world HTML (unclosed tags, void elements, entities) —
    that is the one genuinely new piece.
- Key decisions (need approval):
  1. **Tokenizer**: write our own lenient tokenizer (weavon-style, no new dependency) vs take a
     small crate (`html5gum`/`tl`). Default in this plan: own tokenizer, matching the project's
     minimal-dependency posture; a crate is a human call.
  2. **Hierarchy source**: hierarchy comes from the DOM (heading stack `h1..h6`, list nesting,
     table structure), never from chunk size. Chunk size only decides where JSONL records are cut.
  3. **JSONL record cutting**: never split a block → prefer heading boundaries → a section over
     the target splits at block boundaries and repeats its heading path → a small subsection
     merges into its parent until the target is reached.
  4. **Main-content mode** (`<main>`, `<article>`, `role=main`) is opt-in via the existing options
     struct, default off (a full-page ingest is the safe default).
- Constraints: feature symmetry (`html` feature + `#[cfg(not(feature = "html"))]` stub returning
  `Error::FeatureDisabled`, per AGENTS.md); no new dev-dependencies; fixtures live in
  `tests/fixtures/` only (no downloads); `pdf_text_quality` and other format-specific metadata must
  not leak into HTML documents; `Cargo.lock` is gitignored.

## Refactor assessment (mandatory)
Verdict: **extend** — the EPUB XHTML block parser is generalized into a shared `src/formats/html.rs`
(EPUB keeps calling it for its spine documents), and the JSONL output extends the existing
`Chunk` abstraction in `src/render.rs`. No second document model, no parallel renderer.

## Docs impact (mandatory — read by the SHIP gate)
- `README.md` (format table: HTML row)
- `docs/formats.md` (new `html` section)
- `cli/README.md` (`--format jsonl`, `--html-main-content`)
- `CHANGELOG.md` (Plan ID 20261108-003 entry)

## Exploration
- weavon checkout at `~/Documents/vibe/weavon`: `crates/weavon-tagsoup/src/tokens.rs` (lenient
  tokenization, `LineIndex`), `crates/weavon-html-reader/src/{readability,table,text}.rs`.
- existing office-parser seed: `src/formats/epub.rs` (XHTML → blocks), `src/render.rs::to_chunks`
  (`Chunk { content, block_first, block_last }`).

## Spec Map

| Task | Agent | Goal | Bottleneck | Testing Strategy | Wave | Depends On |
|------|-------|------|------------|------------------|------|------------|
| TASK_1 | worker | Lenient HTML tokenizer + `Format::Html` wiring (feature, enum, hint, dispatch, stub) | 🔴 BLOCKING | example-based | 0 | — |
| TASK_2 | worker | HTML → `Document` block builder (headings, marks, lists, tables, links, images, code) + main-content mode; markdown output | 🔴 BLOCKING | example-based | 1 | TASK_1 |
| TASK_3 | worker | JSONL output: heading-path chunks + CLI `--format jsonl`, target from `--chunk-size` | 🟠 VERIFICATION_HEAVY | example-based | 2 | TASK_2 |
| TASK_4 | worker | Fixtures + docs sweep (formats.md, README, cli/README, CHANGELOG) | ⚪ STANDARD | example-based | 3 | TASK_3 |

Parallel notes: strictly sequential — each task extends the module the previous one created.

## Tasks

### TASK 1 (🔴): Lenient tokenizer + Format::Html wiring
- **Agent**: worker
- **Depends on**: none
- **Wave**: 0
- **Contract**: `.workflows/specs/task-html-tokenizer.spec`
- **Bottleneck**: 🔴 BLOCKING
- **Testing strategy**: example-based
- **What**: `Format::Html` (+ `from_hint` for `html`/`htm`, `as_str`), `html` feature (default on,
  like the other text formats) with the `#[cfg(not(feature = "html"))]` `FeatureDisabled` stub, and
  `src/formats/html/tokenizer.rs`: a lenient tokenizer producing `StartTag { name, attrs }` /
  `EndTag` / `Text` / `Comment` / `Doctype` with a `LineIndex` (byte offset → line/column for
  `SourceSpan`). Handles: void elements, unclosed/mismatched tags, implicit end tags
  (`<p>`, `<li>`, `<td>`), raw-text elements (`script`/`style`), character references
  (`&amp;`, `&#233;`, named table subset + numeric), attribute quoting variants. Bounded: input
  size caps and nesting depth cap (a hostile document cannot exhaust memory).
- **Verify**: `cargo test --features html --test html_reader tokenizer && cargo check --no-default-features --features html`
- context: no changes
- ok:true
- **Status**: 🔨 IN PROGRESS (gate green: 8/8 `html_reader`, 101/0 `--features html`, 0 new-code clippy findings, `--no-default-features --features html` compiles, stub test 2/2; verdict pending)

### TASK 2 (🔴): HTML → Document block builder
- **Agent**: worker
- **Depends on**: TASK 1
- **Wave**: 1
- **Contract**: `.workflows/specs/task-html-blocks.spec`
- **Bottleneck**: 🔴 BLOCKING
- **Testing strategy**: example-based
- **What**: `src/formats/html/mod.rs` `parse`/`parse_with_options` building `Document` blocks from
  the token stream with an explicit open-element stack: `h1..h6` → `Heading{level}`,
  `p`/`div`/`section`/`blockquote`/`pre` → `Paragraph` (with `marks` from `b/strong/i/em/code/s/
  del/a` and `code` fence for `pre`), `ul/ol/li` → `List{ordered, items[level]}`,
  `table/tr/td/th` → `Table{rows: Cell{text, colspan, rowspan}}`, `a` → `Link`, `img` →
  `Image` + `ParsedImage`, `hr` → `Note`/separator per the AST's available blocks, `title` →
  metadata title. `main`/`article`/`role=main` main-content mode behind `HtmlOptions`.
  Whitespace normalization + entity decoding. EPUB's XHTML spine parser delegates here
  (one block builder, two callers).
- **Verify**: `cargo test --features html,epub --test html_reader blocks && cargo test --features epub`
- context: updated
- ok:true
- **Status**: 🔨 IN PROGRESS (gate green: 106/0 `--features html`, 0 new-code clippy findings; verdict pending)
- **Scope note**: the EPUB delegation was deferred (recorded in the spec's Amendments): EPUB resolves
  images against the zip + manifest and carries per-spine state; sharing the builder needs an
  image-resolver API designed against both callers, which re-baselines a working reader for no user
  gain. The builder lives in `html/` and EPUB keeps its parser.

### TASK 3 (🟠): JSONL with hierarchy
- **Agent**: worker
- **Depends on**: TASK 2
- **Wave**: 2
- **Contract**: `.workflows/specs/task-jsonl-hierarchy.spec`
- **Bottleneck**: 🟠 VERIFICATION_HEAVY
- **Testing strategy**: example-based
- **What**: `render::to_chunks_with_context` (or a `ChunkContext` extension of `Chunk`): each chunk
  carries its heading path (stack of heading texts/levels at `block_first`), list depth and
  `block_first/block_last`; cutting rule per decision 3, target = `--chunk-size` chars. CLI
  `--format jsonl` writes one JSON object per line:
  `{"heading_path": [...], "level": n, "block_first": n, "block_last": n, "chars": n,
  "content": "...", "marks": [...]}`. Applies to every format (not only HTML) since it is a
  renderer.
- **Verify**: `cargo test --features html --test html_reader jsonl && cargo test --features html --test jsonl_chunks`
- context: no changes
- ok:true
- **Status**: 🔨 IN PROGRESS (gate green: 5/5 `jsonl_chunks`, CLI jsonl verified on the article fixture; verdict pending)

### TASK 4 (⚪): Fixtures + docs sweep
- **Agent**: worker
- **Depends on**: TASK 3
- **Wave**: 3
- **What**: fixtures in `tests/fixtures/` (well-formed article with nested headings/lists/tables/
  links; malformed soup: unclosed tags, entities, script/style, giant nesting for the cap;
  main-content page), `docs/formats.md` html section, README format table row, `cli/README.md`
  flags, CHANGELOG entry with Plan ID 20261108-003.
- **Verify**: `cargo test --features html && cargo fmt --all --check`
- context: updated
- ok:true
- **Status**: 🔨 IN PROGRESS (gate green: 111/0 `--features html`, fmt clean, 0 new-code clippy findings in the new files; verdict pending)

## Contracts (generated after approval)
| Task | Contract File | Scenarios |
|------|--------------|-----------|
| TASK_1 | .workflows/specs/task-html-tokenizer.spec | 4 |
| TASK_2 | .workflows/specs/task-html-blocks.spec | 4 |
| TASK_3 | .workflows/specs/task-jsonl-hierarchy.spec | 3 |

## Execution Notes
<per-task cost/duration/learnings appended during execution>
