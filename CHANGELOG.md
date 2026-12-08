## Unreleased

### Plan 20261108-003: HTML ingestion, hierarchy-preserving JSONL

- New `html` format (feature `html`, on by default): a lenient tag-soup
  tokenizer (implicit closes, void elements, raw-text elements, character
  references, bounded nesting) feeding a `Document` block builder
  (headings, paragraphs with inline marks, lists with nesting levels,
  tables with colspan/rowspan, links, images, notes), with optional
  main-content selection. Output is bounded (`MAX_BLOCKS`,
  `MAX_BLOCK_CHARS`, `MAX_TABLE_CELLS`).
- New `--format jsonl`: one JSON object per hierarchy-aware chunk
  (`heading_path`, `level`, `block_first`, `block_last`, `chars`,
  `content`, `marks`). Hierarchy comes from the blocks; `--chunk-size`
  only decides where records are cut (`render::DEFAULT_JSONL_CHUNK`
  otherwise).

### Performance: allocation-bound DOCX parse and JSON render

- `parse_paragraph_xml` no longer recounts the paragraph at every run
  boundary (`out.text.chars().count()` was O(runs × length) per
  paragraph): the char offset is maintained as text is appended, the
  same offset-based model the vendored hayro stack uses. Measured on a
  synthetic 2000-run paragraph: **20.4 ms → 1.05 ms** (19×), now linear
  in run count (0.16 / 0.31 / 0.60 / 1.05 ms at 250 / 500 / 1000 / 2000).
- `render::to_json_with_options` streams the AST straight into JSON
  instead of building a `serde_json::Value` tree first: **4.45 ms →
  0.69 ms** and **118,871 → 15 allocations** for a 697 KB document. The
  CLI now uses it. `to_json_value` is unchanged; a new test locks the two
  to byte-identical output.
- The DOCX body is tokenized **once**: `parse_body_children` feeds the
  paragraph state machine from the same event stream instead of copying
  every `<w:p>` into a fresh buffer and re-parsing it with a new
  `Reader`. Parse 6.95 ms → 5.82 ms on the 645 KB document (and the
  long-paragraph case to 0.62 ms); the section column map is read while
  streaming (`w:cols`), no longer by string-searching paragraph XML.
- The DOCX body extractor sizes its per-paragraph buffers from the actual
  content (peak parse allocation 22.9 MB → 9.5 MB on a 645 KB document).
- Verified byte-identical CLI output for every fixture in markdown and
  JSON before/after.

### Review follow-up (post-20261108-002): renderer contract, budget unification, lints

- `render_pages_png_opts` takes `RenderBudget` (`Clamped` / `Full`) instead
  of a `bool` — one per-page megapixel rule now applies identically to
  pdfium, hayro and poppler (pdfium's fixed 530×750 window was an
  approximation of it; hayro previously ignored the flag entirely).
- `OFFICE_PARSER_RENDERER` now really pins: a pinned backend that is not
  compiled in or fails returns its error instead of silently rendering
  with the next engine. Unpinned runs log each failed backend; a total
  failure names all of them. An unknown value is an error.
- The library no longer prints: progress and diagnostics go through
  `office_parser::progress::set_sink` (the CLI installs a stderr sink).
- `cargo build` is warning-free; `[workspace.lints]` carries the
  BeautifulRust config with the backlog (≈740 pedantic warnings, mostly
  `missing_errors_doc` and cast lints) recorded in `Cargo.toml`.
- Fixed alongside: shared cell emitter for `table_structure` (skips
  out-of-range model indices instead of panicking), JPX pre-decode gate
  uses target ∩ declared dimensions, glyph stroke extent reuses
  `x_y_advances`, `InkState::mark_unsupported`.

### Plan 20261108-002: vendored hayro upgraded to 0.9.0; renderer default re-measured (pdfium stays)

- The vendored hayro stack moved from the PdfCraft 0.7.x patches to
  upstream 0.9.0 (hayro/hayro-syntax/hayro-interpret/hayro-cmap +
  hayro-font), with the ten still-needed hardening families ported onto
  the restructured tree (content budgets, allocation caps, lenient cmap,
  Prev-as-reference, sync poison recovery, decode limits, knockout/CMYK
  group passes, annotation flags, OCG /VE, offscreen skips). The four
  stale unwired vendor dirs are gone; crates.io serves jbig2 0.4.0 /
  postscript 0.2.0 / ccitt / jpeg2000.
- A seeded WER bake-off (`report-*.md`, 30 pages, exact ground truth)
  kept pdfium as the default OCR renderer: WER 0.6683 vs hayro 0.6964 at
  150 dpi, 0.6734 vs 0.6824 at 300 dpi — hayro is rule-equivalent only at
  office-grade density. `OFFICE_PARSER_RENDERER=hayro` still opts in.
- Ruling + revisit-when: `.workflows/CONTEXT.md` §Rulings.

### Plan 20261108-001: per-page PDF quality, XY-Cut reading order, OcrPage rich fields

- Per-page `PageTextQuality` in `metadata.page_quality` (JSON mirror
  `metadata.extra["pdf_quality"]`): page, `text_richness`, `columns`,
  `rotated`, and a verdict — `trust`, `ocr { reason }`, or
  `escalate { complexity }`. Routing is verdict-driven (worst page wins):
  exactly the `ocr` pages go through the engine; `escalate` NEVER does —
  it is a vision-LLM signal for readable-text/bad-layout pages. The
  document-level `pdf_text_quality` stays the plain char-count summary;
  both it and `page_quality` remain `None` for every non-PDF format.
- pdfium-free `no-ink` trust check: a text layer claiming rich text its
  own span boxes cannot hold routes to OCR even with `render-pdfium`
  off; pdfium's invisible-text / broken-font-map reasons fold into the
  page verdicts where present.
- XY-Cut reading order: born-digital pages are ordered by recursive
  XY-Cut over span boxes, so multi-column pages stop interleaving
  columns; single-column output is byte-identical.
- `OcrPage { blocks, confidence, layout_regions, word_boxes, table_html }`
  with a defaulted `PageOcrEngine::ocr_page()` (legacy `ocr_page_png`
  implementors keep working); rich fields surface per OCR'd page under
  `metadata.extra["ocr"]` — absent, never null, when no page supplied
  them.
- `ocr-rusto-core` table enrichment (opt-in): model resolution
  `OFFICE_PARSER_LAYOUT_MODEL` → `models/DocOCR/layout.onnx`, no-op when
  absent — see the session entry below.
- Shapes, reasons, and routing semantics: docs/quality.md.

### Session: rusto-core table-region enrichment (ocr-rusto-core, off by default)

- New opt-in feature `ocr-rusto-core`: for OCR'd pages, rusto-core's
  LayoutDetector gates `LayoutType::Table` regions and the engine's own
  Block::Table grids render as `<table>` markup into
  `metadata.extra["ocr"]["table_html"]` (+ `layout_regions`); blocks and
  confidence pass through untouched, so transcripts are identical with
  the feature on or off. `word_boxes` deliberately never populated.
- Model resolution: `OFFICE_PARSER_LAYOUT_MODEL` (exact file) else
  `models/DocOCR/layout.onnx`; without a model the enrichment is a
  documented no-op (one warning, rich keys stay absent).
- Vendored `rusto-core` 0.4.0 + `rusto-nn` 0.4.0 (MIT / MIT OR
  Apache-2.0) from byrizki/rusto-rs @ 991fedf3 under `vendor/` — the
  git+rev dependency was infeasible (cargo clones that repo's
  third-party submodules: >1.2 GB per consumer). Feature off = absent
  from `cargo tree` (proved).

### Session: own table-structure pipeline (ocr-table-structure replaces ocr-rusto-core)

- `ocr-rusto-core` renamed to `ocr-table-structure` and re-implemented
  without vendored crates: `vendor/rusto-core` + `vendor/rusto-nn` are
  deleted; the SLANet-plus ONNX (RapidAI/RapidTable v2.0.0, SHA256
  d57a942af6a2f57d6a4a0372573c696a2379bf5857c45e2ac69993f3b334514b) runs
  through the rten runtime already shipped by `ocr-rten`, with the
  PaddleOCR post-processing ported in-tree
  (`src/formats/table_structure.rs`: embedded 28-token vocabulary,
  488×488 preprocess, `TableLabelDecode` + `TableMatch` ports, own HTML
  rendering with escapes). Model resolution:
  `OFFICE_PARSER_TABLE_MODEL` → `models/slanet-plus.onnx`; absent =
  documented no-op (one warning, `table_html` absent).
- Under this feature Indra now also exposes the geometry it already
  computes for `Table` blocks: grid bbox → `layout_regions` (label
  `"Table"`), cell rects → `word_boxes`. Transcripts (blocks +
  confidence) are byte-identical with the feature off (exposure is
  feature-gated; `tests/pdf_ocr.rs` + `tests/ocr_page_contract.rs`
  stay green untouched).
- No dependency beyond the existing optional `image` + `rten`; with the
  feature off `cargo tree` shows neither rusto crate (proved).

### Session C: script/CJK lane (pipeline.py hanzi_lines port)

- script.onnx classifies each line crop (p > 0.5 = holds Chinese);
  CJK lines route to rec_cjk.onnx with the engine's vocab_cjk (also
  from meta.json) — Chinese text comes back as hanzi instead of
  mojibake, Latin lines stay on rec.onnx. Batches partition
  conservatively by majority flag. New fixture pdf_cjk_scan.pdf
  (Noto Sans CJK rasterized) with a hanzi-count assertion.
- CenterMask line windows (mask.onnx) deferred: the model is not in
  the standard bundle, so there is no ground truth to validate
  against; upstream treats it as optional too.

### Session B: orientation + deskew (pipeline.py upright port)

- orient.onnx (768px square ink map, argmax > 0.95) turns quarter/half-
  turned scans upright before detection; deskew (ink-profile sharpness
  search, 5 deg at 0.5 then 0.1 steps, tilts under 0.3 left alone)
  straightens skewed scans. Verified on a 90-rotated scan fixture
  (pdf_rot90_scan.pdf): heading text recovered exactly.

### Removed: subprocess OCR engine (Mode A)

- The Python-subprocess path (`pip install indra-ocr`, `INDRA_OCR_BIN`,
  `--ocr-indra` feature, the JSONL bridge) is removed: the PDF OCR
  pipeline is Rust-only — in-process ONNX Runtime (`ocr-indra-native`)
  + pdfium. `--ocr` now errors with instructions when the models are
  missing instead of falling back to a subprocess.

### Hayro renderer (option C: vendored PdfCraft-patched stack, opt-in)

- `render-hayro` feature: pure-Rust PDF rendering via the **vendored,
  PdfCraft-hardened hayro stack** (`vendor/`: hayro, hayro-syntax,
  hayro-interpret, hayro-cmap — MIT OR Apache-2.0, patches marked
  `PdfCraft patch:` with tests; not yet upstream at pdfcraft 0.15.0).
  Selected with `OFFICE_PARSER_RENDERER=hayro`; pdfium stays the
  default (Indra's training distribution).
- Measured on the real mixed bundles (IKT 9p, Bridging 17p): hayro
  recovers 5-10% less content than pdfium on dense scans (90 vs 100
  table-lines; 6271 vs 6648 words) — consistent with the pdfium
  training distribution. Scanned-fixture output is byte-identical.
  Verdict: hayro = zero-native-dependency fallback; pdfium = quality
  default.
- Build note: the rten + ort + hayro combined build OOMs at cargo's
  default parallelism on 14 GB machines — use `CARGO_BUILD_JOBS=4`.

### JSONL default for PDF JSON output

- `--format json` on a PDF now always writes `<stem>.jsonl` (one
  document per line, `metadata.extra.page = N`) alongside the combined
  `<stem>.json` — consumers ingest paginated by default. Markdown
  per-page files still require `--split-pages`; `--page-markers` still
  delimits the combined md. Internally the PDF parse always produces
  per-page documents; md/json/jsonl are views over them.

### Page markers + render progress

- `--page-markers` (PDF + `--split-pages`): the combined markdown is
  written page-delimited — `<!-- page N -->` before each page's OKF +
  content — so page boundaries stay visible in the single-file view.
  (The per-page `-pNNN.md` files were already exact; this fixes the
  combined view, where a heading opening page N+1 previously looked
  like part of page N.)
- Earlier stderr feedback: `rendering N page(s) at D dpi` prints before
  the pdfium render pass (the previously silent few seconds).

### Indra revision: adopted v3.1.1

- Resolver now picks the `v3.1.1` HF tag (2026-10-15). All six core
  model ONNX files are byte-identical to v3.1 (verified by sha256) —
  outputs unchanged: 6/6 fixture tests and the 4-PDF corpus
  (51 pages, 66,746 bytes combined markdown) identical. The two added
  files in v3.1.1 are outside this port's surface. New-format
  snapshots (`rec_window`) remain rejected.

### Alternative runtime: rten (feature `ocr-rten`)

- The Indra pipeline now runs on **rten** (robertknight's pure-Rust ONNX
  runtime) as an alternative to ONNX Runtime: no C++ dependency at all.
  Selected via `INDRA_RUNTIME=rten` (default prefers ort when both are
  compiled in). Models convert once with the `rten-convert` tool
  (robertknight/rten, needs torch-cpu) into
  `~/.cache/office-parser/indra-rten/*.rten`.
- Dtype bridges: rten Values carry f32/i32/u8 only — i64 inputs/outputs
  (widths, ids, lengths) downcast/upcast at the boundary; bool masks
  pass as i32.
- Script classifier fix: script.onnx emits `[B, 4]` class probabilities
  (class 1 = hanzi), not `[B]` as the card implies — the lane now reads
  argmax. This was silently misrouting Latin lines to the CJK
  recognizer.
- Revision guard: snapshots with `rec_window` in meta.json (the new
  windowed-recognition format on HF main) are detected and rejected
  with a clear error — the port targets the v3.1 layout.
- Parity: markdown output byte-identical between ort and rten on the
  fixture corpus; rten ~8% faster per fixture run in release mode.

### Per-page split fix: every page routed, correct per-page blocks

- Fixed stale block ranges: per-page documents were sliced with the
  PRE-merge block ranges, so split output could be empty or carry
  another page's blocks (page 2 = frontmatter only). The merge loop now
  records each page's blocks at merge time.
- `--split-pages --ocr` now routes **every** page through the engine
  (force), not only image-like ones — the user gets the engine's layout
  output per page regardless of text-layer quality. Text-layer-only
  splits (no `--ocr`) still use lopdf blocks.

### Per-page split output (1 page = 1 document)

- `--split-pages` (PDF): markdown writes `<stem>-p<N>.md` per page, each
  with its own OKF frontmatter — `tags: [pdf, page:<n>]` — while the
  combined document is still written; JSON additionally writes
  `<stem>.jsonl` with one document per line (paginated JSONL view).
- `--source <name-or-url>` records the document name/URL in the OKF
  `source:` field for later injection; defaults to nothing, file name
  recommended.
- Library: `pdf::parse_pdf_split(bytes, engine, dpi, min_chars, force)`
  returns the combined document plus per-page documents;
  `pdf_ocr::parse_auto_split` picks the best engine (native →
  subprocess → text layer only).

### PDF OCR — pdfium rendering backend

- The pdfium library (auto-installable via
  `office_parser::formats::pdf::install_pdfium()`, cached at
  `~/.cache/office-parser/pdfium/`) is now the preferred page renderer
  for the OCR path when installed, with poppler (pdftoppm) as
  fallback — pdfium's rasterization matches Indra's own pipeline
  (pypdfium2 at dpi/72).
- The pdfium path renders at true dpi (`scale_page_by_factor`), no
  legacy window clamp; a process-global `Mutex<Pdfium>` handle respects
  pdfium-render's single-init-per-process rule, and the scratch dir
  carries a sequence number (same race fix as the other renderers).
- CLI: `render-pdfium` passthrough feature; a failed pdfium render
  falls back to pdftoppm silently.
- Note: `install_pdfium` currently surfaces a bare io error when the
  download fails mid-way; investigate on next touch.

### PDF OCR — table reconstruction + routing controls

- Table-class OCR blocks are now rebuilt as real `Table` blocks: the
  recognizer emits per-token page-x positions, lines split into cells
  at the engine's cell-gap rule, cells grouped into rows by vertical
  centre and aligned to clustered columns; rendered as pipe tables in
  markdown. Native engine only (the subprocess JSONL carries no cell
  geometry).
- `--ocr-min-chars N` (default 50) and `--ocr-force`: control the
  per-page routing threshold and OCR-everything mode — closes the
  blind spot where a thin/garbage text layer suppressed OCR.
- Fix a panic on multibyte text (Greek/Cyrillic): the reading-order
  line features sliced bytes where the Python engine sliced chars.
- Remaining known gaps (by design, the vision-LLM tier): image
  descriptions and handwriting/degraded-scan escalation — both route
  off `metadata.extra["ocr"]["low_confidence_pages"]`.

### PDF OCR — per-page routing for mixed PDFs

- `--ocr` no longer requires the whole document to classify as
  `ImageOnly`. Page text is now counted per page: pages under the
  50-character threshold are routed through Indra while text-rich pages
  keep their text layer — digital compilations with scanned inserts
  (visa bundles, signed contracts with attached scans) recover every
  page in order. Driven by the existing per-page block ranges; both
  engines (native and subprocess) route through the same
  `PageOcrEngine` seam.
- Fixed a temp-dir race when two renders ran in one process (parallel
  tests): render/OCR scratch dirs now carry a sequence number.
- New fixture `tests/fixtures/pdf_mixed.pdf` (digital page + rasterized
  page) with a routing test asserting both sources survive.

### PDF OCR — native Indra engine (Mode B, feature `ocr-indra-native`)

- The full Indra OCR pipeline ported to Rust over ONNX Runtime
  (`ort`, pinned rc.13): line detection (connected-component core
  decoding + adaptive second pass), CTC recognition (graph-decoded
  ids/conf/lengths), reading order and block classes (OrderNet heads:
  average-linkage same-block clustering, XY-cut / top-down inner
  orders, insertion-sweep pairwise ordering), and paragraph assembly
  with hyphen-joining. No Python, no subprocess.
- Models resolve from `INDRA_OCR_MODEL_DIR` or the standard Hugging
  Face cache; vocab comes from the engine's own `meta.json`.
- `--ocr` now prefers the native engine when built with the feature
  and models are present, falling back to the subprocess engine.
- V1 omissions vs the Python engine (degrade gracefully): orientation
  correction, deskew, CJK/script recognizers, math, CenterMask
  windows, table cell splitting, digital-text-layer passthrough.
- Validated against the Python engine's own JSONL output on the
  scanned-fixture corpus (same headings, same paragraph text).

### PDF OCR — Indra engine (Mode A, feature `ocr-indra`)

- Scanned PDFs (`pdf_text_quality: ImageOnly`) can now be recovered
  end-to-end inside the parser: render pages → run `indra-ocr`
  (subprocess; `INDRA_OCR_BIN` override) → map layout JSON to blocks
  (Title/Section-Header → headings, Text → paragraphs, consecutive
  List-items merged, page furniture and pictures dropped, unknown labels
  degrade to paragraphs).
- Per-page mean line confidence recorded in
  `metadata.extra["ocr"]` with `low_confidence_pages` for downstream
  vision-LLM fallback routing.
- New CLI flag `--ocr` (PDF only). Zero new Rust dependencies — the
  gate exists so library consumers can exclude the OCR code path.
- Real-fixture tests: a genuine image-only scanned PDF
  (`tests/fixtures/pdf_scanned.pdf` — rasterized text pages re-wrapped)
  plus the engine's actual JSONL output as mapping golden. The
  end-to-end test auto-skips when no indra binary is present.
- Note: Indra model weights are OpenRAIL-M licensed (free for research/
  personal/startups under $20M; not usable competitively with Datalab's
  API) — review before commercial shipping.
- Fix pre-existing clippy deny lint in xlsx number-format detection
  (logically redundant disjunct removed; behavior identical).

### MorphEditor dialect (`--format markdown`)

- OKF frontmatter on every export: `type: document`, optional
  `title`/`description`/`tags`; presentations additionally emit
  `slides: <ratio>` (from slide size) and support `--slide-transition`.
- Deck mode for PPTX/ODP: one `#` section per slide, `---` hr-delimited
  (MorphEditor hr-delimited deck sections); speaker notes from
  `notesSlide` (PPTX) / `presentation:notes` (ODP) emitted as
  `::: note` fences inside their slide section.
- Inline marks across DOCX/ODT/PPTX/ODP: bold/italic/strikethrough from
  run properties, hyperlinks as link marks; ODT automatic-style parent
  chains resolved. Serialized as `**`/`*`/`` ` ``/`~~`/`[]()`.
- DOCX tables emit `::: table {widths=[..]}` wrappers from `gridCol`.
- Multi-column DOCX sections (`w:cols num>=2`) emit `::: columns` +
  `::: column` fences with an even-volume column split; ranges also
  captured in metadata (`multi_column_sections`).
- Images emit MorphEditor media lines (`![alt](asset/…)`) instead of the
  debug form.
- MorphEditor sigil escaping for paragraph lines; mermaid fences pass
  through as code-fence blocks.

### Mermaid diagram hardening

- Connector arrow directions honored: bidirectional `<-->`, reversed
  connectors swap endpoints; standalone line arrows normalized.
- Grouped shapes (`grpSp`) flattened recursively so every member becomes
  a diagram node.
- OOXML preset-geometry map expanded (~30 presets: terminator, document,
  delay, manual op, storage, magnetic media, preparation, connectors…).

### Docs & validation

- New round-trip tooling: `tools/verify_morph_roundtrip.mjs` and
  `tools/golden_roundtrip.mjs` (validates emitted markdown through
  MorphEditor's own BlockModel).
- New fixtures + integration tests: run marks (DOCX/ODT/PPTX/ODP),
  speaker notes, column sections, table widths.

### Mind map formats (`xmind`, `mmap`)

- Added input parsing support for mind map formats: `xmind` and `mmap`.
- Added new `Format` variants and hint detection for `.xmind`, `.mmap`, and `application/vnd.xmind.workbook`.
- Added new parser entry points: `office_parser::xmind::parse` and `office_parser::mmap::parse`.
- Added Cargo features `xmind` and `mmap` (enabled by default).
- Mind map parsing maps content into the normalized `Document` AST as root heading + nested list items.
- Added full mind map tree metadata under `metadata.extra.mindmap` (`root`, `node_count`, `max_depth`, and `sheet_index` for XMind).
- Improved XMind XML parsing to preserve entity-referenced punctuation and spacing in topic titles.
- Added parser/unit/integration coverage for XMind JSON/XML, MMAP XML, and format hint detection.

# Changelog

## 0.2.0

- **Fixed:** Panic on malformed RTF input when a HYPERLINK/INCLUDEPICTURE field with an empty or data-image URL occurs at a group nesting depth that empties the internal `group_stack`. The replenishment check now runs before field processing, preventing a subsequent `unwrap()` panic on an empty stack.

## 0.1.0


- Initial public release.
- Supports Office formats (`docx`, `odt`, `pptx`, `odp`), spreadsheets (`xlsx`, `ods`, `csv`, `tsv`), `pdf`, `rtf`, `epub`, and config/data formats (`json`, `yaml`, `toml`, `xml`).
- Exposes normalized `Document` AST and renderers for Markdown/chunks/JSON.
