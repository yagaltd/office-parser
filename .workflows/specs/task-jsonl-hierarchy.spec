spec: task
name: "jsonl-hierarchy"
tags: [jsonl, chunks, cli, hierarchy]
verify: "cargo test --features html --test jsonl_chunks && cargo test --features html --test html_reader jsonl"
max-rounds: 3
---

## Intent

Emit JSONL records that keep the document hierarchy. Hierarchy comes from the `Document` blocks
(heading stack, list depth); chunk size only decides where records are cut.

## Decisions

- Context carried with each chunk: `heading_path: Vec<String>` (outermost first, the heading texts
  in force at `block_first`), `level: u8` (the deepest heading's level, 0 at the document root),
  `block_first`, `block_last`, `chars`, `content`, `marks` (inline marks rebased to the chunk text).
- Cutting rule, in order: never split a block; prefer a cut at a heading boundary; a section larger
  than the target splits at block boundaries (and, if one block is larger than the target, the
  existing `render_block_pieces` sentence/table split applies) and every record repeats the same
  `heading_path`; a subsection smaller than the target merges into the parent's record until the
  target is reached.
- The target is the existing `--chunk-size` (chars, default = the current `to_chunks` default);
  `to_chunks` keeps its signature and delegates to the new contextual function with an empty
  context, so existing callers and tests are unchanged.
- CLI: `--format jsonl` (next to markdown/json). One JSON object per line, written to
  `<out>/<stem>.jsonl`. Same records for every input format; HTML is the first format that
  exercises nested headings.
- Determinism: records are ordered by `block_first`; no HashMap iteration reaches the output.

## Boundaries

### Allowed Changes
- `src/render.rs` (chunk context + `to_jsonl`)
- `cli/src/main.rs` (`--format jsonl`)
- `cli/README.md` (flag docs)
- `tests/jsonl_chunks.rs` (new)

### Forbidden
- Changing the existing `to_chunks` output for current callers
- Changing the markdown or JSON output
- Adding a dependency

## Acceptance Criteria

- Scenario: heading path is DOM-derived, not size-derived
  Test: a document `h1 A / h2 B / p / h2 C` with a target large enough for one record yields records whose `heading_path` is `["A","B"]` for the paragraph under B and `["A","C"]` under C
- Scenario: a large section repeats its path
  Test: with a small target, a single `h2` section of many paragraphs yields several records, all with the same `heading_path`, and no record splits a block (`block_first/block_last` cover whole blocks; consecutive records do not overlap)
- Scenario: small subsections merge upward
  Test: with a target larger than a parent section, the children merge into one record whose path is the parent's
- Scenario: CLI writes valid JSONL
  Test: `office-parser tests/fixtures/html_article.html --format jsonl --chunk-size 200` writes one JSON object per line, each parsing as JSON with the documented fields

## Amendments

- 2026-11-09: a heading starts a new record only when the current record already has a
  non-heading block. Consecutive headings therefore merge into the record that follows them
  (an empty section belongs to its parent), and a merged heading updates the record's `level`.
  A record that begins AT a heading carries its ANCESTORS as `heading_path`. Scenarios 1 and 3
  read with that rule: `h1 A / h2 B / p` is one record with path `[]` and level 2, and the next
  `h2 C / p` is a record with path `["A"]`.
