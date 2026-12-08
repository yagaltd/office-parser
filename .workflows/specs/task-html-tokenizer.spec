spec: task
name: "html-tokenizer"
tags: [html, tokenizer, format-wiring]
verify: "cargo test --features html --test html_reader tokenizer && cargo check --no-default-features --features html"
max-rounds: 3
---

## Intent

Add `Format::Html` and a lenient HTML tokenizer. Real-world HTML is not XML: `quick_xml` rejects
unclosed tags, bare `<br>`, and unknown entities. The tokenizer is the one genuinely new piece of
the HTML reader; everything downstream reuses the existing `Document` AST.

## Decisions

- Own tokenizer, no new dependency (project posture: minimal deps; a crate such as `html5gum`
  remains a human call).
- Tokens: `StartTag { name, attrs, self_closing }`, `EndTag { name }`, `Text { decoded }`,
  `Comment`, `Doctype`. Names and attribute values are lowercase-normalized names / raw values.
- Leniency rules: void elements (`area base br col embed hr img input link meta param source
  track wbr`) never open; implicit closes (`p` on block start, `li` on `li`, `td/th` on `td/th/tr`,
  `option` on `option`); unclosed elements are closed at EOF; a mismatched end tag pops to the
  nearest matching open element when one exists, else is ignored.
- Raw-text elements (`script`, `style`, `textarea`, `title`): content until the exact
  case-insensitive close tag, no tokenization inside.
- Character references: numeric (`&#NN;`, `&#xNN;`) + the common named set (`amp lt gt quot apos
  nbsp mdash ndash hellip copy reg trade laquo raquo lsquo rsquo ldquo rdquo`); unknown named
  references stay literal.
- `LineIndex`: byte offset → (line, column), so blocks carry a real `SourceSpan`.
- Bounded: total input bytes capped by the existing reader limits, open-element depth capped
  (hostile nesting cannot exhaust memory), same for tokens.

## Boundaries

### Allowed Changes
- `src/formats/html/mod.rs` (new), `src/formats/html/tokenizer.rs` (new)
- `src/formats/mod.rs` (dispatch + `FeatureDisabled` stub)
- `src/document.rs` (`Format::Html`, `as_str`, `from_hint`)
- `src/lib.rs` (`pub mod html` facade)
- `Cargo.toml` (`html` feature + default list)
- `tests/html_reader.rs` (new), `tests/fixtures/html_*` (new)

### Forbidden
- Changing other format parsers or their tests
- Downloading fixtures (AGENTS.md: corpus is generated or human-provided only)
- Leaking format-specific metadata (e.g. `pdf_text_quality`) into HTML documents
- Adding runtime dependencies without the human's sign-off

## Acceptance Criteria

- Scenario: format wiring is symmetric
  Test: `cargo check --no-default-features --features html` compiles and parsing HTML without the feature returns `Error::FeatureDisabled` (the stub has a test)
- Scenario: well-formed document
  Test: headings, paragraphs, emphasis and links tokenize into the expected token sequence
- Scenario: malformed soup survives
  Test: `<p>a<p>b<br>c<li>1<li>2<div>unclosed` tokenizes with implicit closes and no error; a `<script>if (a < b) {}</script>` body is one raw text token
- Scenario: entities and positions
  Test: `&amp; &#233; &#x1F600; &nbsp; &bogus;` decode to `& é 😀 \u{a0} &bogus;`; the `LineIndex` reports the correct line/column for a tag on line 3
- Scenario: hostile input is bounded
  Test: 100k nested `<div>` returns an error (or a truncated document) instead of exhausting memory
