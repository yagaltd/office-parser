//! HTML reader: HTML text into the [`Document`](crate::Document) AST.
//!
//! Two layers, like the rest of the crate's readers:
//!
//! 1. [`tokenizer`] splits the input into tags, text and comments. It is
//!    deliberately lenient (HTML is not XML) and emits a *balanced* stream,
//!    which is what lets the builder below keep a plain stack.
//! 2. this module maps the stream onto [`Block`]s: headings, paragraphs with
//!    inline marks, lists (one block, items carry their nesting level),
//!    tables, links, images and notes.
//!
//! The `Document` AST is flat, so deeply nested HTML is flattened where the
//! AST has no place for it: a nested table's cells join the outer table, and
//! text around a nested block stays in the enclosing paragraph (see the
//! `shortcut:` notes at those points).

pub mod tokenizer;

use std::collections::HashMap;

use base64::Engine as _;

use crate::Document;
use crate::document_ast::{Block, Cell, InlineMark, LinkKind, ListItem, MarkKind, SourceSpan};
use crate::formats::ParsedImage;

use tokenizer::{Token, is_void, tokenize};

/// Hard cap on emitted blocks: a hostile document cannot grow the output
/// without bound (the reader returns what it has).
pub const MAX_BLOCKS: usize = 200_000;
/// Cap on one block's text (chars).
pub const MAX_BLOCK_CHARS: usize = 4 << 20;
/// Cap on table cells across one document.
pub const MAX_TABLE_CELLS: usize = 1_000_000;

/// Options for the HTML reader.
#[derive(Clone, Copy, Debug, Default)]
pub struct ParseOptions {
    /// Keep only the main-content subtree (`<main>`, `<article>` or
    /// `[role=main]`, first match), falling back to the whole document when
    /// none is present.
    pub main_content: bool,
}

/// Reads HTML with the default options.
///
/// # Errors
/// See [`parse_with_options`].
pub fn parse(bytes: &[u8]) -> crate::Result<Document> {
    parse_with_options(bytes, ParseOptions::default())
}

/// Reads HTML into a [`Document`].
///
/// # Errors
/// Returns an error when the input is not valid UTF-8.
pub fn parse_with_options(bytes: &[u8], opts: ParseOptions) -> crate::Result<Document> {
    let text = std::str::from_utf8(bytes).map_err(|e| {
        crate::Error::from_parse(
            crate::Format::Html,
            anyhow::anyhow!("html is not valid UTF-8: {e}"),
        )
    })?;

    let mut builder = Builder::new();
    // Main-content mode falls back to the whole document when the page has
    // no <main>/<article>: deciding needs one cheap pre-scan.
    let main_present = !opts.main_content
        || tokenize(text).any(|t| {
            matches!(&t, Token::StartTag { name, .. }
                if name.eq_ignore_ascii_case("main") || name.eq_ignore_ascii_case("article"))
        });
    let mut filter = MainFilter::new(ParseOptions {
        main_content: opts.main_content && main_present,
    });
    for token in tokenize(text) {
        if let Some(token) = filter.filter(token) {
            builder.feed(&token);
        }
    }
    Ok(builder.finish())
}

/// Passes only the main-content subtree when enabled.
struct MainFilter {
    enabled: bool,
    /// Nesting depth inside the selected element (None = not found yet).
    depth: Option<usize>,
}

impl MainFilter {
    fn new(opts: ParseOptions) -> Self {
        Self {
            enabled: opts.main_content,
            depth: None,
        }
    }

    fn filter<'t>(&mut self, token: Token<'t>) -> Option<Token<'t>> {
        if !self.enabled {
            return Some(token);
        }
        match self.depth {
            None => {
                let is_main = match &token {
                    Token::StartTag { name, .. } => {
                        name.eq_ignore_ascii_case("main") || name.eq_ignore_ascii_case("article")
                    }
                    _ => false,
                };
                if is_main {
                    self.depth = Some(1);
                    return Some(token);
                }
                None
            }
            Some(depth) => {
                let next = match &token {
                    Token::StartTag {
                        name,
                        self_closing: false,
                        ..
                    } if !is_void(name) => depth + 1,
                    Token::EndTag { .. } => depth.saturating_sub(1),
                    _ => depth,
                };
                self.depth = (next > 0).then_some(next);
                Some(token)
            }
        }
    }
}

/// Where a text block is being collected.
#[derive(Clone, Copy, Debug)]
enum ParaKind {
    Paragraph,
    Heading(u8),
}

/// One open text container.
#[derive(Debug)]
enum Sink {
    Para {
        kind: ParaKind,
        buf: TextBuf,
    },
    Item {
        level: u8,
        buf: TextBuf,
    },
    Cell {
        buf: TextBuf,
        colspan: usize,
        rowspan: usize,
    },
}

/// Text plus the inline marks collected over it. `chars` is the running char
/// count, so marks never rescan the text (same discipline as the DOCX parser).
#[derive(Clone, Debug, Default)]
struct TextBuf {
    text: String,
    marks: Vec<InlineMark>,
    chars: usize,
    /// `pre`: whitespace is kept as written.
    verbatim: bool,
}

impl TextBuf {
    fn push_str(&mut self, s: &str) {
        if self.chars >= MAX_BLOCK_CHARS {
            return;
        }
        if self.verbatim {
            self.text.push_str(s);
            self.chars += s.chars().count();
            return;
        }
        // Collapse whitespace runs to one space, keeping a single space
        // between the pieces of adjacent tokens. A trailing space already in
        // the buffer satisfies the next run, so "Hello " + "world" does not
        // become "Hello  world".
        let mut space = false;
        for ch in s.chars() {
            match ch {
                '\n' => {
                    self.text.push('\n');
                    self.chars += 1;
                    space = false;
                }
                c if c.is_whitespace() => {
                    space = !self.text.is_empty() && !self.text.ends_with(' ');
                }
                c => {
                    if space {
                        self.text.push(' ');
                        self.chars += 1;
                        space = false;
                    }
                    self.text.push(c);
                    self.chars += 1;
                }
            }
        }
        if space && !self.text.is_empty() {
            self.text.push(' ');
            self.chars += 1;
        }
    }

    /// Trim, rebase/clamp marks to the kept text, and return it.
    fn finish(&mut self) -> String {
        let raw = std::mem::take(&mut self.text);
        let (text, lead) = if self.verbatim {
            (raw.trim_end().to_string(), 0)
        } else {
            // Offsets are char-based: count the trimmed prefix in chars.
            let lead = raw[..raw.len() - raw.trim_start().len()].chars().count();
            (raw.trim().to_string(), lead)
        };
        let len = text.chars().count();
        let marks = std::mem::take(&mut self.marks);
        self.marks = marks
            .into_iter()
            .filter_map(|mut m| {
                m.start = m.start.saturating_sub(lead);
                m.end = m.end.saturating_sub(lead).min(len);
                (m.start < m.end).then_some(m)
            })
            .collect();
        self.chars = len;
        text
    }
}

struct Builder {
    blocks: Vec<Block>,
    images: Vec<ParsedImage>,
    image_by_id: HashMap<String, usize>,
    next_index: usize,
    sinks: Vec<Sink>,
    /// Open inline marks with the char offset they started at.
    inline: Vec<(MarkKind, usize)>,
    /// Top-level `<a>` (no text container open): becomes a Link block.
    link: Option<(String, TextBuf)>,
    title: Option<String>,
    in_title: bool,
    /// Open `svg`/`math` elements: their <title> is not the document title.
    foreign: usize,
    title_buf: String,
    /// Open `script`/`style`/`head` elements: their text is not content.
    suppress: usize,
    /// Nesting depth of `ul`/`ol`; items of every open list join `list_items`.
    lists_open: usize,
    list_ordered: bool,
    list_items: Vec<ListItem>,
    /// Nesting depth of `table`; the outer table owns `table_rows`.
    table_depth: usize,
    table_rows: Vec<Vec<Cell>>,
    cell_count: usize,
}

impl Builder {
    fn new() -> Self {
        Self {
            blocks: Vec::new(),
            images: Vec::new(),
            image_by_id: HashMap::new(),
            next_index: 0,
            sinks: Vec::new(),
            inline: Vec::new(),
            link: None,
            title: None,
            in_title: false,
            foreign: 0,
            title_buf: String::new(),
            suppress: 0,
            lists_open: 0,
            list_ordered: false,
            list_items: Vec::new(),
            table_depth: 0,
            table_rows: Vec::new(),
            cell_count: 0,
        }
    }

    fn finish(mut self) -> Document {
        while !self.sinks.is_empty() {
            self.close_sink();
        }
        let mut metadata = serde_json::json!({});
        if let Some(title) = self.title.filter(|t| !t.is_empty()) {
            metadata["title"] = serde_json::Value::String(title);
        }
        super::finalize(
            crate::Format::Html,
            super::ParsedOfficeDocument {
                blocks: self.blocks,
                images: self.images,
                metadata_json: metadata,
            },
        )
    }

    fn push_block(&mut self, mut block: Block) {
        if self.blocks.len() >= MAX_BLOCKS {
            return;
        }
        // Block indices stay dense even when blocks are dropped at the cap.
        let index = self.next_index;
        match &mut block {
            Block::Heading { block_index, .. }
            | Block::Paragraph { block_index, .. }
            | Block::List { block_index, .. }
            | Block::Table { block_index, .. }
            | Block::Image { block_index, .. }
            | Block::Link { block_index, .. }
            | Block::Note { block_index, .. } => *block_index = index,
        }
        self.next_index += 1;
        self.blocks.push(block);
    }

    /// The buffer of the innermost text container, if any.
    fn text_buf(&mut self) -> Option<&mut TextBuf> {
        self.sinks
            .iter_mut()
            .rev()
            .map(|sink| match sink {
                Sink::Para { buf, .. } | Sink::Item { buf, .. } | Sink::Cell { buf, .. } => buf,
            })
            .next()
    }

    fn chars(&self) -> usize {
        self.sinks
            .iter()
            .rev()
            .map(|sink| match sink {
                Sink::Para { buf, .. } | Sink::Item { buf, .. } | Sink::Cell { buf, .. } => {
                    buf.chars
                }
            })
            .next()
            .unwrap_or_else(|| self.link.as_ref().map_or(0, |(_, buf)| buf.chars))
    }

    fn open_para(&mut self, kind: ParaKind) {
        self.sinks.push(Sink::Para {
            kind,
            buf: TextBuf::default(),
        });
    }

    /// `pre`: whitespace kept verbatim.
    fn open_pre(&mut self) {
        self.sinks.push(Sink::Para {
            kind: ParaKind::Paragraph,
            buf: TextBuf {
                verbatim: true,
                ..TextBuf::default()
            },
        });
    }

    fn open_inline(&mut self, kind: MarkKind) {
        let at = self.chars();
        self.inline.push((kind, at));
    }

    fn close_inline(&mut self, same: impl Fn(&MarkKind) -> bool) {
        let Some(pos) = self.inline.iter().rposition(|(k, _)| same(k)) else {
            return;
        };
        let (kind, start) = self.inline.remove(pos);
        let end = self.chars();
        if end <= start {
            return;
        }
        if let Some(buf) = self.text_buf() {
            buf.marks.push(InlineMark { kind, start, end });
        }
    }

    fn close_sink(&mut self) {
        let Some(sink) = self.sinks.pop() else {
            return;
        };
        // A container ended while inline marks were still open (malformed
        // markup): their offsets are relative to the buffer just closed, so
        // they must not carry into the next block (F10).
        self.inline.clear();
        match sink {
            Sink::Para { kind, mut buf } => {
                let text = buf.finish();
                if text.is_empty() {
                    return;
                }
                let marks = std::mem::take(&mut buf.marks);
                // Text wrapped in `p` inside an item/cell belongs to it.
                if let Some(parent) = self.sinks.iter_mut().rev().find_map(|s| match s {
                    Sink::Item { buf, .. } | Sink::Cell { buf, .. } => Some(buf),
                    Sink::Para { .. } => None,
                }) {
                    if !parent.text.is_empty()
                        && !parent.text.ends_with(char::is_whitespace)
                        && !text.starts_with(char::is_whitespace)
                    {
                        parent.text.push(' ');
                        parent.chars += 1;
                    }
                    let base = parent.chars;
                    let len = text.chars().count();
                    parent.text.push_str(&text);
                    parent.chars += len;
                    parent.marks.extend(marks.into_iter().map(|mut m| {
                        m.start += base;
                        m.end += base;
                        m
                    }));
                    return;
                }
                match kind {
                    ParaKind::Heading(level) => self.push_block(Block::Heading {
                        block_index: 0,
                        level,
                        text,
                        marks,
                        source: SourceSpan::default(),
                    }),
                    ParaKind::Paragraph => self.push_block(Block::Paragraph {
                        block_index: 0,
                        text,
                        marks,
                        source: SourceSpan::default(),
                    }),
                }
            }
            Sink::Item { level, mut buf } => {
                let text = buf.finish();
                if !text.is_empty() {
                    self.list_items.push(ListItem {
                        level,
                        text,
                        marks: std::mem::take(&mut buf.marks),
                        source: SourceSpan::default(),
                    });
                }
            }
            Sink::Cell {
                mut buf,
                colspan,
                rowspan,
            } => {
                let text = buf.finish();
                if self.cell_count < MAX_TABLE_CELLS {
                    self.cell_count += 1;
                    if let Some(row) = self.table_rows.last_mut() {
                        row.push(Cell {
                            text,
                            colspan,
                            rowspan,
                        });
                    }
                }
            }
        }
    }

    /// Closes the innermost sink when it is of the expected shape.
    fn close_sink_if(&mut self, matches: impl Fn(&Sink) -> bool) {
        if self.sinks.last().is_some_and(matches) {
            self.close_sink();
        }
    }

    fn image(&mut self, token: &Token<'_>) {
        let Some(src) = token.attr("src") else {
            return;
        };
        let alt = token
            .attr("alt")
            .map(|a| a.split_whitespace().collect::<Vec<_>>().join(" "))
            .filter(|a| !a.is_empty());
        let (bytes, mime) = match src.strip_prefix("data:") {
            Some(rest) => match rest.split_once(";base64,") {
                Some((mime, b64)) => match base64::engine::general_purpose::STANDARD.decode(b64) {
                    Ok(bytes) => (bytes, mime.to_string()),
                    Err(_) => (Vec::new(), "application/octet-stream".to_string()),
                },
                None => (Vec::new(), "text/plain".to_string()),
            },
            None => (Vec::new(), super::mime_from_filename(src)),
        };
        // External images carry no bytes: the id is derived from the source
        // so the same reference dedupes, and `filename` keeps the URL.
        let id = format!(
            "sha256:{}",
            super::sha256_hex(if bytes.is_empty() {
                src.as_bytes()
            } else {
                &bytes
            })
        );
        if let std::collections::hash_map::Entry::Vacant(entry) = self.image_by_id.entry(id.clone())
        {
            entry.insert(self.images.len());
            self.images.push(ParsedImage {
                id: id.clone(),
                bytes,
                mime_type: mime.clone(),
                filename: Some(src.to_string()),
            });
        }
        self.push_block(Block::Image {
            block_index: 0,
            id,
            filename: Some(src.to_string()),
            content_type: Some(mime),
            alt,
            source: SourceSpan::default(),
        });
    }

    fn feed(&mut self, token: &Token<'_>) {
        match token {
            Token::StartTag { name, .. } => self.start_tag(name, token),
            Token::EndTag { name } => self.end_tag(name),
            Token::Text(t) => {
                if self.in_title {
                    self.title_buf.push_str(t);
                } else if self.suppress > 0 {
                    // script/style/head text is not document content
                } else if let Some((_, buf)) = self.link.as_mut() {
                    buf.push_str(t);
                } else {
                    // Text outside any block (fragment input like
                    // `a <b>bold</b>`) still belongs to a paragraph; pure
                    // inter-element whitespace does not open one.
                    if self.text_buf().is_none() {
                        if t.trim().is_empty() {
                            return;
                        }
                        self.open_para(ParaKind::Paragraph);
                    }
                    if let Some(buf) = self.text_buf() {
                        buf.push_str(t);
                    }
                }
            }
            _ => {}
        }
    }

    fn start_tag(&mut self, name: &str, token: &Token<'_>) {
        let lower = name.to_ascii_lowercase();
        match lower.as_str() {
            "title" => self.in_title = true,
            "script" | "style" | "head" => self.suppress += 1,
            // HTML5 lets <body> close <head>/<title> implicitly: without
            // this, a legal unclosed <head> drops the whole document (F7).
            "body" => {
                self.suppress = 0;
                self.in_title = false;
            }
            "h1" | "h2" | "h3" | "h4" | "h5" | "h6" => {
                let level = lower[1..].parse::<u8>().unwrap_or(1);
                self.open_para(ParaKind::Heading(level));
            }
            "p" | "div" | "section" | "article" | "main" | "header" | "footer" | "nav"
            | "aside" | "figure" | "figcaption" | "dd" | "dt" => {
                self.open_para(ParaKind::Paragraph);
            }
            "blockquote" => self.open_para(ParaKind::Paragraph),
            "pre" => self.open_pre(),
            "li" => {
                let level = u8::try_from(self.lists_open.saturating_sub(1)).unwrap_or(u8::MAX);
                self.sinks.push(Sink::Item {
                    level,
                    buf: TextBuf::default(),
                });
            }
            "ul" | "ol" => {
                if self.lists_open == 0 {
                    self.list_ordered = lower == "ol";
                    self.list_items.clear();
                }
                // Document order: the parent item is emitted BEFORE its
                // nested list's items (its `</li>` comes after them).
                if let Some(Sink::Item { level, buf }) = self.sinks.last_mut() {
                    let level = *level;
                    let text = buf.finish();
                    let marks = std::mem::take(&mut buf.marks);
                    if !text.is_empty() {
                        self.list_items.push(ListItem {
                            level,
                            text,
                            marks,
                            source: SourceSpan::default(),
                        });
                    }
                }
                self.lists_open += 1;
            }
            "table" => {
                self.table_depth += 1;
                if self.table_depth == 1 {
                    self.table_rows.clear();
                }
            }
            "tr" => {
                if self.table_depth == 1 {
                    self.table_rows.push(Vec::new());
                }
            }
            "td" | "th" => {
                let span = |key: &str| {
                    token
                        .attr(key)
                        .and_then(|v| v.trim().parse::<usize>().ok())
                        .unwrap_or(1)
                        .max(1)
                };
                self.sinks.push(Sink::Cell {
                    buf: TextBuf::default(),
                    colspan: span("colspan"),
                    rowspan: span("rowspan"),
                });
            }
            _ => self.start_inline_tag(&lower, token),
        }
    }

    /// Inline marks, media and line breaks (the non-container start tags).
    fn start_inline_tag(&mut self, lower: &str, token: &Token<'_>) {
        match lower {
            "b" | "strong" => self.open_inline(MarkKind::Bold),
            "i" | "em" => self.open_inline(MarkKind::Italic),
            "code" | "kbd" | "samp" | "tt" => self.open_inline(MarkKind::Code),
            "s" | "del" | "strike" => self.open_inline(MarkKind::Strikethrough),
            "a" => {
                let Some(href) = token.attr("href").filter(|h| !h.trim().is_empty()) else {
                    return;
                };
                if self.sinks.is_empty() {
                    self.link = Some((href.to_string(), TextBuf::default()));
                } else {
                    self.open_inline(MarkKind::Link {
                        url: href.to_string(),
                    });
                }
            }
            "img" => self.image(token),
            "svg" | "math" => self.foreign += 1,
            "hr" => self.push_block(Block::Note {
                block_index: 0,
                text: String::new(),
                marks: Vec::new(),
                source: SourceSpan::default(),
            }),
            "br" => {
                if let Some(buf) = self.text_buf() {
                    buf.text.push('\n');
                    buf.chars += 1;
                }
            }
            _ => {}
        }
    }

    fn end_tag(&mut self, name: &str) {
        let lower = name.to_ascii_lowercase();
        match lower.as_str() {
            "script" | "style" | "head" => {
                self.suppress = self.suppress.saturating_sub(1);
            }
            "title" => {
                self.in_title = false;
                if self.foreign == 0 {
                    let title = self
                        .title_buf
                        .split_whitespace()
                        .collect::<Vec<_>>()
                        .join(" ");
                    self.title = Some(title);
                }
                self.title_buf.clear();
            }
            "svg" | "math" => self.foreign = self.foreign.saturating_sub(1),
            "h1" | "h2" | "h3" | "h4" | "h5" | "h6" | "p" | "div" | "section" | "article"
            | "main" | "header" | "footer" | "nav" | "aside" | "figure" | "figcaption" | "dd"
            | "dt" | "blockquote" | "pre" => {
                self.close_sink_if(|s| matches!(s, Sink::Para { .. }));
            }
            "li" => self.close_sink_if(|s| matches!(s, Sink::Item { .. })),
            "td" | "th" => self.close_sink_if(|s| matches!(s, Sink::Cell { .. })),
            "ul" | "ol" => {
                self.lists_open = self.lists_open.saturating_sub(1);
                if self.lists_open == 0 && !self.list_items.is_empty() {
                    let items = std::mem::take(&mut self.list_items);
                    self.push_block(Block::List {
                        block_index: 0,
                        ordered: self.list_ordered,
                        items,
                        source: SourceSpan::default(),
                    });
                }
            }
            "table" => {
                self.table_depth = self.table_depth.saturating_sub(1);
                if self.table_depth == 0 && !self.table_rows.is_empty() {
                    let rows = std::mem::take(&mut self.table_rows);
                    self.push_block(Block::Table {
                        block_index: 0,
                        rows,
                        widths: Vec::new(),
                        source: SourceSpan::default(),
                    });
                }
            }
            "b" | "strong" => self.close_inline(|k| matches!(k, MarkKind::Bold)),
            "i" | "em" => self.close_inline(|k| matches!(k, MarkKind::Italic)),
            "code" | "kbd" | "samp" | "tt" => self.close_inline(|k| matches!(k, MarkKind::Code)),
            "s" | "del" | "strike" => self.close_inline(|k| matches!(k, MarkKind::Strikethrough)),
            "a" => {
                if let Some((url, mut buf)) = self.link.take() {
                    let text = buf.finish();
                    let text = (!text.is_empty()).then_some(text);
                    self.push_block(Block::Link {
                        block_index: 0,
                        url,
                        text,
                        kind: LinkKind::Unknown,
                        source: SourceSpan::default(),
                    });
                } else {
                    self.close_inline(|k| matches!(k, MarkKind::Link { .. }));
                }
            }
            _ => {}
        }
    }
}
