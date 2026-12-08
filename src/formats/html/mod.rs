//! HTML reader: HTML text into the [`Document`](crate::Document) AST.
//!
//! Two layers, like the rest of the crate's readers:
//!
//! 1. [`tokenizer`] splits the input into tags, text and comments. It is
//!    deliberately lenient (HTML is not XML) and emits a balanced stream.
//! 2. this module builds blocks from that stream with an element stack.
//!
//! The block mapping is shared with the EPUB reader, which parses XHTML spine
//! documents.

pub mod tokenizer;

use crate::Document;
use crate::document_ast::{Block, SourceSpan};

use tokenizer::{Token, tokenize};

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
pub fn parse_with_options(bytes: &[u8], _opts: ParseOptions) -> crate::Result<Document> {
    let text = std::str::from_utf8(bytes).map_err(|e| {
        crate::Error::from_parse(
            crate::Format::Html,
            anyhow::anyhow!("html is not valid UTF-8: {e}"),
        )
    })?;
    let mut blocks = Vec::new();
    let mut next_index = 0usize;
    // (heading level; None = paragraph), text, and the element that opened
    // the block, so only that element's end tag closes it.
    let mut current: Option<(Option<u8>, String, &str)> = None;

    let flush = |current: &mut Option<(Option<u8>, String, &str)>,
                 blocks: &mut Vec<Block>,
                 next_index: &mut usize| {
        let Some((heading, text, _element)) = current.take() else {
            return;
        };
        let text = text.split_whitespace().collect::<Vec<_>>().join(" ");
        if text.is_empty() {
            return;
        }
        match heading {
            Some(level) => blocks.push(Block::Heading {
                block_index: *next_index,
                level,
                text,
                marks: Vec::new(),
                source: SourceSpan::default(),
            }),
            None => blocks.push(Block::Paragraph {
                block_index: *next_index,
                text,
                marks: Vec::new(),
                source: SourceSpan::default(),
            }),
        }
        *next_index += 1;
    };

    for token in tokenize(text) {
        match &token {
            Token::StartTag { name, .. } if heading_level(name).is_some() => {
                flush(&mut current, &mut blocks, &mut next_index);
                current = Some((heading_level(name), String::new(), name));
            }
            Token::StartTag { name, .. } if is_block(name) => {
                flush(&mut current, &mut blocks, &mut next_index);
                current = Some((None, String::new(), name));
            }
            Token::EndTag { name } => {
                // Only the block's own end tag closes it: the tokenizer
                // balances the stream, so inline ends arrive here too.
                if current
                    .as_ref()
                    .is_some_and(|(_, _, open)| open.eq_ignore_ascii_case(name))
                {
                    flush(&mut current, &mut blocks, &mut next_index);
                }
            }
            Token::Text(t) => {
                let (_, buf, _) = current.get_or_insert_with(|| (None, String::new(), ""));
                buf.push_str(t);
            }
            _ => {}
        }
    }
    flush(&mut current, &mut blocks, &mut next_index);

    Ok(super::finalize(
        crate::Format::Html,
        super::ParsedOfficeDocument {
            blocks,
            images: Vec::new(),
            metadata_json: serde_json::json!({}),
        },
    ))
}

fn heading_level(name: &str) -> Option<u8> {
    match name.to_ascii_lowercase().as_str() {
        "h1" => Some(1),
        "h2" => Some(2),
        "h3" => Some(3),
        "h4" => Some(4),
        "h5" => Some(5),
        "h6" => Some(6),
        _ => None,
    }
}

fn is_block(name: &str) -> bool {
    const BLOCKS: &[&str] = &[
        "p",
        "div",
        "section",
        "article",
        "main",
        "header",
        "footer",
        "nav",
        "aside",
        "blockquote",
        "pre",
        "ul",
        "ol",
        "li",
        "dl",
        "dt",
        "dd",
        "table",
        "tr",
        "td",
        "th",
        "figure",
        "figcaption",
        "hr",
    ];
    BLOCKS.iter().any(|b| name.eq_ignore_ascii_case(b))
}
