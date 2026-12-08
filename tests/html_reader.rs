//! TASK 1 contract (`task-html-tokenizer.spec`): the lenient HTML tokenizer
//! and the `Format::Html` wiring.

use office_parser::Format;
use office_parser::document_ast::Block;
#[cfg(feature = "html")]
use office_parser::formats::html::tokenizer::{LineIndex, Token, tokenize};

#[cfg(feature = "html")]
/// Void elements never open a scope, so they have no matching end tag.
const VOID: &[&str] = &["br", "img", "hr", "input", "meta", "link"];

#[cfg(feature = "html")]
fn texts(input: &str) -> Vec<String> {
    tokenize(input)
        .filter_map(|t| match t {
            Token::Text(t) => Some(t.into_owned()),
            _ => None,
        })
        .collect()
}

#[cfg(feature = "html")]
fn tag_names(input: &str) -> Vec<String> {
    tokenize(input)
        .filter_map(|t| match t {
            Token::StartTag { name, .. } => Some(format!("<{name}>")),
            Token::EndTag { name } => Some(format!("</{name}>")),
            _ => None,
        })
        .collect()
}

#[cfg(feature = "html")]
#[test]
fn tokenizer_well_formed_document() {
    let toks: Vec<Token<'_>> =
        tokenize("<h1>Title</h1><p>a <b>bold</b> and <a href=\"x\">link</a></p>").collect();
    let kinds: Vec<String> = toks
        .iter()
        .map(|t| match t {
            Token::StartTag { name, .. } => format!("<{name}>"),
            Token::EndTag { name } => format!("</{name}>"),
            Token::Text(t) => format!("{t:?}"),
            other => format!("{other:?}"),
        })
        .collect();
    assert_eq!(
        kinds,
        [
            "<h1>",
            "\"Title\"",
            "</h1>",
            "<p>",
            "\"a \"",
            "<b>",
            "\"bold\"",
            "</b>",
            "\" and \"",
            "<a>",
            "\"link\"",
            "</a>",
            "</p>"
        ]
        .iter()
        .map(ToString::to_string)
        .collect::<Vec<_>>()
    );
    // attribute value survives the quoting
    let a = toks.iter().find(|t| t.name_eq("a")).expect("anchor tag");
    assert_eq!(a.attr("href"), Some("x"));
}

#[cfg(feature = "html")]
#[test]
fn tokenizer_malformed_soup_survives_with_implicit_closes() {
    let input = "<p>a<p>b<br>c<li>1<li>2<div>unclosed";
    let toks: Vec<Token<'_>> = tokenize(input).collect();
    // no error: the stream is balanced (every start has an end)
    // void elements never open a scope, so they have no matching end tag
    let starts = toks
        .iter()
        .filter(|t| matches!(t, Token::StartTag { name, .. } if !VOID.iter().any(|v| name.eq_ignore_ascii_case(v))))
        .count();
    let ends = toks
        .iter()
        .filter(|t| matches!(t, Token::EndTag { .. }))
        .count();
    assert_eq!(starts, ends, "{toks:?}");
    // the second <p> implies </p> before it
    let seq = tag_names(input);
    let second_p = seq
        .iter()
        .enumerate()
        .filter(|(_, n)| *n == "<p>")
        .nth(1)
        .map(|(i, _)| i)
        .expect("second p");
    assert_eq!(seq[second_p - 1], "</p>", "{seq:?}");
    // <li> closes the open <li>
    let second_li = seq
        .iter()
        .enumerate()
        .filter(|(_, n)| *n == "<li>")
        .nth(1)
        .map(|(i, _)| i)
        .expect("second li");
    assert_eq!(seq[second_li - 1], "</li>", "{seq:?}");
}

#[cfg(feature = "html")]
#[test]
fn tokenizer_script_body_is_one_raw_text_token() {
    let input = "<script>if (a < b) { document.write(\"<p>x</p>\"); }</script>";
    let toks: Vec<Token<'_>> = tokenize(input).collect();
    assert_eq!(
        toks.iter().map(|t| t.name_eq("script")).collect::<Vec<_>>(),
        [true, false, true]
    );
    match &toks[1] {
        Token::Text(t) => assert_eq!(t, "if (a < b) { document.write(\"<p>x</p>\"); }"),
        other => panic!("expected raw text, got {other:?}"),
    }
}

#[cfg(feature = "html")]
#[test]
fn tokenizer_entities_and_positions() {
    assert_eq!(
        texts("&amp; &#233; &#x1F600; &nbsp; &bogus;"),
        ["& é 😀 \u{a0} &bogus;"]
    );
    // a < b is text, not a tag
    assert_eq!(texts("a < b"), ["a < b"]);
    let idx = LineIndex::new("a\nbb\nccc");
    assert_eq!(idx.line_col(0), (1, 1));
    assert_eq!(idx.line_col(2), (2, 1));
    assert_eq!(idx.line_col(3), (2, 2));
    assert_eq!(idx.line_col(5), (3, 1));
}

#[cfg(feature = "html")]
#[test]
fn tokenizer_attribute_quoting_variants() {
    let toks: Vec<Token<'_>> =
        tokenize("<input type=text value='y z' data-q=\"q&amp;q\" disabled>").collect();
    let t = &toks[0];
    assert_eq!(t.attr("type"), Some("text"));
    assert_eq!(t.attr("value"), Some("y z"));
    assert_eq!(t.attr("data-q"), Some("q&q"));
    assert_eq!(t.attr("disabled"), Some(""));
    // void element: no end tag is synthesized
    assert_eq!(toks.len(), 1);
}

#[cfg(feature = "html")]
#[test]
fn tokenizer_hostile_nesting_is_bounded() {
    // 100k nested <div>: the stream completes and memory stays bounded by
    // MAX_DEPTH (deeper elements are not tracked).
    let input = "<div>".repeat(100_000);
    let count = tokenize(&input).count();
    assert!(count >= 100_000, "tokens kept flowing: {count}");
}

#[test]
fn format_html_hint_and_wiring() {
    assert_eq!(Format::from_hint("report.html"), Some(Format::Html));
    assert_eq!(Format::from_hint("page.htm"), Some(Format::Html));
    assert_eq!(Format::from_hint("text/html"), Some(Format::Html));
    assert_eq!(Format::Html.as_str(), "html");
}

#[cfg(feature = "html")]
#[test]
fn html_parses_to_document_blocks() {
    let doc = office_parser::html::parse(
        b"<h1>Title</h1><p>Hello <b>world</b></p><h2>Sub</h2><p>more</p>",
    )
    .expect("parse");
    assert_eq!(doc.metadata.format, Format::Html);
    let headings: Vec<u8> = doc
        .blocks
        .iter()
        .filter_map(|b| match b {
            Block::Heading { level, .. } => Some(*level),
            _ => None,
        })
        .collect();
    assert_eq!(headings, [1, 2]);
    let paras: Vec<String> = doc
        .blocks
        .iter()
        .filter_map(|b| match b {
            Block::Paragraph { text, .. } => Some(text.clone()),
            _ => None,
        })
        .collect();
    assert_eq!(paras, ["Hello world", "more"]);
}

#[cfg(not(feature = "html"))]
#[test]
fn html_feature_disabled_is_an_error() {
    let err = office_parser::html::parse(b"<p>x</p>").expect_err("disabled");
    assert!(matches!(err, office_parser::Error::FeatureDisabled("html")));
}
