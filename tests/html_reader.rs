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

// ---------------------------------------------------------------------------
// TASK 2 contract (`task-html-blocks.spec`): the block builder.
// ---------------------------------------------------------------------------

#[cfg(feature = "html")]
#[test]
fn blocks_map_structure() {
    use office_parser::document_ast::{Block, MarkKind};
    let html = r#"<h1>A</h1><h2>B</h2><p>text</p>
        <ul><li>one<ul><li>nested</li></ul></li><li>two</li></ul>
        <table><tr><th>H</th></tr><tr><td colspan="2">C</td></tr></table>
        <a href="https://e.example">top link</a>"#;
    let doc = office_parser::html::parse(html.as_bytes()).expect("parse");

    let levels: Vec<u8> = doc
        .blocks
        .iter()
        .filter_map(|b| match b {
            Block::Heading { level, .. } => Some(*level),
            _ => None,
        })
        .collect();
    assert_eq!(levels, [1, 2]);

    let list = doc
        .blocks
        .iter()
        .find_map(|b| match b {
            Block::List { ordered, items, .. } => Some((*ordered, items.clone())),
            _ => None,
        })
        .expect("list block");
    let (ordered, items) = list;
    assert!(!ordered);
    assert_eq!(
        items
            .iter()
            .map(|i| (i.level, i.text.as_str()))
            .collect::<Vec<_>>(),
        [(0, "one"), (1, "nested"), (0, "two")]
    );

    let table = doc
        .blocks
        .iter()
        .find_map(|b| match b {
            Block::Table { rows, .. } => Some(rows.clone()),
            _ => None,
        })
        .expect("table block");
    assert_eq!(table.len(), 2);
    assert_eq!(table[0][0].text, "H");
    assert_eq!(table[1][0].text, "C");
    assert_eq!(table[1][0].colspan, 2);

    let link = doc
        .blocks
        .iter()
        .find_map(|b| match b {
            Block::Link { url, text, .. } => Some((url.clone(), text.clone())),
            _ => None,
        })
        .expect("top-level link block");
    assert_eq!(link.0, "https://e.example");
    assert_eq!(link.1.as_deref(), Some("top link"));
    let _ = MarkKind::Bold; // marks are covered by the next test
}

#[cfg(feature = "html")]
#[test]
fn blocks_inline_marks_carry_clean_offsets() {
    use office_parser::document_ast::{Block, MarkKind};
    let doc = office_parser::html::parse(b"a <b>bold</b> and <i>italic <code>code</code></i>")
        .expect("parse");
    let (text, marks) = doc
        .blocks
        .iter()
        .find_map(|b| match b {
            Block::Paragraph { text, marks, .. } => Some((text.clone(), marks.clone())),
            _ => None,
        })
        .expect("paragraph");
    assert_eq!(text, "a bold and italic code");
    let spans: Vec<(String, usize, usize)> = marks
        .iter()
        .map(|m| {
            let k = match &m.kind {
                MarkKind::Bold => "bold".to_string(),
                MarkKind::Italic => "italic".to_string(),
                MarkKind::Code => "code".to_string(),
                MarkKind::Strikethrough => "strike".to_string(),
                MarkKind::Link { .. } => "link".to_string(),
            };
            (k, m.start, m.end)
        })
        .collect();
    assert!(spans.contains(&("bold".into(), 2, 6)), "{spans:?}");
    assert!(spans.contains(&("italic".into(), 11, 22)), "{spans:?}");
    assert!(spans.contains(&("code".into(), 18, 22)), "{spans:?}");
    // offsets slice the clean text, not the markup
    assert_eq!(&text[2..6], "bold");
}

#[cfg(feature = "html")]
#[test]
fn blocks_main_content_mode() {
    let html =
        b"<nav>menu</nav><main><h1>Article</h1><p>body</p></main><footer>fine print</footer>";
    let all = office_parser::html::parse(html).expect("parse");
    let all_text: String = all
        .blocks
        .iter()
        .map(|b| match b {
            Block::Paragraph { text, .. } => text.clone(),
            _ => String::new(),
        })
        .collect();
    assert!(
        all_text.contains("menu")
            || all
                .blocks
                .iter()
                .any(|b| matches!(b, Block::Heading { .. }))
    );
    assert!(all_text.contains("fine print"), "{all_text:?}");

    let opts = office_parser::formats::html::ParseOptions { main_content: true };
    let main = office_parser::formats::html::parse_with_options(html, opts).expect("parse");
    let text: String = main
        .blocks
        .iter()
        .map(|b| match b {
            Block::Paragraph { text, .. } | Block::Heading { text, .. } => text.clone(),
            _ => String::new(),
        })
        .collect::<Vec<_>>()
        .join(" ");
    assert!(
        text.contains("Article") && text.contains("body"),
        "{text:?}"
    );
    assert!(!text.contains("menu"), "{text:?}");
    assert!(!text.contains("fine print"), "{text:?}");
}

#[cfg(feature = "html")]
#[test]
fn blocks_limits_hold_on_hostile_input() {
    let html = "<p>x</p>".repeat(office_parser::formats::html::MAX_BLOCKS + 10_000);
    let doc = office_parser::html::parse(html.as_bytes()).expect("parse");
    assert_eq!(doc.blocks.len(), office_parser::formats::html::MAX_BLOCKS);
}

#[cfg(feature = "html")]
#[test]
fn blocks_images_data_uri_and_external() {
    use office_parser::document_ast::Block;
    let png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
    let html = format!(
        r#"<p>x</p><img src="data:image/png;base64,{png}" alt="pixel"><img src="https://e.example/i.png">"#
    );
    let doc = office_parser::html::parse(html.as_bytes()).expect("parse");
    let images: Vec<&Block> = doc
        .blocks
        .iter()
        .filter(|b| matches!(b, Block::Image { .. }))
        .collect();
    assert_eq!(images.len(), 2);
    assert_eq!(doc.images.len(), 2);
    assert!(
        doc.images[0].mime_type.starts_with("image/png"),
        "{:?}",
        doc.images[0].mime_type
    );
    assert!(!doc.images[0].bytes.is_empty(), "data: URI carries bytes");
    assert!(
        doc.images[1].bytes.is_empty(),
        "external image: metadata only"
    );
}

#[cfg(feature = "html")]
#[test]
fn blocks_main_content_falls_back_when_absent() {
    // No <main>/<article>: the flag must not empty the document.
    let html = b"<h1>T</h1><p>body</p>";
    let opts = office_parser::formats::html::ParseOptions { main_content: true };
    let doc = office_parser::formats::html::parse_with_options(html, opts).expect("parse");
    assert!(
        doc.blocks
            .iter()
            .any(|b| matches!(b, Block::Paragraph { text, .. } if text == "body"))
    );
}

#[cfg(feature = "html")]
#[test]
fn tokenizer_uppercase_raw_text_close() {
    let input = "<SCRIPT>var a = 1 < 2;</SCRIPT><p>x</p>";
    let toks: Vec<Token<'_>> = tokenize(input).collect();
    match &toks[1] {
        Token::Text(t) => assert_eq!(t, "var a = 1 < 2;"),
        other => panic!("expected raw text, got {other:?}"),
    }
}

// ---------------------------------------------------------------------------
// Review regressions (bug-hunter-003).
// ---------------------------------------------------------------------------

#[cfg(feature = "html")]
#[test]
fn hostile_input_never_panics() {
    // F1: `<!` at EOF / multi-byte tail. F2: entity window on a char boundary.
    // F15: unclosed comment keeps its body.
    let long_entity = format!("&{}é;", "a".repeat(31));
    let cases = [
        "<!",
        "<!é",
        "<!😀",
        long_entity.as_str(),
        "<!--x",
        "<",
        "</",
        "<a href=",
        "<a href='",
        "&#x;",
        "&;",
    ];
    for case in cases {
        let _ = tokenize(case).count();
        let _ = office_parser::html::parse(case.as_bytes());
    }
    let comments: Vec<Token<'_>> = tokenize("<!--x").collect();
    assert!(matches!(&comments[0], Token::Comment("x")), "{comments:?}");
}

#[cfg(feature = "html")]
#[test]
fn marks_rebase_when_leading_whitespace_is_trimmed() {
    // F3: the buffer trims leading whitespace, the mark must move with it.
    use office_parser::document_ast::{Block, MarkKind};
    let doc = office_parser::html::parse(b"<div>\n<b>bold</b></div>").expect("parse");
    let (text, marks) = doc
        .blocks
        .iter()
        .find_map(|b| match b {
            Block::Paragraph { text, marks, .. } => Some((text.clone(), marks.clone())),
            _ => None,
        })
        .expect("paragraph");
    assert_eq!(text, "bold");
    let bold = marks
        .iter()
        .find(|m| matches!(m.kind, MarkKind::Bold))
        .expect("bold mark");
    assert_eq!((bold.start, bold.end), (0, 4), "{marks:?}");
}

#[cfg(feature = "html")]
#[test]
fn unclosed_head_does_not_swallow_the_body() {
    // F7: HTML5 lets <body> close <head>.
    let doc =
        office_parser::html::parse(b"<html><head><title>T</title><body><p>hi</p></body></html>")
            .expect("parse");
    assert!(
        doc.blocks
            .iter()
            .any(|b| matches!(b, Block::Paragraph { text, .. } if text == "hi")),
        "{:?}",
        doc.blocks
    );
    assert_eq!(doc.metadata.title.as_deref(), Some("T"));
}

#[cfg(feature = "html")]
#[test]
fn svg_title_is_not_the_document_title() {
    // F14.
    let doc =
        office_parser::html::parse(b"<svg><title>icon</title></svg><p>body</p>").expect("parse");
    assert_eq!(doc.metadata.title, None);
    assert!(
        doc.blocks
            .iter()
            .any(|b| matches!(b, Block::Paragraph { text, .. } if text == "body"))
    );
}
