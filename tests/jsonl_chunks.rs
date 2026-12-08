//! TASK 3 contract (`task-jsonl-hierarchy.spec`): hierarchy-preserving
//! JSONL chunks. Hierarchy comes from the blocks; chunk size only cuts.

use office_parser::document_ast::{Block, InlineMark, MarkKind, SourceSpan};
use office_parser::render::{to_context_chunks, to_jsonl};
use office_parser::{Document, DocumentMetadata, Format};

fn doc(blocks: Vec<Block>) -> Document {
    Document {
        blocks,
        images: Vec::new(),
        metadata: DocumentMetadata {
            format: Format::Html,
            title: None,
            page_count: None,
            slide_count: None,
            pdf_text_quality: None,
            page_quality: None,
            extra: serde_json::json!({}),
        },
    }
}

fn heading(idx: usize, level: u8, text: &str) -> Block {
    Block::Heading {
        block_index: idx,
        level,
        text: text.to_string(),
        marks: Vec::new(),
        source: SourceSpan::default(),
    }
}

fn para(idx: usize, text: &str) -> Block {
    Block::Paragraph {
        block_index: idx,
        text: text.to_string(),
        marks: Vec::new(),
        source: SourceSpan::default(),
    }
}

#[test]
fn heading_path_is_dom_derived_not_size_derived() {
    let d = doc(vec![
        heading(0, 1, "A"),
        heading(1, 2, "B"),
        para(2, "under b"),
        heading(3, 2, "C"),
        para(4, "under c"),
    ]);
    let chunks = to_context_chunks(&d, 10_000);
    // A and B are consecutive headings: they merge into one record that is
    // anchored where it started (before A) and deepened by B.
    assert_eq!(chunks[0].heading_path, Vec::<String>::new(), "{chunks:?}");
    assert_eq!(chunks[0].level, 2);
    assert!(chunks[0].content.contains("under b"));
    // C is a sibling of B: a new record whose path is [A].
    assert_eq!(chunks[1].heading_path, vec!["A".to_string()]);
    assert_eq!(chunks[1].level, 2);
    assert!(chunks[1].content.contains("under c"));
}

#[test]
fn large_section_repeats_its_path_without_overlap() {
    let mut blocks = vec![heading(0, 1, "A")];
    for i in 0..20 {
        blocks.push(para(i + 1, &"x".repeat(100)));
    }
    let chunks = to_context_chunks(&doc(blocks), 250);
    assert!(chunks.len() > 5, "{}", chunks.len());
    for (i, c) in chunks.iter().enumerate() {
        // The first record starts AT the heading, so its path is its
        // ancestors; every later record is under A.
        let want: Vec<String> = if i == 0 {
            vec![]
        } else {
            vec!["A".to_string()]
        };
        assert_eq!(c.heading_path, want);
        assert!(c.chars <= 250, "{}", c.chars);
    }
    for pair in chunks.windows(2) {
        assert!(pair[0].block_last < pair[1].block_first, "{pair:?}");
    }
    // whole blocks, in order
    assert_eq!(chunks[0].block_first, 0);
    assert_eq!(chunks.last().unwrap().block_last, 20);
}

#[test]
fn small_subsections_merge_upward() {
    let d = doc(vec![
        heading(0, 1, "A"),
        heading(1, 2, "B"),
        heading(2, 3, "C"),
        para(3, "body"),
    ]);
    let chunks = to_context_chunks(&d, 10_000);
    assert_eq!(chunks.len(), 1, "{chunks:?}");
    assert_eq!(chunks[0].level, 3);
    assert!(chunks[0].content.starts_with('A'));
    assert!(chunks[0].content.contains('C'));
}

#[test]
fn marks_are_rebased_onto_the_chunk() {
    let mut first = para(0, "abc");
    if let Block::Paragraph { marks, .. } = &mut first {
        marks.push(InlineMark {
            kind: MarkKind::Bold,
            start: 0,
            end: 2,
        });
    }
    let d = doc(vec![first, para(1, "de")]);
    let chunks = to_context_chunks(&d, 10_000);
    assert_eq!(chunks.len(), 1);
    // "abc\n\nde": the bold mark still covers "ab" at 0..2
    assert_eq!(chunks[0].content, "abc\n\nde");
    let m = &chunks[0].marks[0];
    assert_eq!((m.start, m.end), (0, 2), "{:?}", chunks[0].marks);
}

#[test]
fn jsonl_is_one_object_per_line() {
    let d = doc(vec![
        heading(0, 1, "A"),
        para(1, "x"),
        heading(2, 2, "B"),
        para(3, "y"),
    ]);
    let out = to_jsonl(&d, 10_000).expect("jsonl");
    let lines: Vec<&str> = out.lines().collect();
    assert_eq!(lines.len(), 2, "{out}");
    for line in lines {
        let v: serde_json::Value = serde_json::from_str(line).expect("valid json");
        for key in [
            "heading_path",
            "level",
            "block_first",
            "block_last",
            "chars",
            "content",
            "marks",
        ] {
            assert!(v.get(key).is_some(), "missing {key}: {line}");
        }
    }
}

#[test]
fn marks_in_later_blocks_are_rebased_forward() {
    let d = doc(vec![para(0, "abc"), {
        let mut second = para(1, "defg");
        if let Block::Paragraph { marks, .. } = &mut second {
            marks.push(InlineMark {
                kind: MarkKind::Italic,
                start: 1,
                end: 3,
            });
        }
        second
    }]);
    let chunks = to_context_chunks(&d, 10_000);
    assert_eq!(chunks.len(), 1);
    // "abc\n\ndefg": the mark on "ef" is at 6..8, not 1..3.
    assert_eq!(chunks[0].content, "abc\n\ndefg");
    let m = &chunks[0].marks[0];
    assert_eq!((m.start, m.end), (6, 8), "{:?}", chunks[0].marks);
    assert_eq!(&chunks[0].content[6..8], "ef");
}
