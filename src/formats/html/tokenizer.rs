//! Lenient HTML tokenizer.
//!
//! Real-world HTML is not XML: elements are left open, void elements have no
//! end tag, and text is full of character references. This tokenizer therefore
//! emits a *balanced* stream: implicit closes are synthesized as real
//! [`Token::EndTag`]s, so a consumer can keep a plain stack.
//!
//! It is zero-copy where possible: names borrow from the input, and text is
//! borrowed unless a character reference forces a rewrite.

use std::borrow::Cow;
use std::collections::VecDeque;

/// Is `name` a void element (never opens a scope)?
#[must_use]
pub fn is_void(name: &str) -> bool {
    VOID.iter().any(|v| name.eq_ignore_ascii_case(v))
}

/// Elements that never open a scope.
const VOID: &[&str] = &[
    "area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source",
    "track", "wbr",
];

/// Elements whose content is not tokenized (only the matching close tag ends
/// them). `textarea`/`title` still decode character references (RCDATA);
/// `script`/`style` do not (RAWTEXT).
const RAW_TEXT: &[&str] = &["script", "style", "textarea", "title"];

/// Elements that close an open `<p>` when they start.
const P_CLOSERS: &[&str] = &[
    "address",
    "article",
    "aside",
    "blockquote",
    "details",
    "div",
    "dl",
    "fieldset",
    "figcaption",
    "figure",
    "footer",
    "form",
    "h1",
    "h2",
    "h3",
    "h4",
    "h5",
    "h6",
    "header",
    "hgroup",
    "hr",
    "main",
    "menu",
    "nav",
    "ol",
    "p",
    "pre",
    "section",
    "table",
    "ul",
];

/// Deepest element nesting the tokenizer tracks. Deeper elements are still
/// emitted but not pushed, so their end tags are simply ignored: a hostile
/// document cannot grow the stack.
pub const MAX_DEPTH: usize = 256;

/// One lexical token. Every token borrows from the input when it can.
///
/// Non-exhaustive: the token set grows (processing instructions, CDATA), and
/// a consumer must keep a wildcard arm anyway.
#[derive(Clone, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum Token<'a> {
    StartTag {
        /// As written in the source (case preserved); compare with
        /// [`Token::name_eq`].
        name: &'a str,
        attrs: Vec<(&'a str, Cow<'a, str>)>,
        self_closing: bool,
    },
    EndTag {
        name: &'a str,
    },
    Text(Cow<'a, str>),
    Comment(&'a str),
    Doctype(&'a str),
}

impl Token<'_> {
    /// Case-insensitive element-name match (`HTML` == `html`).
    pub fn name_eq(&self, expected: &str) -> bool {
        match self {
            Self::StartTag { name, .. } | Self::EndTag { name } => {
                name.eq_ignore_ascii_case(expected)
            }
            _ => false,
        }
    }

    /// Case-insensitive attribute lookup on a start tag.
    #[must_use]
    pub fn attr(&self, key: &str) -> Option<&str> {
        match self {
            Self::StartTag { attrs, .. } => attrs
                .iter()
                .find(|(k, _)| k.eq_ignore_ascii_case(key))
                .map(|(_, v)| v.as_ref()),
            _ => None,
        }
    }
}

/// Byte offset → line/column, for diagnostics and source spans.
#[derive(Clone, Debug, Default)]
pub struct LineIndex {
    /// Byte offset of the first character of each line.
    starts: Vec<usize>,
}

impl LineIndex {
    #[must_use]
    pub fn new(text: &str) -> Self {
        let mut starts = vec![0];
        starts.extend(
            text.bytes()
                .enumerate()
                .filter(|(_, b)| *b == b'\n')
                .map(|(i, _)| i + 1),
        );
        Self { starts }
    }

    /// 1-based line and 1-based byte column of `offset`.
    #[must_use]
    pub fn line_col(&self, offset: usize) -> (usize, usize) {
        let line = self.starts.partition_point(|&s| s <= offset);
        (line, offset - self.starts[line - 1] + 1)
    }
}

/// Tokenizes `input`, yielding a balanced token stream.
#[must_use]
pub fn tokenize(input: &str) -> Tokenizer<'_> {
    Tokenizer::new(input)
}

/// The token stream. See [`tokenize`].
#[derive(Clone, Debug)]
pub struct Tokenizer<'a> {
    input: &'a str,
    pos: usize,
    /// Open elements, outermost first.
    open: Vec<&'a str>,
    /// Synthesized end tags waiting to be emitted, in emission order.
    pending: VecDeque<Token<'a>>,
    /// Raw-text element whose content is the next token.
    raw: Option<&'a str>,
    lines: LineIndex,
}

impl<'a> Tokenizer<'a> {
    #[must_use]
    pub fn new(input: &'a str) -> Self {
        Self {
            input,
            pos: 0,
            open: Vec::new(),
            pending: VecDeque::new(),
            raw: None,
            lines: LineIndex::new(input),
        }
    }

    /// Line/column of a byte offset in the source.
    #[must_use]
    pub fn line_col(&self, offset: usize) -> (usize, usize) {
        self.lines.line_col(offset)
    }

    fn bytes(&self) -> &'a [u8] {
        self.input.as_bytes()
    }

    fn push_open(&mut self, name: &'a str) {
        if self.open.len() < MAX_DEPTH {
            self.open.push(name);
        }
    }

    /// Closes `name` if it is open, synthesizing end tags for everything
    /// above it (innermost first).
    fn close_to(&mut self, name: &'a str) {
        let Some(pos) = self.open.iter().rposition(|n| n.eq_ignore_ascii_case(name)) else {
            return; // stray end tag: ignored
        };
        while self.open.len() > pos {
            let top = self.open.pop().expect("non-empty above pos");
            self.pending.push_back(Token::EndTag { name: top });
        }
    }

    /// Implicit closes triggered by starting `name`.
    fn close_implied(&mut self, name: &str) {
        loop {
            let Some(top) = self.open.last().copied() else {
                return;
            };
            let closes = if top.eq_ignore_ascii_case("p") {
                P_CLOSERS.iter().any(|c| name.eq_ignore_ascii_case(c))
            } else if top.eq_ignore_ascii_case("li") {
                name.eq_ignore_ascii_case("li")
            } else if top.eq_ignore_ascii_case("dt") || top.eq_ignore_ascii_case("dd") {
                name.eq_ignore_ascii_case("dt") || name.eq_ignore_ascii_case("dd")
            } else if top.eq_ignore_ascii_case("td") || top.eq_ignore_ascii_case("th") {
                matches_any(name, &["td", "th", "tr"])
            } else if top.eq_ignore_ascii_case("tr") {
                name.eq_ignore_ascii_case("tr")
            } else if top.eq_ignore_ascii_case("option") {
                matches_any(name, &["option", "optgroup"])
            } else if top.eq_ignore_ascii_case("optgroup") {
                name.eq_ignore_ascii_case("optgroup")
            } else if matches_any(top, &["thead", "tbody", "tfoot"]) {
                matches_any(name, &["thead", "tbody", "tfoot"])
            } else {
                false
            };
            if !closes {
                return;
            }
            let top = self.open.pop().expect("checked above");
            self.pending.push_back(Token::EndTag { name: top });
        }
    }

    /// Element name: stops at whitespace, `>` and `/`.
    fn parse_name(&mut self) -> &'a str {
        let start = self.pos;
        let b = self.bytes();
        while self.pos < b.len()
            && !b[self.pos].is_ascii_whitespace()
            && !matches!(b[self.pos], b'>' | b'/')
        {
            self.pos += 1;
        }
        &self.input[start..self.pos]
    }

    /// Attribute name: same, but also stops at `=` (`href=`).
    fn parse_attr_name(&mut self) -> &'a str {
        let start = self.pos;
        let b = self.bytes();
        while self.pos < b.len()
            && !b[self.pos].is_ascii_whitespace()
            && !matches!(b[self.pos], b'>' | b'/' | b'=')
        {
            self.pos += 1;
        }
        &self.input[start..self.pos]
    }

    fn skip_ws(&mut self) {
        let b = self.bytes();
        while self.pos < b.len() && b[self.pos].is_ascii_whitespace() {
            self.pos += 1;
        }
    }

    /// Parses a start tag at `self.pos` (which is at `<`).
    fn start_tag(&mut self) -> Token<'a> {
        self.pos += 1; // '<'
        let name = self.parse_name();
        let mut attrs = Vec::new();
        let mut self_closing = false;
        loop {
            self.skip_ws();
            let b = self.bytes();
            if self.pos >= b.len() {
                break;
            }
            match b[self.pos] {
                b'>' => {
                    self.pos += 1;
                    break;
                }
                b'/' => {
                    self.pos += 1;
                    if self.bytes().get(self.pos) == Some(&b'>') {
                        self.pos += 1;
                        self_closing = true;
                        break;
                    }
                }
                _ => {
                    let key = self.parse_attr_name();
                    if key.is_empty() {
                        self.pos += 1; // never stall on junk
                        continue;
                    }
                    self.skip_ws();
                    let value = if self.bytes().get(self.pos) == Some(&b'=') {
                        self.pos += 1;
                        self.skip_ws();
                        self.attr_value()
                    } else {
                        Cow::Borrowed("")
                    };
                    attrs.push((key, value));
                }
            }
        }
        Token::StartTag {
            name,
            attrs,
            self_closing,
        }
    }

    fn attr_value(&mut self) -> Cow<'a, str> {
        let b = self.bytes();
        let Some(&first) = b.get(self.pos) else {
            return Cow::Borrowed("");
        };
        if first == b'"' || first == b'\'' {
            self.pos += 1;
            let start = self.pos;
            while self.pos < b.len() && b[self.pos] != first {
                self.pos += 1;
            }
            let value = &self.input[start..self.pos];
            if self.pos < b.len() {
                self.pos += 1; // closing quote
            }
            decode_entities(value)
        } else {
            let start = self.pos;
            while self.pos < b.len()
                && !b[self.pos].is_ascii_whitespace()
                && self.bytes()[self.pos] != b'>'
            {
                self.pos += 1;
            }
            decode_entities(&self.input[start..self.pos])
        }
    }

    /// Emits raw text up to the close tag of `name` (if any).
    fn raw_text(&mut self, name: &'a str) -> Option<Token<'a>> {
        let rest = &self.input[self.pos..];
        let rel = find_close_tag(rest, name)?;
        let text_end = self.pos + rel;
        let text = &self.input[self.pos..text_end];
        self.pos = text_end;
        self.raw = None;
        let decode = name.eq_ignore_ascii_case("textarea") || name.eq_ignore_ascii_case("title");
        Some(Token::Text(if decode {
            decode_entities(text)
        } else {
            Cow::Borrowed(text)
        }))
    }
}

/// Offset of the first `</name` in `hay`, ASCII case-insensitively and
/// without allocating a lowercased copy of the rest of the document.
fn find_close_tag(hay: &str, name: &str) -> Option<usize> {
    let mut from = 0;
    while let Some(rel) = hay[from..].find("</") {
        let at = from + rel;
        let rest = &hay[at + 2..];
        if rest.len() >= name.len() && rest[..name.len()].eq_ignore_ascii_case(name) {
            return Some(at);
        }
        from = at + 2;
    }
    None
}

fn matches_any(name: &str, expected: &[&str]) -> bool {
    expected.iter().any(|e| name.eq_ignore_ascii_case(e))
}

impl<'a> Iterator for Tokenizer<'a> {
    type Item = Token<'a>;

    fn next(&mut self) -> Option<Token<'a>> {
        loop {
            if let Some(tok) = self.pending.pop_front() {
                return Some(tok);
            }
            if let Some(name) = self.raw {
                if let Some(tok) = self.raw_text(name) {
                    return Some(tok);
                }
                self.raw = None;
            }
            if self.pos >= self.input.len() {
                if !self.open.is_empty() {
                    let top = self.open.pop().expect("checked above");
                    self.pending.push_back(Token::EndTag { name: top });
                    continue;
                }
                return None;
            }
            let b = self.bytes();
            if b[self.pos] != b'<' {
                // text run, ending at the next '<' that really starts markup
                let start = self.pos;
                let mut i = self.pos;
                while i < b.len() {
                    if b[i] == b'<' {
                        let rest = &self.input[i..];
                        let is_markup = rest.starts_with("<!--")
                            || rest.starts_with("<!")
                            || rest.starts_with("</")
                            || rest[1..]
                                .chars()
                                .next()
                                .is_some_and(|c| c.is_ascii_alphabetic());
                        if is_markup {
                            break;
                        }
                    }
                    i += 1;
                }
                self.pos = i;
                return Some(Token::Text(decode_entities(&self.input[start..i])));
            }
            let rest = &self.input[self.pos..];
            if let Some(after) = rest.strip_prefix("<!--") {
                let (body, consumed) = match after.find("-->") {
                    Some(i) => (&after[..i], i + 3 + 4),
                    None => (after, rest.len()),
                };
                self.pos += consumed;
                return Some(Token::Comment(body));
            }
            if rest.starts_with("<!") {
                let end = rest.find('>').map_or(rest.len(), |e| e + 1);
                // `get` (not a range) because `<!` at EOF ends at 1 < 2 and a
                // multi-byte last char puts `end - 1` inside it (F1).
                let body = rest.get(2..end.saturating_sub(1)).unwrap_or("").trim();
                self.pos += end;
                return Some(Token::Doctype(body));
            }
            if rest.starts_with("</") {
                self.pos += 2;
                let name = self.parse_name();
                if let Some(gt) = self.input[self.pos..].find('>') {
                    self.pos += gt + 1;
                }
                self.close_to(name);
                continue; // the pending queue now holds the real end tag(s)
            }
            // '<' followed by a letter: a start tag
            let start = self.start_tag();
            // The inner block moves `start` into `pending`; a let-chain would
            // hold it borrowed, so the nested `if let` stays.
            #[expect(
                clippy::collapsible_if,
                reason = "the inner block moves `start` into `pending`"
            )]
            if let Token::StartTag {
                name,
                self_closing: false,
                ..
            } = start
            {
                if !matches_any(name, VOID) {
                    self.close_implied(name);
                    // implied closes must be emitted BEFORE this start tag
                    self.pending.push_back(start);
                    self.push_open(name);
                    if matches_any(name, RAW_TEXT) {
                        self.raw = Some(name);
                    }
                    continue;
                }
            }
            return Some(start);
        }
    }
}

/// Decodes character references; borrows when there is nothing to decode.
#[must_use]
pub fn decode_entities(s: &str) -> Cow<'_, str> {
    if !s.contains('&') {
        return Cow::Borrowed(s);
    }
    let mut out = String::with_capacity(s.len());
    let mut last = 0;
    let mut i = 0;
    let bytes = s.as_bytes();
    while i < bytes.len() {
        if bytes[i] != b'&' {
            i += 1;
            continue;
        }
        if let Some((decoded, consumed)) = entity_at(&s[i..]) {
            out.push_str(&s[last..i]);
            out.push_str(&decoded);
            i += consumed;
            last = i;
        } else {
            i += 1;
        }
    }
    out.push_str(&s[last..]);
    Cow::Owned(out)
}

/// `(replacement, bytes consumed)` for the reference at the start of `s`.
fn entity_at(s: &str) -> Option<(Cow<'static, str>, usize)> {
    let rest = s.strip_prefix('&')?;
    // Bound the scan: a reference name is short, and a stray '&' must not
    // search the rest of the document for a ';'.
    let mut cut = rest.len().min(32);
    while cut > 0 && !rest.is_char_boundary(cut) {
        cut -= 1;
    }
    let window = &rest[..cut];
    let semi = window.find(';')?;
    let name = &window[..semi];
    let consumed = semi + 2;
    if let Some(num) = name.strip_prefix('#') {
        let value = if let Some(hex) = num.strip_prefix(['x', 'X']) {
            u32::from_str_radix(hex, 16).ok()?
        } else {
            num.parse::<u32>().ok()?
        };
        let c = char::from_u32(value).unwrap_or('\u{FFFD}');
        return Some((Cow::Owned(c.to_string()), consumed));
    }
    let replacement: &'static str = match name {
        "amp" => "&",
        "lt" => "<",
        "gt" => ">",
        "quot" => "\"",
        "apos" => "'",
        "nbsp" => "\u{a0}",
        "mdash" => "\u{2014}",
        "ndash" => "\u{2013}",
        "hellip" => "\u{2026}",
        "copy" => "\u{a9}",
        "reg" => "\u{ae}",
        "trade" => "\u{2122}",
        "laquo" => "\u{ab}",
        "raquo" => "\u{bb}",
        "lsquo" => "\u{2018}",
        "rsquo" => "\u{2019}",
        "ldquo" => "\u{201c}",
        "rdquo" => "\u{201d}",
        _ => return None,
    };
    Some((Cow::Borrowed(replacement), consumed))
}
