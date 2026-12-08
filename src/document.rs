use crate::document_ast::Block;
use serde::{Deserialize, Serialize};

#[derive(Clone, Debug)]
pub struct Document {
    pub blocks: Vec<Block>,
    pub images: Vec<ExtractedImage>,
    pub metadata: DocumentMetadata,
}

#[derive(Clone, Debug)]
pub struct ExtractedImage {
    pub bytes: Vec<u8>,
    pub mime_type: String,
    pub filename: Option<String>,
    pub source_ref: Option<String>,
    pub id: String,
    /// Human-readable description of image content.
    ///
    /// Set externally by the consumer (agent / pipeline) after parsing,
    /// typically via a vision model. The parser itself never fills this.
    pub description: Option<String>,
}

#[derive(Clone, Debug)]
pub struct DocumentMetadata {
    pub format: Format,
    pub title: Option<String>,
    pub page_count: Option<usize>,
    pub slide_count: Option<usize>,
    /// Quality of extracted text for PDF documents.
    ///
    /// `None` for non-PDF formats. Set automatically during PDF parsing.
    /// Consumers can use this to decide whether to OCR scanned pages.
    pub pdf_text_quality: Option<PdfTextQuality>,
    /// Per-page text quality for PDF documents.
    ///
    /// `None` for non-PDF formats. Filled per page by the PDF parser; never
    /// populated for other formats (same discipline as `pdf_text_quality`).
    pub page_quality: Option<Vec<crate::quality::PageTextQuality>>,
    pub extra: serde_json::Value,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Format {
    Docx,
    Odt,
    Pptx,
    Odp,
    Xlsx,
    Ods,
    Csv,
    Tsv,
    Pdf,
    Rtf,
    Json,
    Yaml,
    Toml,
    Xml,
    Epub,
    Html,
    Xmind,
    Mmap,
}

/// Classifies how much extractable text a PDF document has.
///
/// Set automatically on [`DocumentMetadata::pdf_text_quality`] during parsing.
/// Consumers use this to decide if OCR or other remediation is needed.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub enum PdfTextQuality {
    /// More than 500 alphanumeric characters — text was extracted well.
    TextRich,
    /// Between 50 and 500 alphanumeric characters — partial text.
    TextSparse,
    /// Fewer than 50 alphanumeric characters — likely scanned, needs OCR.
    ImageOnly,
}

impl Format {
    #[must_use]
    pub const fn as_str(&self) -> &'static str {
        match self {
            Self::Docx => "docx",
            Self::Odt => "odt",
            Self::Pptx => "pptx",
            Self::Odp => "odp",
            Self::Xlsx => "xlsx",
            Self::Ods => "ods",
            Self::Csv => "csv",
            Self::Tsv => "tsv",
            Self::Pdf => "pdf",
            Self::Rtf => "rtf",
            Self::Json => "json",
            Self::Yaml => "yaml",
            Self::Toml => "toml",
            Self::Xml => "xml",
            Self::Epub => "epub",
            Self::Html => "html",
            Self::Xmind => "xmind",
            Self::Mmap => "mmap",
        }
    }

    #[must_use]
    pub fn from_hint(hint: &str) -> Option<Self> {
        let h = hint.trim().to_ascii_lowercase();

        // MIME
        match h.as_str() {
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document" => {
                return Some(Self::Docx);
            }
            "application/vnd.oasis.opendocument.text" => return Some(Self::Odt),
            "application/vnd.openxmlformats-officedocument.presentationml.presentation" => {
                return Some(Self::Pptx);
            }
            "application/vnd.oasis.opendocument.presentation" => return Some(Self::Odp),
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" => {
                return Some(Self::Xlsx);
            }
            "application/vnd.oasis.opendocument.spreadsheet" => return Some(Self::Ods),
            "text/csv" => return Some(Self::Csv),
            "text/tab-separated-values" => return Some(Self::Tsv),
            "application/pdf" => return Some(Self::Pdf),
            "text/rtf" | "application/rtf" => return Some(Self::Rtf),
            "application/json" => return Some(Self::Json),
            "application/yaml" | "application/x-yaml" | "text/yaml" | "text/x-yaml" => {
                return Some(Self::Yaml);
            }
            "application/toml" | "application/x-toml" | "text/toml" | "text/x-toml" => {
                return Some(Self::Toml);
            }
            "application/xml" | "text/xml" | "application/rss+xml" => return Some(Self::Xml),
            "application/epub+zip" => return Some(Self::Epub),
            "text/html" | "application/xhtml+xml" => return Some(Self::Html),
            "application/vnd.xmind.workbook" => return Some(Self::Xmind),
            "application/x-mindmanager" | "application/vnd.mindjet.mindmanager" => {
                return Some(Self::Mmap);
            }
            _ => {}
        }

        // Extension/path
        let ext = h
            .rsplit('.')
            .next()
            .unwrap_or("")
            .trim_matches(|c: char| !c.is_ascii_alphanumeric());
        match ext {
            "docx" => Some(Self::Docx),
            "odt" => Some(Self::Odt),
            "pptx" => Some(Self::Pptx),
            "odp" => Some(Self::Odp),
            "xlsx" => Some(Self::Xlsx),
            "ods" => Some(Self::Ods),
            "csv" => Some(Self::Csv),
            "tsv" => Some(Self::Tsv),
            "pdf" => Some(Self::Pdf),
            "rtf" => Some(Self::Rtf),
            "json" => Some(Self::Json),
            "yaml" | "yml" => Some(Self::Yaml),
            "toml" => Some(Self::Toml),
            "xml" => Some(Self::Xml),
            "epub" => Some(Self::Epub),
            "html" | "htm" | "xhtml" => Some(Self::Html),
            "xmind" => Some(Self::Xmind),
            "mmap" => Some(Self::Mmap),
            _ => None,
        }
    }
}
