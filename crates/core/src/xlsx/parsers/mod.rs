//! One parser for each kind of part of a workbook; all of them are handlers of [`crate::xlsx::xml::XmlReader`].

pub(crate) mod content_types;
pub(crate) mod header_sniffer;
pub(crate) mod range_sniffer;
pub(crate) mod relationships;
pub(crate) mod row_collector;
pub(crate) mod shared_strings;
pub(crate) mod styles;
pub(crate) mod styles_append;
pub mod workbook;
pub(crate) mod worksheet;
