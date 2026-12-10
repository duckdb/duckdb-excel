//! Workbooks in the Office Open XML format (`.xlsx`).

pub mod archive;
pub(crate) mod cell;
pub(crate) mod copy;
pub(crate) mod encoding;
pub(crate) mod escape;
pub(crate) mod names;
pub(crate) mod options;
pub mod parsers;
pub(crate) mod parts;
pub(crate) mod read;
pub(crate) mod replacement;
pub(crate) mod resolve;
pub(crate) mod scan;
pub(crate) mod serial;
pub(crate) mod strings;
pub(crate) mod write;
pub mod xml;
