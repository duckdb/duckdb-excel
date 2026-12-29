//! Shared by the unit tests of the crate.

use crate::xlsx::cell::{CellPos, CellRange};

/// Numbers that look random and are the same in every run.
pub fn sequence(mut state: u64) -> impl FnMut() -> u64 {
    move || {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        state
    }
}

/// `text` in UTF-16, without a byte order mark.
pub fn utf16(text: &str, is_big_endian: bool) -> Vec<u8> {
    text.encode_utf16()
        .flat_map(|unit| {
            if is_big_endian {
                unit.to_be_bytes()
            } else {
                unit.to_le_bytes()
            }
        })
        .collect()
}

/// The range from row `beg_row` and column `beg_col` up to, without, row `end_row` and column `end_col`.
pub fn range(beg_row: u64, beg_col: u64, end_row: u64, end_col: u64) -> CellRange {
    CellRange {
        beg: CellPos::new(beg_row, beg_col),
        end: CellPos::new(end_row, end_col),
    }
}
