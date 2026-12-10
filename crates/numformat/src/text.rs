//! Byte strings with checked positions.
//!
//! Format codes travel through the formatter as opaque bytes, so multi-byte characters are never
//! interpreted. A position outside a string is a [`FormatError`] instead of a panic.

use crate::FormatError;

pub(crate) type Text = Vec<u8>;

/// Reading a byte string at checked positions.
pub(crate) trait TextSlice {
    fn at(&self, position: usize) -> Result<u8, FormatError>;

    fn tail(&self, position: usize) -> Result<&[u8], FormatError>;

    fn starts_with_ignoring_case(&self, upper_case_prefix: &[u8]) -> bool;

    /// The decimal number the bytes stand for, each byte taken as a digit; an error when it does not fit an
    /// `i32`.
    fn parse_decimal(&self) -> Result<i32, FormatError>;
}

impl TextSlice for [u8] {
    fn at(&self, position: usize) -> Result<u8, FormatError> {
        self.get(position).copied().ok_or(FormatError)
    }

    fn tail(&self, position: usize) -> Result<&[u8], FormatError> {
        self.get(position..).ok_or(FormatError)
    }

    fn starts_with_ignoring_case(&self, upper_case_prefix: &[u8]) -> bool {
        self.len() >= upper_case_prefix.len()
            && self
                .iter()
                .zip(upper_case_prefix)
                .all(|(byte, expected)| byte.to_ascii_uppercase() == *expected)
    }

    fn parse_decimal(&self) -> Result<i32, FormatError> {
        self.iter()
            .try_fold(0i32, |value, &digit| {
                value
                    .checked_mul(10)?
                    .checked_add(i32::from(digit.wrapping_sub(b'0')))
            })
            .ok_or(FormatError)
    }
}

/// Editing a byte string at checked positions.
pub(crate) trait TextEdit {
    fn insert_at(&mut self, position: usize, piece: &[u8]) -> Result<(), FormatError>;

    fn insert_byte_at(&mut self, position: usize, byte: u8) -> Result<(), FormatError>;

    /// Removes up to `count` bytes from `position` on.
    fn erase_at(&mut self, position: usize, count: usize) -> Result<(), FormatError>;

    /// Removes the leading run of `byte`, except the last byte even if it matches.
    fn erase_leading(&mut self, byte: u8);

    fn erase_all(&mut self, byte: u8);
}

impl TextEdit for Text {
    fn insert_at(&mut self, position: usize, piece: &[u8]) -> Result<(), FormatError> {
        if position > self.len() {
            return Err(FormatError);
        }
        self.splice(position..position, piece.iter().copied());
        Ok(())
    }

    fn insert_byte_at(&mut self, position: usize, byte: u8) -> Result<(), FormatError> {
        self.insert_at(position, &[byte])
    }

    fn erase_at(&mut self, position: usize, count: usize) -> Result<(), FormatError> {
        if position > self.len() {
            return Err(FormatError);
        }

        let end = position.saturating_add(count).min(self.len());
        self.drain(position..end);
        Ok(())
    }

    // Time formats call it for every value; the hint keeps that call inlined.
    #[inline]
    fn erase_leading(&mut self, byte: u8) {
        let Some(last) = self.len().checked_sub(1) else {
            return;
        };
        let count = self
            .iter()
            .position(|&other| other != byte)
            .unwrap_or(last)
            .min(last);
        self.drain(..count);
    }

    fn erase_all(&mut self, byte: u8) {
        self.retain(|&other| other != byte);
    }
}
