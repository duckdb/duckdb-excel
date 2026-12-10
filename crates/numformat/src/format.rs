//! A parsed format code and the formatting of values with it.
//!
//! A format code has up to four sections separated by `;`: by default for positive numbers,
//! negative numbers, zero and text. `[<100]`-style conditions in front of the first two sections
//! replace the default ranges. Other bracketed prefixes, such as colours and locales, are skipped.
//! While the sections are read the format code is rewritten in place, and positions in it are
//! 16-bit quantities; both show in how overlong or malformed codes are read.
//!
//! A format whose sections are all text formats shows numbers in the standard notation, which is
//! also what `General` stands for: two decimals without trailing zeros, scientific above 1e15.
//!
//! Number-like output is assembled from the last symbol of a section to the first: `number_fill`
//! merges a string of digits with the symbols down to a stop symbol, `fill_with_thousands` does
//! the same for the integer digits and adds the group separators.

use crate::FormatError;
use crate::calendar::{CalendarDate, EPOCH_OFFSET};
use crate::condition::parse_limit;
use crate::locale;
use crate::math::{
    Notation, X86Truncate, double_to_string, integer_digits, pow, round_half_up_corrected,
};
use crate::scanner::{DigitGrouping, FormatScanner, GENERAL_IN_FORMAT, ScanInfo};
use crate::symbol::{FormatType, Keyword, Symbol, SymbolKind};
use crate::text::{Text, TextEdit, TextSlice};

// The integer part of fractions and elapsed seconds must not exceed this.
const MAX_U32: f64 = 4294967295.0;

/// The comparison of a condition.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Comparison {
    Equal,
    NotEqual,
    Less,
    LessEqual,
    Greater,
    GreaterEqual,
}

impl Comparison {
    fn holds(self, number: f64, limit: f64) -> bool {
        match self {
            Comparison::Equal => number == limit,
            Comparison::NotEqual => number != limit,
            Comparison::Less => number < limit,
            Comparison::LessEqual => number <= limit,
            Comparison::Greater => number > limit,
            Comparison::GreaterEqual => number >= limit,
        }
    }
}

/// What the format code holds at the current position: the text of a section (`Format`), a
/// bracketed prefix without function such as `[Red]` or `[$-409]` (`Prefix`), or a condition.
#[derive(Clone, Copy, PartialEq, Eq)]
enum BracketSymbol {
    Format,
    Prefix,
    Error,
    Condition(Comparison),
}

/// One section of a format code.
#[derive(Clone, Debug)]
struct Section {
    symbols: Vec<Symbol>,
    info: ScanInfo,
}

impl Section {
    fn scanned(scanner: &mut FormatScanner, count: u16) -> Section {
        Section {
            info: scanner.info(),
            symbols: scanner.take_symbols(count),
        }
    }

    fn kind(&self, index: usize) -> SymbolKind {
        self.symbols
            .get(index)
            .map_or(SymbolKind::None, |symbol| symbol.kind)
    }

    fn text(&self, index: usize) -> &[u8] {
        self.symbols
            .get(index)
            .map_or(&[], |symbol| symbol.text.as_slice())
    }

    fn shows_separator(&self, index: usize) -> bool {
        index == 0
            || !matches!(
                self.kind(index - 1),
                SymbolKind::Digit | SymbolKind::ThousandSeparator
            )
            || self.kind(index + 1) == SymbolKind::Digit
    }
}

/// A parsed Excel number format that can be applied to many values.
#[derive(Clone, Debug)]
pub struct NumberFormat {
    sections: [Section; 3],
    limit1: f64,
    limit2: f64,
    comparison1: Option<Comparison>,
    comparison2: Option<Comparison>,
    is_text: bool,
}

impl NumberFormat {
    /// Parses an Excel number format.
    pub fn new(format: &str) -> Result<NumberFormat, FormatError> {
        const UNSCANNED: Section = Section {
            symbols: Vec::new(),
            info: ScanInfo::UNSCANNED,
        };
        let mut format: Text = format.as_bytes().to_vec();
        let mut scanner = FormatScanner::new();
        let mut sections = [UNSCANNED; 3];
        let mut limits = [0.0; 2];
        let mut comparison1 = None;
        let mut comparison2 = None;
        let mut format_type = FormatType::Defined;
        let mut has_condition = false;
        let mut failed = false;
        let mut cancel = false;
        let mut position = 0u16;
        let mut section_text = Text::new();
        let mut index = 0;

        while index < 4 && !cancel {
            let mut start = position;
            let mut symbol;
            // Bracketed prefixes come first: conditions, colours and the like.
            loop {
                symbol = next_bracket_symbol(&mut format, &mut position, &mut section_text)?;
                match symbol {
                    BracketSymbol::Condition(comparison) => {
                        if index == 0 && !has_condition {
                            has_condition = true;
                            comparison1 = Some(comparison);
                        } else if index == 1 && has_condition {
                            comparison2 = Some(comparison);
                        } else {
                            failed = true;
                            break;
                        }

                        let count = read_limit_text(&mut format, &mut position, &mut section_text)?;
                        let limit = if count > 0 {
                            parse_limit(&section_text)?
                        } else {
                            None
                        };
                        // Anything but a number is replaced by 0, also in the format code.
                        if limit.is_none() {
                            position -= count;
                            format.erase_at(usize::from(position), usize::from(count))?;
                            format.insert_byte_at(usize::from(position), b'0')?;
                            position = position.wrapping_add(1);
                        }
                        limits[index] = limit.unwrap_or(0.0);
                        if format.at(usize::from(position))? != b']' {
                            failed = true;
                            break;
                        }
                        position = position.wrapping_add(1);
                        start = position;
                    }
                    BracketSymbol::Prefix => {
                        replace_section(&mut format, start, &mut position, &section_text)?;
                        format.insert_byte_at(usize::from(position), b']')?;
                        format.insert_byte_at(usize::from(start), b'[')?;
                        position = position.wrapping_add(2);
                        start = position;
                    }
                    BracketSymbol::Format | BracketSymbol::Error => break,
                }
            }

            if failed || symbol == BracketSymbol::Error {
                failed = true;
                cancel = true;
            } else {
                // Without conditions the sections are for positive, negative and zero values.
                if index == 1 && comparison1.is_none() {
                    comparison1 = Some(Comparison::Greater);
                } else if index == 2 && comparison2.is_none() {
                    comparison2 = Some(Comparison::Less);
                }
                if !section_text.is_empty() {
                    let result = scanner.scan(&mut section_text)?;
                    let count = scanner.result_count();
                    if result == 0 && count != 0 {
                        replace_section(&mut format, start, &mut position, &section_text)?;
                        if usize::from(position) < format.len() {
                            format.insert_byte_at(usize::from(position), b';')?;
                            position = position.wrapping_add(1);
                        }

                        let section = Section::scanned(&mut scanner, count);
                        if index == 0 {
                            format_type = section.info.format_type;
                        } else if index < 3 && section.info.format_type != format_type {
                            format_type = FormatType::Defined;
                        }
                        if let Some(slot) = sections.get_mut(index) {
                            *slot = section;
                        }
                    } else {
                        failed = true;
                        cancel = true;
                    }
                }
            }
            if format.len() == usize::from(position) {
                if index == 2 && symbol == BracketSymbol::Format {
                    let before = usize::from(position).checked_sub(1).ok_or(FormatError)?;
                    format.at(before)?;
                }
                cancel = true;
            }
            index += 1;
        }

        // A section left out after a condition formats as General, unless it is explicitly empty.
        if has_condition && !failed {
            let general = general_section(&sections, index, &format, comparison2)?;
            if let Some(general) = general {
                let mut text = Keyword::General.spelling().to_vec();
                if scanner.scan(&mut text)? == 0 && scanner.result_count() != 0 {
                    let count = scanner.result_count();
                    sections[general] = Section::scanned(&mut scanner, count);
                }
            }
        }

        let [limit1, limit2] = limits;
        if sections[2].symbols.is_empty()
            && comparison1 == Some(Comparison::Greater)
            && comparison2.is_none()
            && limit1 == 0.0
            && limit2 == 0.0
        {
            comparison1 = Some(Comparison::GreaterEqual);
        }
        Ok(NumberFormat {
            sections,
            limit1,
            limit2,
            comparison1,
            comparison2,
            is_text: format_type == FormatType::Text,
        })
    }

    /// Formats `value`. Output that is not valid UTF-8, from a cut multi-byte character or a
    /// negative number in a text format, comes out as U+FFFD.
    pub fn format(&self, value: f64) -> Result<String, FormatError> {
        let bytes = self.format_bytes(value)?;
        Ok(String::from_utf8(bytes)
            .unwrap_or_else(|error| String::from_utf8_lossy(error.as_bytes()).into_owned()))
    }

    /// Formats `value` like [`NumberFormat::format`] but returns the raw bytes, which need not be
    /// valid UTF-8.
    pub fn format_bytes(&self, value: f64) -> Result<Vec<u8>, FormatError> {
        let mut number = value;
        if self.is_text {
            return standard(number);
        }

        let holds = |comparison: Option<Comparison>, limit| {
            comparison.is_none_or(|comparison| comparison.holds(number, limit))
        };
        let index = if holds(self.comparison1, self.limit1) {
            0
        } else if holds(self.comparison2, self.limit2) {
            1
        } else {
            2
        };
        // The sign is dropped where the section itself stands for "negative".
        let section_is_negative = match index {
            0 => self.first_section_is_negative(),
            1 => self.second_section_is_negative(),
            _ => false,
        };
        if section_is_negative && number < 0.0 {
            number = -number;
        }

        let section = &self.sections[index];
        let signed = index == 0;
        match section.info.format_type {
            _ if section.symbols.is_empty() => Ok(Text::new()),
            FormatType::Text | FormatType::Defined => Ok(literal_output(section)),
            FormatType::Date => date_output(section, number),
            FormatType::Time => time_output(section, number, signed),
            FormatType::DateTime => date_time_output(section, number),
            FormatType::Number | FormatType::Percent | FormatType::Currency => {
                number_output(section, number, signed)
            }
            FormatType::Fraction => fraction_output(section, number, signed),
            FormatType::Scientific => scientific_output(section, number, signed),
            FormatType::Undefined => Ok(Text::new()),
        }
    }

    fn limits_are_zero(&self) -> bool {
        self.limit1 == 0.0 && self.limit2 == 0.0
    }

    fn second_section_is_negative(&self) -> bool {
        use Comparison::{Greater, GreaterEqual, Less};
        self.limits_are_zero()
            && matches!(
                (self.comparison1, self.comparison2),
                (Some(GreaterEqual), None) | (Some(Greater), Some(Less)) | (None, None)
            )
    }

    fn first_section_is_negative(&self) -> bool {
        use Comparison::{Equal, Greater, GreaterEqual, Less, LessEqual};
        self.limits_are_zero()
            && matches!(
                (self.comparison1, self.comparison2),
                (Some(Less), None | Some(Greater | Equal | GreaterEqual))
                    | (Some(LessEqual), None | Some(Greater))
            )
    }
}

fn is_escaped(format: &[u8], before: u16) -> Result<bool, FormatError> {
    let mut escaped = false;
    let mut position = usize::from(before);
    // An odd run of \, _ and * makes the next character part of an escape, a blank or a fill.
    while position > 0 && matches!(format.at(position)?, b'*' | b'\\' | b'_') {
        escaped = !escaped;
        position -= 1;
    }
    Ok(escaped)
}

fn erase_blanks(format: &mut Text, position: u16, length: u16) -> Result<u16, FormatError> {
    let start = usize::from(position);
    let blanks = format
        .get(start..usize::from(length))
        .ok_or(FormatError)?
        .iter()
        .take_while(|&&byte| byte == b' ')
        .count();
    format.erase_at(start, blanks)?;
    Ok(blanks as u16)
}

fn next_bracket_symbol(
    format: &mut Text,
    position: &mut u16,
    symbol: &mut Text,
) -> Result<BracketSymbol, FormatError> {
    enum State {
        Start,
        Bracketed,
        Condition,
        Section,
        Prefix,
        Time,
    }
    let is_time_letter = |token: u8| matches!(token.to_ascii_uppercase(), b'H' | b'M' | b'S');
    let mut kind = BracketSymbol::Format;
    let mut letter = b' ';
    // With 16-bit positions a longer format code is read up to its length modulo 65536.
    let mut length = format.len() as u16;
    let mut state = State::Start;
    symbol.clear();
    while *position < length {
        let token = format.at(usize::from(*position))?;
        *position += 1;
        if token == b' ' && matches!(state, State::Start | State::Bracketed | State::Condition) {
            *position -= 1;
            length -= erase_blanks(format, *position, length)?;
            continue;
        }
        match state {
            State::Start => match token {
                b'[' => {
                    state = State::Bracketed;
                    symbol.push(token);
                }
                b';' => {
                    state = State::Section;
                    *position -= 1;
                }
                b']' => return Ok(BracketSymbol::Error),
                _ => {
                    symbol.push(token);
                    state = State::Section;
                }
            },
            State::Bracketed => match token {
                b'<' | b'>' | b'=' => {
                    symbol.erase_all(b'[');
                    symbol.push(token);
                    letter = token;
                    state = State::Condition;
                    kind = BracketSymbol::Condition(match token {
                        b'<' => Comparison::Less,
                        b'>' => Comparison::Greater,
                        _ => Comparison::Equal,
                    });
                }
                b'$' => {
                    if format.at(usize::from(*position))? == b'-' {
                        symbol.erase_all(b'[');
                        kind = BracketSymbol::Prefix;
                        state = State::Prefix;
                    } else {
                        state = State::Section;
                    }
                    symbol.push(token);
                }
                b'~' => {
                    symbol.push(token);
                    state = State::Section;
                }
                _ if is_time_letter(token) => {
                    symbol.push(token);
                    state = State::Time;
                    letter = token;
                }
                _ => {
                    symbol.erase_all(b'[');
                    symbol.push(token);
                    kind = BracketSymbol::Prefix;
                    state = State::Prefix;
                }
            },
            State::Section => {
                if token == b';' && *position >= 2 && !is_escaped(format, *position - 2)? {
                    break;
                }
                symbol.push(token);
            }
            State::Time => {
                if token == b']' {
                    symbol.push(token);
                    state = State::Section;
                    kind = BracketSymbol::Format;
                } else if is_time_letter(token) && letter == token {
                    symbol.push(token);
                    letter = b' ';
                } else {
                    // Not an elapsed time bracket after all; mixed time letters stay section text.
                    if !is_time_letter(token) {
                        kind = BracketSymbol::Prefix;
                    }
                    symbol.erase_all(b'[');
                    symbol.push(token);
                    state = State::Prefix;
                }
            }
            State::Condition => match (token, letter) {
                (b'>', b'<') => {
                    symbol.push(token);
                    return Ok(BracketSymbol::Condition(Comparison::NotEqual));
                }
                (b'=', b'<') => {
                    symbol.push(token);
                    letter = b' ';
                    kind = BracketSymbol::Condition(Comparison::LessEqual);
                }
                (b'=', b'>') => {
                    symbol.push(token);
                    letter = b' ';
                    kind = BracketSymbol::Condition(Comparison::GreaterEqual);
                }
                (b'<' | b'>' | b'=', _) => return Ok(BracketSymbol::Error),
                _ => {
                    *position -= 1;
                    break;
                }
            },
            State::Prefix => {
                if token == b']' {
                    break;
                }
                symbol.push(token);
            }
        }
    }
    Ok(kind)
}

fn read_limit_text(
    format: &mut Text,
    position: &mut u16,
    symbol: &mut Text,
) -> Result<u16, FormatError> {
    let start = *position;
    let mut length = format.len() as u16;
    symbol.clear();
    while *position < length {
        let token = format.at(usize::from(*position))?;
        if token == b']' {
            break;
        }
        if token == b' ' {
            length -= erase_blanks(format, *position, length)?;
        } else {
            *position += 1;
            symbol.push(token);
        }
    }
    Ok(*position - start)
}

fn replace_section(
    format: &mut Text,
    start: u16,
    position: &mut u16,
    replacement: &[u8],
) -> Result<(), FormatError> {
    // A position before the start erases to the end of the format code.
    let count = usize::from(*position).checked_sub(usize::from(start));
    format.erase_at(usize::from(start), count.unwrap_or(usize::MAX))?;
    format.insert_at(usize::from(start), replacement)?;
    *position = (usize::from(start) + replacement.len()) as u16;
    Ok(())
}

fn general_section(
    sections: &[Section; 3],
    count: usize,
    format: &[u8],
    comparison2: Option<Comparison>,
) -> Result<Option<usize>, FormatError> {
    let general = if count == 1 && sections[0].symbols.is_empty() && last_byte(format)? != b';' {
        Some(0)
    } else if count == 1
        && sections[1].symbols.is_empty()
        && last_byte(format)? != b';'
        && (sections[0].symbols.len() > 1
            || (sections[0].symbols.len() == 1
                && sections[0].kind(0) != SymbolKind::Keyword(Keyword::General)))
    {
        Some(1)
    } else if count == 2
        && sections[2].symbols.is_empty()
        && last_byte(format)? != b';'
        && comparison2.is_some()
    {
        Some(2)
    } else {
        None
    };
    Ok(general)
}

fn last_byte(format: &[u8]) -> Result<u8, FormatError> {
    format.last().copied().ok_or(FormatError)
}

fn standard(number: f64) -> Result<Text, FormatError> {
    if number.abs() > 1.0e15 {
        return Ok(double_to_string(number, Notation::Exponential, 2, false));
    }

    let text = double_to_string(number, Notation::Fixed, 2, true);
    // Only a negative number can come out empty.
    if text.is_empty() {
        return Err(FormatError);
    }
    Ok(text)
}

fn insert_keyword(
    digits: &mut Text,
    at: usize,
    keyword: Keyword,
    number: f64,
) -> Result<(), FormatError> {
    match keyword {
        Keyword::BankSymbol => digits.insert_at(at, locale::CURRENCY_BANK_SYMBOL),
        Keyword::General => digits.insert_at(at, &general(number)?),
        _ => Ok(()),
    }
}

fn general(number: f64) -> Result<Text, FormatError> {
    let mut text = standard(number)?;
    text.erase_leading(b'-');
    Ok(text)
}

fn append_blank(output: &mut Text) {
    // The position is a 16-bit quantity: past 65,535 bytes of output it wraps to the front.
    let end = output.len() as u16;
    output.insert(usize::from(end), b' ');
}

fn push_int(text: &mut Text, value: i32) {
    text.extend_from_slice(value.to_string().as_bytes());
}

fn push_int2(text: &mut Text, value: i32) {
    if (0..10).contains(&value) {
        text.push(b'0');
    }
    push_int(text, value);
}

fn literal_output(section: &Section) -> Text {
    let mut output = Text::new();
    for symbol in &section.symbols {
        match symbol.kind {
            SymbolKind::Blank => append_blank(&mut output),
            SymbolKind::String | SymbolKind::Currency => output.extend_from_slice(&symbol.text),
            SymbolKind::ThousandSeparator if section.info.thousand_count == 0 => {
                output.extend_from_slice(&symbol.text);
            }
            _ => {}
        }
    }
    output
}

fn append_date_keyword(
    output: &mut Text,
    keyword: Keyword,
    date: &CalendarDate,
) -> Result<(), FormatError> {
    let month = locale::MONTHS.get(usize::from(date.month_index));
    let day = locale::DAYS_FROM_SUNDAY.get(usize::from(date.days_since_sunday));
    let quarter = &locale::QUARTERS[usize::from(date.month_index / 3).min(3)];
    let year = i32::from(date.year as i16);
    let name = |name: Option<&locale::Name>, full: bool| {
        name.map_or("", |name| if full { name.full } else { name.abbreviation })
            .as_bytes()
    };
    match keyword {
        Keyword::Month => push_int(output, i32::from(date.month_index) + 1),
        Keyword::Month2 => push_int2(output, i32::from(date.month_index) + 1),
        Keyword::MonthAbbreviation => output.extend_from_slice(name(month, false)),
        Keyword::MonthName => output.extend_from_slice(name(month, true)),
        Keyword::MonthInitial => output.push(name(month, true).at(0)?),
        Keyword::Quarter => output.extend_from_slice(quarter.abbreviation.as_bytes()),
        Keyword::QuarterName => output.extend_from_slice(quarter.full.as_bytes()),
        Keyword::Day => push_int(output, i32::from(date.day)),
        Keyword::Day2 => push_int2(output, i32::from(date.day)),
        Keyword::DayAbbreviation | Keyword::WeekdayAbbreviation | Keyword::AltDayAbbreviation => {
            output.extend_from_slice(name(day, false));
        }
        Keyword::DayName | Keyword::WeekdayName | Keyword::AltDayName => {
            output.extend_from_slice(name(day, true));
        }
        Keyword::WeekdayNameSeparator => {
            output.extend_from_slice(name(day, true));
            output.extend_from_slice(locale::LONG_DATE_DAY_OF_WEEK_SEPARATOR);
        }
        Keyword::Year2 | Keyword::EraYear => {
            if year < 100 {
                push_int(output, year);
            } else {
                push_int2(output, year % 100);
            }
        }
        Keyword::Year4 | Keyword::EraYear2 | Keyword::EraYearShort => push_int(output, year),
        Keyword::WeekOfYear => push_int(output, i32::from(date.week_of_year as i16)),
        Keyword::Era | Keyword::Era2 => {
            output.extend_from_slice(locale::ERA.abbreviation.as_bytes());
        }
        Keyword::EraName => output.extend_from_slice(locale::ERA.full.as_bytes()),
        Keyword::EraYearLong => {
            output.extend_from_slice(locale::ERA.full.as_bytes());
            push_int(output, year);
        }
        _ => {}
    }
    Ok(())
}

/// Hours, minutes and seconds as a time format shows them.
struct Clock {
    hour: u64,
    minute: u64,
    second: u64,
    is_am: bool,
    fraction: Text,
    fraction_digits: u16,
    fraction_position: usize,
}

impl Clock {
    fn new(time: f64, info: &ScanInfo) -> Clock {
        let seconds = time.floor().x86_u64();
        let mut fraction = double_to_string(
            time - seconds as f64,
            Notation::Fixed,
            i32::from(info.count_post),
            false,
        );
        fraction.erase_leading(b'0');
        fraction.erase_leading(b'.');

        let (mut hour, minute, second) = match (info.thousand, info.thousand_count) {
            (false, _) => ((seconds / 3600) % 24, (seconds % 3600) / 60, seconds % 60),
            (true, 3) => (0, 0, seconds),
            (true, 2) => (0, seconds / 60, seconds % 60),
            (true, 1) => (seconds / 3600, (seconds % 3600) / 60, seconds % 60),
            (true, _) => (0, 0, 0),
        };
        let mut is_am = false;
        if info.count_exp != 0 {
            is_am = hour < 12;
            if hour == 0 {
                hour = 12;
            } else if hour > 12 {
                hour -= 12;
            }
        }
        Clock {
            hour,
            minute,
            second,
            is_am,
            fraction,
            fraction_digits: info.count_post,
            fraction_position: 0,
        }
    }

    fn append_fraction(
        &mut self,
        output: &mut Text,
        placeholder: &[u8],
    ) -> Result<(), FormatError> {
        for _ in 0..placeholder.len() {
            if self.fraction_position >= usize::from(self.fraction_digits) {
                break;
            }
            output.push(self.fraction.at(self.fraction_position)?);
            self.fraction_position += 1;
        }
        Ok(())
    }

    fn append_keyword(&self, output: &mut Text, keyword: Keyword) {
        // Units are shown as 32-bit integers; elapsed times beyond that wrap around.
        match keyword {
            Keyword::AmPm => {
                output.extend_from_slice(if self.is_am {
                    locale::TIME_AM
                } else {
                    locale::TIME_PM
                });
            }
            Keyword::AP => output.push(if self.is_am { b'a' } else { b'p' }),
            Keyword::Minute => push_int(output, self.minute as i32),
            Keyword::Minute2 => push_int2(output, self.minute as i32),
            Keyword::Hour => push_int(output, self.hour as i32),
            Keyword::Hour2 => push_int2(output, self.hour as i32),
            Keyword::Second => push_int(output, self.second as i32),
            Keyword::Second2 => push_int2(output, self.second as i32),
            _ => {}
        }
    }
}

fn is_date_time_literal(kind: SymbolKind) -> bool {
    matches!(
        kind,
        SymbolKind::String
            | SymbolKind::Currency
            | SymbolKind::DateSeparator
            | SymbolKind::TimeSeparator
            | SymbolKind::Time100SecSeparator
    )
}

fn date_output(section: &Section, number: f64) -> Result<Text, FormatError> {
    let date = CalendarDate::from_epoch_days(number + EPOCH_OFFSET);
    let mut output = Text::new();
    for symbol in &section.symbols {
        match symbol.kind {
            SymbolKind::Blank => append_blank(&mut output),
            SymbolKind::Keyword(keyword) => append_date_keyword(&mut output, keyword, &date)?,
            kind if is_date_time_literal(kind) => output.extend_from_slice(&symbol.text),
            _ => {}
        }
    }
    Ok(output)
}

fn split_sign(number: f64, signed: bool) -> (f64, bool) {
    if number < 0.0 {
        (-number, signed)
    } else {
        (number, false)
    }
}

fn time_output(section: &Section, number: f64, signed: bool) -> Result<Text, FormatError> {
    let info = &section.info;
    let (mut number, mut negative) = split_sign(number, signed);
    if info.thousand {
        if number > 1.0e10 {
            return Ok(locale::ERROR_STRING.to_vec());
        }
    } else {
        number -= number.floor();
        // A negative time of day counts back from midnight.
        if negative {
            number = 1.0 - number;
        }
    }

    let time = round_half_up_corrected(number * 86400.0, i32::from(info.count_post));
    if time == 0.0 {
        negative = false;
    }
    if time.floor() > MAX_U32 {
        return Ok(locale::ERROR_STRING.to_vec());
    }

    let mut clock = Clock::new(time, info);
    let mut output = Text::new();
    for symbol in &section.symbols {
        match symbol.kind {
            SymbolKind::Blank => append_blank(&mut output),
            SymbolKind::Digit => clock.append_fraction(&mut output, &symbol.text)?,
            SymbolKind::Keyword(keyword) => clock.append_keyword(&mut output, keyword),
            kind if is_date_time_literal(kind) => output.extend_from_slice(&symbol.text),
            _ => {}
        }
    }
    if negative && info.thousand {
        output.insert(0, b'-');
    }
    Ok(output)
}

fn date_time_output(section: &Section, number: f64) -> Result<Text, FormatError> {
    let info = &section.info;
    let mut number = number + EPOCH_OFFSET;
    let mut time = round_half_up_corrected(
        (number - number.floor()) * 86400.0,
        i32::from(info.count_post),
    );
    // A time rounded up to midnight belongs to the next day.
    if time >= 86400.0 {
        time -= 86400.0;
        number = (number + 0.5).floor() + time;
    }

    let date = CalendarDate::from_epoch_days(number);
    let mut clock = Clock::new(time, info);
    let mut output = Text::new();
    for symbol in &section.symbols {
        match symbol.kind {
            SymbolKind::Blank => append_blank(&mut output),
            SymbolKind::Digit => clock.append_fraction(&mut output, &symbol.text)?,
            SymbolKind::Keyword(keyword) => {
                clock.append_keyword(&mut output, keyword);
                append_date_keyword(&mut output, keyword, &date)?;
            }
            kind if is_date_time_literal(kind) => output.extend_from_slice(&symbol.text),
            _ => {}
        }
    }
    Ok(output)
}

struct DigitCursor {
    position: u16,
    digit_count: u16,
    grouping: DigitGrouping,
}

impl DigitCursor {
    fn digit_fill(
        &mut self,
        digits: &mut Text,
        start: u16,
        info: &ScanInfo,
    ) -> Result<(), FormatError> {
        if !info.thousand {
            self.position = start;
            return Ok(());
        }
        while self.position > start {
            if i32::from(self.digit_count) == self.grouping.position() {
                digits.insert_byte_at(usize::from(self.position), locale::THOUSAND_SEPARATOR)?;
                self.grouping.advance();
            }
            self.digit_count = self.digit_count.wrapping_add(1);
            self.position -= 1;
        }
        Ok(())
    }

    fn thousand_separator(
        &mut self,
        section: &Section,
        index: usize,
        digits: &mut Text,
        wanted_digits: u16,
    ) -> Result<(), FormatError> {
        let symbol = section.text(index);
        if self.position > 0 {
            digits.insert_at(usize::from(self.position), symbol)?;
        } else if self.digit_count < wanted_digits {
            // In front of the number a leading # shows nothing and a ? a blank.
            let leader = if index > 0 && section.kind(index - 1) == SymbolKind::Digit {
                section.text(index - 1).last().copied()
            } else {
                None
            };
            match leader {
                Some(b'#') => {}
                Some(b'?') => digits.insert_byte_at(0, b' ')?,
                _ => digits.insert_at(0, symbol)?,
            }
        }
        self.grouping.advance();
        Ok(())
    }

    fn digit_placeholders(
        &mut self,
        placeholders: &[u8],
        digits: &mut Text,
        wanted_digits: u16,
        info: &ScanInfo,
    ) -> Result<(), FormatError> {
        for &placeholder in placeholders.iter().rev() {
            self.digit_count = self.digit_count.wrapping_add(1);
            if self.position > 0 {
                self.position -= 1;
            } else {
                match placeholder {
                    b'0' => digits.insert(0, b'0'),
                    b'?' => digits.insert(0, b' '),
                    _ => {}
                }
            }
            if self.digit_count == wanted_digits && self.position > 0 {
                self.digit_fill(digits, 0, info)?;
            }
        }
        Ok(())
    }
}

fn fill_with_thousands(
    section: &Section,
    digits: &mut Text,
    number: f64,
    position: u16,
    mut index: usize,
    wanted_digits: u16,
) -> Result<(), FormatError> {
    let info = &section.info;
    let mut leading_chars = 0u16;
    let mut do_thousands = info.thousand_count == 0;
    let mut cursor = DigitCursor {
        position,
        digit_count: 0,
        grouping: DigitGrouping::new(),
    };
    loop {
        let kind = section.kind(index);
        let symbol = section.text(index);
        match kind {
            SymbolKind::DecimalSeparator
            | SymbolKind::String
            | SymbolKind::Currency
            | SymbolKind::Percent => {
                if kind == SymbolKind::DecimalSeparator {
                    cursor.grouping.reset();
                }
                digits.insert_at(usize::from(cursor.position), symbol)?;
                if cursor.position == 0 {
                    leading_chars = leading_chars.wrapping_add(symbol.len() as u16);
                }
            }
            SymbolKind::Blank => digits.insert_byte_at(usize::from(cursor.position), b' ')?,
            SymbolKind::ThousandSeparator => {
                if !do_thousands && index + 1 < section.symbols.len() {
                    do_thousands = section.shows_separator(index);
                }
                if do_thousands {
                    cursor.thousand_separator(section, index, digits, wanted_digits)?;
                }
            }
            SymbolKind::Digit => cursor.digit_placeholders(symbol, digits, wanted_digits, info)?,
            SymbolKind::Keyword(keyword @ (Keyword::BankSymbol | Keyword::General)) => {
                insert_keyword(digits, usize::from(cursor.position), keyword, number)?;
            }
            _ => {}
        }
        if index == 0 {
            break;
        }
        index -= 1;
    }
    cursor.position = cursor.position.wrapping_add(leading_chars);
    if cursor.position > leading_chars {
        cursor.digit_fill(digits, leading_chars, info)?;
    }
    Ok(())
}

fn number_fill(
    section: &Section,
    digits: &mut Text,
    number: f64,
    mut index: usize,
    stop: SymbolKind,
) -> Result<(usize, u16), FormatError> {
    let mut position = digits.len() as u16;
    let mut do_thousands = section.info.thousand_count == 0;
    while index > 0 {
        let kind = section.kind(index);
        if kind == stop {
            break;
        }

        let symbol = section.text(index);
        match kind {
            SymbolKind::Star => {}
            SymbolKind::Blank => {
                digits.insert_byte_at(usize::from(position), b' ')?;
                position = position.wrapping_add(1);
            }
            SymbolKind::ThousandSeparator => {
                if !do_thousands && index + 1 < section.symbols.len() {
                    do_thousands = section.shows_separator(index);
                }
                if do_thousands && position > 0 {
                    digits.insert_at(usize::from(position), symbol)?;
                }
            }
            SymbolKind::Digit => {
                for &placeholder in symbol.iter().rev() {
                    if position > 0 {
                        position -= 1;
                    } else {
                        match placeholder {
                            b'0' => digits.insert(0, b'0'),
                            b'?' => digits.insert(0, b' '),
                            _ => {}
                        }
                    }
                }
            }
            SymbolKind::Keyword(keyword @ (Keyword::BankSymbol | Keyword::General)) => {
                insert_keyword(digits, usize::from(position), keyword, number)?;
            }
            _ => digits.insert_at(usize::from(position), symbol)?,
        }
        index -= 1;
    }
    Ok((index, position))
}

fn number_output(section: &Section, number: f64, signed: bool) -> Result<Text, FormatError> {
    let info = &section.info;
    let (mut number, mut negative) = split_sign(number, signed);
    if info.format_type == FormatType::Percent {
        if number < 1.7e306 {
            number *= 100.0;
        } else {
            return Ok(locale::ERROR_STRING.to_vec());
        }
    }

    let mut digits = Text::new();
    let mut is_integer = false;
    if info.thousand_count != GENERAL_IN_FORMAT {
        number = in_thousands(number, info.thousand_count);
        (digits, is_integer) = fixed_digits(number, info.count_post);
        if digits.is_empty() {
            negative = false;
        }
    }

    // Decimals first, from the last symbol back to the decimal separator.
    let mut position = digits.len() as u16;
    let mut index = section.symbols.len().saturating_sub(1);
    if info.count_post > 0 {
        let mut trailing = true;
        let mut filled = false;
        while index > 0 {
            let kind = section.kind(index);
            if kind == SymbolKind::DecimalSeparator {
                break;
            }

            let symbol = section.text(index);
            let at = usize::from(position);
            match kind {
                SymbolKind::Blank => digits.insert_byte_at(at, b' ')?,
                SymbolKind::String | SymbolKind::Currency | SymbolKind::Percent => {
                    digits.insert_at(at, symbol)?;
                }
                SymbolKind::ThousandSeparator if info.thousand_count == 0 => {
                    digits.insert_at(at, symbol)?;
                }
                SymbolKind::Digit => {
                    for &placeholder in symbol.iter().rev() {
                        position = position.wrapping_sub(1);
                        let at = usize::from(position);
                        if digits.at(at)? != b'0' {
                            trailing = false;
                        }
                        if !trailing {
                            continue;
                        }
                        // Trailing zeros stay for 0, become a blank for ? and go away for #.
                        match placeholder {
                            b'0' => filled = true,
                            b'-' => {
                                if is_integer {
                                    digits[at] = b'-';
                                }
                                filled = true;
                            }
                            b'?' => {
                                digits[at] = b' ';
                                filled = true;
                            }
                            _ if !filled => digits.erase_at(at, 1)?,
                            _ => {}
                        }
                    }
                }
                SymbolKind::Keyword(keyword @ (Keyword::BankSymbol | Keyword::General)) => {
                    insert_keyword(&mut digits, at, keyword, number)?;
                }
                _ => {}
            }
            index -= 1;
        }
    }

    fill_with_thousands(
        section,
        &mut digits,
        number,
        position,
        index,
        info.count_pre,
    )?;
    if info.count_post > 0 && digits.len() > 1 && digits.last() == Some(&locale::DECIMAL_SEPARATOR)
    {
        digits.pop();
    }
    if negative {
        digits.insert(0, b'-');
    }
    Ok(digits)
}

fn in_thousands(mut number: f64, thousand_count: u16) -> f64 {
    for _ in 0..thousand_count {
        number = if number > 2.3e-305 {
            number / 1000.0
        } else {
            0.0
        };
    }
    number
}

fn fixed_digits(number: f64, count_post: u16) -> (Text, bool) {
    let integer_digits = if number > 0.0 {
        integer_digits(number)
    } else {
        0
    };
    let decimals = i64::from(count_post);
    let mut digits = Text::new();
    if decimals != 0 {
        // Not more than 15 significant digits; the rest of the decimals are zeros.
        let significant = 15i64.saturating_sub(integer_digits);
        if integer_digits < 15 && significant < decimals {
            digits = double_to_string(number, Notation::Fixed, significant as i32, false);
            digits.resize(digits.len() + (decimals - significant) as usize, b'0');
        } else {
            digits = double_to_string(number, Notation::Fixed, decimals as i32, false);
        }
        digits.erase_leading(b'0');
    } else if number != 0.0 {
        digits = double_to_string(number, Notation::Fixed, 0, false);
        digits.erase_leading(b'0');
    }

    let mut is_integer = false;
    if let Some(point) = digits.iter().position(|&byte| byte == b'.') {
        is_integer = digits[point + 1..].iter().all(|&byte| byte == b'0');
        digits.remove(point);
    }
    (digits, is_integer)
}

fn gcd(mut x: u64, mut y: u64) -> u64 {
    if y == 0 {
        return x;
    }

    let mut remainder = x % y;
    while remainder != 0 {
        x = y;
        y = remainder;
        remainder = x % y;
    }
    y
}

fn approximate_gcd(mut x: u64, mut y: u64) -> u64 {
    if y == 0 {
        return x;
    }

    let mut remainder = x % y;
    while remainder as f64 / y as f64 > 1.0e-2 {
        x = y;
        y = remainder;
        remainder = x % y;
    }
    y
}

fn divide(x: u64, y: u64) -> Result<u64, FormatError> {
    x.checked_div(y).ok_or(FormatError)
}

fn ratio(x: u64, y: u64) -> f64 {
    x as f64 / y as f64
}

struct Fraction {
    numerator: u64,
    denominator: u64,
    rounds_to_one: bool,
    approximated: f64,
}

type Ratio = (u64, u64);

fn farey_neighbours(number: f64, basis: u64) -> Result<(Ratio, Ratio), FormatError> {
    let mut x0 = (number * basis as f64).floor().x86_u64();
    let mut y0;
    let mut x1;
    let mut y1;
    if x0 == 0 {
        y0 = 1;
        x1 = 1;
        y1 = basis;
    } else if x0 == basis.wrapping_sub(1) / 2 {
        y0 = basis;
        x1 = 1;
        y1 = 2;
    } else if x0 == 1 {
        y0 = basis;
        x1 = 1;
        y1 = basis.wrapping_sub(1);
    } else {
        y0 = basis;
        x1 = x0;
        y1 = basis.wrapping_sub(1);
        let lower = ratio(x0, y0);
        let mut upper = ratio(x1, y1);
        let divisor = gcd(y0, x0);
        x0 = divide(x0, divisor)?;
        y0 = divide(y0, divisor)?;
        let mut x2;
        let mut y2;
        loop {
            let mut test = ratio(x1, y1);
            loop {
                while test > upper {
                    x1 = x1.wrapping_sub(1);
                    test = ratio(x1, y1);
                }
                while test < lower && y1 > 1 {
                    y1 -= 1;
                    test = ratio(x1, y1);
                }
                if test <= upper {
                    upper = test;
                    break;
                } else if y1 == 1 {
                    break;
                }
            }

            let divisor = gcd(y1, x1);
            x2 = divide(x1, divisor)?;
            y2 = divide(y1, divisor)?;
            if x2.wrapping_mul(y0).wrapping_sub(x0.wrapping_mul(y2)) == 1 || y1 <= 1 {
                break;
            }
            y1 -= 1;
        }
        x1 = x2;
        y1 = y2;
    }
    Ok(((x0, y0), (x1, y1)))
}

fn farey_fraction(mut number: f64, basis: u64) -> Result<Fraction, FormatError> {
    // The search does not end in practice for NaN.
    if number.is_nan() {
        return Err(FormatError);
    }

    let upper_half = number > 0.5;
    if upper_half {
        number -= (number - 0.5) * 2.0;
    }

    // Two neighbours in the series enclosing the number, starting from denominator `basis`.
    let ((mut x0, mut y0), (mut x1, mut y1)) = farey_neighbours(number, basis)?;

    let mut low = ratio(x0, y0);
    let mut up = ratio(x1, y1);
    // The series has fewer than basis² terms; the bound only guards against an endless walk.
    let mut steps = basis.saturating_mul(basis);
    while number > up {
        steps = steps.checked_sub(1).ok_or(FormatError)?;
        let factor = divide(y0.wrapping_add(basis), y1)?;
        let x2 = factor.wrapping_mul(x1).wrapping_sub(x0);
        let y2 = factor.wrapping_mul(y1).wrapping_sub(y0);
        x0 = x1;
        y0 = y1;
        x1 = x2;
        y1 = y2;
        low = up;
        up = ratio(x1, y1);
    }

    let (mut numerator, denominator) = if number - low < up - number {
        (x0, y0)
    } else {
        (x1, y1)
    };
    let mut rounds_to_one = false;
    if upper_half {
        if numerator == 0 && denominator == 1 {
            rounds_to_one = true;
        } else {
            numerator = denominator.wrapping_sub(numerator);
        }
    }
    Ok(Fraction {
        numerator,
        denominator,
        rounds_to_one,
        approximated: number,
    })
}

fn decimal_fraction(
    number: f64,
    basis: u64,
    denominator_digits: u16,
) -> Result<(u64, u64), FormatError> {
    let mut denominator = 10_000_000;
    let mut numerator = (0.5 + number * 10_000_000.0).floor().x86_u64();
    let divisor = gcd(denominator, numerator);
    if divisor > 1 {
        denominator = divide(denominator, divisor)?;
        numerator = divide(numerator, divisor)?;
    }
    if denominator > basis {
        let divisor = approximate_gcd(denominator, numerator);
        if divisor > 1 {
            denominator = divide(denominator, divisor)?;
            numerator = divide(numerator, divisor)?;
        }
    }
    if denominator > basis {
        denominator = basis;
        let scale = pow(10.0, f64::from(denominator_digits));
        numerator = (0.5 + number * scale).floor().x86_u64();
        let divisor = approximate_gcd(denominator, numerator);
        if divisor > 1 {
            denominator = divide(denominator, divisor)?;
            numerator = divide(numerator, divisor)?;
        }
    }
    Ok((numerator, denominator))
}

fn fraction_of(number: f64, info: &ScanInfo) -> Result<Fraction, FormatError> {
    if info.exp_val != 0 {
        return Ok(fixed_denominator_fraction(number, u64::from(info.exp_val)));
    }

    let basis = pow(10.0, f64::from(info.count_exp))
        .floor()
        .x86_u64()
        .wrapping_sub(1);
    if info.count_exp <= 3 {
        return farey_fraction(number, basis);
    }

    let (numerator, denominator) = decimal_fraction(number, basis, info.count_exp)?;
    Ok(Fraction {
        numerator,
        denominator,
        rounds_to_one: false,
        approximated: number,
    })
}

fn fixed_denominator_fraction(number: f64, denominator: u64) -> Fraction {
    let scaled = number * denominator as f64;
    let mut numerator = scaled.floor().x86_u64();
    if scaled - numerator as f64 >= 0.5 {
        numerator = numerator.wrapping_add(1);
    }

    let rounds_to_one = numerator == denominator;
    Fraction {
        numerator: if rounds_to_one { 0 } else { numerator },
        denominator: if rounds_to_one { 1 } else { denominator },
        rounds_to_one,
        approximated: number,
    }
}

fn whole_text(whole: f64) -> Text {
    let mut integer = Text::new();
    // The sign bit shows for -0 and NaN, the only values that can still carry it.
    if whole.is_sign_negative() {
        integer.push(b'-');
    }
    if whole.is_nan() {
        integer.extend_from_slice(b"nan");
    } else {
        integer.extend_from_slice(whole.x86_u64().to_string().as_bytes());
    }
    integer
}

struct FractionTexts {
    integer: Text,
    numerator: Text,
    denominator: Text,
}

impl FractionTexts {
    fn fill(
        &mut self,
        section: &Section,
        number: f64,
        no_fraction: bool,
    ) -> Result<(), FormatError> {
        // From the last symbol backwards: denominator, numerator, integer part.
        let mut index = section.symbols.len().saturating_sub(1);
        let mut more = true;
        (index, _) = number_fill(
            section,
            &mut self.denominator,
            number,
            index,
            SymbolKind::Fraction,
        )?;
        if section.kind(index) == SymbolKind::Fraction {
            let slash = if no_fraction {
                b' '
            } else {
                section.text(index).at(0)?
            };
            self.denominator.insert(0, slash);
            more = index > 0;
            index = index.saturating_sub(1);
        }
        if !more {
            self.numerator.clear();
        } else {
            (index, _) = number_fill(
                section,
                &mut self.numerator,
                number,
                index,
                SymbolKind::FractionBlank,
            )?;
            if section.kind(index) == SymbolKind::FractionBlank {
                self.numerator.insert_at(0, section.text(index))?;
                more = index > 0;
                index = index.saturating_sub(1);
            }
        }
        if !more {
            self.integer.clear();
        } else if !self.integer.is_empty() {
            let position = self.integer.len() as u16;
            fill_with_thousands(
                section,
                &mut self.integer,
                number,
                position,
                index,
                section.info.count_pre,
            )?;
        }
        Ok(())
    }
}

fn fraction_output(section: &Section, number: f64, signed: bool) -> Result<Text, FormatError> {
    let info = &section.info;
    let (mut number, negative) = split_sign(number, signed);
    let mut whole = number.floor();
    number -= whole;
    if whole > MAX_U32 || info.count_exp > 9 {
        return Ok(locale::ERROR_STRING.to_vec());
    }
    if info.count_exp == 0 {
        return Ok(Text::new());
    }

    let fraction = fraction_of(number, info)?;
    // Above one half the Farey search reflects the number, and the fills go on with the reflection.
    number = fraction.approximated;
    let (mut numerator, denominator) = (fraction.numerator, fraction.denominator);
    if fraction.rounds_to_one {
        whole += 1.0;
    }

    let mut integer = Text::new();
    if info.count_pre == 0 {
        // No integer part in the format: an improper fraction.
        let total = whole * denominator as f64 + numerator as f64;
        if total > MAX_U32 {
            return Ok(locale::ERROR_STRING.to_vec());
        }
        numerator = total.floor().x86_u64();
    } else if !(whole == 0.0 && numerator != 0) {
        integer = whole_text(whole);
    }

    let mut texts = FractionTexts {
        integer,
        numerator: Text::new(),
        denominator: Text::new(),
    };
    let no_fraction = info.count_pre > 0 && numerator == 0;
    if !no_fraction {
        push_int(&mut texts.numerator, numerator as i32);
        push_int(&mut texts.denominator, denominator as i32);
    }
    texts.fill(section, number, no_fraction)?;

    let mut output = Text::new();
    if negative && !(numerator == 0 && whole == 0.0) {
        output.push(b'-');
    }
    output.extend_from_slice(&texts.integer);
    output.extend_from_slice(&texts.numerator);
    output.extend_from_slice(&texts.denominator);
    Ok(output)
}

fn exponential_parts(
    number: f64,
    significant: i32,
    count_pre: u16,
) -> Result<(Text, Text, bool), FormatError> {
    let mut mantissa = double_to_string(number, Notation::Exponential, significant - 1, false);
    let mut exponent = Text::new();
    let mut exponent_is_negative = false;
    if let Some(e_position) = mantissa.iter().position(|&byte| byte == b'E') {
        let mut start = e_position + 1;
        match mantissa.at(start)? {
            b'-' => {
                exponent_is_negative = true;
                start += 1;
            }
            b'+' => start += 1,
            _ => {}
        }
        exponent.extend_from_slice(mantissa.tail(start)?);
        mantissa.truncate(e_position);
        mantissa.erase_all(b'.');
        // More than one integer digit shifts the exponent.
        if count_pre != 1 {
            let mut value = exponent.iter().fold(0i32, |value, &digit| {
                value * 10 + i32::from(digit.wrapping_sub(b'0'))
            });
            if exponent_is_negative {
                value = -value;
            }
            value -= i32::from(count_pre) - 1;
            exponent_is_negative = value < 0;
            exponent.clear();
            push_int(&mut exponent, value.abs());
        }
    }
    Ok((mantissa, exponent, exponent_is_negative))
}

fn scientific_output(section: &Section, number: f64, signed: bool) -> Result<Text, FormatError> {
    let info = &section.info;
    let (number, negative) = split_sign(number, signed);
    let significant = i32::from(info.count_pre) + i32::from(info.count_post);
    let (mut mantissa, mut exponent, exponent_is_negative) =
        exponential_parts(number, significant, info.count_pre)?;

    let last = section.symbols.len().saturating_sub(1);
    let (mut index, position) =
        number_fill(section, &mut exponent, number, last, SymbolKind::Exponent)?;
    let mut zeros = 0;
    while zeros < usize::from(position) && exponent.at(zeros)? == b'0' {
        zeros += 1;
    }
    exponent.drain(..zeros);

    let mut more = true;
    if section.kind(index) == SymbolKind::Exponent {
        let symbol = section.text(index);
        if exponent_is_negative {
            exponent.insert(0, b'-');
        } else if symbol.get(1) == Some(&b'+') {
            exponent.insert(0, b'+');
        }
        exponent.insert(0, symbol.at(0)?);
        more = index > 0;
        index = index.saturating_sub(1);
    }
    if !more {
        mantissa.clear();
    } else {
        let position = mantissa.len() as u16;
        fill_with_thousands(
            section,
            &mut mantissa,
            number,
            position,
            index,
            significant as u16,
        )?;
    }
    if negative {
        mantissa.insert(0, b'-');
    }
    mantissa.extend_from_slice(&exponent);
    Ok(mantissa)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn format(format: &str, value: f64) -> Result<String, FormatError> {
        NumberFormat::new(format)?.format(value)
    }

    #[test]
    fn one_parsed_format_formats_many_values() {
        let format = NumberFormat::new("#,##0.00;(#,##0.00);\"zero\"").unwrap();
        assert_eq!(format.format(1234.5).unwrap(), "1,234.50");
        assert_eq!(format.format(-1234.5).unwrap(), "(1,234.50)");
        assert_eq!(format.format(0.0).unwrap(), "zero");
    }

    #[test]
    fn conditions_select_the_section() {
        let format = NumberFormat::new("[<100]\"small\";[>=1000]\"big\";0").unwrap();
        assert_eq!(format.format(99.0).unwrap(), "small");
        assert_eq!(format.format(1000.0).unwrap(), "big");
        assert_eq!(format.format(500.0).unwrap(), "500");
    }

    #[test]
    fn new_fails_on_format_codes_the_scanner_cannot_read() {
        for code in [
            "[$",
            "E",
            "0E",
            "x/",
            "[>5",
            "# ?/99999999999",
            "[>99999999999:00]0",
        ] {
            assert_eq!(NumberFormat::new(code).err(), Some(FormatError), "{code}");
        }
    }

    #[test]
    fn format_fails_on_values_without_result() {
        assert_eq!(format("# ?/?", f64::NAN), Err(FormatError));
        assert_eq!(format("@", -48.5), Err(FormatError));
        assert_eq!(format("0.0555", 1.5), Err(FormatError));
        assert_eq!(format("h:mm:ss.0000", f64::NAN), Err(FormatError));
    }

    #[test]
    fn unusable_sections_show_nothing() {
        assert_eq!(format("#,##0", 1.0).unwrap(), "1");
        assert_eq!(
            format(&format!("#,##0{}", "0".repeat(100)), 1.0).unwrap(),
            ""
        );
        assert_eq!(format("0.00;[", -1.0).unwrap(), "");
        assert_eq!(format("0.00;[", 1.0).unwrap(), "1.00");
    }

    #[test]
    fn digits_of_huge_values_are_written_out() {
        let expected = format!("1{}", "0".repeat(300));
        assert_eq!(format("0", 1e300).unwrap(), expected);
        let expected = format!("17976931348623200{}.00", "0".repeat(292));
        assert_eq!(format("0.00", f64::MAX).unwrap(), expected);
    }

    #[test]
    fn blanks_after_65535_bytes_of_output_wrap_to_the_front() {
        let blanks = |format_code: &str, value| {
            let output = format(format_code, value).unwrap();
            let blanks: Vec<_> = output.match_indices(' ').map(|(index, _)| index).collect();
            (output.len(), blanks)
        };
        let literal = "x".repeat(65300);
        let days = "dddd".repeat(40);

        let date = format!("\"{literal}\"{days}_-");
        assert_eq!(blanks(&date, 45000.0), (65661, vec![124]));

        let time = format!("\"{}\"[s]{}_-s_)", "x".repeat(65450), ":s".repeat(20));
        assert_eq!(blanks(&time, 49000.0), (65670, vec![123, 133]));

        let date_time = format!("\"{literal}\"{days} h:mm_-ss_)");
        assert_eq!(blanks(&date_time, 45000.25), (65669, vec![129, 132, 65662]));
    }

    #[test]
    fn non_finite_values_format() {
        assert_eq!(format("0.00", f64::NAN).unwrap(), "N.aN");
        assert_eq!(format("0.00", f64::NEG_INFINITY).unwrap(), "-I.NF");
        assert_eq!(format("General", f64::INFINITY).unwrap(), "INF");
        assert_eq!(format("yyyy-mm-dd", f64::NAN).unwrap(), "0-01-01");
        assert_eq!(format("hh:mm:ss", f64::NAN).unwrap(), "15:30:08");
        assert_eq!(format("0%", f64::INFINITY).unwrap(), "###");
    }

    #[test]
    fn text_passes_through_as_bytes() {
        assert_eq!(format("€", 1234.567).unwrap(), "€");
        assert_eq!(format("0.0 \"日本語\"", 1.25).unwrap(), "1.3 日本語");
        assert_eq!(format("yyyy\"年\"m\"月\"", 45000.0).unwrap(), "2023年3月");
    }

    #[test]
    fn split_multi_byte_characters_are_replaced_in_strings_only() {
        let format = NumberFormat::new("_€0").unwrap();
        assert_eq!(format.format_bytes(5.0).unwrap(), b" \x82\xAC5");
        assert_eq!(format.format(5.0).unwrap(), " \u{FFFD}\u{FFFD}5");
    }
}
