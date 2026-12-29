//! `text(number, format)` and its alias `excel_text`: a number as Excel's `TEXT` function shows it.

use duckdb_neo::{
    DuckDBType, Result,
    connection::{Context, HasFactory},
    data_chunk::VectorCollection,
    scalar::{MicroScalar, ScalarCallbacks, ScalarFunctionBuilder},
    signature::{FunctionParameter, FunctionParameterKind, SignatureBuilder},
    types::Varchar,
    vector::{StorageKind, Vector},
};
use excel_numformat::{FormatError, NumberFormat};

use crate::error::invalid_input;

/// The scalar function under `name`, `text` or `excel_text`: formats a DOUBLE with an Excel number format, NULL
/// when either argument is NULL. A format the formatter cannot process is an error.
pub fn text_function<C: HasFactory + ?Sized>(
    link: &C,
    name: &str,
) -> Result<ScalarFunctionBuilder<impl ScalarCallbacks>> {
    let signature = SignatureBuilder::new()
        .param(FunctionParameter::new::<f64>("col0").kind(FunctionParameterKind::PositionalOnly))
        .param(FunctionParameter::new::<String>("col1").kind(FunctionParameterKind::PositionalOnly))
        .return_type(String::logical_type(link)?);
    Ok(MicroScalar::with_signature::<String, _>(
        name,
        signature,
        format_numbers,
    ))
}

fn format_numbers(
    _context: &Context,
    vectors: &mut VectorCollection,
    mut output: Vector<'_, String>,
) -> Result<()> {
    let [mut numbers, mut formats] = vectors.get_vector_array_mut([0, 1])?;

    for vector in [&mut numbers, &mut formats] {
        if vector.storage_kind() == StorageKind::Other {
            vector.flatten()?;
        }
    }

    let numbers = numbers.cast::<f64>()?;
    // Read as bytes: their UTF-8 is checked once for each format parsed rather than on every row.
    let formats = formats.cast::<Varchar>()?;
    let (numbers, formats) = (numbers.reader()?, formats.reader()?);
    let mut writer = output.writer()?;
    let mut parsed: Option<(&[u8], NumberFormat)> = None;
    for (row, values) in numbers.iter().zip(formats.iter()).enumerate() {
        let (Some(number), Some(code)) = values else {
            writer.set_null(row)?;
            continue;
        };
        let format = match &parsed {
            Some((parsed_code, format)) if *parsed_code == code => format,
            _ => {
                let text =
                    std::str::from_utf8(code).map_err(|error| invalid_input(error.to_string()))?;
                let format = NumberFormat::new(text).map_err(unexpected_result)?;
                &parsed.insert((code, format)).1
            }
        };
        writer.set(row, &format.format(*number).map_err(unexpected_result)?)?;
    }
    Ok(())
}

fn unexpected_result(error: FormatError) -> duckdb_neo::Error {
    invalid_input(error.to_string())
}
