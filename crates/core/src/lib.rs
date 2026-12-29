//! The DuckDB Excel extension: `text`, `excel_text`, `read_xlsx` and `COPY ... (FORMAT xlsx)`.

use duckdb_neo::{Result, connection::FunctionRegistrar};

pub mod duckdb_compat;
mod error;
pub mod file;
mod text;
pub mod xlsx;

#[cfg(test)]
mod test_support;

/// Registers everything the extension provides through `link`, an `Extension` or a `Connection`.
pub fn register<C: FunctionRegistrar>(link: &C) -> Result<()> {
    text::text_function(link, "text")?.register(link)?;
    text::text_function(link, "excel_text")?.register(link)?;
    xlsx::read::table_function().register(link)?;
    xlsx::replacement::replacement_scan().register(link)?;
    xlsx::copy::copy_function().register_to_and_from(link, xlsx::scan::data_source())
}
