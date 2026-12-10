//! Turns the values of a chunk into the text of their cells.
//!
//! DuckDB casts every value to text. Booleans become integers first, and dates, times and timestamps the
//! serial numbers spreadsheets count time in, from the day the workbook counts from.

use duckdb_neo::{
    DuckDBType, Result,
    connection::Context,
    data_chunk::DataChunk,
    logical_type::{LogicalType, LogicalTypeID},
    types::{DateValue, TimeValue, TimestampValue, Varchar},
    vector::{NativeElement, Unknown, Vector, VectorReader},
};

use crate::{
    error::{internal, reraise},
    xlsx::{
        serial::{DateSystem, epoch_days_to_serial, epoch_micros_to_serial, time_micros_to_serial},
        write::sheet::CellKind,
    },
};

/// How the values of a column become text; the numbers are the scratch vectors the conversion goes through.
///
/// For most types the cast to text is all it takes. A time with a zone offset is cast to a time, which drops
/// the offset, and a timestamp of another precision or with a time zone to a plain timestamp.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Conversion {
    Cast,
    Boolean { integer: usize },
    Date { serial: usize },
    Time { serial: usize },
    ZonedTime { time: usize, serial: usize },
    Timestamp { serial: usize },
    OtherTimestamp { timestamp: usize, serial: usize },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ScratchType {
    Integer,
    Time,
    Timestamp,
    Serial,
}

impl ScratchType {
    fn logical_type(self, context: &Context) -> Result<LogicalType> {
        match self {
            ScratchType::Integer => i32::logical_type(context),
            ScratchType::Time => TimeValue::logical_type(context),
            ScratchType::Timestamp => TimestampValue::logical_type(context),
            ScratchType::Serial => f64::logical_type(context),
        }
    }
}

/// The conversions of the columns of a sheet, decided when the statement is bound.
#[derive(Debug, Default)]
pub struct ConversionPlan {
    conversions: Vec<Conversion>,
    scratch: Vec<ScratchType>,
}

impl ConversionPlan {
    /// Adds a column of the type `type_id` and returns the kind of cell its values are written as.
    pub fn add_column(&mut self, type_id: LogicalTypeID) -> CellKind {
        use LogicalTypeID as Id;
        let mut scratch = |scratch_type: ScratchType| {
            self.scratch.push(scratch_type);
            self.scratch.len() - 1
        };
        let (conversion, kind) = match type_id {
            Id::Boolean => {
                let integer = scratch(ScratchType::Integer);
                (Conversion::Boolean { integer }, CellKind::Boolean)
            }
            Id::Date => {
                let serial = scratch(ScratchType::Serial);
                (Conversion::Date { serial }, CellKind::Date)
            }
            Id::Time => {
                let serial = scratch(ScratchType::Serial);
                (Conversion::Time { serial }, CellKind::Time)
            }
            Id::TimeTz => {
                let time = scratch(ScratchType::Time);
                let serial = scratch(ScratchType::Serial);
                (Conversion::ZonedTime { time, serial }, CellKind::Time)
            }
            Id::Timestamp => {
                let serial = scratch(ScratchType::Serial);
                (Conversion::Timestamp { serial }, CellKind::Timestamp)
            }
            Id::TimestampTz | Id::TimestampMs | Id::TimestampNs | Id::TimestampSec => {
                let timestamp = scratch(ScratchType::Timestamp);
                let serial = scratch(ScratchType::Serial);
                let kind = if type_id == Id::TimestampSec {
                    CellKind::TimestampSeconds
                } else {
                    CellKind::Timestamp
                };
                (Conversion::OtherTimestamp { timestamp, serial }, kind)
            }
            Id::TinyInt
            | Id::SmallInt
            | Id::Integer
            | Id::BigInt
            | Id::HugeInt
            | Id::UTinyInt
            | Id::USmallInt
            | Id::UInteger
            | Id::UBigInt
            | Id::UHugeInt
            | Id::Float
            | Id::Double
            | Id::Decimal => (Conversion::Cast, CellKind::Number),
            _ => (Conversion::Cast, CellKind::Text),
        };
        self.conversions.push(conversion);
        kind
    }

    pub fn column_count(&self) -> usize {
        self.conversions.len()
    }
}

/// Converts the chunks written to one workbook, which must have a column at least, following the plan it was
/// made for. Every vector it casts into is written once for a chunk and read only after that, and all of them
/// are reset before the next chunk.
#[derive(Debug)]
pub struct TextConverter {
    date_system: DateSystem,
    texts: DataChunk<'static>,
    scratch: Option<DataChunk<'static>>,
}

impl TextConverter {
    /// A converter whose serial numbers count from where the workbook they are written to counts from.
    pub fn new(
        context: &Context,
        plan: &ConversionPlan,
        date_system: DateSystem,
    ) -> Result<TextConverter> {
        let text = String::logical_type(context)?;
        let texts = DataChunk::create(context, vec![text; plan.conversions.len()], true)?;
        let scratch_types = plan
            .scratch
            .iter()
            .map(|scratch_type| scratch_type.logical_type(context))
            .collect::<Result<Vec<LogicalType>>>()?;
        let scratch = if scratch_types.is_empty() {
            None
        } else {
            Some(DataChunk::create(context, scratch_types, true)?)
        };
        Ok(TextConverter {
            date_system,
            texts,
            scratch,
        })
    }

    /// Converts the columns of `chunk`; [`Self::texts`] has the result until the next chunk is converted.
    pub fn convert(
        &mut self,
        context: &Context,
        plan: &ConversionPlan,
        chunk: &DataChunk<'_>,
    ) -> Result<()> {
        self.texts.clear()?;
        if let Some(scratch) = self.scratch.as_mut() {
            scratch.clear()?;
        }
        for (column, conversion) in plan.conversions.iter().enumerate() {
            let source = chunk.get_vector_at::<Unknown>(column)?;
            let Some(last) = self.fill_scratch(context, source, *conversion)? else {
                cast(context, source, self.texts.get_vector_at_mut(column)?)?;
                continue;
            };
            let text = self.texts.get_vector_at_mut(column)?;
            let Some(scratch) = self.scratch.as_ref() else {
                return Err(no_scratch());
            };
            cast(context, scratch.get_vector_at::<Unknown>(last)?, text)?;
        }
        Ok(())
    }

    /// The text of the cells of the chunk converted last, a reader for each column.
    pub fn texts(&self) -> Result<Vec<VectorReader<'_, Varchar>>> {
        (0..self.texts.col_count())
            .map(|column| self.texts.get_vector_at::<Varchar>(column)?.reader())
            .collect()
    }

    fn fill_scratch(
        &mut self,
        context: &Context,
        source: &Vector<'_, Unknown>,
        conversion: Conversion,
    ) -> Result<Option<usize>> {
        let system = self.date_system;
        let last = match conversion {
            Conversion::Cast => return Ok(None),
            Conversion::Boolean { integer } => {
                self.cast_to_scratch(context, source, integer)?;
                integer
            }
            Conversion::Date { serial } => {
                let dates = source.cast_ref::<DateValue>()?.reader()?;
                let serials = self.scratch()?.get_vector_at_mut(serial)?;
                write_serials(serials, date_serials(&dates, system))?;
                serial
            }
            Conversion::Time { serial } => {
                let times = source.cast_ref::<TimeValue>()?.reader()?;
                let serials = self.scratch()?.get_vector_at_mut(serial)?;
                write_serials(serials, time_serials(&times))?;
                serial
            }
            Conversion::ZonedTime { time, serial } => {
                self.cast_to_scratch(context, source, time)?;
                let [times, serials] = self.scratch()?.get_vector_array_mut([time, serial])?;
                let times = times.cast::<TimeValue>()?;
                let times = times.reader()?;
                write_serials(serials.cast()?, time_serials(&times))?;
                serial
            }
            Conversion::Timestamp { serial } => {
                let timestamps = source.cast_ref::<TimestampValue>()?.reader()?;
                let serials = self.scratch()?.get_vector_at_mut(serial)?;
                write_serials(serials, timestamp_serials(&timestamps, system))?;
                serial
            }
            Conversion::OtherTimestamp { timestamp, serial } => {
                self.cast_to_scratch(context, source, timestamp)?;
                let [timestamps, serials] =
                    self.scratch()?.get_vector_array_mut([timestamp, serial])?;
                let timestamps = timestamps.cast::<TimestampValue>()?;
                let timestamps = timestamps.reader()?;
                write_serials(serials.cast()?, timestamp_serials(&timestamps, system))?;
                serial
            }
        };
        Ok(Some(last))
    }

    fn cast_to_scratch(
        &mut self,
        context: &Context,
        source: &Vector<'_, Unknown>,
        index: usize,
    ) -> Result<()> {
        cast(context, source, self.scratch()?.get_vector_at_mut(index)?)
    }

    fn scratch(&mut self) -> Result<&mut DataChunk<'static>> {
        self.scratch.as_mut().ok_or_else(no_scratch)
    }
}

fn no_scratch() -> duckdb_neo::Error {
    internal("COPY TO xlsx: a conversion has no scratch vector")
}

fn cast<T: NativeElement>(
    context: &Context,
    source: &Vector<'_, T>,
    target: Vector<'_, Unknown>,
) -> Result<()> {
    // SAFETY: the source is a vector of the chunk being converted, which nothing writes to, or a scratch vector
    // that was filled before; the target is read once the cast is done and not written until both are reset.
    unsafe { target.cast_rows(source, context) }.map_err(reraise)
}

fn date_serials(
    dates: &VectorReader<'_, DateValue>,
    system: DateSystem,
) -> impl ExactSizeIterator<Item = Option<f64>> {
    dates
        .iter()
        .map(move |date| date.map(|date| epoch_days_to_serial(date.0, system)))
}

fn time_serials(times: &VectorReader<'_, TimeValue>) -> impl ExactSizeIterator<Item = Option<f64>> {
    times
        .iter()
        .map(|time| time.map(|time| time_micros_to_serial(time.0)))
}

fn timestamp_serials(
    timestamps: &VectorReader<'_, TimestampValue>,
    system: DateSystem,
) -> impl ExactSizeIterator<Item = Option<f64>> {
    timestamps.iter().map(move |timestamp| {
        timestamp.map(|timestamp| epoch_micros_to_serial(timestamp.0, system))
    })
}

fn write_serials(
    mut serials: Vector<'_, f64>,
    serials_of_rows: impl ExactSizeIterator<Item = Option<f64>>,
) -> Result<()> {
    serials.set_size(serials_of_rows.len())?;
    let mut writer = serials.writer()?;
    for (row, serial) in serials_of_rows.enumerate() {
        writer.set_option(row, serial.as_ref())?;
    }
    Ok(())
}
