package excel

import (
	"context"
	"iter"
)

// The concerns are Laravel Excel's interfaces, as small Go interfaces. An
// export or import is any value, and what it implements says what it does,
// as PHP's instanceof checks do. Concerns that PHP declares without methods
// are a method that returns a bool, so they may also be turned off.

// FromCollection is an export whose rows come from Collection. Each item is a
// row: a []any, or a struct, map or other value that [WithMapping] maps or
// that becomes a row as described at [Cells].
type FromCollection interface {
	Collection(ctx context.Context) ([]any, error)
}

// FromArray is an export whose rows are Array's.
type FromArray interface {
	Array(ctx context.Context) ([][]any, error)
}

// FromIterator is an export whose rows come from an iterator, such as a
// generator that reads a file, as FromIterator and FromGenerator do.
type FromIterator interface {
	Iterator(ctx context.Context) iter.Seq2[any, error]
}

// FromQuery is an export whose rows come from a database query, read in
// chunks. Build the [Query] with [QueryModels] or [QueryTable].
type FromQuery interface {
	Query(ctx context.Context) Query
}

// FromView is an export whose sheet is the first HTML table of a rendered
// view, with its th and td cells, colspan and rowspan.
type FromView interface {
	View(ctx context.Context) (name string, data any)
}

// WithHeadings writes headings above the rows. Headings returns one row,
// or several when each item is a []any.
type WithHeadings interface {
	Headings() []any
}

// WithMapping maps each item of the source to a row, or to several rows when
// each item it returns is a []any.
type WithMapping interface {
	Map(ctx context.Context, item any) ([]any, error)
}

// WithColumnFormatting sets the number format of columns or ranges, such as
// "B" or "C2:C10", to formats such as [FormatDateYYYYMMDD].
type WithColumnFormatting interface {
	ColumnFormats() map[string]string
}

// WithColumnWidths sets the width of columns, by letter.
type WithColumnWidths interface {
	ColumnWidths() map[string]float64
}

// WithStyles styles a sheet once it's filled. Styles returns styles by a row
// number ("1"), a column ("B"), a cell ("B2") or a range ("A1:C3"); each is
// merged into the styles the cells already have. It may also change the
// sheet itself.
type WithStyles interface {
	Styles(sheet *Sheet) (map[string]Style, error)
}

// WithTitle names the sheet.
type WithTitle interface {
	Title() string
}

// WithMultipleSheets is an export or import of several sheets. For an
// export, each item is a sheet's export. For an import, each item imports
// the sheet at its index, or the sheet a [Named] item names.
type WithMultipleSheets interface {
	Sheets() []any
}

// ShouldAutoSize sizes each column to its widest value.
type ShouldAutoSize interface {
	ShouldAutoSize() bool
}

// WithCustomStartCell writes the sheet from a cell other than A1. It
// applies to FromCollection, FromArray, FromIterator and FromQuery sheets.
type WithCustomStartCell interface {
	StartCell() string
}

// WithFreezePane freezes the rows above and the columns left of a cell, such
// as "A2" for the heading row.
type WithFreezePane interface {
	FreezePane() string
}

// WithTabColor colors the sheet's tab, as an RGB hex color such as "1F4E78".
type WithTabColor interface {
	TabColor() string
}

// WithProperties sets the workbook's document properties, over the defaults
// in [ExportsConfig.Properties].
type WithProperties interface {
	Properties() Properties
}

// WithCustomCsvSettings changes the CSV settings of one export or import.
type WithCustomCsvSettings interface {
	CsvSettings() CSVSettings
}

// WithCustomChunkSize changes how many rows each job of a queued FromQuery
// export appends.
type WithCustomChunkSize interface {
	ChunkSize() int
}

// WithEvents registers listeners for an export's or import's events.
type WithEvents interface {
	RegisterEvents() Events
}

// ShouldQueue queues an export, so [Store] queues it as [Queue] does, or
// queues an import, which must also implement [WithChunkReading], so
// [Import] reads it in jobs. Its type must be listed in [Config.Queueable],
// and survive a trip through JSON.
type ShouldQueue interface {
	ShouldQueue() bool
}

// Queueing chooses the queue connection and queue of a queued export's or
// import's jobs. Empty strings mean the defaults.
type Queueing interface {
	QueueOn() (connection, queue string)
}

// ToModel is an import that turns each row into models, which are created
// one at a time, or inserted in batches with [WithBatchInserts]. Return
// [ModelsOf] with the models, or nil to skip the row.
type ToModel interface {
	Model(ctx context.Context, row Row) (Models, error)
}

// ToCollection is an import that receives every row of a sheet at once, or
// each chunk's rows with [WithChunkReading].
type ToCollection interface {
	Collection(ctx context.Context, rows []Row) error
}

// ToArray is an import that receives every row of a sheet at once, as
// [ToCollection] does.
type ToArray interface {
	Array(ctx context.Context, rows []Row) error
}

// OnEachRow is an import that handles each row as it is read.
type OnEachRow interface {
	OnRow(ctx context.Context, row Row) error
}

// WithHeadingRow keys each row by the headings in the sheet's row HeadingRow
// (usually 1), formatted by [ImportsConfig.HeadingRowFormatter]. The rows
// start below it.
type WithHeadingRow interface {
	HeadingRow() int
}

// WithStartRow starts reading at a row other than the first.
type WithStartRow interface {
	StartRow() int
}

// WithLimit reads at most Limit rows.
type WithLimit interface {
	Limit() int
}

// WithColumnLimit reads the columns up to EndColumn, such as "D".
type WithColumnLimit interface {
	EndColumn() string
}

// WithValidation validates each row before it's imported. ValidationTarget
// returns a pointer to a struct, such as &UserRow{}: each row fills a new one
// by its json tags, which is validated with its Rules method, as
// validation.Validate checks it. A row that fails stops the import with a
// [*ValidationError], unless the import implements [SkipsOnFailure].
type WithValidation interface {
	ValidationTarget() any
}

// PrepareForValidation changes a row before it is validated.
type PrepareForValidation interface {
	PrepareForValidation(row Row) Row
}

// WithBatchInserts inserts the models of [ToModel] in batches of BatchSize,
// with one query each, rather than creating them one at a time. Batches
// don't run model hooks or events.
type WithBatchInserts interface {
	BatchSize() int
}

// WithUpserts upserts the models of [ToModel] with [WithBatchInserts],
// matching existing rows on the UniqueBy columns.
type WithUpserts interface {
	UniqueBy() []string
}

// WithUpsertColumns limits which columns an upsert updates.
type WithUpsertColumns interface {
	UpsertColumns() []string
}

// WithChunkReading reads the file ChunkSize rows at a time: each chunk is
// handled in its own transaction, and a queued import reads each chunk in its
// own job.
type WithChunkReading interface {
	ChunkSize() int
}

// SkipsOnError keeps importing when a row's model can't be saved or its
// handler fails, handing the error to OnError.
type SkipsOnError interface {
	OnError(ctx context.Context, err error)
}

// SkipsOnFailure keeps importing when rows fail validation, handing their
// failures to OnFailure and skipping them.
type SkipsOnFailure interface {
	OnFailure(ctx context.Context, failures ...Failure)
}

// SkipsEmptyRows skips rows whose cells are all empty.
type SkipsEmptyRows interface {
	SkipsEmptyRows() bool
}

// SkipsUnknownSheets is a [WithMultipleSheets] import that skips the sheets
// it names that the file doesn't have, rather than failing. OnUnknownSheet
// hears of each.
type SkipsUnknownSheets interface {
	OnUnknownSheet(ctx context.Context, sheet string)
}

// Named selects a sheet of a [WithMultipleSheets] import by its name.
func Named(sheet string, imp any) any {
	return namedSheet{name: sheet, imp: imp}
}

// namedSheet is an import of the sheet named name.
type namedSheet struct {
	name string
	imp  any
}

// WithStrictNullComparison writes zero values, false and empty strings to
// their cells. Without it, they are left empty, as PHP's loose comparison
// with null leaves them, unless [ExportsConfig.StrictNullComparison] is set.
type WithStrictNullComparison interface {
	StrictNullComparison() bool
}
