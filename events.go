package excel

import (
	"context"
	"errors"

	"github.com/xuri/excelize/v2"
)

// Events are listeners of an export's or import's events, after Laravel
// Excel's event classes. A nil listener is skipped, and a listener's error
// stops the export or import.
type Events struct {
	// BeforeExport runs when the workbook is created, before any sheet.
	BeforeExport func(ctx context.Context, e *BeforeExport) error
	// BeforeWriting runs when every sheet is filled, before the file is
	// written.
	BeforeWriting func(ctx context.Context, e *BeforeWriting) error
	// BeforeSheet runs when a sheet is created, before its rows.
	BeforeSheet func(ctx context.Context, e *BeforeSheet) error
	// AfterSheet runs when a sheet is filled, formatted and styled.
	AfterSheet func(ctx context.Context, e *AfterSheet) error

	// BeforeImport runs when the file is opened.
	BeforeImport func(ctx context.Context, e *BeforeImport) error
	// AfterImport runs when every sheet is imported.
	AfterImport func(ctx context.Context, e *AfterImport) error
	// AfterChunk runs when each chunk of a [WithChunkReading] import is
	// handled.
	AfterChunk func(ctx context.Context, e *AfterChunk) error
	// AfterBatch runs when each batch of a [WithBatchInserts] import is
	// inserted.
	AfterBatch func(ctx context.Context, e *AfterBatch) error
	// ImportFailed runs when an import fails, with its error.
	ImportFailed func(ctx context.Context, e *ImportFailed) error
}

// BeforeExport is raised when an export's workbook is created.
type BeforeExport struct {
	// Export is the export.
	Export any
	// Workbook is the workbook being written.
	Workbook *excelize.File
}

// BeforeWriting is raised when an export's workbook is about to be written.
type BeforeWriting struct {
	Export   any
	Workbook *excelize.File
}

// BeforeSheet is raised when a sheet is created.
type BeforeSheet struct {
	// Export is the sheet's export.
	Export any
	Sheet  *Sheet
}

// AfterSheet is raised when a sheet is filled.
type AfterSheet struct {
	Export any
	Sheet  *Sheet
}

// BeforeImport is raised when an import's file is opened.
type BeforeImport struct {
	// Import is the import.
	Import any
	// Sheets are the names of the file's sheets.
	Sheets []string
}

// AfterImport is raised when an import is done.
type AfterImport struct {
	Import any
}

// AfterChunk is raised when a chunk of rows is handled.
type AfterChunk struct {
	Import any
	// StartRow is the number of the chunk's first row.
	StartRow int
}

// AfterBatch is raised when a batch of models is inserted.
type AfterBatch struct {
	Import any
	// BatchSize is how many models the batch held.
	BatchSize int
	// StartRow is the number of the batch's first row.
	StartRow int
}

// ImportFailed is raised when an import fails.
type ImportFailed struct {
	Import any
	Err    error
}

// listenersOf returns the listeners that run for subject: its own, then the
// application's.
func (e *Excel) listenersOf(subject any) []Events {
	var all []Events
	if with, ok := subject.(WithEvents); ok {
		all = append(all, with.RegisterEvents())
	}

	return append(all, e.config.Events)
}

// raise calls the listener pick returns of each of listeners with event,
// stopping at the first error.
func raise[E any](ctx context.Context, listeners []Events, pick func(Events) func(context.Context, *E) error, event *E) error {
	for _, l := range listeners {
		if fn := pick(l); fn != nil {
			if err := fn(ctx, event); err != nil {
				return err
			}
		}
	}

	return nil
}

// raiseFailed tells listeners an import failed, and returns err with any
// error a listener returned.
func raiseFailed(ctx context.Context, listeners []Events, imp any, err error) error {
	failed := raise(ctx, listeners, func(e Events) func(context.Context, *ImportFailed) error { return e.ImportFailed }, &ImportFailed{Import: imp, Err: err})

	return errors.Join(err, failed)
}
