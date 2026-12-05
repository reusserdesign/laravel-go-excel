package excel

import (
	"bytes"
	"context"
	"encoding/json/jsontext"
	"encoding/json/v2"
	"errors"
	"fmt"
	"reflect"

	"github.com/xuri/excelize/v2"

	"go.laravel.com/queue"
)

// jobs are the jobs queued exports and imports run as, after Laravel Excel's
// job classes.
var jobs = []any{
	QueueExport{}, AppendQueryToSheet{}, AppendDataToSheet{}, CloseSheet{}, StoreQueuedExport{},
	QueueImportJob{}, ReadChunk{}, AfterImportJob{},
}

// registry finds the types of queued exports and imports by name.
type registry struct {
	types map[string]reflect.Type
}

func newRegistry(values []any) (*registry, error) {
	r := &registry{types: map[string]reflect.Type{}}
	for _, v := range values {
		t := reflect.TypeOf(v)
		if t == nil {
			return nil, errors.New("excel: Config.Queueable holds nil: list a value of each queued export and import type")
		}
		name := typeName(t)
		if existing, ok := r.types[name]; ok && existing != t {
			return nil, fmt.Errorf("excel: Config.Queueable lists both %s and %s, which have the same name", existing, t)
		}
		r.types[name] = t
	}

	return r, nil
}

// typeName returns the name a type is queued under: its package path and
// name, as a job's.
func typeName(t reflect.Type) string {
	prefix := ""
	for t.Kind() == reflect.Pointer {
		prefix += "*"
		t = t.Elem()
	}

	return prefix + t.PkgPath() + "." + t.Name()
}

// Payload is a queued export or import: its type's name and its JSON.
type Payload struct {
	Type string         `json:"type"`
	Data jsontext.Value `json:"data"`
}

// encode returns v's payload.
func (r *registry) encode(v any) (Payload, error) {
	name := typeName(reflect.TypeOf(v))
	if _, ok := r.types[name]; !ok {
		return Payload{}, &NotQueueableError{Type: name}
	}
	data, err := json.Marshal(v)
	if err != nil {
		return Payload{}, fmt.Errorf("excel: %s couldn't be queued: %w", name, err)
	}

	return Payload{Type: name, Data: data}, nil
}

// decode returns the export or import p holds.
func (r *registry) decode(p Payload) (any, error) {
	t, ok := r.types[p.Type]
	if !ok {
		return nil, &NotQueueableError{Type: p.Type}
	}
	v := reflect.New(t)
	if err := json.Unmarshal(p.Data, v.Interface()); err != nil {
		return nil, fmt.Errorf("excel: the queued %s couldn't be read: %w", p.Type, err)
	}

	return v.Elem().Interface(), nil
}

// queueOf returns the connection and queue subject's jobs go to.
func queueOf(subject any, chain *queue.Chain) *queue.Chain {
	with, ok := subject.(Queueing)
	if !ok {
		return chain
	}
	connection, name := with.QueueOn()
	if connection != "" {
		chain = chain.OnConnection(connection)
	}
	if name != "" {
		chain = chain.OnQueue(name)
	}

	return chain
}

// Queue queues export to be written to filePath on the default disk, or the
// disk [Disk] names, by a chain of jobs: one opens the workbook, one appends
// each chunk of a FromQuery sheet (or a whole sheet of another source), one
// closes each sheet, and the last stores the file. Between jobs, the
// workbook is a temporary file (see [TemporaryFilesConfig]).
func (e *Excel) Queue(ctx context.Context, export any, filePath string, with ...Option) error {
	o := optionsOf(with)
	typ, err := e.config.detect(filePath, o.typ)
	if err != nil {
		return err
	}
	if _, ok := writers[typ]; !ok {
		return fmt.Errorf("%w: %s can't be written", ErrUnsupportedType, typ)
	}
	disk := o.diskName(ctx)
	if e.record(ctx, Call{Kind: CallQueue, Subject: export, Path: filePath, Disk: disk, Type: typ}) {
		return nil
	}
	payload, err := e.registry.encode(export)
	if err != nil {
		return err
	}
	temp := temporaryName(".xlsx")
	steps := []any{QueueExport{Export: payload, Temp: temp}}
	for i, sheet := range sheetsOf(export) {
		if from, ok := sheet.(FromQuery); ok {
			size := e.chunkSize(sheet)
			count, err := from.Query(ctx).Count(ctx)
			if err != nil {
				return err
			}
			for page := 1; (page-1)*size < count; page++ {
				steps = append(steps, AppendQueryToSheet{Export: payload, Temp: temp, Sheet: i, Page: page, ChunkSize: size})
			}
		} else {
			steps = append(steps, AppendDataToSheet{Export: payload, Temp: temp, Sheet: i})
		}
		steps = append(steps, CloseSheet{Export: payload, Temp: temp, Sheet: i})
	}
	steps = append(steps, StoreQueuedExport{Export: payload, Temp: temp, Path: filePath, Disk: disk, Type: typ})
	_, err = queueOf(export, queue.NewChain(steps...)).Dispatch(ctx)

	return err
}

// exportState is where a queued export's sheets are, between its jobs.
type exportState struct {
	Sheets []sheetState `json:"sheets"`
}

type sheetState struct {
	Name        string `json:"name"`
	Next        int    `json:"next"`
	StartColumn int    `json:"start_column"`
}

// stateName returns the name of the temporary file that holds the state of
// the export kept in temp.
func stateName(temp string) string { return temp + ".json" }

// load returns a queued export's workbook, its export, and its sheets.
func (e *Excel) load(ctx context.Context, payload Payload, temp string) (*excelize.File, any, []*Sheet, error) {
	export, err := e.registry.decode(payload)
	if err != nil {
		return nil, nil, nil, err
	}
	data, err := e.getTemporary(ctx, temp)
	if err != nil {
		return nil, nil, nil, err
	}
	stateData, err := e.getTemporary(ctx, stateName(temp))
	if err != nil {
		return nil, nil, nil, err
	}
	var state exportState
	if err := json.Unmarshal(stateData, &state); err != nil {
		return nil, nil, nil, err
	}
	f, err := excelize.OpenReader(bytes.NewReader(data))
	if err != nil {
		return nil, nil, nil, err
	}
	sheets := make([]*Sheet, len(state.Sheets))
	for i, s := range state.Sheets {
		sheets[i] = &Sheet{Workbook: f, Name: s.Name, next: s.Next, startColumn: s.StartColumn}
	}

	return f, export, sheets, nil
}

// save keeps a queued export's workbook and sheets for its next job.
func (e *Excel) save(ctx context.Context, f *excelize.File, sheets []*Sheet, temp string) error {
	buf, err := f.WriteToBuffer()
	if err != nil {
		return err
	}
	if err := e.putTemporary(ctx, temp, buf.Bytes()); err != nil {
		return err
	}
	state := exportState{Sheets: make([]sheetState, len(sheets))}
	for i, s := range sheets {
		state.Sheets[i] = sheetState{Name: s.Name, Next: s.next, StartColumn: s.startColumn}
	}
	data, err := json.Marshal(state)
	if err != nil {
		return err
	}

	return e.putTemporary(ctx, stateName(temp), data)
}

// cleanUp deletes a failed queued export's temporary files.
func cleanUp(ctx context.Context, temp string) error {
	return From(ctx).deleteTemporary(ctx, temp, stateName(temp))
}

// QueueExport is the first job of a queued export: it creates the workbook
// and its sheets, with their headings.
type QueueExport struct {
	Export Payload
	Temp   string
}

// JobName names the job.
func (QueueExport) JobName() string { return "excel.QueueExport" }

// Handle creates the workbook.
func (j QueueExport) Handle(ctx context.Context) error {
	e := From(ctx)
	export, err := e.registry.decode(j.Export)
	if err != nil {
		return err
	}
	f, err := e.open(ctx, export)
	if err != nil {
		return err
	}
	defer f.Close()
	var sheets []*Sheet
	for i, sheetExport := range sheetsOf(export) {
		sheet, err := e.addSheet(ctx, f, i, sheetExport)
		if err != nil {
			return err
		}
		if _, ok := sheetExport.(FromView); !ok {
			if err := e.writeHeadings(sheet, sheetExport); err != nil {
				return err
			}
		}
		sheets = append(sheets, sheet)
	}

	return e.save(ctx, f, sheets, j.Temp)
}

// Failed deletes the export's temporary files.
func (j QueueExport) Failed(ctx context.Context, _ error) error { return cleanUp(ctx, j.Temp) }

// AppendQueryToSheet appends a page of a FromQuery sheet's rows.
type AppendQueryToSheet struct {
	Export    Payload
	Temp      string
	Sheet     int
	Page      int
	ChunkSize int
}

// JobName names the job.
func (AppendQueryToSheet) JobName() string { return "excel.AppendQueryToSheet" }

// Handle appends the page.
func (j AppendQueryToSheet) Handle(ctx context.Context) error {
	return withSheet(ctx, j.Export, j.Temp, j.Sheet, func(e *Excel, sheet *Sheet, export any) error {
		from, ok := export.(FromQuery)
		if !ok {
			return ErrNoSource
		}
		items, err := from.Query(ctx).Page(ctx, (j.Page-1)*j.ChunkSize, j.ChunkSize)
		if err != nil {
			return err
		}
		strict := e.strict(export)
		for _, item := range items {
			rows, err := mapItem(ctx, export, item)
			if err != nil {
				return err
			}
			if err := sheet.append(rows, strict); err != nil {
				return err
			}
		}

		return nil
	})
}

// Failed deletes the export's temporary files.
func (j AppendQueryToSheet) Failed(ctx context.Context, _ error) error {
	return cleanUp(ctx, j.Temp)
}

// AppendDataToSheet appends every row of a sheet whose source isn't a query:
// a collection, array, iterator or view.
type AppendDataToSheet struct {
	Export Payload
	Temp   string
	Sheet  int
}

// JobName names the job.
func (AppendDataToSheet) JobName() string { return "excel.AppendDataToSheet" }

// Handle appends the rows.
func (j AppendDataToSheet) Handle(ctx context.Context) error {
	return withSheet(ctx, j.Export, j.Temp, j.Sheet, func(e *Excel, sheet *Sheet, export any) error {
		if _, ok := export.(FromView); ok {
			return e.fill(ctx, sheet, export)
		}

		return e.fillRows(ctx, sheet, export)
	})
}

// Failed deletes the export's temporary files.
func (j AppendDataToSheet) Failed(ctx context.Context, _ error) error {
	return cleanUp(ctx, j.Temp)
}

// CloseSheet formats, sizes and styles a sheet, and raises AfterSheet.
type CloseSheet struct {
	Export Payload
	Temp   string
	Sheet  int
}

// JobName names the job.
func (CloseSheet) JobName() string { return "excel.CloseSheet" }

// Handle closes the sheet.
func (j CloseSheet) Handle(ctx context.Context) error {
	return withSheet(ctx, j.Export, j.Temp, j.Sheet, func(e *Excel, sheet *Sheet, export any) error {
		return e.close(ctx, sheet, export)
	})
}

// Failed deletes the export's temporary files.
func (j CloseSheet) Failed(ctx context.Context, _ error) error { return cleanUp(ctx, j.Temp) }

// withSheet loads a queued export, changes the sheet at index with change,
// and saves it.
func withSheet(ctx context.Context, payload Payload, temp string, index int, change func(e *Excel, sheet *Sheet, export any) error) error {
	e := From(ctx)
	f, export, sheets, err := e.load(ctx, payload, temp)
	if err != nil {
		return err
	}
	defer f.Close()
	exports := sheetsOf(export)
	if index >= len(exports) || index >= len(sheets) {
		return fmt.Errorf("excel: the queued export has no sheet %d", index)
	}
	if err := change(e, sheets[index], exports[index]); err != nil {
		return err
	}

	return e.save(ctx, f, sheets, temp)
}

// StoreQueuedExport writes a queued export's workbook as its type to its
// disk, and deletes the temporary files.
type StoreQueuedExport struct {
	Export Payload
	Temp   string
	Path   string
	Disk   string
	Type   Type
}

// JobName names the job.
func (StoreQueuedExport) JobName() string { return "excel.StoreQueuedExport" }

// Handle stores the file.
func (j StoreQueuedExport) Handle(ctx context.Context) error {
	e := From(ctx)
	f, export, _, err := e.load(ctx, j.Export, j.Temp)
	if err != nil {
		return err
	}
	defer f.Close()
	contents, err := e.output(ctx, export, f, j.Type)
	if err != nil {
		return err
	}
	if err := diskOf(ctx, j.Disk).Put(ctx, j.Path, contents); err != nil {
		return err
	}

	return e.deleteTemporary(ctx, j.Temp, stateName(j.Temp))
}

// Failed deletes the export's temporary files.
func (j StoreQueuedExport) Failed(ctx context.Context, _ error) error {
	return cleanUp(ctx, j.Temp)
}

// QueueImport queues the import of file into imp, which must implement
// [WithChunkReading]: the file is kept as a temporary file, a job reads each
// chunk of each sheet, and a last job raises AfterImport and deletes it.
func (e *Excel) QueueImport(ctx context.Context, imp any, file any, with ...Option) error {
	if _, ok := imp.(WithChunkReading); !ok {
		return ErrQueueWithoutChunks
	}
	src, err := e.source(ctx, file, optionsOf(with))
	if err != nil {
		return err
	}
	if e.record(ctx, Call{Kind: CallQueueImport, Subject: imp, Path: src.path, Disk: src.disk, Type: src.typ}) {
		return nil
	}
	payload, err := e.registry.encode(imp)
	if err != nil {
		return err
	}
	if err := src.load(ctx); err != nil {
		return err
	}
	b, err := e.openBook(src.data, src.typ, imp)
	if err != nil {
		return err
	}
	defer b.close()
	listeners := e.listenersOf(imp)
	if err := raise(ctx, listeners, func(l Events) func(context.Context, *BeforeImport) error { return l.BeforeImport }, &BeforeImport{Import: imp, Sheets: b.names()}); err != nil {
		return err
	}
	targets, err := e.targets(ctx, imp, b.names(), false)
	if err != nil {
		return err
	}
	temp := temporaryName("." + string(src.typ))
	steps := []any{QueueImportJob{Import: payload}}
	for _, target := range targets {
		l, err := e.layoutOf(target.imp)
		if err != nil {
			return err
		}
		total := 0
		for _, err := range b.rows(target.index) {
			if err != nil {
				return err
			}
			total++
		}
		if l.limit > 0 {
			total = min(total, l.startRow+l.limit-1)
		}
		size := chunkOf(target.imp, imp)
		for first := l.startRow; first <= total; first += size {
			steps = append(steps, ReadChunk{Import: payload, Temp: temp, Type: src.typ, Sheet: target.index, Entry: target.entry, First: first, Last: min(first+size-1, total)})
		}
	}
	steps = append(steps, AfterImportJob{Import: payload, Temp: temp})
	if err := e.putTemporary(ctx, temp, src.data); err != nil {
		return err
	}
	if _, err := queueOf(imp, queue.NewChain(steps...)).Dispatch(ctx); err != nil {
		return errors.Join(err, e.deleteTemporary(ctx, temp))
	}

	return nil
}

// chunkOf returns the chunk size of a sheet's import, or else of the import
// it belongs to.
func chunkOf(sheetImp, imp any) int {
	for _, candidate := range []any{sheetImp, imp} {
		if with, ok := candidate.(WithChunkReading); ok && with.ChunkSize() > 0 {
			return with.ChunkSize()
		}
	}

	return 1000
}

// QueueImportJob is the first job of a queued import, Laravel Excel's
// QueueImport. It does nothing.
type QueueImportJob struct {
	Import Payload
}

// JobName names the job.
func (QueueImportJob) JobName() string { return "excel.QueueImport" }

// Handle does nothing.
func (QueueImportJob) Handle(context.Context) error { return nil }

// ReadChunk imports the rows First through Last of a sheet of a queued
// import.
type ReadChunk struct {
	Import Payload
	Temp   string
	Type   Type
	Sheet  int
	// Entry is the position of the sheet's import in the import's
	// WithMultipleSheets list, or -1.
	Entry int
	First int
	Last  int
}

// JobName names the job.
func (ReadChunk) JobName() string { return "excel.ReadChunk" }

// Handle imports the chunk.
func (j ReadChunk) Handle(ctx context.Context) error {
	e := From(ctx)
	imp, err := e.registry.decode(j.Import)
	if err != nil {
		return err
	}
	sheetImp := imp
	if j.Entry >= 0 {
		multiple, ok := imp.(WithMultipleSheets)
		if !ok || j.Entry >= len(multiple.Sheets()) {
			return fmt.Errorf("excel: the queued import has no sheet import %d", j.Entry)
		}
		sheetImp = multiple.Sheets()[j.Entry]
		if named, ok := sheetImp.(namedSheet); ok {
			sheetImp = named.imp
		}
	}
	data, err := e.getTemporary(ctx, j.Temp)
	if err != nil {
		return err
	}
	b, err := e.openBook(data, j.Type, imp)
	if err != nil {
		return err
	}
	defer b.close()
	if j.Sheet >= len(b.names()) {
		return &UnknownSheetError{Sheet: fmt.Sprint(j.Sheet)}
	}
	return e.importSheet(ctx, sheetImp, b.rows(j.Sheet), window{first: j.First, last: j.Last})
}

// Failed raises ImportFailed and deletes the import's temporary file.
func (j ReadChunk) Failed(ctx context.Context, err error) error {
	e := From(ctx)
	var heard error
	if imp, decodeErr := e.registry.decode(j.Import); decodeErr == nil {
		event := &ImportFailed{Import: imp, Err: err}
		heard = raise(ctx, e.listenersOf(imp), func(l Events) func(context.Context, *ImportFailed) error { return l.ImportFailed }, event)
	}

	return errors.Join(heard, e.deleteTemporary(ctx, j.Temp))
}

// AfterImportJob is the last job of a queued import: it raises AfterImport
// and deletes the temporary file.
type AfterImportJob struct {
	Import Payload
	Temp   string
}

// JobName names the job.
func (AfterImportJob) JobName() string { return "excel.AfterImportJob" }

// Handle finishes the import.
func (j AfterImportJob) Handle(ctx context.Context) error {
	e := From(ctx)
	imp, err := e.registry.decode(j.Import)
	if err != nil {
		return err
	}
	if err := raise(ctx, e.listenersOf(imp), func(l Events) func(context.Context, *AfterImport) error { return l.AfterImport }, &AfterImport{Import: imp}); err != nil {
		return err
	}

	return e.deleteTemporary(ctx, j.Temp)
}
