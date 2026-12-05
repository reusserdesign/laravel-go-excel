package excel

import (
	"bytes"
	"context"
	"fmt"
	"io"
	"iter"
	"os"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"go.laravel.com/db"
	"go.laravel.com/web"
)

// source is a file to import.
type source struct {
	path string
	disk string
	typ  Type
	data []byte
	// read reads the file into data.
	read func(ctx context.Context) ([]byte, error)
}

// load reads the file, once.
func (s *source) load(ctx context.Context) error {
	if s.data != nil {
		return nil
	}
	data, err := s.read(ctx)
	if err != nil {
		return err
	}
	s.data = data

	return nil
}

// source locates file, a path or a *web.Upload, without reading it.
func (e *Excel) source(ctx context.Context, file any, o options) (*source, error) {
	switch file := file.(type) {
	case string:
		typ, err := e.config.detect(file, o.typ)
		if err != nil {
			return nil, err
		}
		if o.disk == "" {
			if info, err := os.Stat(file); err == nil && !info.IsDir() {
				return &source{path: file, typ: typ, read: func(context.Context) ([]byte, error) { return os.ReadFile(file) }}, nil
			}
		}
		disk := o.diskName(ctx)
		read := func(ctx context.Context) ([]byte, error) { return diskOf(ctx, disk).Get(ctx, file) }

		return &source{path: file, disk: disk, typ: typ, read: read}, nil
	case *web.Upload:
		typ, err := e.config.detect(file.Name, o.typ)
		if err != nil {
			return nil, err
		}
		read := func(context.Context) ([]byte, error) {
			opened, err := file.Open()
			if err != nil {
				return nil, err
			}
			defer opened.Close()

			return io.ReadAll(opened)
		}

		return &source{path: file.Name, typ: typ, read: read}, nil
	}

	return nil, fmt.Errorf("excel: can't import a %T: pass a path or a *web.Upload", file)
}

// book is an opened file's sheets.
type book interface {
	names() []string
	rows(sheet int) iter.Seq2[[]any, error]
	close()
}

// openBook opens data as typ.
func (e *Excel) openBook(data []byte, typ Type, imp any) (book, error) {
	switch typ {
	case XLSX:
		f, err := excelize.OpenReader(bytes.NewReader(data))
		if err != nil {
			return nil, err
		}

		return xlsxBook{f}, nil
	case CSV, TSV:
		src, err := readCSV(data, e.csvSettings(imp, typ, true))
		if err != nil {
			return nil, err
		}

		return memoryBook{sheets: []string{"Worksheet"}, data: [][][]any{src.rows}}, nil
	case ODS:
		src, err := readODS(data)
		if err != nil {
			return nil, err
		}

		return memoryBook{sheets: src.names, data: src.rows}, nil
	case HTML:
		tables, err := parseTables(data)
		if err != nil {
			return nil, err
		}
		var rows [][]any
		for _, t := range tables {
			for _, row := range t.rows {
				values := make([]any, len(row))
				for i, cell := range row {
					if cell.value != "" {
						values[i], _ = bind(cell.value)
					}
				}
				rows = append(rows, values)
			}
		}

		return memoryBook{sheets: []string{"Worksheet"}, data: [][][]any{rows}}, nil
	}

	return nil, fmt.Errorf("%w: %s can't be read", ErrUnsupportedType, typ)
}

// memoryBook is a file read into rows.
type memoryBook struct {
	sheets []string
	data   [][][]any
}

func (b memoryBook) names() []string { return b.sheets }
func (b memoryBook) close()          {}

func (b memoryBook) rows(sheet int) iter.Seq2[[]any, error] {
	return func(yield func([]any, error) bool) {
		for _, row := range b.data[sheet] {
			if !yield(row, nil) {
				return
			}
		}
	}
}

// xlsxBook is an XLSX workbook.
type xlsxBook struct{ f *excelize.File }

func (b xlsxBook) names() []string { return b.f.GetSheetList() }
func (b xlsxBook) close()          { b.f.Close() }

// rows yields a sheet's rows, gaps included, with numbers as int64 or
// float64 and booleans as bool.
func (b xlsxBook) rows(sheet int) iter.Seq2[[]any, error] {
	return func(yield func([]any, error) bool) {
		name := b.names()[sheet]
		rows, err := b.f.Rows(name)
		if err != nil {
			yield(nil, err)
			return
		}
		defer rows.Close()
		for number := 1; rows.Next(); number++ {
			raw, err := rows.Columns(excelize.Options{RawCellValue: true})
			if err != nil {
				yield(nil, err)
				return
			}
			values := make([]any, len(raw))
			for i, s := range raw {
				if s == "" {
					continue
				}
				values[i] = s
				if !numeric.MatchString(s) {
					continue
				}
				cell, _ := excelize.CoordinatesToCellName(i+1, number)
				typ, err := b.f.GetCellType(name, cell)
				if err != nil {
					yield(nil, err)
					return
				}
				switch typ {
				case excelize.CellTypeBool:
					values[i] = s == "1"
				case excelize.CellTypeNumber, excelize.CellTypeUnset, excelize.CellTypeDate:
					values[i] = number64(s)
				}
			}
			if !yield(values, nil) {
				return
			}
		}
		if err := rows.Error(); err != nil {
			yield(nil, err)
		}
	}
}

// number64 returns s as an int64 when it's a whole number, else a float64.
func number64(s string) any {
	if !strings.ContainsAny(s, ".eE") {
		if n, err := strconv.ParseInt(s, 10, 64); err == nil {
			return n
		}
	}
	f, err := strconv.ParseFloat(s, 64)
	if err != nil {
		return s
	}
	if f == float64(int64(f)) && f < 1<<53 && f > -(1<<53) && !strings.ContainsAny(s, "eE") {
		return int64(f)
	}

	return f
}

// sheetTarget is a sheet to import and the import of it.
type sheetTarget struct {
	index int
	imp   any
	// entry is the position of imp in its WithMultipleSheets list, or -1.
	entry int
}

// targets returns the sheets of b that imp imports, or that ToArray reads
// when every is set and imp doesn't choose sheets.
func (e *Excel) targets(ctx context.Context, imp any, names []string, every bool) ([]sheetTarget, error) {
	multiple, ok := imp.(WithMultipleSheets)
	if !ok {
		if every {
			targets := make([]sheetTarget, len(names))
			for i := range names {
				targets[i] = sheetTarget{index: i, imp: imp, entry: -1}
			}

			return targets, nil
		}

		return []sheetTarget{{index: 0, imp: imp, entry: -1}}, nil
	}
	var targets []sheetTarget
	for entry, item := range multiple.Sheets() {
		index, label, sheetImp := entry, strconv.Itoa(entry), item
		if named, ok := item.(namedSheet); ok {
			index, label, sheetImp = -1, named.name, named.imp
			for i, name := range names {
				if name == named.name {
					index = i
				}
			}
		}
		if index < 0 || index >= len(names) {
			if skips, ok := imp.(SkipsUnknownSheets); ok {
				skips.OnUnknownSheet(ctx, label)

				continue
			}

			return nil, &UnknownSheetError{Sheet: label}
		}
		targets = append(targets, sheetTarget{index: index, imp: sheetImp, entry: entry})
	}

	return targets, nil
}

// read imports src into imp.
func (e *Excel) read(ctx context.Context, imp any, src *source) error {
	if err := src.load(ctx); err != nil {
		return err
	}
	b, err := e.openBook(src.data, src.typ, imp)
	if err != nil {
		return err
	}
	defer b.close()
	listeners := e.listenersOf(imp)
	event := &BeforeImport{Import: imp, Sheets: b.names()}
	if err := raise(ctx, listeners, func(l Events) func(context.Context, *BeforeImport) error { return l.BeforeImport }, event); err != nil {
		return raiseFailed(ctx, listeners, imp, err)
	}
	targets, err := e.targets(ctx, imp, b.names(), false)
	if err != nil {
		return raiseFailed(ctx, listeners, imp, err)
	}
	for _, target := range targets {
		if err := e.importSheet(ctx, target.imp, b.rows(target.index), window{}); err != nil {
			return raiseFailed(ctx, listeners, imp, err)
		}
	}

	return raise(ctx, listeners, func(l Events) func(context.Context, *AfterImport) error { return l.AfterImport }, &AfterImport{Import: imp})
}

// rows reads src's sheets into rows, as ToArray does.
func (e *Excel) rows(ctx context.Context, imp any, src *source) ([][]Row, error) {
	if err := src.load(ctx); err != nil {
		return nil, err
	}
	b, err := e.openBook(src.data, src.typ, imp)
	if err != nil {
		return nil, err
	}
	defer b.close()
	targets, err := e.targets(ctx, imp, b.names(), true)
	if err != nil {
		return nil, err
	}
	sheets := make([][]Row, 0, len(targets))
	for _, target := range targets {
		var rows []Row
		err := e.eachRow(target.imp, b.rows(target.index), window{}, func(row Row) error {
			rows = append(rows, row)

			return nil
		})
		if err != nil {
			return nil, err
		}
		sheets = append(sheets, rows)
	}

	return sheets, nil
}

// window limits the rows read to those from first through last, when set.
type window struct {
	first, last int
}

// layout is where an import's rows are in its sheet.
type layout struct {
	headingRow, startRow, limit, endColumn int
	skipEmpty                              bool
}

func (e *Excel) layoutOf(imp any) (layout, error) {
	l := layout{startRow: 1, skipEmpty: e.config.Imports.IgnoreEmpty}
	if with, ok := imp.(WithHeadingRow); ok {
		l.headingRow = max(with.HeadingRow(), 1)
		l.startRow = l.headingRow + 1
	}
	if with, ok := imp.(WithStartRow); ok {
		l.startRow = max(with.StartRow(), 1)
	}
	if with, ok := imp.(WithLimit); ok {
		l.limit = with.Limit()
	}
	if with, ok := imp.(WithColumnLimit); ok {
		n, err := excelize.ColumnNameToNumber(with.EndColumn())
		if err != nil {
			return l, err
		}
		l.endColumn = n
	}
	if with, ok := imp.(SkipsEmptyRows); ok {
		l.skipEmpty = l.skipEmpty || with.SkipsEmptyRows()
	}

	return l, nil
}

// eachRow calls handle with each row of a sheet that imp reads, within w.
func (e *Excel) eachRow(imp any, rows iter.Seq2[[]any, error], w window, handle func(Row) error) error {
	l, err := e.layoutOf(imp)
	if err != nil {
		return err
	}
	formatter := e.config.Imports.HeadingRowFormatters[e.config.Imports.HeadingRowFormatter]
	var headings []string
	if l.headingRow > 0 {
		headings = []string{}
	}
	number := 0
	for values, err := range rows {
		if err != nil {
			return err
		}
		number++
		if l.endColumn > 0 && len(values) > l.endColumn {
			values = values[:l.endColumn]
		}
		if number == l.headingRow {
			headings = make([]string, len(values))
			for i, v := range values {
				headings[i] = formatter(textOf(v), i)
			}

			continue
		}
		if number < l.startRow || (w.first > 0 && number < w.first) {
			continue
		}
		if (l.limit > 0 && number >= l.startRow+l.limit) || (w.last > 0 && number > w.last) {
			return nil
		}
		for _, middleware := range e.config.Imports.CellMiddleware {
			values = append([]any(nil), values...)
			for i, v := range values {
				values[i] = middleware(v)
			}
		}
		row := Row{number: number, values: values, headings: headings}
		if l.skipEmpty && row.IsEmpty() {
			continue
		}
		if err := handle(row); err != nil {
			return err
		}
	}

	return nil
}

// importSheet imports a sheet's rows into imp, a chunk at a time with
// WithChunkReading, and else at once.
func (e *Excel) importSheet(ctx context.Context, imp any, rows iter.Seq2[[]any, error], w window) error {
	if !isImport(imp) {
		return ErrNoDestination
	}
	chunk := 0
	if with, ok := imp.(WithChunkReading); ok && w == (window{}) {
		chunk = with.ChunkSize()
	}
	var buffer []Row
	flush := func() error {
		if len(buffer) == 0 {
			return nil
		}
		rows := buffer
		buffer = nil
		if err := e.transaction(ctx, func(ctx context.Context) error { return e.handle(ctx, imp, rows) }); err != nil {
			return err
		}
		if _, ok := imp.(WithChunkReading); ok {
			event := &AfterChunk{Import: imp, StartRow: rows[0].number}

			return raise(ctx, e.listenersOf(imp), func(l Events) func(context.Context, *AfterChunk) error { return l.AfterChunk }, event)
		}

		return nil
	}
	err := e.eachRow(imp, rows, w, func(row Row) error {
		buffer = append(buffer, row)
		if chunk > 0 && len(buffer) >= chunk {
			return flush()
		}

		return nil
	})
	if err != nil {
		return err
	}

	return flush()
}

func isImport(imp any) bool {
	switch imp.(type) {
	case ToModel, ToCollection, ToArray, OnEachRow:
		return true
	}

	return false
}

// transaction runs fn in a database transaction, unless the handler is null
// or the application has no database.
func (e *Excel) transaction(ctx context.Context, fn func(ctx context.Context) error) error {
	if e.config.Transactions.Handler != "db" || db.InTransaction(ctx) || db.From(ctx) == nil {
		return fn(ctx)
	}

	return db.Transaction(ctx, fn)
}

// saveOrFail saves models with save. For an import that skips errors, it
// saves them in a nested transaction, as Eloquent's saveOrFail does, so a
// failed save leaves the import's transaction usable on PostgreSQL.
func (e *Excel) saveOrFail(ctx context.Context, imp any, save func(ctx context.Context) error) error {
	if _, ok := imp.(SkipsOnError); !ok || e.config.Transactions.Handler != "db" || db.From(ctx) == nil {
		return save(ctx)
	}

	return db.Transaction(ctx, save)
}

// handle validates rows and hands them to imp's destination.
func (e *Excel) handle(ctx context.Context, imp any, rows []Row) error {
	if validated, ok := imp.(WithValidation); ok {
		passed, failures, err := validate(ctx, imp, validated, rows)
		if err != nil {
			return err
		}
		if len(failures) > 0 {
			skips, ok := imp.(SkipsOnFailure)
			if !ok {
				return &ValidationError{failures: failures}
			}
			skips.OnFailure(ctx, failures...)
		}
		rows = passed
	}
	skip := func(err error) error {
		if skips, ok := imp.(SkipsOnError); ok && err != nil {
			skips.OnError(ctx, err)

			return nil
		}

		return err
	}
	switch to := imp.(type) {
	case ToCollection:
		return skip(to.Collection(ctx, rows))
	case ToArray:
		return skip(to.Array(ctx, rows))
	case OnEachRow:
		for _, row := range rows {
			if err := skip(to.OnRow(ctx, row)); err != nil {
				return err
			}
		}

		return nil
	case ToModel:
		return e.persist(ctx, imp, to, rows, skip)
	}

	return ErrNoDestination
}

// persist saves the models of each row: one at a time, or in batches.
func (e *Excel) persist(ctx context.Context, imp any, to ToModel, rows []Row, skip func(error) error) error {
	batched, isBatched := imp.(WithBatchInserts)
	if !isBatched {
		for _, row := range rows {
			models, err := to.Model(ctx, row)
			if err != nil {
				if err := skip(err); err != nil {
					return err
				}

				continue
			}
			if models == nil {
				continue
			}
			if err := skip(e.saveOrFail(ctx, imp, models.create)); err != nil {
				return err
			}
		}

		return nil
	}
	var unique, update []string
	if upserts, ok := imp.(WithUpserts); ok {
		unique = upserts.UniqueBy()
		if columns, ok := imp.(WithUpsertColumns); ok {
			update = columns.UpsertColumns()
		}
	}
	size := max(batched.BatchSize(), 1)
	var batch []Models
	count, startRow := 0, 0
	insert := func() error {
		if len(batch) == 0 {
			return nil
		}
		for _, group := range groupModels(batch) {
			insert := func(ctx context.Context) error { return group.insert(ctx, unique, update) }
			if err := skip(e.saveOrFail(ctx, imp, insert)); err != nil {
				return err
			}
		}
		event := &AfterBatch{Import: imp, BatchSize: count, StartRow: startRow}
		batch, count = nil, 0

		return raise(ctx, e.listenersOf(imp), func(l Events) func(context.Context, *AfterBatch) error { return l.AfterBatch }, event)
	}
	for _, row := range rows {
		models, err := to.Model(ctx, row)
		if err != nil {
			if err := skip(err); err != nil {
				return err
			}

			continue
		}
		if models == nil || models.len() == 0 {
			continue
		}
		if count == 0 {
			startRow = row.number
		}
		batch = append(batch, models)
		count += models.len()
		if count >= size {
			if err := insert(); err != nil {
				return err
			}
		}
	}

	return insert()
}
