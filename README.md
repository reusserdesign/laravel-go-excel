# Laravel Excel for Laravel for Go

Excel (XLSX), CSV, TSV, ODS and HTML exports and imports for [Laravel for Go](https://go.laravel.com), after [Laravel Excel](https://github.com/SpartnerNL/Laravel-Excel) (`maatwebsite/excel`): exports from collections, arrays, iterators, queries and views, imports into models, collections or a handler per row, heading rows, validation, batch inserts, chunk reading, queued exports and imports, events, `make:export` and `make:import`, and a fake for tests.

XLSX files are written and read with [excelize](https://github.com/xuri/excelize). CSV, TSV, ODS and HTML are written and read by the package, the way PhpSpreadsheet writes and reads them.

Laravel Excel is MIT licensed, © Spartner. This port is not affiliated with Spartner.

## Install

```shell
go get github.com/reusserdesign/laravel-go-excel
```

In `bootstrap/app.go`, install the package:

```go
import excel "github.com/reusserdesign/laravel-go-excel"

Packages: []laravel.Package{
	excel.New(),
},
```

There are no migrations. Queued exports and imports use the application's queue.

## Configuration

| Variable | Default | |
| --- | --- | --- |
| `EXCEL_CHUNK_SIZE` | `1000` | Rows each job of a queued `FromQuery` export appends, and each page a query export reads |
| `EXCEL_STRICT_NULL_COMPARISON` | `false` | Write zeros, `false` and empty strings, which are otherwise left empty, as in Laravel Excel |
| `EXCEL_IGNORE_EMPTY` | `false` | Skip empty rows in every import |
| `EXCEL_HEADING_ROW_FORMATTER` | `slug` | `slug`, `none`, or one of `Config.Imports.HeadingRowFormatters` |
| `EXCEL_TRANSACTION_HANDLER` | `db` | `db` runs each import, or each chunk, in a transaction; `null` doesn't |
| `EXCEL_TEMPORARY_FILES_LOCAL_PATH` | `storage/framework/cache/laravel-excel` | Where queued exports and imports keep their files between jobs |
| `EXCEL_TEMPORARY_FILES_REMOTE_DISK`, `EXCEL_TEMPORARY_FILES_REMOTE_PREFIX` | none | A disk to keep them on instead, so workers on other servers reach them |

With `null`, a model import's inserts run outside a transaction, where Laravel for Go retries a write once if the database connection drops. A row the database committed before the connection dropped can then be inserted twice. Keep the `db` handler, or give the table a unique index and import with `WithUpserts`, when rows must not repeat.

The rest of `config/excel.php` is `excel.Config`, which you change in code: the CSV settings of exports and imports, document properties, the extension detector, cell middleware, heading row formatters, listeners of every export and import, and the queued types:

```go
excel.New(func(cfg *excel.Config) {
	cfg.Exports.CSV.Delimiter = ";"
	cfg.Imports.CellMiddleware = []func(any) any{excel.TrimCellValue, excel.ConvertEmptyCellValuesToNull}
	cfg.Queueable = []any{exports.InvoicesExport{}, imports.UsersImport{}}
})
```

## Exports

An export is any value. The methods it has are Laravel Excel's concerns, as optional interfaces:

```go
package exports

type UsersExport struct{}

func (UsersExport) Query(ctx context.Context) excel.Query {
	return excel.QueryModels(model.Query[models.User]().OrderBy("id"))
}

func (UsersExport) Headings() []any { return []any{"#", "Name", "Email"} }

func (UsersExport) Map(_ context.Context, item any) ([]any, error) {
	user := item.(models.User)

	return []any{user.ID, user.Name, user.Email}, nil
}

func (UsersExport) ColumnFormats() map[string]string {
	return map[string]string{"D": excel.FormatDateYYYYMMDD}
}

func (UsersExport) ShouldAutoSize() bool { return true }
```

| Laravel Excel | Go |
| --- | --- |
| `Excel::download($export, 'users.xlsx')` | `excel.Download(r, export, "users.xlsx")`, a `*web.Response` |
| `Excel::store($export, 'users.xlsx', 's3')` | `excel.Store(ctx, export, "users.xlsx", excel.Disk("s3"))` |
| `Excel::queue($export, 'users.xlsx')` | `excel.Queue(ctx, export, "users.xlsx")` |
| `Excel::raw($export, Excel::CSV)` | `excel.Raw(ctx, export, excel.CSV)` |
| `$writerType` | `excel.As(excel.CSV)` |
| `$headers` of a download | `excel.Headers(map[string]string{...})` |

The type comes from the file's extension: `xlsx` (and `xlsm`, `xltx`, `xltm`), `csv`, `tsv`, `ods` (and `ots`), `html` (and `htm`).

**Sources:** `FromCollection` (`Collection(ctx) ([]any, error)`; `excel.Items(users)` turns a slice into `[]any`), `FromArray`, `FromIterator` (an `iter.Seq2[any, error]`, for `FromIterator` and `FromGenerator`), `FromQuery` (read a page at a time; build the query with `excel.QueryModels(model.Query[M]()...)` or `excel.QueryRows[T](db.Table(...)...)`), and `FromView` (the first `<table>` of a rendered view, with `colspan`, `rowspan` and bold `<th>` cells).

Without `WithMapping`, an item becomes a row as `excel.Cells` describes: a slice as its items, a struct as its exported fields in order (leave one out with `excel:"-"` or `json:"-"`), a map as its values by sorted key. `Map` may return several rows: a `[]any` of `[]any`.

**Concerns:** `WithHeadings`, `WithMapping`, `WithColumnFormatting` (with PhpSpreadsheet's number formats as `excel.Format...` constants), `WithColumnWidths`, `WithStyles` (`Styles(sheet *excel.Sheet) (map[string]excel.Style, error)`, keyed by row, column, cell or range; an `excel.Style` is an excelize style, merged into the cells' styles), `WithTitle`, `WithMultipleSheets`, `ShouldAutoSize`, `WithCustomStartCell`, `WithFreezePane`, `WithTabColor`, `WithProperties`, `WithStrictNullComparison`, `WithCustomCsvSettings`, `WithCustomChunkSize`, `WithEvents`, `ShouldQueue` and `Queueing`.

### Queued exports

An export with `ShouldQueue() bool` returning true is queued by `excel.Store`; `excel.Queue` queues any export. List its type in `Config.Queueable`, because the jobs carry the export as JSON, as jobs carry their fields. The jobs are Laravel Excel's: `QueueExport` opens the workbook, `AppendQueryToSheet` appends each chunk of a `FromQuery` sheet (or `AppendDataToSheet` a sheet of another source), `CloseSheet` formats and styles each sheet, and `StoreQueuedExport` writes the file to its disk. `QueueOn() (connection, queue string)` chooses where they go.

## Imports

```go
package imports

type UsersImport struct{}

func (UsersImport) Model(ctx context.Context, row excel.Row) (excel.Models, error) {
	return excel.ModelsOf(models.User{Name: row.String("name"), Email: row.String("email")}), nil
}

func (UsersImport) HeadingRow() int { return 1 }
func (UsersImport) BatchSize() int  { return 500 }
func (UsersImport) ChunkSize() int  { return 1000 }
```

| Laravel Excel | Go |
| --- | --- |
| `Excel::import($import, 'users.xlsx')` | `excel.Import(ctx, import, "users.xlsx")`: from the default disk, or this machine when the file is there |
| `Excel::import($import, $request->file('file'))` | `excel.Import(r, import, upload)`, with a `*web.Upload` |
| `Excel::import($import, 'users.xlsx', 's3')` | `excel.Import(ctx, import, "users.xlsx", excel.Disk("s3"))` |
| `Excel::queueImport($import, 'users.xlsx')` | `excel.QueueImport(ctx, import, "users.xlsx")` |
| `Excel::toArray($import, 'users.xlsx')` | `excel.Rows(ctx, import, "users.xlsx")`, or `excel.From(ctx).ToArray(...)`; the import may be nil |

An `excel.Row` holds a row's values by heading (with `WithHeadingRow`) or position: `Get`, `At`, `String`, `Int`, `Float`, `Bool`, `Time` (Excel serial dates and dates in text), `Map`, `Number`, and `Decode` into a struct by its json tags. Numbers are `int64` or `float64`, as PhpSpreadsheet reads them: in CSV too, unless they have a leading zero.

**Destinations:** `ToModel` (each row's `excel.ModelsOf(...)` is created with `model.Create`, with hooks and events, or with `WithBatchInserts` inserted a batch at a time, or upserted with `WithUpserts` and `WithUpsertColumns`), `ToCollection`, `ToArray` and `OnEachRow`.

**Concerns:** `WithHeadingRow` (with the `slug` formatter, as `Str::slug($value, '_')`), `WithStartRow`, `WithLimit`, `WithColumnLimit`, `WithValidation`, `PrepareForValidation`, `SkipsOnFailure`, `SkipsOnError`, `SkipsEmptyRows`, `WithBatchInserts`, `WithUpserts`, `WithUpsertColumns`, `WithChunkReading`, `WithMultipleSheets` (with `excel.Named("Users", import)` to pick a sheet by name), `SkipsUnknownSheets`, `WithCustomCsvSettings`, `WithEvents`, `ShouldQueue` and `Queueing`.

### Validation

`ValidationTarget` returns a pointer to a struct with a `Rules` method. Each row fills a new one by its json tags, and is validated as `validation.Validate` validates a struct, with the row as the request's data, so `rule.Required` sees an empty cell as missing:

```go
type UserRow struct {
	Name  string `json:"name"`
	Email string `json:"email"`
}

func (r *UserRow) Rules() validation.Rules {
	return validation.For(r,
		rule.Field(&r.Name, rule.Required),
		rule.Field(&r.Email, rule.Required, rule.Email, model.Unique[models.User]()),
	)
}

func (UsersImport) ValidationTarget() any { return &UserRow{} }
```

Failed rows stop the import with an `*excel.ValidationError`, whose `Failures()` are `excel.Failure` values (row, attribute, errors, values), and whose `Errors()` key each message by `row.attribute` as Laravel Excel does ("There was an error on row 2. The email field is required."). `web.Fail` answers it with 422; `web.InvalidErrors(err.Errors())` lists the failures. With `SkipsOnFailure`, failed rows are handed to `OnFailure` and skipped.

### Queued imports

An import with `ShouldQueue` and `WithChunkReading` is queued by `excel.Import`. The file is kept as a temporary file, `ReadChunk` imports each chunk in a job, and `AfterImportJob` raises `AfterImport` and deletes the file. List the import's type in `Config.Queueable`.

## Events

`RegisterEvents() excel.Events` returns listeners: `BeforeExport`, `BeforeWriting`, `BeforeSheet`, `AfterSheet`, `BeforeImport`, `AfterImport`, `AfterChunk`, `AfterBatch` and `ImportFailed`. The export events carry the excelize workbook, and the sheet events an `*excel.Sheet` with its workbook, so a listener may change anything about it. `Config.Events` holds listeners of every export and import, as `Writer::listen` and `Reader::listen` add them.

## Commands

| Command | |
| --- | --- |
| `make:export UsersExport [--model=User] [--query] [--force]` | Writes `exports/users_export.go`: a `FromCollection`, or `FromQuery` with `--query`, of the model's rows when given |
| `make:import UsersImport [--model=User] [--force]` | Writes `imports/users_import.go`: a `ToCollection`, or `ToModel` of the model |

## Testing an application

Package `exceltest` replaces exports and imports with a fake that records them, as `Excel::fake()` does:

```go
import "github.com/reusserdesign/laravel-go-excel/exceltest"

fake := exceltest.New(t, client)

client.Get("/users/export").AssertOK()

fake.AssertDownloaded("users.xlsx", exceltest.Match(func(e exports.UsersExport) bool { return e.Year == 2026 }))
fake.AssertStored("reports/users.xlsx")
fake.AssertStoredOn("s3", "reports/users.xlsx")
fake.AssertQueued("reports/users.xlsx")
fake.AssertImported("users.xlsx")
fake.AssertExportedInRaw[exports.UsersExport]()
fake.MatchByRegex()
fake.AssertStored(`reports/users-\d+\.xlsx`)
```

A faked download answers with an empty file, `Raw` returns `RAW-CONTENTS`, and imports read nothing, so the files needn't exist.

## Differences from Laravel Excel

- Concerns are optional interfaces. Marker concerns are a method returning a bool, such as `ShouldAutoSize() bool`, and properties such as `$queue` are methods, such as `QueueOn`. `WithEvents` returns an `excel.Events` struct of typed listeners.
- `Excel::toArray` is `excel.Rows`, because the package's `ToArray` and `ToCollection` are the import concerns. Both receive `[]excel.Row`.
- A queued export or import must be listed in `Config.Queueable`, and is carried as JSON. Sheets that aren't a query are filled in one job, rather than in chunks carrying their rows.
- Validation rules come from a struct's `Rules` method, not a `rules()` array keyed by column.
- A non-queued `WithChunkReading` import reads the file once and handles it a chunk at a time, each chunk in its own transaction.
- `time.Time` values are written as Excel dates, rather than as text. Dates are read as Excel serial numbers, as in Laravel Excel; `Row.Time` and `excel.ExcelToDateTime` convert them.
- Formulas are never calculated. Imports read the value stored with a formula, as `WithCalculatedFormulas` does, and CSV writes a formula without one as `=...`.
- The CSV writer writes the first sheet, as PhpSpreadsheet does. TSV is a type of its own. The ODS writer writes values without styles. XLS, SLK, XML, Gnumeric and PDF aren't supported.
- Not ported: `FromScout`, `WithCharts`, `WithDrawings`, `WithColumns`, `WithMappedCells`, `WithGroupedHeadingRow`, `WithCustomValueBinder`, `WithReadFilter`, `WithProgressBar`, `WithPreCalculateFormulas`, `WithSheetProtection`, `WithPageBreaks`, `WithPrintArea`, `WithExportTemplate`, `ShouldBatch`, `Exportable` and `Importable` (Go has no traits; call the package's functions), and the cache settings, which PhpSpreadsheet needs and excelize doesn't.

## Testing this package

```shell
go test ./...
```

The tests use SQLite in memory. To run them on PostgreSQL or MySQL, name a database in `EXCEL_TEST_DATABASE_URL`, and they run in copies beside it, such as `excel_test_1`, which they create and wipe:

```shell
EXCEL_TEST_DATABASE_URL=postgres://postgres@127.0.0.1/excel go test ./...
```
