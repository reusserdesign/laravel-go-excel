// Package excel exports and imports Excel (XLSX), CSV, TSV, ODS and HTML
// files for Laravel for Go, after Laravel Excel (maatwebsite/excel).
//
// An export or import is a value whose methods are Laravel Excel's
// concerns, as optional interfaces:
//
//	type UsersExport struct{}
//
//	func (UsersExport) Query(ctx context.Context) excel.Query {
//		return excel.QueryModels(model.Query[models.User]().OrderBy("id"))
//	}
//
//	func (UsersExport) Headings() []any { return []any{"#", "Name", "Email"} }
//
//	func (UsersExport) Map(_ context.Context, item any) ([]any, error) {
//		user := item.(models.User)
//		return []any{user.ID, user.Name, user.Email}, nil
//	}
//
//	func (UsersExport) ShouldAutoSize() bool { return true }
//
// A handler downloads it, and a job or command stores it on a disk:
//
//	return excel.Download(r, exports.UsersExport{}, "users.xlsx")
//
//	err := excel.Store(ctx, exports.UsersExport{}, "reports/users.csv", excel.Disk("s3"))
//
// Install the package in bootstrap/app.go with [New].
package excel

import (
	"bytes"
	"cmp"
	"context"
	"fmt"
	"maps"
	"sync"

	laravel "go.laravel.com"
	"go.laravel.com/config"
	"go.laravel.com/web"
)

// Type is a file type that exports are written as and imports are read as.
type Type string

// The types, named as Laravel Excel's Excel constants. TSV is a CSV with a
// tab between values.
const (
	XLSX Type = "Xlsx"
	CSV  Type = "Csv"
	TSV  Type = "Tsv"
	ODS  Type = "Ods"
	HTML Type = "Html"
)

// contentTypes are the Content-Type of a download of each type.
var contentTypes = map[Type]string{
	XLSX: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
	CSV:  "text/csv; charset=UTF-8",
	TSV:  "text/tab-separated-values; charset=UTF-8",
	ODS:  "application/vnd.oasis.opendocument.spreadsheet",
	HTML: "text/html; charset=UTF-8",
}

// Package is the package. Install it with laravel.Options.Packages.
type Package struct {
	configure []func(cfg *Config)
}

// New returns the package. Each configure function changes the settings read
// from the environment.
func New(configure ...func(cfg *Config)) *Package {
	return &Package{configure: configure}
}

// Register installs the package: the [Excel] service, the jobs of queued
// exports and imports, and the make:export and make:import commands.
func (p *Package) Register(app *laravel.Registrar) error {
	cfg := configFromEnv(app.Env(), app.Config().App)
	for _, change := range p.configure {
		change(&cfg)
	}
	if cfg.Exports.ChunkSize <= 0 {
		return fmt.Errorf("EXCEL_CHUNK_SIZE must be positive, not %d", cfg.Exports.ChunkSize)
	}
	if cfg.Transactions.Handler != "db" && cfg.Transactions.Handler != "null" {
		return fmt.Errorf("EXCEL_TRANSACTION_HANDLER must be db or null, not %q", cfg.Transactions.Handler)
	}
	formatters := maps.Clone(cfg.Imports.HeadingRowFormatters)
	if formatters == nil {
		formatters = map[string]func(string, int) string{}
	}
	formatters["slug"], formatters["none"] = slugHeading, noneHeading
	if _, ok := formatters[cfg.Imports.HeadingRowFormatter]; !ok {
		return fmt.Errorf("EXCEL_HEADING_ROW_FORMATTER names %q, which isn't slug, none or one of Config.Imports.HeadingRowFormatters", cfg.Imports.HeadingRowFormatter)
	}
	cfg.Imports.HeadingRowFormatters = formatters

	registry, err := newRegistry(cfg.Queueable)
	if err != nil {
		return err
	}
	app.Services(&Excel{config: cfg, registry: registry})
	app.Jobs(jobs...)
	app.Commands(&MakeExport{}, &MakeImport{})

	return nil
}

// Excel is the service that exports and imports files. Reach it with
// [From], or call the package's functions, which do.
type Excel struct {
	config   Config
	registry *registry

	mu       sync.Mutex
	recorder Recorder
}

// From returns the Excel that ctx's application installed. It panics if the
// application didn't install the package.
func From(ctx context.Context) *Excel {
	return laravel.ServicesOf[*Excel](ctx)
}

// Config returns the settings.
func (e *Excel) Config() *Config {
	return &e.config
}

// An Option changes how a file is downloaded, stored, queued or imported.
type Option func(o *options)

type options struct {
	disk    string
	typ     Type
	headers map[string]string
}

// Disk stores or reads the file on the storage disk named name, rather than
// the default disk.
func Disk(name string) Option {
	return func(o *options) { o.disk = name }
}

// As writes or reads the file as typ, rather than the type its extension
// maps to.
func As(typ Type) Option {
	return func(o *options) { o.typ = typ }
}

// Headers adds headers to a download.
func Headers(headers map[string]string) Option {
	return func(o *options) { o.headers = headers }
}

func optionsOf(with []Option) options {
	var o options
	for _, option := range with {
		option(&o)
	}

	return o
}

// diskName returns the disk o names, or the default disk.
func (o options) diskName(ctx context.Context) string {
	return cmp.Or(o.disk, config.From(ctx).Filesystems.Default)
}

// Download answers with export written as a file named fileName, whose
// type comes from its extension unless [As] gives one. An error becomes the
// response web.Fail gives it.
func (e *Excel) Download(ctx context.Context, export any, fileName string, with ...Option) *web.Response {
	o := optionsOf(with)
	typ, err := e.config.detect(fileName, o.typ)
	if err != nil {
		return web.Fail(err)
	}
	var contents []byte
	if e.record(ctx, Call{Kind: CallDownload, Subject: export, Path: fileName, Type: typ}) {
		contents = []byte{}
	} else if contents, err = e.write(ctx, export, typ); err != nil {
		return web.Fail(err)
	}
	response := web.Attachment(fileName, bytes.NewReader(contents)).
		WithHeader("Content-Type", contentTypes[typ])
	for name, value := range o.headers {
		response = response.WithHeader(name, value)
	}

	return response
}

// Store writes export to filePath on the default disk, or the disk [Disk]
// names. An export that implements [ShouldQueue] is queued as [Excel.Queue]
// queues it.
func (e *Excel) Store(ctx context.Context, export any, filePath string, with ...Option) error {
	if queued, ok := export.(ShouldQueue); ok && queued.ShouldQueue() {
		return e.Queue(ctx, export, filePath, with...)
	}
	o := optionsOf(with)
	typ, err := e.config.detect(filePath, o.typ)
	if err != nil {
		return err
	}
	disk := o.diskName(ctx)
	if e.record(ctx, Call{Kind: CallStore, Subject: export, Path: filePath, Disk: disk, Type: typ}) {
		return nil
	}
	contents, err := e.write(ctx, export, typ)
	if err != nil {
		return err
	}

	return diskOf(ctx, disk).Put(ctx, filePath, contents)
}

// Raw returns export written as typ.
func (e *Excel) Raw(ctx context.Context, export any, typ Type) ([]byte, error) {
	if e.record(ctx, Call{Kind: CallRaw, Subject: export, Type: typ}) {
		return []byte("RAW-CONTENTS"), nil
	}

	return e.write(ctx, export, typ)
}

// Import imports file into imp. file is a path on the default disk, or the
// disk [Disk] names, or a path on this machine when no disk is given and the
// file exists there; or a *web.Upload. An import that implements
// [ShouldQueue] is queued as [Excel.QueueImport] queues it.
func (e *Excel) Import(ctx context.Context, imp any, file any, with ...Option) error {
	if queued, ok := imp.(ShouldQueue); ok && queued.ShouldQueue() {
		return e.QueueImport(ctx, imp, file, with...)
	}
	src, err := e.source(ctx, file, optionsOf(with))
	if err != nil {
		return err
	}
	if e.record(ctx, Call{Kind: CallImport, Subject: imp, Path: src.path, Disk: src.disk, Type: src.typ}) {
		return nil
	}

	return e.read(ctx, imp, src)
}

// ToArray reads file's sheets into rows, as imp's concerns read them
// (heading row, start row, limit), without importing them. imp may be nil.
// file is as [Excel.Import] takes it.
func (e *Excel) ToArray(ctx context.Context, imp any, file any, with ...Option) ([][]Row, error) {
	src, err := e.source(ctx, file, optionsOf(with))
	if err != nil {
		return nil, err
	}
	if e.record(ctx, Call{Kind: CallImport, Subject: imp, Path: src.path, Disk: src.disk, Type: src.typ}) {
		return nil, nil
	}

	return e.rows(ctx, imp, src)
}

// ToCollection reads file's sheets into rows, as [Excel.ToArray] does.
func (e *Excel) ToCollection(ctx context.Context, imp any, file any, with ...Option) ([][]Row, error) {
	return e.ToArray(ctx, imp, file, with...)
}

// Download answers with export as a file named fileName, using the [Excel]
// of ctx's application. See [Excel.Download].
func Download(ctx context.Context, export any, fileName string, with ...Option) *web.Response {
	return From(ctx).Download(ctx, export, fileName, with...)
}

// Store writes export to filePath on a disk. See [Excel.Store].
func Store(ctx context.Context, export any, filePath string, with ...Option) error {
	return From(ctx).Store(ctx, export, filePath, with...)
}

// Queue queues export to be written to filePath on a disk. See [Excel.Queue].
func Queue(ctx context.Context, export any, filePath string, with ...Option) error {
	return From(ctx).Queue(ctx, export, filePath, with...)
}

// Raw returns export written as typ. See [Excel.Raw].
func Raw(ctx context.Context, export any, typ Type) ([]byte, error) {
	return From(ctx).Raw(ctx, export, typ)
}

// Import imports file into imp. See [Excel.Import].
func Import(ctx context.Context, imp any, file any, with ...Option) error {
	return From(ctx).Import(ctx, imp, file, with...)
}

// QueueImport queues the import of file into imp. See [Excel.QueueImport].
func QueueImport(ctx context.Context, imp any, file any, with ...Option) error {
	return From(ctx).QueueImport(ctx, imp, file, with...)
}

// Rows reads file's sheets into rows, as Excel::toArray does. See
// [Excel.ToArray].
func Rows(ctx context.Context, imp any, file any, with ...Option) ([][]Row, error) {
	return From(ctx).ToArray(ctx, imp, file, with...)
}
