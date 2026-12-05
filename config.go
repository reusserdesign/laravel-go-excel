package excel

import (
	"path/filepath"
	"strings"

	"go.laravel.com/config"
)

// Config is the package's settings, after config/excel.php. Register reads
// them from the environment, then hands them to each function given to
// [New]:
//
//	excel.New(func(cfg *excel.Config) {
//		cfg.Exports.CSV.Delimiter = ";"
//		cfg.Queueable = []any{exports.InvoicesExport{}, imports.UsersImport{}}
//	})
type Config struct {
	// Exports holds the settings of exports (excel.exports).
	Exports ExportsConfig
	// Imports holds the settings of imports (excel.imports).
	Imports ImportsConfig
	// ExtensionDetector maps a file extension, without the dot, to the type
	// a file with that extension is written or read as
	// (excel.extension_detector).
	ExtensionDetector map[string]Type
	// Transactions wraps each import, or each chunk of a chunked import, in
	// a database transaction (excel.transactions).
	Transactions TransactionsConfig
	// TemporaryFiles is where queued exports and imports keep their files
	// between jobs (excel.temporary_files).
	TemporaryFiles TemporaryFilesConfig
	// Queueable lists a value of each export and import type that is queued,
	// as jobs.All lists jobs, so a worker can rebuild the export or import
	// from the JSON its job carries.
	Queueable []any
	// Events are listeners that run for every export and import, after the
	// export's or import's own, as Laravel Excel's Writer::listen and
	// Reader::listen do.
	Events Events
}

// ExportsConfig is excel.exports.
type ExportsConfig struct {
	// ChunkSize is how many rows each job of a queued FromQuery export
	// appends. EXCEL_CHUNK_SIZE sets it, and it is 1000 unless set.
	ChunkSize int
	// StrictNullComparison writes zero values, false and empty strings,
	// which are otherwise left empty, as in Laravel Excel.
	// EXCEL_STRICT_NULL_COMPARISON sets it.
	StrictNullComparison bool
	// CSV is the default CSV settings of exports.
	CSV CSVSettings
	// Properties are the default document properties of exports.
	Properties Properties
}

// ImportsConfig is excel.imports.
type ImportsConfig struct {
	// IgnoreEmpty skips empty rows in every import, as SkipsEmptyRows does
	// for one. EXCEL_IGNORE_EMPTY sets it.
	IgnoreEmpty bool
	// HeadingRowFormatter names the formatter WithHeadingRow keys rows by:
	// slug (the default), none, or one of HeadingRowFormatters.
	// EXCEL_HEADING_ROW_FORMATTER sets it.
	HeadingRowFormatter string
	// HeadingRowFormatters are formatters of your own, by name, as
	// HeadingRowFormatter::extend adds them.
	HeadingRowFormatters map[string]func(value string, column int) string
	// CSV is the default CSV settings of imports.
	CSV CSVSettings
	// CellMiddleware change each cell's value as it is read, in order, such
	// as [TrimCellValue] and [ConvertEmptyCellValuesToNull].
	CellMiddleware []func(value any) any
}

// TransactionsConfig is excel.transactions.
type TransactionsConfig struct {
	// Handler is db, which runs each import in a transaction of the
	// application's database, or null, which doesn't.
	// EXCEL_TRANSACTION_HANDLER sets it.
	Handler string
}

// TemporaryFilesConfig is excel.temporary_files.
type TemporaryFilesConfig struct {
	// LocalPath is the directory temporary files are kept in.
	// EXCEL_TEMPORARY_FILES_LOCAL_PATH sets it, and it is
	// storage/framework/cache/laravel-excel unless set.
	LocalPath string
	// RemoteDisk is the storage disk temporary files are kept on instead,
	// so queue workers on other servers can reach them.
	// EXCEL_TEMPORARY_FILES_REMOTE_DISK sets it.
	RemoteDisk string
	// RemotePrefix is a directory on RemoteDisk to keep them in.
	// EXCEL_TEMPORARY_FILES_REMOTE_PREFIX sets it.
	RemotePrefix string
}

// CSVSettings are how CSV and TSV files are written and read. The zero value
// of a field means the default, except where noted.
type CSVSettings struct {
	// Delimiter separates values: "," unless set. On import, an empty
	// delimiter is guessed from the file's first line.
	Delimiter string
	// Enclosure wraps every value on export, and quotes values on import:
	// `"` unless set.
	Enclosure string
	// LineEnding ends each line on export: "\n" unless set.
	LineEnding string
	// UseBOM starts the file with a UTF-8 byte order mark.
	UseBOM bool
	// IncludeSeparatorLine starts the file with a sep= line, which tells
	// Excel the delimiter.
	IncludeSeparatorLine bool
	// ExcelCompatibility writes what Excel opens without asking: a BOM, a
	// sep= line, ";" between values and "\r\n" line endings.
	ExcelCompatibility bool
	// OutputEncoding is the export's character set, such as UTF-16LE or
	// Windows-1252: UTF-8 unless set.
	OutputEncoding string
	// InputEncoding is the import's character set: guessed from a byte
	// order mark, else UTF-8, unless set.
	InputEncoding string
	// EscapeCharacter escapes an enclosure inside a value on import, besides
	// doubling it: `\` unless set.
	EscapeCharacter string
}

// merge returns s with each set field of over in place of s's.
func (s CSVSettings) merge(over CSVSettings) CSVSettings {
	if over.Delimiter != "" {
		s.Delimiter = over.Delimiter
	}
	if over.Enclosure != "" {
		s.Enclosure = over.Enclosure
	}
	if over.LineEnding != "" {
		s.LineEnding = over.LineEnding
	}
	if over.OutputEncoding != "" {
		s.OutputEncoding = over.OutputEncoding
	}
	if over.InputEncoding != "" {
		s.InputEncoding = over.InputEncoding
	}
	if over.EscapeCharacter != "" {
		s.EscapeCharacter = over.EscapeCharacter
	}
	s.UseBOM = s.UseBOM || over.UseBOM
	s.IncludeSeparatorLine = s.IncludeSeparatorLine || over.IncludeSeparatorLine
	s.ExcelCompatibility = s.ExcelCompatibility || over.ExcelCompatibility

	return s
}

// Properties are a workbook's document properties. PhpSpreadsheet's
// manager property has no place in excelize, so it is left out.
type Properties struct {
	Creator        string
	LastModifiedBy string
	Title          string
	Description    string
	Subject        string
	Keywords       string
	Category       string
	Company        string
}

// merge returns p with each set field of over in place of p's.
func (p Properties) merge(over Properties) Properties {
	set := func(into *string, value string) {
		if value != "" {
			*into = value
		}
	}
	set(&p.Creator, over.Creator)
	set(&p.LastModifiedBy, over.LastModifiedBy)
	set(&p.Title, over.Title)
	set(&p.Description, over.Description)
	set(&p.Subject, over.Subject)
	set(&p.Keywords, over.Keywords)
	set(&p.Category, over.Category)
	set(&p.Company, over.Company)

	return p
}

// configFromEnv reads the settings from env, with Laravel Excel's defaults.
func configFromEnv(env *config.Env, app config.App) Config {
	return Config{
		Exports: ExportsConfig{
			ChunkSize:            env.Int("EXCEL_CHUNK_SIZE", 1000),
			StrictNullComparison: env.Bool("EXCEL_STRICT_NULL_COMPARISON", false),
			CSV: CSVSettings{
				Delimiter:  ",",
				Enclosure:  `"`,
				LineEnding: "\n",
			},
		},
		Imports: ImportsConfig{
			IgnoreEmpty:         env.Bool("EXCEL_IGNORE_EMPTY", false),
			HeadingRowFormatter: env.String("EXCEL_HEADING_ROW_FORMATTER", "slug"),
			CSV: CSVSettings{
				Enclosure:       `"`,
				EscapeCharacter: `\`,
			},
		},
		ExtensionDetector: map[string]Type{
			"xlsx": XLSX, "xlsm": XLSX, "xltx": XLSX, "xltm": XLSX,
			"ods": ODS, "ots": ODS,
			"csv": CSV, "tsv": TSV,
			"htm": HTML, "html": HTML,
		},
		Transactions: TransactionsConfig{
			Handler: env.String("EXCEL_TRANSACTION_HANDLER", "db"),
		},
		TemporaryFiles: TemporaryFilesConfig{
			LocalPath:    env.String("EXCEL_TEMPORARY_FILES_LOCAL_PATH", app.StoragePath("framework", "cache", "laravel-excel")),
			RemoteDisk:   env.String("EXCEL_TEMPORARY_FILES_REMOTE_DISK", ""),
			RemotePrefix: env.String("EXCEL_TEMPORARY_FILES_REMOTE_PREFIX", ""),
		},
	}
}

// detect returns the type of a file named name: as, when set, else the type
// its extension maps to.
func (c *Config) detect(name string, as Type) (Type, error) {
	if as != "" {
		return as, nil
	}
	ext := strings.ToLower(strings.TrimPrefix(filepath.Ext(name), "."))
	if ext == "" {
		return "", &NoTypeDetectedError{Name: name}
	}
	if typ, ok := c.ExtensionDetector[ext]; ok {
		return typ, nil
	}

	return "", &NoTypeDetectedError{Name: name}
}
