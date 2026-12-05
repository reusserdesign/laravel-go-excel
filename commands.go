package excel

import (
	"bufio"
	"bytes"
	"context"
	"errors"
	"flag"
	"fmt"
	"go/format"
	"os"
	"path/filepath"
	"strings"
	"text/template"
	"unicode"

	"go.laravel.com/config"
	"go.laravel.com/console"
	"go.laravel.com/str"

	laravel "go.laravel.com"
)

// MakeExport is make:export, which writes a new export to exports/, as
// Laravel Excel's make:export does: one FromCollection, or FromQuery with
// --query, of --model's rows when given.
type MakeExport struct {
	model string
	query bool
	force bool
}

// Name is make:export.
func (*MakeExport) Name() string { return "make:export" }

// Description describes the command.
func (*MakeExport) Description() string { return "Create a new export class" }

// Arguments is the export's name.
func (*MakeExport) Arguments() []laravel.Argument {
	return []laravel.Argument{{Name: "NAME", Description: "The export's type, such as UsersExport", Required: true}}
}

// Flags are --model, --query and --force.
func (c *MakeExport) Flags(f *flag.FlagSet) {
	f.StringVar(&c.model, "model", "", "Export the rows of this model, such as User")
	f.BoolVar(&c.query, "query", false, "Export from a query, read in chunks")
	f.BoolVar(&c.force, "force", false, "Replace the export if it exists")
}

// Run writes the export.
func (c *MakeExport) Run(ctx context.Context, out *console.Console) error {
	stub := exportPlain
	switch {
	case c.query && c.model != "":
		stub = exportQueryModel
	case c.query:
		stub = exportQuery
	case c.model != "":
		stub = exportModel
	}

	return generate(ctx, out, "exports", out.Args[0], c.model, stub, c.force)
}

// MakeImport is make:import, which writes a new import to imports/, as
// Laravel Excel's make:import does: one ToCollection, or ToModel of --model.
type MakeImport struct {
	model string
	force bool
}

// Name is make:import.
func (*MakeImport) Name() string { return "make:import" }

// Description describes the command.
func (*MakeImport) Description() string { return "Create a new import class" }

// Arguments is the import's name.
func (*MakeImport) Arguments() []laravel.Argument {
	return []laravel.Argument{{Name: "NAME", Description: "The import's type, such as UsersImport", Required: true}}
}

// Flags are --model and --force.
func (c *MakeImport) Flags(f *flag.FlagSet) {
	f.StringVar(&c.model, "model", "", "Import rows into this model, such as User")
	f.BoolVar(&c.force, "force", false, "Replace the import if it exists")
}

// Run writes the import.
func (c *MakeImport) Run(ctx context.Context, out *console.Console) error {
	stub := importCollection
	if c.model != "" {
		stub = importModel
	}

	return generate(ctx, out, "imports", out.Args[0], c.model, stub, c.force)
}

// stubData is what a stub is filled with.
type stubData struct {
	Package, Name, Model, Module, Table string
}

// generate writes the file for name, from stub, into dir of the
// application's base path.
func generate(ctx context.Context, out *console.Console, dir, name, modelName string, stub *template.Template, force bool) error {
	name = str.Studly(name)
	if name == "" || !unicode.IsLetter([]rune(name)[0]) {
		return console.Usagef("%q isn't a Go type name", name)
	}
	base := config.From(ctx).App.BasePath
	data := stubData{Package: dir, Name: name, Model: str.Studly(modelName), Table: str.Plural(str.Snake(strings.TrimSuffix(name, "Export")))}
	if modelName != "" {
		module, err := moduleOf(base)
		if err != nil {
			return err
		}
		data.Module = module
	}
	file := filepath.Join(base, dir, str.Snake(name)+".go")
	display := filepath.ToSlash(filepath.Join(dir, str.Snake(name)+".go"))
	if _, err := os.Stat(file); err == nil && !force {
		return fmt.Errorf("%s already exists: pass --force to replace it", display)
	}
	var buf bytes.Buffer
	if err := stub.Execute(&buf, data); err != nil {
		return err
	}
	source, err := format.Source(buf.Bytes())
	if err != nil {
		return err
	}
	if err := os.MkdirAll(filepath.Dir(file), 0o755); err != nil {
		return err
	}
	if err := os.WriteFile(file, source, 0o644); err != nil {
		return err
	}
	out.Success(fmt.Sprintf("%s [%s] created successfully.", strings.TrimSuffix(strings.ToUpper(dir[:1])+dir[1:], "s"), display))

	return nil
}

// moduleOf returns the module path in base's go.mod.
func moduleOf(base string) (string, error) {
	data, err := os.ReadFile(filepath.Join(base, "go.mod"))
	if err != nil {
		return "", fmt.Errorf("--model needs the application's go.mod: %w", err)
	}
	scanner := bufio.NewScanner(bytes.NewReader(data))
	for scanner.Scan() {
		if module, ok := strings.CutPrefix(strings.TrimSpace(scanner.Text()), "module "); ok {
			return strings.Trim(strings.TrimSpace(module), `"`), nil
		}
	}

	return "", errors.New("go.mod names no module")
}

var exportPlain = template.Must(template.New("export.plain").Parse(`package {{.Package}}

import "context"

// {{.Name}} is an export.
type {{.Name}} struct{}

// Collection returns the export's rows.
func ({{.Name}}) Collection(ctx context.Context) ([]any, error) {
	return nil, nil
}
`))

var exportModel = template.Must(template.New("export.model").Parse(`package {{.Package}}

import (
	"context"

	excel "github.com/reusserdesign/laravel-go-excel"
	"go.laravel.com/model"

	"{{.Module}}/models"
)

// {{.Name}} is an export of every {{.Model}}.
type {{.Name}} struct{}

// Collection returns the export's rows.
func ({{.Name}}) Collection(ctx context.Context) ([]any, error) {
	all, err := model.Query[models.{{.Model}}]().Get(ctx)

	return excel.Items(all), err
}
`))

var exportQuery = template.Must(template.New("export.query").Parse(`package {{.Package}}

import (
	"context"

	excel "github.com/reusserdesign/laravel-go-excel"
	"go.laravel.com/db"
)

// {{.Name}}Row is a row of the export's query.
type {{.Name}}Row struct {
	ID int64
}

// {{.Name}} is an export of a query.
type {{.Name}} struct{}

// Query returns the export's query, which is read in chunks.
func ({{.Name}}) Query(ctx context.Context) excel.Query {
	return excel.QueryRows[{{.Name}}Row](db.Table("{{.Table}}").OrderBy("id"))
}
`))

var exportQueryModel = template.Must(template.New("export.query-model").Parse(`package {{.Package}}

import (
	"context"

	excel "github.com/reusserdesign/laravel-go-excel"
	"go.laravel.com/model"

	"{{.Module}}/models"
)

// {{.Name}} is an export of a query of {{.Model}}.
type {{.Name}} struct{}

// Query returns the export's query, which is read in chunks.
func ({{.Name}}) Query(ctx context.Context) excel.Query {
	return excel.QueryModels(model.Query[models.{{.Model}}]().OrderBy("id"))
}
`))

var importCollection = template.Must(template.New("import.collection").Parse(`package {{.Package}}

import (
	"context"

	excel "github.com/reusserdesign/laravel-go-excel"
)

// {{.Name}} is an import.
type {{.Name}} struct{}

// Collection receives the sheet's rows.
func ({{.Name}}) Collection(ctx context.Context, rows []excel.Row) error {
	return nil
}
`))

var importModel = template.Must(template.New("import.model").Parse(`package {{.Package}}

import (
	"context"

	excel "github.com/reusserdesign/laravel-go-excel"

	"{{.Module}}/models"
)

// {{.Name}} is an import of {{.Model}} rows.
type {{.Name}} struct{}

// Model returns the model each row becomes.
func ({{.Name}}) Model(ctx context.Context, row excel.Row) (excel.Models, error) {
	return excel.ModelsOf(models.{{.Model}}{
		//
	}), nil
}
`))
