package excel_test

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"go.laravel.com/laraveltest"
)

func TestMakeCommandsWriteExportsAndImports(t *testing.T) {
	base := t.TempDir()
	if err := os.WriteFile(filepath.Join(base, "go.mod"), []byte("module example.com/app\n\ngo 1.27\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	client := newApp(t, nil, laraveltest.Env(map[string]string{"APP_BASE_PATH": base}))

	client.Command("make:export UsersExport").AssertSuccessful().AssertErrorOutputContains("exports/users_export.go")
	client.Command("make:export UsersExport").AssertFailed().AssertErrorOutputContains("already exists")
	client.Command("make:export --model=User --query ModelExport").AssertSuccessful()
	client.Command("make:export --query QueryExport").AssertSuccessful()
	client.Command("make:export --model=User ListExport").AssertSuccessful()
	client.Command("make:import --model=User UsersImport").AssertSuccessful().AssertErrorOutputContains("imports/users_import.go")
	client.Command("make:import RowsImport").AssertSuccessful()

	for file, wants := range map[string][]string{
		"exports/users_export.go": {"package exports", "func (UsersExport) Collection(ctx context.Context) ([]any, error)"},
		"exports/model_export.go": {`"example.com/app/models"`, "excel.QueryModels(model.Query[models.User]().OrderBy(\"id\"))"},
		"exports/query_export.go": {`excel.QueryRows[QueryExportRow](db.Table("queries").OrderBy("id"))`},
		"exports/list_export.go":  {"model.Query[models.User]().Get(ctx)", "excel.Items(all)"},
		"imports/users_import.go": {"func (UsersImport) Model(ctx context.Context, row excel.Row) (excel.Models, error)", "excel.ModelsOf(models.User{"},
		"imports/rows_import.go":  {"func (RowsImport) Collection(ctx context.Context, rows []excel.Row) error"},
	} {
		data, err := os.ReadFile(filepath.Join(base, file))
		if err != nil {
			t.Fatal(err)
		}
		for _, want := range wants {
			if !strings.Contains(string(data), want) {
				t.Errorf("%s doesn't contain %q:\n%s", file, want, data)
			}
		}
	}
}
