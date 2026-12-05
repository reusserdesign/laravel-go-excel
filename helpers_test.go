package excel_test

import (
	"bytes"
	"cmp"
	"context"
	"os"
	"testing"
	"testing/fstest"
	"time"

	"github.com/xuri/excelize/v2"

	laravel "go.laravel.com"
	"go.laravel.com/config"
	"go.laravel.com/db"
	"go.laravel.com/db/mysql"
	"go.laravel.com/db/postgres"
	"go.laravel.com/db/sqlite"
	"go.laravel.com/laraveltest"
	"go.laravel.com/routing"
	"go.laravel.com/schema"
	"go.laravel.com/storage"

	excel "github.com/reusserdesign/laravel-go-excel"
)

type User struct {
	ID        int64     `json:"id"`
	Name      string    `json:"name"`
	Email     string    `json:"email"`
	Votes     int64     `json:"votes"`
	CreatedAt time.Time `json:"created_at"`
	UpdatedAt time.Time `json:"updated_at"`
}

func createUsersTable(ctx context.Context) error {
	return schema.Create(ctx, "users", func(table *schema.Blueprint) {
		table.ID()
		table.String("name")
		table.String("email").Unique()
		table.BigInteger("votes").Default(0)
		table.Timestamps()
	})
}

// testViews are the views FromView exports render.
var testViews = fstest.MapFS{
	"users.html": {Data: []byte(`<table>
<thead><tr><th>Name</th><th colspan="2">Contact</th></tr></thead>
<tbody>{{range .}}<tr><td>{{.Name}}</td><td>{{.Email}}</td><td>{{.Votes}}</td></tr>{{end}}</tbody>
</table>`)},
}

// newApp builds a host application with the package, a users table, and
// faked local and public disks.
func newApp(t testing.TB, configure func(cfg *excel.Config), with ...laraveltest.Option) *laraveltest.Client {
	t.Helper()

	var changes []func(cfg *excel.Config)
	if configure != nil {
		changes = append(changes, configure)
	}
	with = append([]laraveltest.Option{
		// EXCEL_TEST_DATABASE_URL runs the tests on another database, such as
		// a Postgres or MySQL database kept for them, which they wipe.
		laraveltest.Env(map[string]string{
			"DATABASE_URL":                     cmp.Or(os.Getenv("EXCEL_TEST_DATABASE_URL"), "sqlite::memory:"),
			"EXCEL_TEMPORARY_FILES_LOCAL_PATH": t.TempDir(),
		}),
		laraveltest.RefreshDatabase,
		laraveltest.FakeDisk("local", "public"),
	}, with...)

	return laraveltest.New(t, laravel.Options{
		Drivers:    []db.Driver{sqlite.Driver, postgres.Driver, mysql.Driver},
		Packages:   []laravel.Package{excel.New(changes...)},
		Migrations: []db.Migration{{Name: "0001_01_01_000000_create_users_table", Run: createUsersTable}},
		Views:      testViews,
		Routes:     laravel.Routes{Web: testRoutes},
	}, with...)
}

var testRoutes = func(route *routing.Router, _ *config.Config) {
	route.Get("/users/export", downloadUsers)
	route.Post("/users/import", importUsers)
}

// openXLSX opens a written XLSX file.
func openXLSX(t testing.TB, data []byte) *excelize.File {
	t.Helper()
	f, err := excelize.OpenReader(bytes.NewReader(data))
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { f.Close() })

	return f
}

// rowsOf returns the shown values of a sheet of a written XLSX file.
func rowsOf(t testing.TB, data []byte, sheet string) [][]string {
	t.Helper()
	rows, err := openXLSX(t, data).GetRows(sheet)
	if err != nil {
		t.Fatal(err)
	}

	return rows
}

// put stores contents at path on the default disk.
func put(t testing.TB, client *laraveltest.Client, path string, contents []byte) {
	t.Helper()
	if err := storage.Put(client.Context(), path, contents); err != nil {
		t.Fatal(err)
	}
}

// get returns the file at path on disk.
func get(t testing.TB, client *laraveltest.Client, disk, path string) []byte {
	t.Helper()
	data, err := storage.From(client.Context()).Disk(disk).Get(client.Context(), path)
	if err != nil {
		t.Fatal(err)
	}

	return data
}

// xlsxOf returns an XLSX file with rows on a sheet per name, in order.
func xlsxOf(t testing.TB, sheets map[string][][]any, order ...string) []byte {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	for i, name := range order {
		if i == 0 {
			if err := f.SetSheetName("Sheet1", name); err != nil {
				t.Fatal(err)
			}
		} else if _, err := f.NewSheet(name); err != nil {
			t.Fatal(err)
		}
		for r, row := range sheets[name] {
			cell, _ := excelize.CoordinatesToCellName(1, r+1)
			values := row
			if err := f.SetSheetRow(name, cell, &values); err != nil {
				t.Fatal(err)
			}
		}
	}
	buf, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}

	return buf.Bytes()
}
