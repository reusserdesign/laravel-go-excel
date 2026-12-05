package excel_test

import (
	"bytes"
	"context"
	"errors"
	"fmt"
	"mime/multipart"
	"net/http"
	"slices"
	"strings"
	"testing"

	"go.laravel.com/db"
	"go.laravel.com/model"
	"go.laravel.com/validation"
	"go.laravel.com/validation/rule"
	"go.laravel.com/web"

	excel "github.com/reusserdesign/laravel-go-excel"
)

// UsersImport makes a user of each row, keyed by the heading row.
type UsersImport struct {
	Batch int  `json:"batch"`
	Chunk int  `json:"chunk"`
	Queue bool `json:"queue"`
}

func (UsersImport) Model(_ context.Context, row excel.Row) (excel.Models, error) {
	if row.String("name") == "" {
		return nil, nil
	}

	return excel.ModelsOf(User{Name: row.String("name"), Email: row.String("e_mail"), Votes: row.Int("votes")}), nil
}

func (UsersImport) HeadingRow() int { return 1 }

func (i UsersImport) ChunkSize() int { return i.Chunk }

func (i UsersImport) ShouldQueue() bool { return i.Queue }

// batchedUsersImport inserts in batches and hears of them.
type batchedUsersImport struct {
	UsersImport
	batches *[]int
}

func (i batchedUsersImport) BatchSize() int { return i.Batch }

func (i batchedUsersImport) RegisterEvents() excel.Events {
	return excel.Events{AfterBatch: func(_ context.Context, e *excel.AfterBatch) error {
		*i.batches = append(*i.batches, e.BatchSize)
		return nil
	}}
}

var usersCSV = []byte("Name,E-mail,Votes\nTaylor,taylor@laravel.com,10\nAbigail,abigail@laravel.com,5\n,,\nJames,james@laravel.com,7\n")

func names(t testing.TB, ctx context.Context) []string {
	t.Helper()
	users, err := model.Query[User]().OrderBy("id").Get(ctx)
	if err != nil {
		t.Fatal(err)
	}
	out := make([]string, len(users))
	for i, u := range users {
		out[i] = u.Name
	}

	return out
}

func TestImportCreatesModelsByHeading(t *testing.T) {
	client := newApp(t, nil)
	ctx := client.Context()
	put(t, client, "users.csv", usersCSV)

	if err := excel.Import(ctx, UsersImport{}, "users.csv"); err != nil {
		t.Fatal(err)
	}
	if got := names(t, ctx); !slices.Equal(got, []string{"Taylor", "Abigail", "James"}) {
		t.Errorf("users = %q", got)
	}
	client.AssertDatabaseHas("users", db.Values{"email": "taylor@laravel.com", "votes": 10})
}

func TestBatchInsertsAndChunks(t *testing.T) {
	client := newApp(t, nil)
	ctx := client.Context()
	put(t, client, "users.csv", usersCSV)

	var batches []int
	if err := excel.Import(ctx, batchedUsersImport{UsersImport{Batch: 2}, &batches}, "users.csv"); err != nil {
		t.Fatal(err)
	}
	if !slices.Equal(batches, []int{2, 1}) {
		t.Errorf("batches = %v, want [2 1]", batches)
	}
	client.AssertDatabaseCount("users", 3)
}

// upsertImport upserts users by email.
type upsertImport struct{ UsersImport }

func (upsertImport) BatchSize() int          { return 10 }
func (upsertImport) UniqueBy() []string      { return []string{"email"} }
func (upsertImport) UpsertColumns() []string { return []string{"votes"} }

func TestUpserts(t *testing.T) {
	client := newApp(t, nil)
	ctx := client.Context()
	put(t, client, "users.csv", usersCSV)
	if err := excel.Import(ctx, upsertImport{}, "users.csv"); err != nil {
		t.Fatal(err)
	}
	put(t, client, "again.csv", []byte("name,e-mail,votes\nRenamed,taylor@laravel.com,99\n"))
	if err := excel.Import(ctx, upsertImport{}, "again.csv"); err != nil {
		t.Fatal(err)
	}
	client.AssertDatabaseCount("users", 3)
	client.AssertDatabaseHas("users", db.Values{"name": "Taylor", "email": "taylor@laravel.com", "votes": 99})
}

// collector keeps what an import receives.
type collector struct {
	rows   *[]excel.Row
	chunks *[]int
}

func (c collector) Collection(_ context.Context, rows []excel.Row) error {
	*c.rows = append(*c.rows, rows...)
	*c.chunks = append(*c.chunks, len(rows))

	return nil
}

type layoutImport struct {
	collector
	start, limit int
	column       string
}

func (i layoutImport) StartRow() int     { return i.start }
func (i layoutImport) Limit() int        { return i.limit }
func (i layoutImport) EndColumn() string { return i.column }

func TestStartRowLimitAndColumnLimit(t *testing.T) {
	client := newApp(t, nil)
	put(t, client, "users.csv", usersCSV)

	var rows []excel.Row
	var chunks []int
	err := excel.Import(client.Context(), layoutImport{collector{&rows, &chunks}, 2, 2, "B"}, "users.csv")
	if err != nil {
		t.Fatal(err)
	}
	if len(rows) != 2 || rows[0].Number() != 2 || rows[1].Number() != 3 {
		t.Fatalf("rows = %v", rows)
	}
	if got := rows[0].Values(); !slices.Equal(got, []any{"Taylor", "taylor@laravel.com"}) {
		t.Errorf("values = %v", got)
	}
	if rows[1].At(0) != "Abigail" || rows[0].Get("1") != "taylor@laravel.com" || rows[0].Headings() != nil {
		t.Errorf("rows aren't keyed by position: %v", rows)
	}
}

type chunkedImport struct {
	collector
	after *[]int
}

func (chunkedImport) ChunkSize() int  { return 2 }
func (chunkedImport) HeadingRow() int { return 1 }
func (chunkedImport) SkipsEmptyRows() bool {
	return true
}
func (i chunkedImport) RegisterEvents() excel.Events {
	return excel.Events{AfterChunk: func(_ context.Context, e *excel.AfterChunk) error {
		*i.after = append(*i.after, e.StartRow)
		return nil
	}}
}

func TestChunkReadingAndSkippingEmptyRows(t *testing.T) {
	client := newApp(t, nil)
	put(t, client, "users.csv", usersCSV)
	var rows []excel.Row
	var chunks, after []int
	if err := excel.Import(client.Context(), chunkedImport{collector{&rows, &chunks}, &after}, "users.csv"); err != nil {
		t.Fatal(err)
	}
	if !slices.Equal(chunks, []int{2, 1}) || !slices.Equal(after, []int{2, 5}) {
		t.Errorf("chunks = %v, after = %v", chunks, after)
	}
	if rows[2].String("name") != "James" || rows[2].Int("votes") != 7 {
		t.Errorf("last row = %v", rows[2].Map())
	}
}

// UserRow is a row the validated import checks.
type UserRow struct {
	Name  string `json:"name"`
	Email string `json:"e_mail"`
	Votes int64  `json:"votes"`
}

func (r *UserRow) Rules() validation.Rules {
	return validation.For(r,
		rule.Field(&r.Name, rule.Required),
		rule.Field(&r.Email, rule.Required, rule.Email),
		rule.Field(&r.Votes, rule.Max(100)),
	)
}

type validatedImport struct{ UsersImport }

func (validatedImport) ValidationTarget() any { return &UserRow{} }

type skippingImport struct {
	validatedImport
	failures *[]excel.Failure
	errs     *[]error
}

func (i skippingImport) OnFailure(_ context.Context, failures ...excel.Failure) {
	*i.failures = append(*i.failures, failures...)
}

func (i skippingImport) OnError(_ context.Context, err error) {
	*i.errs = append(*i.errs, err)
}

var invalidCSV = []byte("name,e-mail,votes\nTaylor,taylor@laravel.com,10\nAbigail,not-an-email,5\nJames,james@laravel.com,500\nTaylor Again,taylor@laravel.com,1\n")

func TestValidationFailuresStopTheImport(t *testing.T) {
	client := newApp(t, nil)
	put(t, client, "users.csv", invalidCSV)

	err := excel.Import(client.Context(), validatedImport{}, "users.csv")
	verr, ok := errors.AsType[*excel.ValidationError](err)
	if !ok {
		t.Fatalf("err = %v, want a ValidationError", err)
	}
	failures := verr.Failures()
	if len(failures) != 2 || failures[0].Row != 3 || failures[0].Attribute != "e_mail" || failures[1].Row != 4 || failures[1].Attribute != "votes" {
		t.Fatalf("failures = %+v", failures)
	}
	if !strings.HasPrefix(err.Error(), "There was an error on row 3. ") || !strings.HasSuffix(err.Error(), "(and 1 more error)") {
		t.Errorf("message = %q", err.Error())
	}
	if verr.StatusCode() != http.StatusUnprocessableEntity || len(verr.Errors().Messages("3.e_mail")) != 1 {
		t.Errorf("errors = %v", verr.Errors())
	}
	// The import ran in a transaction, so the valid rows were rolled back.
	client.AssertDatabaseCount("users", 0)
}

func TestSkipsOnFailureAndSkipsOnError(t *testing.T) {
	client := newApp(t, nil)
	put(t, client, "users.csv", invalidCSV)

	var failures []excel.Failure
	var errs []error
	if err := excel.Import(client.Context(), skippingImport{failures: &failures, errs: &errs}, "users.csv"); err != nil {
		t.Fatal(err)
	}
	if len(failures) != 2 || failures[0].Values["name"] != "Abigail" {
		t.Errorf("failures = %+v", failures)
	}
	// The duplicate email couldn't be created, and was skipped.
	if len(errs) != 1 {
		t.Errorf("errs = %v", errs)
	}
	if got := names(t, client.Context()); !slices.Equal(got, []string{"Taylor"}) {
		t.Errorf("users = %q", got)
	}
}

type rowHandler struct {
	seen *[]string
}

func (h rowHandler) OnRow(_ context.Context, row excel.Row) error {
	*h.seen = append(*h.seen, fmt.Sprintf("%d:%v", row.Number(), row.Values()))

	return nil
}

type sheetsImport struct {
	first, second rowHandler
}

func (i sheetsImport) Sheets() []any {
	return []any{i.first, excel.Named("Second", i.second), excel.Named("Missing", i.second)}
}

type skipUnknown struct {
	sheetsImport
	unknown *[]string
}

func (i skipUnknown) OnUnknownSheet(_ context.Context, sheet string) {
	*i.unknown = append(*i.unknown, sheet)
}

func TestMultipleSheets(t *testing.T) {
	client := newApp(t, nil)
	put(t, client, "book.xlsx", xlsxOf(t, map[string][][]any{
		"First":  {{"a", 1}, {"b", 2.5}},
		"Second": {{"c", true}},
	}, "First", "Second"))

	var first, second []string
	err := excel.Import(client.Context(), sheetsImport{rowHandler{&first}, rowHandler{&second}}, "book.xlsx")
	if unknown, ok := errors.AsType[*excel.UnknownSheetError](err); !ok || unknown.Sheet != "Missing" {
		t.Fatalf("err = %v, want an unknown sheet error", err)
	}

	first, second = nil, nil
	var unknown []string
	if err := excel.Import(client.Context(), skipUnknown{sheetsImport{rowHandler{&first}, rowHandler{&second}}, &unknown}, "book.xlsx"); err != nil {
		t.Fatal(err)
	}
	if !slices.Equal(first, []string{"1:[a 1]", "2:[b 2.5]"}) || !slices.Equal(second, []string{"1:[c true]"}) || !slices.Equal(unknown, []string{"Missing"}) {
		t.Errorf("first = %q, second = %q, unknown = %q", first, second, unknown)
	}
}

type eventsImport struct {
	UsersImport
	heard *[]string
}

func (i eventsImport) RegisterEvents() excel.Events {
	note := func(name string) { *i.heard = append(*i.heard, name) }

	return excel.Events{
		BeforeImport: func(_ context.Context, e *excel.BeforeImport) error {
			note("BeforeImport " + strings.Join(e.Sheets, ","))
			return nil
		},
		AfterImport:  func(context.Context, *excel.AfterImport) error { note("AfterImport"); return nil },
		ImportFailed: func(_ context.Context, e *excel.ImportFailed) error { note("ImportFailed"); return nil },
	}
}

func TestImportEvents(t *testing.T) {
	client := newApp(t, nil)
	put(t, client, "users.csv", usersCSV)
	put(t, client, "bad.csv", []byte("name,e-mail\nTaylor,same@example.com\nAbigail,same@example.com\n"))

	var heard []string
	if err := excel.Import(client.Context(), eventsImport{heard: &heard}, "users.csv"); err != nil {
		t.Fatal(err)
	}
	if err := excel.Import(client.Context(), eventsImport{heard: &heard}, "bad.csv"); err == nil {
		t.Fatal("a duplicate email didn't fail the import")
	}
	if want := []string{"BeforeImport Worksheet", "AfterImport", "BeforeImport Worksheet", "ImportFailed"}; !slices.Equal(heard, want) {
		t.Errorf("heard = %q, want %q", heard, want)
	}
}

func TestToArrayReadsEverySheet(t *testing.T) {
	client := newApp(t, nil)
	put(t, client, "book.xlsx", xlsxOf(t, map[string][][]any{
		"One": {{"Name", "Votes"}, {"Taylor", 3}},
		"Two": {{"Name", "Votes"}, {"Abigail", 4}, {nil, nil}, {"James", 5}},
	}, "One", "Two"))

	sheets, err := excel.Rows(client.Context(), UsersImport{}, "book.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	if len(sheets) != 2 || len(sheets[0]) != 1 || len(sheets[1]) != 3 {
		t.Fatalf("sheets = %v", sheets)
	}
	if sheets[1][2].Map()["name"] != "James" || sheets[1][2].Number() != 4 || sheets[1][2].Int("votes") != 5 {
		t.Errorf("row = %v", sheets[1][2].Map())
	}
	plain, err := excel.From(client.Context()).ToCollection(client.Context(), nil, "book.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	if len(plain[0]) != 2 || plain[0][0].At(0) != "Name" {
		t.Errorf("plain = %v", plain)
	}
}

func TestCSVImportSettings(t *testing.T) {
	client := newApp(t, func(cfg *excel.Config) {
		cfg.Imports.CellMiddleware = []func(any) any{excel.TrimCellValue, excel.ConvertEmptyCellValuesToNull}
	})
	for name, data := range map[string]string{
		"semicolons.csv": "\uFEFFname;votes\n\"  Taylor ; Otwell \";007\n",
		"sep.csv":        "sep=|\nname|votes\n\"  Taylor ; Otwell \"|007\n",
		"quoted.tsv":     "name\tvotes\n\"  Taylor ; Otwell \"\t007\n",
	} {
		put(t, client, name, []byte(data))
		sheets, err := excel.Rows(client.Context(), UsersImport{}, name)
		if err != nil {
			t.Fatal(err)
		}
		row := sheets[0][0]
		if row.Get("name") != "Taylor ; Otwell" || row.Get("votes") != "007" {
			t.Errorf("%s: row = %v", name, row.Map())
		}
	}
}

func TestODSAndHTMLRoundTrip(t *testing.T) {
	client := newApp(t, nil)
	export := ArrayExport{Rows: [][]any{{"Name", "Votes", "Admin"}, {"Taylor", 12.5, true}, {"Abigail", 3, false}}, Strict: true}
	for _, typ := range []excel.Type{excel.ODS, excel.HTML, excel.XLSX, excel.CSV} {
		data, err := excel.Raw(client.Context(), export, typ)
		if err != nil {
			t.Fatal(err)
		}
		name := "round." + strings.ToLower(string(typ))
		put(t, client, name, data)
		sheets, err := excel.Rows(client.Context(), UsersImport{}, name)
		if err != nil {
			t.Fatalf("%s: %v", typ, err)
		}
		rows := sheets[0]
		if len(rows) != 2 || rows[0].Get("name") != "Taylor" || rows[0].Float("votes") != 12.5 || rows[1].Int("votes") != 3 || !rows[0].Bool("admin") || rows[1].Bool("admin") {
			t.Errorf("%s: rows = %v %v", typ, rows[0].Map(), rows[1].Map())
		}
	}
}

func importUsers(r *web.Request) *web.Response {
	var form struct {
		File *web.Upload `json:"file"`
	}
	if err := r.BindInto(&form); err != nil {
		return web.Fail(err)
	}
	if err := excel.Import(r, validatedImport{}, form.File); err != nil {
		if verr, ok := errors.AsType[*excel.ValidationError](err); ok {
			return web.InvalidErrors(verr.Errors())
		}

		return web.Fail(err)
	}

	return web.Text("imported")
}

func multipartBody(t testing.TB, name string, data []byte) (string, []byte) {
	t.Helper()
	var body bytes.Buffer
	w := multipart.NewWriter(&body)
	part, err := w.CreateFormFile("file", name)
	if err != nil {
		t.Fatal(err)
	}
	part.Write(data)
	w.Close()

	return w.FormDataContentType(), body.Bytes()
}

func TestImportingAnUpload(t *testing.T) {
	client := newApp(t, nil)

	contentType, body := multipartBody(t, "users.csv", []byte("name,e-mail,votes\nTaylor,taylor@laravel.com,10\n"))
	client.PostBody("/users/import", contentType, body).AssertOK()
	client.AssertDatabaseCount("users", 1)

	contentType, body = multipartBody(t, "users.csv", invalidCSV)
	res := client.WithHeader("Accept", "application/json").PostBody("/users/import", contentType, body).
		AssertStatus(http.StatusUnprocessableEntity)
	if !strings.Contains(res.Body, `"3.e_mail":["There was an error on row 3. The e mail field must be a valid email address."]`) {
		t.Errorf("body = %s", res.Body)
	}
}

func TestQueuedImportReadsChunksInJobs(t *testing.T) {
	var heard []string
	client := newApp(t, func(cfg *excel.Config) {
		cfg.Queueable = []any{UsersImport{}}
		cfg.Events.AfterChunk = func(_ context.Context, e *excel.AfterChunk) error {
			heard = append(heard, fmt.Sprintf("chunk %d", e.StartRow))
			return nil
		}
		cfg.Events.AfterImport = func(context.Context, *excel.AfterImport) error {
			heard = append(heard, "after")
			return nil
		}
	})
	put(t, client, "users.csv", usersCSV)

	if err := excel.Import(client.Context(), UsersImport{Chunk: 2, Queue: true}, "users.csv"); err != nil {
		t.Fatal(err)
	}
	if got := names(t, client.Context()); !slices.Equal(got, []string{"Taylor", "Abigail", "James"}) {
		t.Errorf("users = %q", got)
	}
	if want := []string{"chunk 2", "chunk 4", "after"}; !slices.Equal(heard, want) {
		t.Errorf("heard = %q, want %q", heard, want)
	}
}

func TestQueuedImportsNeedChunksAndARegisteredType(t *testing.T) {
	client := newApp(t, nil)
	put(t, client, "users.csv", usersCSV)
	if err := excel.QueueImport(client.Context(), rowHandler{}, "users.csv"); !errors.Is(err, excel.ErrQueueWithoutChunks) {
		t.Errorf("err = %v, want ErrQueueWithoutChunks", err)
	}
	if err := excel.QueueImport(client.Context(), UsersImport{Chunk: 1}, "users.csv"); !errors.As(err, new(*excel.NotQueueableError)) {
		t.Errorf("err = %v, want NotQueueableError", err)
	}
}

func TestImportErrors(t *testing.T) {
	client := newApp(t, nil)
	put(t, client, "users.csv", usersCSV)
	if err := excel.Import(client.Context(), struct{}{}, "users.csv"); !errors.Is(err, excel.ErrNoDestination) {
		t.Errorf("err = %v, want ErrNoDestination", err)
	}
	if err := excel.Import(client.Context(), UsersImport{}, 42); err == nil {
		t.Error("an int was imported")
	}
	if err := excel.Import(client.Context(), UsersImport{}, "missing.csv"); err == nil {
		t.Error("a missing file was imported")
	}
}
