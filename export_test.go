package excel_test

import (
	"bytes"
	"context"
	"errors"
	"fmt"
	"iter"
	"slices"
	"strings"
	"testing"
	"time"

	"github.com/xuri/excelize/v2"

	"go.laravel.com/model"
	"go.laravel.com/web"

	excel "github.com/reusserdesign/laravel-go-excel"
)

// UsersExport exports the users table, a page of Chunk at a time.
type UsersExport struct {
	Chunk int `json:"chunk"`
}

func (UsersExport) Query(context.Context) excel.Query {
	return excel.QueryModels(model.Query[User]().OrderBy("id"))
}

func (UsersExport) Headings() []any { return []any{"#", "Name", "Email"} }

func (UsersExport) Map(_ context.Context, item any) ([]any, error) {
	user := item.(User)

	return []any{user.ID, user.Name, user.Email}, nil
}

func (e UsersExport) ChunkSize() int { return e.Chunk }

func (UsersExport) Title() string { return "Users" }

// ArrayExport exports fixed rows.
type ArrayExport struct {
	Rows   [][]any `json:"rows"`
	Strict bool    `json:"strict"`
}

func (e ArrayExport) Array(context.Context) ([][]any, error) { return e.Rows, nil }

func (e ArrayExport) StrictNullComparison() bool { return e.Strict }

func seedUsers(t testing.TB, ctx context.Context, n int) []User {
	t.Helper()
	users := make([]User, n)
	for i := range users {
		users[i] = User{Name: fmt.Sprintf("User %d", i+1), Email: fmt.Sprintf("user%d@example.com", i+1), Votes: int64(i)}
		if err := model.Create(ctx, &users[i]); err != nil {
			t.Fatal(err)
		}
	}

	return users
}

func TestRawWritesAQueryExportWithHeadingsAndMapping(t *testing.T) {
	client := newApp(t, nil)
	ctx := client.Context()
	users := seedUsers(t, ctx, 5)

	data, err := excel.Raw(ctx, UsersExport{Chunk: 2}, excel.XLSX)
	if err != nil {
		t.Fatal(err)
	}
	rows := rowsOf(t, data, "Users")
	want := [][]string{{"#", "Name", "Email"}}
	for _, user := range users {
		want = append(want, []string{fmt.Sprint(user.ID), user.Name, user.Email})
	}
	if !slices.EqualFunc(rows, want, slices.Equal) {
		t.Errorf("rows = %q, want %q", rows, want)
	}
	if typ, _ := openXLSX(t, data).GetCellType("Users", "A2"); typ != excelize.CellTypeUnset && typ != excelize.CellTypeNumber {
		t.Errorf("the ID was written as %v, not a number", typ)
	}
}

func TestCSVIsWrittenAsPhpSpreadsheetWritesIt(t *testing.T) {
	client := newApp(t, nil)
	export := ArrayExport{Rows: [][]any{{"Name", "Quote"}, {"Taylor", `Say "hi"`}, {"Abigail"}}}

	data, err := excel.Raw(client.Context(), export, excel.CSV)
	if err != nil {
		t.Fatal(err)
	}
	want := "\"Name\",\"Quote\"\n\"Taylor\",\"Say \"\"hi\"\"\"\n\"Abigail\",\"\"\n"
	if string(data) != want {
		t.Errorf("csv = %q, want %q", data, want)
	}

	tsv, err := excel.Raw(client.Context(), export, excel.TSV)
	if err != nil {
		t.Fatal(err)
	}
	if !strings.HasPrefix(string(tsv), "\"Name\"\t\"Quote\"\n") {
		t.Errorf("tsv = %q", tsv)
	}
}

type customCSV struct{ ArrayExport }

func (customCSV) CsvSettings() excel.CSVSettings {
	return excel.CSVSettings{Delimiter: ";", UseBOM: true, IncludeSeparatorLine: true, LineEnding: "\r\n"}
}

func TestCustomCSVSettings(t *testing.T) {
	client := newApp(t, nil)
	data, err := excel.Raw(client.Context(), customCSV{ArrayExport{Rows: [][]any{{"a", "b"}}}}, excel.CSV)
	if err != nil {
		t.Fatal(err)
	}
	if want := "\uFEFFsep=;\r\n\"a\";\"b\"\r\n"; string(data) != want {
		t.Errorf("csv = %q, want %q", data, want)
	}
}

func TestCSVSettingsFromConfigAndEncoding(t *testing.T) {
	client := newApp(t, func(cfg *excel.Config) {
		cfg.Exports.CSV.ExcelCompatibility = true
	})
	data, err := excel.Raw(client.Context(), ArrayExport{Rows: [][]any{{"é", 1}}}, excel.CSV)
	if err != nil {
		t.Fatal(err)
	}
	if want := "\uFEFFsep=;\r\n\"é\";\"1\"\r\n"; string(data) != want {
		t.Errorf("csv = %q, want %q", data, want)
	}

	latin := newApp(t, func(cfg *excel.Config) { cfg.Exports.CSV.OutputEncoding = "windows-1252" })
	data, err = excel.Raw(latin.Context(), ArrayExport{Rows: [][]any{{"é"}}}, excel.CSV)
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Equal(data, []byte{'"', 0xE9, '"', '\n'}) {
		t.Errorf("csv = %q, want é in Windows-1252", data)
	}
}

func TestLooseNullComparisonLeavesZeroValuesEmpty(t *testing.T) {
	client := newApp(t, nil)
	rows := [][]any{{"a", 0, false, "", nil, "0", 1.5}}

	loose, err := excel.Raw(client.Context(), ArrayExport{Rows: rows}, excel.CSV)
	if err != nil {
		t.Fatal(err)
	}
	if want := "\"a\",\"\",\"\",\"\",\"\",\"0\",\"1.5\"\n"; string(loose) != want {
		t.Errorf("loose = %q, want %q", loose, want)
	}
	strict, err := excel.Raw(client.Context(), ArrayExport{Rows: rows, Strict: true}, excel.CSV)
	if err != nil {
		t.Fatal(err)
	}
	if want := "\"a\",\"0\",\"FALSE\",\"\",\"\",\"0\",\"1.5\"\n"; string(strict) != want {
		t.Errorf("strict = %q, want %q", strict, want)
	}
}

func TestStringsAreBoundAsPhpSpreadsheetBindsThem(t *testing.T) {
	client := newApp(t, nil)
	data, err := excel.Raw(client.Context(), ArrayExport{Rows: [][]any{{"42", "007", "3.5", "=1+2", "text"}}}, excel.XLSX)
	if err != nil {
		t.Fatal(err)
	}
	f := openXLSX(t, data)
	for cell, want := range map[string]excelize.CellType{"A1": excelize.CellTypeUnset, "C1": excelize.CellTypeUnset, "B1": excelize.CellTypeSharedString, "E1": excelize.CellTypeSharedString} {
		if got, _ := f.GetCellType("Worksheet", cell); got != want {
			t.Errorf("%s is %v, want %v", cell, got, want)
		}
	}
	if formula, _ := f.GetCellFormula("Worksheet", "D1"); formula != "1+2" {
		t.Errorf("D1's formula = %q, want 1+2", formula)
	}
}

// collectionExport exports structs without mapping.
type collectionExport struct{}

type product struct {
	SKU    string
	Price  float64
	Secret string `excel:"-"`
	Added  time.Time
}

func (collectionExport) Collection(context.Context) ([]any, error) {
	return excel.Items([]product{
		{SKU: "A-1", Price: 9.99, Secret: "x", Added: time.Date(2026, 1, 2, 0, 0, 0, 0, time.UTC)},
	}), nil
}

func (collectionExport) ColumnFormats() map[string]string {
	return map[string]string{"C": excel.FormatDateYYYYMMDD, "B": excel.FormatNumber00}
}

func TestCollectionsOfStructsAndColumnFormats(t *testing.T) {
	client := newApp(t, nil)
	data, err := excel.Raw(client.Context(), collectionExport{}, excel.XLSX)
	if err != nil {
		t.Fatal(err)
	}
	if rows := rowsOf(t, data, "Worksheet"); !slices.Equal(rows[0], []string{"A-1", "9.99", "2026-01-02"}) {
		t.Errorf("rows = %q", rows)
	}
}

type iteratorExport struct{}

func (iteratorExport) Iterator(context.Context) iter.Seq2[any, error] {
	return func(yield func(any, error) bool) {
		for i := range 3 {
			if !yield([]any{i + 1, "row"}, nil) {
				return
			}
		}
	}
}

func (iteratorExport) Map(_ context.Context, item any) ([]any, error) {
	row := item.([]any)

	return []any{[]any{row[0], row[1]}, []any{"extra"}}, nil
}

func (iteratorExport) StartCell() string { return "B2" }

func TestIteratorsMappingToSeveralRowsAndAStartCell(t *testing.T) {
	client := newApp(t, nil)
	data, err := excel.Raw(client.Context(), iteratorExport{}, excel.CSV)
	if err != nil {
		t.Fatal(err)
	}
	want := "\"\",\"\",\"\"\n\"\",\"1\",\"row\"\n\"\",\"extra\",\"\"\n\"\",\"2\",\"row\"\n\"\",\"extra\",\"\"\n\"\",\"3\",\"row\"\n\"\",\"extra\",\"\"\n"
	if string(data) != want {
		t.Errorf("csv = %q, want %q", data, want)
	}
}

type viewExport struct{}

func (viewExport) View(ctx context.Context) (string, any) {
	users, _ := model.Query[User]().OrderBy("id").Get(ctx)

	return "users", users
}

func TestFromViewWritesTheTableWithMergesAndBoldHeadings(t *testing.T) {
	client := newApp(t, nil)
	seedUsers(t, client.Context(), 2)
	data, err := excel.Raw(client.Context(), viewExport{}, excel.XLSX)
	if err != nil {
		t.Fatal(err)
	}
	f := openXLSX(t, data)
	rows, _ := f.GetRows("Worksheet")
	want := [][]string{{"Name", "Contact"}, {"User 1", "user1@example.com", "0"}, {"User 2", "user2@example.com", "1"}}
	if !slices.EqualFunc(rows, want, slices.Equal) {
		t.Errorf("rows = %q, want %q", rows, want)
	}
	merged, _ := f.GetMergeCells("Worksheet")
	if len(merged) != 1 || merged[0].GetStartAxis() != "B1" || merged[0].GetEndAxis() != "C1" {
		t.Errorf("merged = %v, want B1:C1", merged)
	}
	style, _ := f.GetCellStyle("Worksheet", "A1")
	if s, _ := f.GetStyle(style); s.Font == nil || !s.Font.Bold {
		t.Error("th cells aren't bold")
	}
}

// workbookExport has two sheets and every styling concern.
type workbookExport struct{}

func (workbookExport) Sheets() []any {
	return []any{styledSheet{}, ArrayExport{Rows: [][]any{{"second"}}}}
}

func (workbookExport) Properties() excel.Properties {
	return excel.Properties{Creator: "Taylor", Title: "Report", Company: "Laravel"}
}

type styledSheet struct{}

func (styledSheet) Array(context.Context) ([][]any, error) {
	return [][]any{{"A very long value in the first column", 1}, {"b", 2}}, nil
}
func (styledSheet) Headings() []any      { return []any{"Value", "Count"} }
func (styledSheet) Title() string        { return "Styled" }
func (styledSheet) ShouldAutoSize() bool { return true }
func (styledSheet) ColumnWidths() map[string]float64 {
	return map[string]float64{"B": 20}
}
func (styledSheet) FreezePane() string { return "A2" }
func (styledSheet) TabColor() string   { return "#1F4E78" }
func (styledSheet) Styles(sheet *excel.Sheet) (map[string]excel.Style, error) {
	if err := sheet.Workbook.SetCellValue(sheet.Name, "D1", "styled"); err != nil {
		return nil, err
	}

	return map[string]excel.Style{
		"1":  {Font: &excelize.Font{Bold: true}},
		"B2": {Font: &excelize.Font{Italic: true}, Fill: excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{"FFFF00"}}},
	}, nil
}

func TestMultipleSheetsAndStyling(t *testing.T) {
	client := newApp(t, nil)
	data, err := excel.Raw(client.Context(), workbookExport{}, excel.XLSX)
	if err != nil {
		t.Fatal(err)
	}
	f := openXLSX(t, data)
	if sheets := f.GetSheetList(); !slices.Equal(sheets, []string{"Styled", "Worksheet 1"}) {
		t.Errorf("sheets = %q", sheets)
	}
	if width, _ := f.GetColWidth("Styled", "A"); width < 30 {
		t.Errorf("column A is %v wide, not sized to its value", width)
	}
	if width, _ := f.GetColWidth("Styled", "B"); width != 20 {
		t.Errorf("column B is %v wide, want 20", width)
	}
	bold := func(cell string) *excelize.Style {
		id, _ := f.GetCellStyle("Styled", cell)
		s, _ := f.GetStyle(id)

		return s
	}
	if s := bold("A1"); s.Font == nil || !s.Font.Bold {
		t.Error("row 1 isn't bold")
	}
	if s := bold("B2"); s.Font == nil || !s.Font.Italic || s.Fill.Type != "pattern" {
		t.Errorf("B2's style = %+v", s)
	}
	if value, _ := f.GetCellValue("Styled", "D1"); value != "styled" {
		t.Error("Styles couldn't change the sheet")
	}
	panes, _ := f.GetPanes("Styled")
	if !panes.Freeze || panes.YSplit != 1 {
		t.Errorf("panes = %+v", panes)
	}
	props, _ := f.GetSheetProps("Styled")
	if props.TabColorRGB == nil || !strings.HasSuffix(*props.TabColorRGB, "1F4E78") {
		t.Errorf("tab color = %v", props.TabColorRGB)
	}
	doc, _ := f.GetDocProps()
	if doc.Creator != "Taylor" || doc.Title != "Report" {
		t.Errorf("properties = %+v", doc)
	}
	app, _ := f.GetAppProps()
	if app.Company != "Laravel" {
		t.Errorf("company = %q", app.Company)
	}
}

// eventsExport records its events.
type eventsExport struct {
	ArrayExport
	heard *[]string
}

func (e eventsExport) RegisterEvents() excel.Events {
	note := func(name string) { *e.heard = append(*e.heard, name) }

	return excel.Events{
		BeforeExport: func(context.Context, *excel.BeforeExport) error { note("BeforeExport"); return nil },
		BeforeSheet:  func(context.Context, *excel.BeforeSheet) error { note("BeforeSheet"); return nil },
		AfterSheet: func(_ context.Context, e *excel.AfterSheet) error {
			note("AfterSheet")
			return e.Sheet.Workbook.SetCellValue(e.Sheet.Name, "C1", "after")
		},
		BeforeWriting: func(context.Context, *excel.BeforeWriting) error { note("BeforeWriting"); return nil },
	}
}

func TestExportEventsRunInOrder(t *testing.T) {
	var global []string
	client := newApp(t, func(cfg *excel.Config) {
		cfg.Events.BeforeExport = func(context.Context, *excel.BeforeExport) error {
			global = append(global, "global")
			return nil
		}
	})
	var heard []string
	data, err := excel.Raw(client.Context(), eventsExport{ArrayExport{Rows: [][]any{{"a"}}}, &heard}, excel.CSV)
	if err != nil {
		t.Fatal(err)
	}
	if want := []string{"BeforeExport", "BeforeSheet", "AfterSheet", "BeforeWriting"}; !slices.Equal(heard, want) {
		t.Errorf("heard %q, want %q", heard, want)
	}
	if !slices.Equal(global, []string{"global"}) {
		t.Errorf("the application's listener heard %q", global)
	}
	if want := "\"a\",\"\",\"after\"\n"; string(data) != want {
		t.Errorf("csv = %q, want %q", data, want)
	}
}

type failingExport struct{}

func (failingExport) Collection(context.Context) ([]any, error) {
	return nil, errors.New("no rows today")
}

func TestErrors(t *testing.T) {
	client := newApp(t, nil)
	ctx := client.Context()
	if _, err := excel.Raw(ctx, failingExport{}, excel.XLSX); err == nil || err.Error() != "no rows today" {
		t.Errorf("err = %v", err)
	}
	if _, err := excel.Raw(ctx, struct{}{}, excel.XLSX); !errors.Is(err, excel.ErrNoSource) {
		t.Errorf("err = %v, want ErrNoSource", err)
	}
	if _, err := excel.Raw(ctx, ArrayExport{}, "Pdf"); !errors.Is(err, excel.ErrUnsupportedType) {
		t.Errorf("err = %v, want ErrUnsupportedType", err)
	}
	var noType *excel.NoTypeDetectedError
	if err := excel.Store(ctx, ArrayExport{}, "report"); !errors.As(err, &noType) {
		t.Errorf("err = %v, want NoTypeDetectedError", err)
	}
}

func downloadUsers(r *web.Request) *web.Response {
	return excel.Download(r, UsersExport{Chunk: 100}, "users.csv", excel.Headers(map[string]string{"X-Report": "users"}))
}

func TestDownload(t *testing.T) {
	client := newApp(t, nil)
	seedUsers(t, client.Context(), 2)

	res := client.Get("/users/export").AssertOK().AssertDownload("users.csv").
		AssertHeader("Content-Type", "text/csv; charset=UTF-8").AssertHeader("X-Report", "users")
	if !strings.HasPrefix(res.Body, "\"#\",\"Name\",\"Email\"\n\"") || !strings.Contains(res.Body, "\"User 1\",\"user1@example.com\"\n") {
		t.Errorf("body = %q", res.Body)
	}
}

func TestStoreWritesToADisk(t *testing.T) {
	client := newApp(t, nil)
	ctx := client.Context()
	seedUsers(t, ctx, 3)

	if err := excel.Store(ctx, UsersExport{Chunk: 10}, "reports/users.xlsx"); err != nil {
		t.Fatal(err)
	}
	if rows := rowsOf(t, get(t, client, "local", "reports/users.xlsx"), "Users"); len(rows) != 4 {
		t.Errorf("rows = %q", rows)
	}
	if err := excel.Store(ctx, UsersExport{Chunk: 10}, "users.data", excel.Disk("public"), excel.As(excel.CSV)); err != nil {
		t.Fatal(err)
	}
	if data := get(t, client, "public", "users.data"); !strings.HasPrefix(string(data), "\"#\"") {
		t.Errorf("csv = %q", data)
	}
}

func TestODSAndHTMLAreWritten(t *testing.T) {
	client := newApp(t, nil)
	export := ArrayExport{Rows: [][]any{{"Name", "Votes", "Admin"}, {"Taylor <3", 12.5, true}}, Strict: true}
	ods, err := excel.Raw(client.Context(), export, excel.ODS)
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Contains(ods, []byte("mimetypeapplication/vnd.oasis.opendocument.spreadsheet")) {
		t.Error("the ODS file doesn't start with its mimetype")
	}
	html, err := excel.Raw(client.Context(), export, excel.HTML)
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(string(html), "<td>Taylor &lt;3</td><td>12.5</td><td>TRUE</td>") {
		t.Errorf("html = %s", html)
	}
}
