package excel_test

import (
	"archive/zip"
	"bytes"
	"context"
	"errors"
	"os"
	"slices"
	"testing"

	"golang.org/x/text/encoding/unicode"

	"go.laravel.com/db"

	excel "github.com/reusserdesign/laravel-go-excel"
)

// tableExport reads the users table without models, on its own queue.
type tableExport struct{}

type userRow struct {
	Name  string
	Votes int64
}

func (tableExport) Query(context.Context) excel.Query {
	return excel.QueryRows[userRow](db.Table("users").Select("name", "votes").OrderBy("id"))
}

func (tableExport) QueueOn() (string, string) { return "", "exports" }

func (tableExport) RegisterEvents() excel.Events {
	return excel.Events{AfterSheet: func(_ context.Context, e *excel.AfterSheet) error {
		if err := e.Sheet.Append([]any{"total", e.Sheet.HighestRow()}); err != nil {
			return err
		}

		return e.Sheet.Workbook.SetCellValue(e.Sheet.Name, "D1", e.Sheet.HighestColumn())
	}}
}

func TestTableQueriesQueuesAndAppendingInEvents(t *testing.T) {
	client := newApp(t, func(cfg *excel.Config) { cfg.Queueable = []any{tableExport{}} })
	seedUsers(t, client.Context(), 3)

	if err := excel.Queue(client.Context(), tableExport{}, "table.csv"); err != nil {
		t.Fatal(err)
	}
	want := "\"User 1\",\"\",\"\",\"B\"\n\"User 2\",\"1\",\"\",\"\"\n\"User 3\",\"2\",\"\",\"\"\n\"total\",\"3\",\"\",\"\"\n"
	if got := string(get(t, client, "local", "table.csv")); got != want {
		t.Errorf("csv = %q, want %q", got, want)
	}
}

// sheetsUsersImport imports users from the sheet named People, in queued
// chunks.
type sheetsUsersImport struct{}

func (sheetsUsersImport) Sheets() []any     { return []any{excel.Named("People", UsersImport{Chunk: 1})} }
func (sheetsUsersImport) ChunkSize() int    { return 1 }
func (sheetsUsersImport) ShouldQueue() bool { return true }

func TestQueuedImportsOfNamedSheets(t *testing.T) {
	client := newApp(t, func(cfg *excel.Config) { cfg.Queueable = []any{sheetsUsersImport{}} })
	put(t, client, "book.xlsx", xlsxOf(t, map[string][][]any{
		"Cover":  {{"ignored"}},
		"People": {{"Name", "E-mail", "Votes"}, {"Taylor", "taylor@laravel.com", 1}, {"James", "james@laravel.com", 2}},
	}, "Cover", "People"))

	if err := excel.Import(client.Context(), sheetsUsersImport{}, "book.xlsx"); err != nil {
		t.Fatal(err)
	}
	if got := names(t, client.Context()); !slices.Equal(got, []string{"Taylor", "James"}) {
		t.Errorf("users = %q", got)
	}
}

func TestAFailedChunkRaisesImportFailedAndDeletesTheFile(t *testing.T) {
	temp := t.TempDir()
	var failed []error
	client := newApp(t, func(cfg *excel.Config) {
		cfg.Queueable = []any{UsersImport{}}
		cfg.TemporaryFiles.LocalPath = temp
		cfg.Events.ImportFailed = func(_ context.Context, e *excel.ImportFailed) error {
			failed = append(failed, e.Err)
			return nil
		}
	})
	if err := os.WriteFile(temp+"/import.csv", []byte("name,e-mail\nTaylor,same@example.com\nAbigail,same@example.com\n"), 0o600); err != nil {
		t.Fatal(err)
	}
	payload := excel.Payload{Type: "github.com/reusserdesign/laravel-go-excel_test.UsersImport", Data: []byte(`{"chunk":5}`)}
	job := excel.ReadChunk{Import: payload, Temp: "import.csv", Type: excel.CSV, Entry: -1, First: 2, Last: 3}

	result := client.Attempt(job).AssertFailed()
	if err := job.Failed(client.Context(), result.Err); err != nil {
		t.Fatal(err)
	}
	if len(failed) != 1 {
		t.Errorf("ImportFailed heard %v", failed)
	}
	if _, err := os.Stat(temp + "/import.csv"); !errors.Is(err, os.ErrNotExist) {
		t.Errorf("the temporary file is left: %v", err)
	}
}

func TestUTF16CSVAndODSValueTypes(t *testing.T) {
	client := newApp(t, nil)
	encoded, err := unicode.UTF16(unicode.LittleEndian, unicode.UseBOM).NewEncoder().Bytes([]byte("name,votes\nZoë,3\n"))
	if err != nil {
		t.Fatal(err)
	}
	put(t, client, "utf16.csv", encoded)
	sheets, err := excel.Rows(client.Context(), UsersImport{}, "utf16.csv")
	if err != nil {
		t.Fatal(err)
	}
	if row := sheets[0][0]; row.Get("name") != "Zoë" || row.Get("votes") != int64(3) {
		t.Errorf("utf-16 row = %v", row.Map())
	}

	var buf bytes.Buffer
	archive := zip.NewWriter(&buf)
	content, _ := archive.Create("content.xml")
	content.Write([]byte(`<?xml version="1.0"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:spreadsheet>
<table:table table:name="Data">
<table:table-row><table:table-cell office:value-type="date" office:date-value="2026-01-01T12:00:00"/><table:table-cell office:value-type="time" office:time-value="PT06H00M00S"/><table:table-cell office:value-type="percentage" office:value="0.25"/><table:table-cell table:number-columns-repeated="2" office:value-type="string"><text:p>a<text:s text:c="2"/>b</text:p><text:p>c</text:p></table:table-cell></table:table-row>
<table:table-row table:number-rows-repeated="3"><table:table-cell/></table:table-row>
<table:table-row><table:table-cell office:value-type="boolean" office:boolean-value="true"/></table:table-row>
<table:table-row table:number-rows-repeated="1048000"><table:table-cell table:number-columns-repeated="1024"/></table:table-row>
</table:table></office:spreadsheet></office:body></office:document-content>`))
	archive.Close()
	put(t, client, "types.ods", buf.Bytes())
	sheets, err = excel.Rows(client.Context(), nil, "types.ods")
	if err != nil {
		t.Fatal(err)
	}
	rows := sheets[0]
	if len(rows) != 5 {
		t.Fatalf("rows = %d, want 5", len(rows))
	}
	want := []any{46023.5, 0.25, 0.25, "a  b\nc", "a  b\nc"}
	if !slices.Equal(rows[0].Values(), want) || rows[4].At(0) != true || !rows[1].IsEmpty() {
		t.Errorf("rows = %v ... %v", rows[0].Values(), rows[4].Values())
	}
}
