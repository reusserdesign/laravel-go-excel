package excel_test

import (
	"fmt"
	"strings"
	"testing"

	excel "github.com/reusserdesign/laravel-go-excel"
	"github.com/reusserdesign/laravel-go-excel/exceltest"
)

// recorder is a testing.TB that keeps the failures reported to it.
type recorder struct {
	testing.TB
	failures []string
}

func (r *recorder) Errorf(format string, args ...any) {
	r.failures = append(r.failures, fmt.Sprintf(format, args...))
}

func TestTheFakeRecordsInsteadOfRunning(t *testing.T) {
	client := newApp(t, nil)
	ctx := client.Context()
	fake := exceltest.New(t, client)

	client.Get("/users/export").AssertOK().AssertDownload("users.csv")
	if err := excel.Store(ctx, UsersExport{Chunk: 7}, "reports/users.xlsx", excel.Disk("public")); err != nil {
		t.Fatal(err)
	}
	if err := excel.Store(ctx, QueuedUsersExport{}, "queued.xlsx"); err != nil {
		t.Fatal(err)
	}
	raw, err := excel.Raw(ctx, ArrayExport{Strict: true}, excel.CSV)
	if err != nil || string(raw) != "RAW-CONTENTS" {
		t.Errorf("raw = %q, %v", raw, err)
	}
	if err := excel.Import(ctx, UsersImport{}, "missing.csv"); err != nil {
		t.Fatal(err)
	}
	if err := excel.Import(ctx, UsersImport{Queue: true, Chunk: 5}, "queued.csv", excel.Disk("public")); err != nil {
		t.Fatal(err)
	}

	fake.AssertDownloaded("users.csv", exceltest.Match(func(e UsersExport) bool { return e.Chunk == 100 }))
	fake.AssertStoredOn("public", "reports/users.xlsx", exceltest.Match(func(e UsersExport) bool { return e.Chunk == 7 }))
	fake.AssertQueued("queued.xlsx")
	fake.AssertExportedInRaw(func(e ArrayExport) bool { return e.Strict })
	fake.AssertImported("missing.csv")
	fake.AssertImportedOn("public", "queued.csv", exceltest.Match(func(i UsersImport) bool { return i.Queue }))
	fake.MatchByRegex()
	fake.AssertStoredOn("public", `reports/\w+\.xlsx`)
	fake.DoNotMatchByRegex()
	client.AssertDatabaseCount("users", 0)
	if len(fake.Calls()) != 6 {
		t.Errorf("calls = %v", fake.Calls())
	}
}

func TestTheFakeReportsWhatWasRecorded(t *testing.T) {
	failing := &recorder{TB: t}
	client := newApp(failing, nil)
	fake := exceltest.New(failing, client)
	if err := excel.Store(client.Context(), UsersExport{}, "users.xlsx"); err != nil {
		t.Fatal(err)
	}

	fake.AssertStored("other.xlsx")
	fake.AssertStoredOn("public", "users.xlsx")
	fake.AssertStored("users.xlsx", exceltest.Match(func(e UsersExport) bool { return e.Chunk == 1 }))
	fake.AssertDownloaded("users.xlsx")
	fake.AssertExportedInRaw[ArrayExport]()
	fake.AssertNothingExported()
	fake.AssertNothingImported()

	want := []string{
		"other.xlsx is not stored on disk local; recorded:\n  stored excel_test.UsersExport (users.xlsx) on disk local",
		"users.xlsx is not stored on disk public",
		"users.xlsx was stored on disk local, but not by a matching export or import",
		"users.xlsx is not downloaded",
		"excel_test.ArrayExport was not exported in raw",
		"expected no exports, but excel_test.UsersExport (users.xlsx) was stored",
	}
	if len(failing.failures) != len(want) {
		t.Fatalf("failures = %q", failing.failures)
	}
	for i, failure := range failing.failures {
		if !strings.Contains(failure, want[i]) {
			t.Errorf("failure %d = %q, want it to contain %q", i, failure, want[i])
		}
	}
}
