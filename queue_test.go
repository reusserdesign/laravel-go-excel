package excel_test

import (
	"context"
	"errors"
	"os"
	"slices"
	"strings"
	"testing"

	excel "github.com/reusserdesign/laravel-go-excel"
)

// QueuedUsersExport is a UsersExport that Store queues, with a second sheet.
type QueuedUsersExport struct {
	Chunk int `json:"chunk"`
}

func (QueuedUsersExport) ShouldQueue() bool { return true }

func (e QueuedUsersExport) Sheets() []any {
	return []any{UsersExport{Chunk: e.Chunk}, summarySheet{}}
}

type summarySheet struct{}

func (summarySheet) Array(context.Context) ([][]any, error) { return [][]any{{"total", 5}}, nil }
func (summarySheet) Title() string                          { return "Summary" }
func (summarySheet) ShouldAutoSize() bool                   { return true }

func TestQueuedExportsAppendEachChunkInAJob(t *testing.T) {
	temp := t.TempDir()
	var sheets []string
	client := newApp(t, func(cfg *excel.Config) {
		cfg.Queueable = []any{QueuedUsersExport{}, UsersExport{}}
		cfg.TemporaryFiles.LocalPath = temp
		cfg.Events.AfterSheet = func(_ context.Context, e *excel.AfterSheet) error {
			sheets = append(sheets, e.Sheet.Name)
			return nil
		}
	})
	ctx := client.Context()
	seedUsers(t, ctx, 5)

	if err := excel.Store(ctx, QueuedUsersExport{Chunk: 2}, "exports/users.xlsx", excel.Disk("public")); err != nil {
		t.Fatal(err)
	}
	data := get(t, client, "public", "exports/users.xlsx")
	users := rowsOf(t, data, "Users")
	if len(users) != 6 || users[5][1] != "User 5" {
		t.Errorf("users = %q", users)
	}
	if summary := rowsOf(t, data, "Summary"); !slices.Equal(summary[0], []string{"total", "5"}) {
		t.Errorf("summary = %q", summary)
	}
	if !slices.Equal(sheets, []string{"Users", "Summary"}) {
		t.Errorf("AfterSheet heard %q", sheets)
	}
	if left, _ := os.ReadDir(temp); len(left) != 0 {
		t.Errorf("temporary files were left: %v", left)
	}

	if err := excel.Queue(ctx, UsersExport{Chunk: 3}, "users.csv"); err != nil {
		t.Fatal(err)
	}
	if csv := string(get(t, client, "local", "users.csv")); strings.Count(csv, "\n") != 6 {
		t.Errorf("csv = %q", csv)
	}
}

func TestQueuedExportsKeepTemporaryFilesOnARemoteDisk(t *testing.T) {
	client := newApp(t, func(cfg *excel.Config) {
		cfg.Queueable = []any{UsersExport{}}
		cfg.TemporaryFiles.RemoteDisk = "public"
		cfg.TemporaryFiles.RemotePrefix = "excel-tmp"
	})
	seedUsers(t, client.Context(), 3)
	if err := excel.Queue(client.Context(), UsersExport{Chunk: 1}, "users.xlsx"); err != nil {
		t.Fatal(err)
	}
	if rows := rowsOf(t, get(t, client, "local", "users.xlsx"), "Users"); len(rows) != 4 {
		t.Errorf("rows = %q", rows)
	}
}

func TestQueueRefusesUnlistedTypes(t *testing.T) {
	client := newApp(t, nil)
	var notQueueable *excel.NotQueueableError
	if err := excel.Queue(client.Context(), UsersExport{}, "users.xlsx"); !errors.As(err, &notQueueable) {
		t.Errorf("err = %v, want NotQueueableError", err)
	} else if !strings.HasSuffix(notQueueable.Type, "laravel-go-excel_test.UsersExport") {
		t.Errorf("type = %q", notQueueable.Type)
	}
}
