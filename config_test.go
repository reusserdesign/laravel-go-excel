package excel_test

import (
	"strings"
	"testing"
	"time"

	laravel "go.laravel.com"
	"go.laravel.com/config"
	"go.laravel.com/laraveltest"

	excel "github.com/reusserdesign/laravel-go-excel"
)

func TestRegisterRefusesBadSettings(t *testing.T) {
	for env, want := range map[string]string{
		"EXCEL_CHUNK_SIZE":            "EXCEL_CHUNK_SIZE must be positive",
		"EXCEL_TRANSACTION_HANDLER":   "EXCEL_TRANSACTION_HANDLER must be db or null",
		"EXCEL_HEADING_ROW_FORMATTER": "EXCEL_HEADING_ROW_FORMATTER names",
	} {
		value := map[string]string{"EXCEL_CHUNK_SIZE": "0", "EXCEL_TRANSACTION_HANDLER": "redis", "EXCEL_HEADING_ROW_FORMATTER": "camel"}[env]
		_, err := laravel.New(laravel.Options{Env: config.NewEnv(map[string]string{env: value}), Packages: []laravel.Package{excel.New()}})
		if err == nil || !strings.Contains(err.Error(), want) {
			t.Errorf("%s=%s: err = %v, want %q", env, value, err, want)
		}
	}
	_, err := laravel.New(laravel.Options{Env: config.NewEnv(nil), Packages: []laravel.Package{excel.New(func(cfg *excel.Config) {
		cfg.Queueable = []any{nil}
	})}})
	if err == nil || !strings.Contains(err.Error(), "Config.Queueable holds nil") {
		t.Errorf("err = %v", err)
	}
}

func TestHeadingRowFormatters(t *testing.T) {
	csv := []byte("First Name,E-mail\nTaylor,taylor@laravel.com\n")

	none := newApp(t, nil, laraveltest.Env(map[string]string{"EXCEL_HEADING_ROW_FORMATTER": "none"}))
	put(t, none, "users.csv", csv)
	sheets, err := excel.Rows(none.Context(), UsersImport{}, "users.csv")
	if err != nil {
		t.Fatal(err)
	}
	if sheets[0][0].Get("First Name") != "Taylor" {
		t.Errorf("none: %v", sheets[0][0].Map())
	}

	custom := newApp(t, func(cfg *excel.Config) {
		cfg.Imports.HeadingRowFormatter = "upper"
		cfg.Imports.HeadingRowFormatters = map[string]func(string, int) string{
			"upper": func(value string, _ int) string { return strings.ToUpper(value) },
		}
	})
	put(t, custom, "users.csv", csv)
	sheets, err = excel.Rows(custom.Context(), UsersImport{}, "users.csv")
	if err != nil {
		t.Fatal(err)
	}
	if sheets[0][0].Get("E-MAIL") != "taylor@laravel.com" {
		t.Errorf("upper: %v", sheets[0][0].Map())
	}
}

func TestTimesAreWrittenAsDates(t *testing.T) {
	client := newApp(t, nil)
	when := time.Date(2026, 3, 4, 5, 6, 7, 0, time.UTC)
	data, err := excel.Raw(client.Context(), ArrayExport{Rows: [][]any{{when}}}, excel.XLSX)
	if err != nil {
		t.Fatal(err)
	}
	put(t, client, "dates.xlsx", data)
	sheets, err := excel.Rows(client.Context(), nil, "dates.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	if got := sheets[0][0].Time("0"); !got.Equal(when) {
		t.Errorf("read back %v (%v), want %v", got, sheets[0][0].Values(), when)
	}
}
