// Package exceltest replaces an application's exports and imports with a
// [Fake] that records them instead of writing or reading files, as
// Excel::fake() does in Laravel Excel:
//
//	func TestExportingUsers(t *testing.T) {
//		client := laraveltest.New(t, bootstrap.Options())
//		excel := exceltest.New(t, client)
//
//		client.Get("/users/export").AssertOK()
//
//		excel.AssertDownloaded("users.xlsx", exceltest.Match(func(e exports.UsersExport) bool {
//			return e.Year == 2026
//		}))
//	}
package exceltest

import (
	"context"
	"fmt"
	"reflect"
	"regexp"
	"slices"
	"strings"
	"sync"
	"testing"

	"go.laravel.com/config"

	excel "github.com/reusserdesign/laravel-go-excel"
)

// Fake records exports and imports. Its assertions fail the test given to
// [New]. It is safe for concurrent use.
type Fake struct {
	t           testing.TB
	defaultDisk string

	mu    sync.Mutex
	calls []excel.Call
	regex bool
}

// New installs a [Fake] on the application client tests, and returns it. It
// fails the test if the application already has one.
func New(t testing.TB, client interface{ Context() context.Context }) *Fake {
	t.Helper()
	ctx := client.Context()
	f := &Fake{t: t, defaultDisk: config.From(ctx).Filesystems.Default}
	if !excel.From(ctx).Fake(f) {
		t.Fatal("exceltest.New: the application under test has an Excel fake already, from an earlier call: keep the fake that call returned, and assert on it")
	}

	return f
}

// Record keeps a call. The application calls it in place of exporting or
// importing.
func (f *Fake) Record(_ context.Context, call excel.Call) {
	f.mu.Lock()
	defer f.mu.Unlock()
	f.calls = append(f.calls, call)
}

// Calls returns the recorded calls, in order.
func (f *Fake) Calls() []excel.Call {
	f.mu.Lock()
	defer f.mu.Unlock()

	return append([]excel.Call(nil), f.calls...)
}

// MatchByRegex makes the assertions take file names and paths as regular
// expressions, such as `users-\d+\.xlsx`.
func (f *Fake) MatchByRegex() {
	f.mu.Lock()
	defer f.mu.Unlock()
	f.regex = true
}

// DoNotMatchByRegex makes the assertions take file names and paths as they
// are, as they do unless MatchByRegex was called.
func (f *Fake) DoNotMatchByRegex() {
	f.mu.Lock()
	defer f.mu.Unlock()
	f.regex = false
}

// Match returns a match function for the assertions that matches an export
// or import of type E that match reports true for.
func Match[E any](match func(E) bool) func(any) bool {
	return func(subject any) bool {
		typed, ok := subject.(E)

		return ok && match(typed)
	}
}

// AssertDownloaded asserts that a file named fileName was downloaded, of an
// export that every match function reports true for.
func (f *Fake) AssertDownloaded(fileName string, match ...func(export any) bool) {
	f.t.Helper()
	f.assert("downloaded", fileName, nil, match, excel.CallDownload)
}

// AssertStored asserts that a file was stored at filePath on the default
// disk, of an export that every match function reports true for.
func (f *Fake) AssertStored(filePath string, match ...func(export any) bool) {
	f.t.Helper()
	f.assert("stored", filePath, []string{f.defaultDisk}, match, excel.CallStore)
}

// AssertStoredOn asserts that a file was stored at filePath on disk.
func (f *Fake) AssertStoredOn(disk, filePath string, match ...func(export any) bool) {
	f.t.Helper()
	f.assert("stored", filePath, []string{disk}, match, excel.CallStore)
}

// AssertQueued asserts that an export was queued to be stored at filePath
// on the default disk.
func (f *Fake) AssertQueued(filePath string, match ...func(export any) bool) {
	f.t.Helper()
	f.assert("queued", filePath, []string{f.defaultDisk}, match, excel.CallQueue)
}

// AssertQueuedOn asserts that an export was queued to be stored at filePath
// on disk.
func (f *Fake) AssertQueuedOn(disk, filePath string, match ...func(export any) bool) {
	f.t.Helper()
	f.assert("queued", filePath, []string{disk}, match, excel.CallQueue)
}

// AssertImported asserts that a file at filePath on the default disk, on
// this machine or uploaded was imported, or queued to be imported, into an
// import that every match function reports true for.
func (f *Fake) AssertImported(filePath string, match ...func(imp any) bool) {
	f.t.Helper()
	f.assert("imported", filePath, []string{f.defaultDisk, ""}, match, excel.CallImport, excel.CallQueueImport)
}

// AssertImportedOn asserts that a file at filePath on disk was imported.
func (f *Fake) AssertImportedOn(disk, filePath string, match ...func(imp any) bool) {
	f.t.Helper()
	f.assert("imported", filePath, []string{disk}, match, excel.CallImport, excel.CallQueueImport)
}

// AssertExportedInRaw asserts that an export of type E was exported with
// Raw, matching every match function.
func (f *Fake) AssertExportedInRaw[E any](match ...func(E) bool) {
	f.t.Helper()
	for _, call := range f.Calls() {
		export, ok := call.Subject.(E)
		if call.Kind != excel.CallRaw || !ok {
			continue
		}
		if matchesAll(export, match) {
			return
		}
		f.t.Errorf("exceltest: %s was exported in raw, but didn't match", typeName[E]())

		return
	}
	f.t.Errorf("exceltest: %s was not exported in raw", typeName[E]())
}

// AssertNothingExported asserts that nothing was downloaded, stored, queued
// or exported in raw.
func (f *Fake) AssertNothingExported() {
	f.t.Helper()
	for _, call := range f.Calls() {
		if call.Kind != excel.CallImport && call.Kind != excel.CallQueueImport {
			f.t.Errorf("exceltest: expected no exports, but %s was %s", describe(call), verb(call.Kind))

			return
		}
	}
}

// AssertNothingImported asserts that nothing was imported.
func (f *Fake) AssertNothingImported() {
	f.t.Helper()
	for _, call := range f.Calls() {
		if call.Kind == excel.CallImport || call.Kind == excel.CallQueueImport {
			f.t.Errorf("exceltest: expected no imports, but %s was imported", describe(call))

			return
		}
	}
}

// assert fails the test unless a call of one of kinds was made for path on
// one of disks (any disk when nil) that matches.
func (f *Fake) assert(what, path string, disks []string, match []func(any) bool, kinds ...excel.CallKind) {
	f.t.Helper()
	f.mu.Lock()
	calls, regex := append([]excel.Call(nil), f.calls...), f.regex
	f.mu.Unlock()
	var pattern *regexp.Regexp
	if regex {
		var err error
		if pattern, err = regexp.Compile("^" + path + "$"); err != nil {
			f.t.Fatalf("exceltest: %q isn't a regular expression: %v", path, err)
		}
	}
	found := false
	for _, call := range calls {
		if !slices.Contains(kinds, call.Kind) || (disks != nil && !slices.Contains(disks, call.Disk)) {
			continue
		}
		if pattern != nil && !pattern.MatchString(call.Path) || pattern == nil && call.Path != path {
			continue
		}
		found = true
		if matchesAll(call.Subject, match) {
			return
		}
	}
	where := ""
	if disks != nil && disks[0] != "" {
		where = " on disk " + disks[0]
	}
	if found {
		f.t.Errorf("exceltest: %s was %s%s, but not by a matching export or import", path, what, where)

		return
	}
	f.t.Errorf("exceltest: %s is not %s%s%s", path, what, where, recorded(calls))
}

func matchesAll[S any](subject S, match []func(S) bool) bool {
	for _, m := range match {
		if !m(subject) {
			return false
		}
	}

	return true
}

func typeName[E any]() string {
	return reflect.TypeFor[E]().String()
}

func verb(kind excel.CallKind) string {
	switch kind {
	case excel.CallDownload:
		return "downloaded"
	case excel.CallStore:
		return "stored"
	case excel.CallQueue:
		return "queued"
	case excel.CallRaw:
		return "exported in raw"
	}

	return "imported"
}

func describe(call excel.Call) string {
	name := fmt.Sprintf("%T", call.Subject)
	if call.Path != "" {
		name += " (" + call.Path + ")"
	}

	return name
}

// recorded lists what was recorded, for a failure message.
func recorded(calls []excel.Call) string {
	if len(calls) == 0 {
		return ": nothing was exported or imported"
	}
	var lines []string
	for _, call := range calls {
		line := "  " + verb(call.Kind) + " " + describe(call)
		if call.Disk != "" {
			line += " on disk " + call.Disk
		}
		lines = append(lines, line)
	}

	return "; recorded:\n" + strings.Join(lines, "\n")
}
