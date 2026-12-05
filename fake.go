package excel

import "context"

// CallKind is what a recorded [Call] did.
type CallKind int

// The kinds of calls a [Recorder] hears of.
const (
	// CallDownload is a call of Download.
	CallDownload CallKind = iota + 1
	// CallStore is a call of Store that wasn't queued.
	CallStore
	// CallQueue is a call of Queue, or of Store with a ShouldQueue export.
	CallQueue
	// CallRaw is a call of Raw.
	CallRaw
	// CallImport is a call of Import or Rows that wasn't queued.
	CallImport
	// CallQueueImport is a call of QueueImport, or of Import with a
	// ShouldQueue import.
	CallQueueImport
)

// Call is an export or import that a [Recorder] heard of instead of it
// running.
type Call struct {
	Kind CallKind
	// Subject is the export or import.
	Subject any
	// Path is the file's name or path, or an upload's name.
	Path string
	// Disk names the disk the file is stored on or read from, or is empty
	// for a download, raw export, upload or local file.
	Disk string
	// Type is the file's type.
	Type Type
}

// Recorder hears of exports and imports in place of their running, as
// Excel::fake() does. Install one with [Excel.Fake]; package exceltest has
// one with assertions.
type Recorder interface {
	Record(ctx context.Context, call Call)
}

// Fake installs recorder: from then on, downloads, stores, queues, raw
// exports and imports are recorded and don't run. A download answers with an
// empty file, Raw returns RAW-CONTENTS, and ToArray returns no rows. Fake
// returns false, and changes nothing, if a recorder is already installed.
func (e *Excel) Fake(recorder Recorder) bool {
	e.mu.Lock()
	defer e.mu.Unlock()
	if e.recorder != nil {
		return false
	}
	e.recorder = recorder

	return true
}

// record hands call to the recorder, and reports whether there is one.
func (e *Excel) record(ctx context.Context, call Call) bool {
	e.mu.Lock()
	recorder := e.recorder
	e.mu.Unlock()
	if recorder == nil {
		return false
	}
	recorder.Record(ctx, call)

	return true
}
