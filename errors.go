package excel

import (
	"errors"
	"fmt"
)

// NoTypeDetectedError is returned when a file's type can't be told from its
// extension and none was given with [As].
type NoTypeDetectedError struct {
	Name string
}

// Error names the file.
func (e *NoTypeDetectedError) Error() string {
	return fmt.Sprintf("excel: no type was detected for %q: pass one with excel.As, or use an extension excel.Config.ExtensionDetector knows", e.Name)
}

// UnknownSheetError is returned when a [WithMultipleSheets] import names a
// sheet the file doesn't have, and doesn't implement [SkipsUnknownSheets].
type UnknownSheetError struct {
	Sheet string
}

// Error names the sheet.
func (e *UnknownSheetError) Error() string {
	return fmt.Sprintf("excel: the file has no sheet %s", e.Sheet)
}

// NotQueueableError is returned when an export or import is queued but its
// type isn't listed in [Config.Queueable].
type NotQueueableError struct {
	Type string
}

// Error names the type.
func (e *NotQueueableError) Error() string {
	return fmt.Sprintf("excel: %s can't be queued: list a value of it in excel.Config.Queueable", e.Type)
}

var (
	// ErrNoSource is returned for an export that implements none of the
	// From concerns, or a sheet of one.
	ErrNoSource = errors.New("excel: the export has no source: implement FromCollection, FromArray, FromIterator, FromQuery or FromView")
	// ErrNoDestination is returned for an import that implements none of
	// ToModel, ToCollection, ToArray and OnEachRow, or a sheet of one.
	ErrNoDestination = errors.New("excel: the import has no destination: implement ToModel, ToCollection, ToArray or OnEachRow")
	// ErrQueueWithoutChunks is returned when a ShouldQueue import doesn't
	// implement WithChunkReading, as Laravel Excel refuses it.
	ErrQueueWithoutChunks = errors.New("excel: ShouldQueue is only supported in combination with WithChunkReading")
	// ErrUnsupportedType is returned for a type that can't be written or
	// read.
	ErrUnsupportedType = errors.New("excel: the type isn't supported")
)
