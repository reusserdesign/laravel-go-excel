package excel

import (
	"encoding/json/v2"
	"errors"
	"fmt"
	"math"
	"reflect"
	"regexp"
	"strconv"
	"strings"
	"time"

	"go.laravel.com/str"
)

// Row is a row of an import: its values by heading, with [WithHeadingRow],
// or else by position.
type Row struct {
	number   int
	values   []any
	headings []string
}

// NewRow returns a row numbered number, with values under headings, or by
// position when headings is nil. It's for tests of an import's methods.
func NewRow(number int, values []any, headings []string) Row {
	return Row{number: number, values: values, headings: headings}
}

// Number returns the row's number in its sheet, counting from 1.
func (r Row) Number() int { return r.number }

// Values returns the row's values in column order.
func (r Row) Values() []any { return r.values }

// Headings returns the headings the row is keyed by, or nil.
func (r Row) Headings() []string { return r.headings }

// index returns the position of the value under key: its heading, or its
// position as a number when the row has no headings.
func (r Row) index(key string) int {
	if r.headings == nil {
		i, err := strconv.Atoi(key)
		if err != nil {
			return -1
		}

		return i
	}
	found := -1
	for i, heading := range r.headings {
		if heading == key {
			found = i
		}
	}

	return found
}

// Has reports whether the row has a column key.
func (r Row) Has(key string) bool {
	i := r.index(key)

	return i >= 0 && (r.headings != nil || i < len(r.values))
}

// Get returns the value under key: nil for an empty cell, a string, an
// int64 or float64 for a number (dates are Excel serial numbers, which
// [Row.Time] reads), or a bool.
func (r Row) Get(key string) any {
	return r.At(r.index(key))
}

// At returns the value of the column at position i, counting from 0.
func (r Row) At(i int) any {
	if i < 0 || i >= len(r.values) {
		return nil
	}

	return r.values[i]
}

// String returns the value under key as text, or "" for an empty cell.
func (r Row) String(key string) string {
	return textOf(r.Get(key))
}

func textOf(v any) string {
	switch v := v.(type) {
	case nil:
		return ""
	case string:
		return v
	case int64:
		return strconv.FormatInt(v, 10)
	case float64:
		return strconv.FormatFloat(v, 'f', -1, 64)
	case bool:
		if v {
			return "1"
		}

		return ""
	}

	return textOf(cellValue(v))
}

// Int returns the value under key as an integer, or 0 when it isn't a
// number.
func (r Row) Int(key string) int64 {
	switch v := r.Get(key).(type) {
	case int64:
		return v
	case float64:
		return int64(v)
	case bool:
		if v {
			return 1
		}
	case string:
		s := strings.TrimSpace(v)
		if n, err := strconv.ParseInt(s, 10, 64); err == nil {
			return n
		}
		if f, err := strconv.ParseFloat(s, 64); err == nil && !math.IsInf(f, 0) && !math.IsNaN(f) {
			return int64(f)
		}
	}

	return 0
}

// Float returns the value under key as a number, or 0 when it isn't one.
func (r Row) Float(key string) float64 {
	switch v := r.Get(key).(type) {
	case int64:
		return float64(v)
	case float64:
		return v
	case bool:
		if v {
			return 1
		}
	case string:
		if f, err := strconv.ParseFloat(strings.TrimSpace(v), 64); err == nil {
			return f
		}
	}

	return 0
}

// Bool returns the value under key as a boolean: true for true, a non-zero
// number, or text such as 1, true, yes or on.
func (r Row) Bool(key string) bool {
	switch v := r.Get(key).(type) {
	case bool:
		return v
	case int64:
		return v != 0
	case float64:
		return v != 0
	case string:
		switch strings.ToLower(strings.TrimSpace(v)) {
		case "1", "true", "yes", "y", "on":
			return true
		}
	}

	return false
}

// Time returns the value under key as a time: an Excel serial date, or
// text in RFC 3339 or as 2006-01-02 15:04:05 or 2006-01-02. It is the zero
// time otherwise.
func (r Row) Time(key string) time.Time {
	switch v := r.Get(key).(type) {
	case int64:
		return ExcelToDateTime(float64(v))
	case float64:
		return ExcelToDateTime(v)
	case string:
		s := strings.TrimSpace(v)
		for _, layout := range []string{time.RFC3339Nano, time.DateTime, time.DateOnly, "2006-01-02T15:04:05", "01/02/2006"} {
			if t, err := time.Parse(layout, s); err == nil {
				return t
			}
		}
	}

	return time.Time{}
}

// IsEmpty reports whether every value of the row is empty.
func (r Row) IsEmpty() bool {
	for _, v := range r.values {
		if v != nil && v != "" {
			return false
		}
	}

	return true
}

// Map returns the row's values by heading, or by position as "0", "1" and
// so on.
func (r Row) Map() map[string]any {
	out := make(map[string]any, len(r.values))
	for i, v := range r.values {
		out[r.key(i)] = v
	}
	if r.headings != nil {
		for i, heading := range r.headings {
			if _, ok := out[heading]; !ok && i >= len(r.values) {
				out[heading] = nil
			}
		}
	}

	return out
}

// key returns the key of the column at position i.
func (r Row) key(i int) string {
	if r.headings != nil && i < len(r.headings) {
		return r.headings[i]
	}

	return strconv.Itoa(i)
}

// With returns a copy of the row with value under key, as
// PrepareForValidation may change it.
func (r Row) With(key string, value any) Row {
	values := append([]any(nil), r.values...)
	i := r.index(key)
	if i < 0 {
		if r.headings == nil {
			return r
		}
		r.headings = append(append([]string(nil), r.headings...), key)
		i = len(r.headings) - 1
	}
	for len(values) <= i {
		values = append(values, nil)
	}
	values[i] = value
	r.values = values

	return r
}

// MarshalJSON encodes the row as an object by heading, or as an array.
func (r Row) MarshalJSON() ([]byte, error) {
	if r.headings == nil {
		return json.Marshal(r.values)
	}

	return json.Marshal(r.Map(), json.Deterministic(true))
}

var _ json.Marshaler = Row{}

// Decode fills target, a pointer to a struct, from the row by its fields'
// json names (or names), converting text, numbers and booleans to each
// field's type as far as they convert: an Excel serial number or a date in
// text fills a time.Time. A value that doesn't convert returns a
// [*DecodeError] naming its field.
func (r Row) Decode(target any) error {
	v := reflect.ValueOf(target)
	if v.Kind() != reflect.Pointer || v.IsNil() || v.Elem().Kind() != reflect.Struct {
		return fmt.Errorf("excel: Decode needs a pointer to a struct, not %T", target)
	}

	return decodeStruct(v.Elem(), r.Map())
}

// DecodeError is a row's value that doesn't convert to its field's type.
type DecodeError struct {
	// Field is the field's json name.
	Field string
	Value any
	Type  reflect.Type
}

// Error names the field and the value.
func (e *DecodeError) Error() string {
	return fmt.Sprintf("excel: %v can't fill %s, a %s", e.Value, e.Field, e.Type)
}

func decodeStruct(v reflect.Value, values map[string]any) error {
	t := v.Type()
	for i := range t.NumField() {
		field := t.Field(i)
		if !field.IsExported() {
			continue
		}
		name, _, _ := strings.Cut(field.Tag.Get("json"), ",")
		if name == "-" {
			continue
		}
		if field.Anonymous && name == "" && field.Type.Kind() == reflect.Struct {
			if err := decodeStruct(v.Field(i), values); err != nil {
				return err
			}

			continue
		}
		if name == "" {
			name = field.Name
		}
		value, ok := values[name]
		if !ok {
			for key, candidate := range values {
				if strings.EqualFold(key, name) {
					value, ok = candidate, true
				}
			}
		}
		if !ok || value == nil {
			continue
		}
		if err := assign(v.Field(i), value); err != nil {
			return &DecodeError{Field: name, Value: value, Type: field.Type}
		}
	}

	return nil
}

var errNoConversion = errors.New("excel: no conversion")

// assign sets dst to value, converted to dst's type.
func assign(dst reflect.Value, value any) error {
	if dst.Kind() == reflect.Pointer {
		elem := reflect.New(dst.Type().Elem())
		if err := assign(elem.Elem(), value); err != nil {
			return err
		}
		dst.Set(elem)

		return nil
	}
	if dst.Type() == timeType {
		row := Row{values: []any{value}}
		t := row.Time("0")
		if t.IsZero() {
			return errNoConversion
		}
		dst.Set(reflect.ValueOf(t))

		return nil
	}
	row := Row{values: []any{value}}
	switch dst.Kind() {
	case reflect.Interface:
		if reflect.TypeOf(value).AssignableTo(dst.Type()) {
			dst.Set(reflect.ValueOf(value))

			return nil
		}
	case reflect.String:
		dst.SetString(textOf(value))

		return nil
	case reflect.Bool:
		switch v := value.(type) {
		case bool:
			dst.SetBool(v)
		case int64, float64:
			dst.SetBool(row.Bool("0"))
		case string:
			switch strings.ToLower(strings.TrimSpace(v)) {
			case "1", "true", "yes", "y", "on":
				dst.SetBool(true)
			case "0", "false", "no", "n", "off", "":
			default:
				return errNoConversion
			}
		}

		return nil
	case reflect.Int, reflect.Int8, reflect.Int16, reflect.Int32, reflect.Int64:
		f, ok := numberOf(value)
		if !ok || f != math.Trunc(f) || dst.OverflowInt(int64(f)) {
			return errNoConversion
		}
		dst.SetInt(int64(f))

		return nil
	case reflect.Uint, reflect.Uint8, reflect.Uint16, reflect.Uint32, reflect.Uint64:
		f, ok := numberOf(value)
		if !ok || f < 0 || f != math.Trunc(f) || dst.OverflowUint(uint64(f)) {
			return errNoConversion
		}
		dst.SetUint(uint64(f))

		return nil
	case reflect.Float32, reflect.Float64:
		f, ok := numberOf(value)
		if !ok {
			return errNoConversion
		}
		dst.SetFloat(f)

		return nil
	}
	data, err := json.Marshal(value)
	if err != nil {
		return err
	}

	return json.Unmarshal(data, dst.Addr().Interface())
}

// numberOf returns value as a number, if it is one or text that holds one.
func numberOf(value any) (float64, bool) {
	switch v := value.(type) {
	case int64:
		return float64(v), true
	case float64:
		return v, true
	case string:
		f, err := strconv.ParseFloat(strings.TrimSpace(v), 64)

		return f, err == nil && !math.IsInf(f, 0) && !math.IsNaN(f)
	}

	return 0, false
}

// slugHeading formats a heading as Laravel's Str::slug($value, '_') does:
// ASCII, lowercase, with runs of other characters as one underscore.
func slugHeading(value string, column int) string {
	s := str.ASCII(value)
	s = strings.ReplaceAll(s, "-", "_")
	s = strings.ReplaceAll(s, "@", "_at_")
	s = slugStrip.ReplaceAllString(strings.ToLower(s), "")
	s = strings.Trim(slugJoin.ReplaceAllString(s, "_"), "_")
	if s == "" {
		return strconv.Itoa(column)
	}

	return s
}

var (
	slugStrip = regexp.MustCompile(`[^_\pL\pN\s]+`)
	slugJoin  = regexp.MustCompile(`[_\s]+`)
)

// noneHeading leaves a heading as it is.
func noneHeading(value string, column int) string {
	if value == "" {
		return strconv.Itoa(column)
	}

	return value
}

// TrimCellValue is cell middleware that trims white space from text, as
// Laravel Excel's TrimCellValue does.
func TrimCellValue(value any) any {
	if s, ok := value.(string); ok {
		return strings.TrimSpace(s)
	}

	return value
}

// ConvertEmptyCellValuesToNull is cell middleware that turns empty text into
// nil, as Laravel Excel's ConvertEmptyCellValuesToNull does.
func ConvertEmptyCellValuesToNull(value any) any {
	if s, ok := value.(string); ok && s == "" {
		return nil
	}

	return value
}
