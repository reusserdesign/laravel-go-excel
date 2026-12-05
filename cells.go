package excel

import (
	"context"
	"encoding"
	"encoding/json/v2"
	"fmt"
	"math"
	"reflect"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"time"

	"go.laravel.com/db"
	"go.laravel.com/model"
)

// Number formats, after PhpSpreadsheet's NumberFormat constants, for
// [WithColumnFormatting].
const (
	FormatGeneral             = "General"
	FormatText                = "@"
	FormatNumber              = "0"
	FormatNumber0             = "0.0"
	FormatNumber00            = "0.00"
	FormatNumberCommaSep1     = "#,##0.00"
	FormatNumberCommaSep2     = "#,##0.00_-"
	FormatPercentage          = "0%"
	FormatPercentage0         = "0.0%"
	FormatPercentage00        = "0.00%"
	FormatDateYYYYMMDD        = "yyyy-mm-dd"
	FormatDateDDMMYYYY        = "dd/mm/yyyy"
	FormatDateDMYSlash        = "d/m/yy"
	FormatDateDMYMinus        = "d-m-y"
	FormatDateDMMinus         = "d-m"
	FormatDateMYMinus         = "m-y"
	FormatDateXlsx14          = "mm-dd-yy"
	FormatDateXlsx15          = "d-mmm-yy"
	FormatDateXlsx16          = "d-mmm"
	FormatDateXlsx17          = "mmm-yy"
	FormatDateXlsx22          = "m/d/yy h:mm"
	FormatDateDatetime        = "d/m/yy h:mm"
	FormatDateTime1           = "h:mm AM/PM"
	FormatDateTime2           = "h:mm:ss AM/PM"
	FormatDateTime3           = "h:mm"
	FormatDateTime4           = "h:mm:ss"
	FormatDateTime5           = "mm:ss"
	FormatDateTime6           = "h:mm:ss"
	FormatDateTime8           = "h:mm:ss;@"
	FormatDateYYYYMMDDSlash   = "yyyy/mm/dd;@"
	FormatCurrencyUSDInteger  = "$#,##0_-"
	FormatCurrencyUSD         = "$#,##0.00_-"
	FormatCurrencyEURInteger  = "#,##0_-[$€]"
	FormatCurrencyEUR         = "#,##0.00_-[$€]"
	FormatAccountingUSD       = `_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)`
	FormatAccountingEUR       = `_("€"* #,##0.00_);_("€"* \(#,##0.00\);_("€"* "-"??_);_(@_)`
	FormatNumberCommaSepInt   = "#,##0"
	FormatScientific          = "0.00E+00"
	FormatFraction            = "# ?/?"
	FormatDateTimeISO8601Like = "yyyy-mm-dd hh:mm:ss"
)

// Query is an export's database query, read a page at a time. Build one with
// [QueryModels] or [QueryRows].
type Query interface {
	// Count returns how many rows the query matches.
	Count(ctx context.Context) (int, error)
	// Page returns at most limit rows, after skipping offset.
	Page(ctx context.Context, offset, limit int) ([]any, error)
}

// QueryModels is a query of models, which arrive at [WithMapping] as M
// values. Order the query, so its pages don't overlap.
func QueryModels[M any](query *model.Builder[M]) Query {
	return modelQuery[M]{query: query}
}

type modelQuery[M any] struct{ query *model.Builder[M] }

func (q modelQuery[M]) Count(ctx context.Context) (int, error) { return q.query.Count(ctx) }

func (q modelQuery[M]) Page(ctx context.Context, offset, limit int) ([]any, error) {
	found, err := q.query.Offset(offset).Limit(limit).Get(ctx)

	return anys(found), err
}

// QueryRows is a query of a table, whose rows are scanned into T values, as
// db.Query.Get scans them. Order the query, so its pages don't overlap.
func QueryRows[T any](query *db.Query) Query {
	return rowQuery[T]{query: query}
}

type rowQuery[T any] struct{ query *db.Query }

func (q rowQuery[T]) Count(ctx context.Context) (int, error) { return q.query.Count(ctx) }

func (q rowQuery[T]) Page(ctx context.Context, offset, limit int) ([]any, error) {
	found, err := q.query.Offset(offset).Limit(limit).Get[T](ctx)

	return anys(found), err
}

func anys[T any](items []T) []any {
	out := make([]any, len(items))
	for i, item := range items {
		out[i] = item
	}

	return out
}

// Cells returns the cells of a row of an export that has no [WithMapping]: a
// []any as it is; another slice or array as its items; a map's values in
// the order of its sorted keys; a struct's exported fields in order, leaving
// out those tagged excel:"-" or json:"-"; any other value as one cell.
func Cells(item any) []any {
	switch item := item.(type) {
	case nil:
		return nil
	case []any:
		return item
	case []string:
		return anys(item)
	}
	v := reflect.ValueOf(item)
	for v.Kind() == reflect.Pointer {
		if v.IsNil() {
			return nil
		}
		v = v.Elem()
	}
	if isScalar(v) {
		return []any{v.Interface()}
	}
	switch v.Kind() {
	case reflect.Slice, reflect.Array:
		out := make([]any, v.Len())
		for i := range out {
			out[i] = v.Index(i).Interface()
		}

		return out
	case reflect.Map:
		keys := v.MapKeys()
		slices.SortFunc(keys, func(a, b reflect.Value) int {
			return strings.Compare(fmt.Sprint(a.Interface()), fmt.Sprint(b.Interface()))
		})
		out := make([]any, len(keys))
		for i, key := range keys {
			out[i] = v.MapIndex(key).Interface()
		}

		return out
	case reflect.Struct:
		return structCells(v)
	}

	return []any{v.Interface()}
}

func structCells(v reflect.Value) []any {
	var out []any
	t := v.Type()
	for i := range t.NumField() {
		field := t.Field(i)
		if !field.IsExported() || field.Tag.Get("excel") == "-" || field.Tag.Get("json") == "-" {
			continue
		}
		if field.Anonymous && field.Type.Kind() == reflect.Struct && !isScalar(v.Field(i)) {
			out = append(out, structCells(v.Field(i))...)

			continue
		}
		out = append(out, v.Field(i).Interface())
	}

	return out
}

var (
	textMarshalerType = reflect.TypeFor[encoding.TextMarshaler]()
	stringerType      = reflect.TypeFor[fmt.Stringer]()
	timeType          = reflect.TypeFor[time.Time]()
)

// isScalar reports whether v is written as one cell, though it may be a
// struct, such as a time.Time.
func isScalar(v reflect.Value) bool {
	t := v.Type()
	switch {
	case t == timeType, t.Implements(textMarshalerType), t.Implements(stringerType):
		return true
	case t.Kind() == reflect.Slice && t.Elem().Kind() == reflect.Uint8:
		return true
	}
	switch t.Kind() {
	case reflect.Struct, reflect.Slice, reflect.Array, reflect.Map:
		return false
	}

	return true
}

// cellValue returns the value v is written as: nil, a string, a bool, an
// int64, a float64 or a time.Time.
func cellValue(v any) any {
	switch v := v.(type) {
	case nil:
		return nil
	case string:
		return v
	case bool:
		return v
	case int:
		return int64(v)
	case int8:
		return int64(v)
	case int16:
		return int64(v)
	case int32:
		return int64(v)
	case int64:
		return v
	case uint:
		return uint64ToCell(uint64(v))
	case uint8:
		return int64(v)
	case uint16:
		return int64(v)
	case uint32:
		return int64(v)
	case uint64:
		return uint64ToCell(v)
	case float32:
		return float64(v)
	case float64:
		return v
	case time.Time:
		if v.IsZero() {
			return nil
		}

		return v
	case []byte:
		return string(v)
	case encoding.TextMarshaler:
		text, err := v.MarshalText()
		if err != nil {
			return err.Error()
		}

		return string(text)
	case fmt.Stringer:
		return v.String()
	case error:
		return v.Error()
	}
	rv := reflect.ValueOf(v)
	switch rv.Kind() {
	case reflect.Pointer, reflect.Interface:
		if rv.IsNil() {
			return nil
		}

		return cellValue(rv.Elem().Interface())
	case reflect.String:
		return rv.String()
	case reflect.Bool:
		return rv.Bool()
	case reflect.Int, reflect.Int8, reflect.Int16, reflect.Int32, reflect.Int64:
		return rv.Int()
	case reflect.Uint, reflect.Uint8, reflect.Uint16, reflect.Uint32, reflect.Uint64:
		return uint64ToCell(rv.Uint())
	case reflect.Float32, reflect.Float64:
		return rv.Float()
	}
	data, err := json.Marshal(v)
	if err != nil {
		return fmt.Sprint(v)
	}

	return string(data)
}

func uint64ToCell(v uint64) any {
	if v > math.MaxInt64 {
		return strconv.FormatUint(v, 10)
	}

	return int64(v)
}

// numeric matches what PhpSpreadsheet's DefaultValueBinder takes for a
// number.
var numeric = regexp.MustCompile(`^[+-]?(\d+\.?\d*|\d*\.?\d+)([Ee][-+]?[0-2]?\d{1,3})?$`)

// bind returns the value a string becomes, as PhpSpreadsheet's
// DefaultValueBinder binds it: a number when it looks like one (but not
// with a leading zero, such as a phone number), else the string. formula
// reports a string that starts with =.
func bind(s string) (value any, formula bool) {
	if len(s) > 1 && s[0] == '=' {
		return s, true
	}
	if !numeric.MatchString(s) {
		return s, false
	}
	digits := strings.TrimLeft(s, "+-")
	if len(digits) > 1 && digits[0] == '0' && digits[1] != '.' {
		return s, false
	}
	if !strings.ContainsAny(s, ".eE") {
		if n, err := strconv.ParseInt(s, 10, 64); err == nil {
			return n, false
		}
	}
	if f, err := strconv.ParseFloat(s, 64); err == nil && !math.IsInf(f, 0) {
		return f, false
	}

	return s, false
}

// looselyNull reports whether v equals null in PHP's loose comparison, as
// cells are left empty without strict null comparison: nil, false, zero
// and the empty string.
func looselyNull(v any) bool {
	switch v := v.(type) {
	case nil:
		return true
	case bool:
		return !v
	case int64:
		return v == 0
	case float64:
		return v == 0
	case string:
		return v == ""
	}

	return false
}

// excelEpoch is day 0 of Excel's 1900 date system, which counts the
// 29 February 1900 that never was.
var excelEpoch = time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC)

// DateTimeToExcel returns t as an Excel serial date: days since 1900, with
// the time of day as the fraction, as PhpSpreadsheet's
// Date::dateTimeToExcel does. Give the cell a date format to show it.
func DateTimeToExcel(t time.Time) float64 {
	wall := time.Date(t.Year(), t.Month(), t.Day(), t.Hour(), t.Minute(), t.Second(), t.Nanosecond(), time.UTC)
	days := wall.Sub(excelEpoch).Hours() / 24
	if wall.Before(time.Date(1900, 3, 1, 0, 0, 0, 0, time.UTC)) {
		days--
	}

	return days
}

// ExcelToDateTime returns the time of an Excel serial date, in UTC, as
// PhpSpreadsheet's Date::excelToDateTimeObject does.
func ExcelToDateTime(serial float64) time.Time {
	if serial < 61 {
		serial++
	}
	days := math.Floor(serial)
	nanos := math.Round((serial - days) * 86400 * 1e3)

	return excelEpoch.AddDate(0, 0, int(days)).Add(time.Duration(nanos) * time.Millisecond)
}
