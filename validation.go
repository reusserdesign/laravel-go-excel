package excel

import (
	"context"
	"encoding/json/v2"
	"errors"
	"fmt"
	"net/http"
	"reflect"
	"strconv"
	"strings"

	"go.laravel.com/validation"
)

// Failure is a row that failed validation, after Laravel Excel's Failure.
type Failure struct {
	// Row is the row's number.
	Row int
	// Attribute is the field that failed, by its json name.
	Attribute string
	// Errors are the field's messages.
	Errors []string
	// Values are the row's values.
	Values map[string]any
}

// Message returns the failure as Laravel Excel words it: "There was an error
// on row 2. The email field is required."
func (f Failure) Message() string {
	return fmt.Sprintf("There was an error on row %d. %s", f.Row, strings.Join(f.Errors, " "))
}

// ValidationError is returned when rows of a [WithValidation] import fail
// validation, after Laravel Excel's ValidationException. web.Fail answers it
// with 422; pass its Errors to web.InvalidErrors to list them.
type ValidationError struct {
	failures []Failure
}

// Failures returns the failed rows.
func (e *ValidationError) Failures() []Failure {
	return e.failures
}

// Errors returns the failures as validation errors, under "row.attribute"
// keys such as "2.email", each message starting with the row.
func (e *ValidationError) Errors() validation.Errors {
	var out validation.Errors
	for _, f := range e.failures {
		for _, message := range f.Errors {
			out.Add(strconv.Itoa(f.Row)+"."+f.Attribute, fmt.Sprintf("There was an error on row %d. %s", f.Row, message))
		}
	}

	return out
}

// Error is the first failure's message, and how many more there are.
func (e *ValidationError) Error() string {
	if len(e.failures) == 0 {
		return "excel: the rows are invalid"
	}
	message := e.failures[0].Message()
	switch more := len(e.failures) - 1; {
	case more == 1:
		message += " (and 1 more error)"
	case more > 1:
		message += fmt.Sprintf(" (and %d more errors)", more)
	}

	return message
}

// StatusCode is 422.
func (e *ValidationError) StatusCode() int {
	return http.StatusUnprocessableEntity
}

// validate checks each row against the struct the import's
// ValidationTarget returns, and returns the rows that passed and the
// failures of those that didn't.
func validate(ctx context.Context, imp any, with WithValidation, rows []Row) ([]Row, []Failure, error) {
	target := reflect.TypeOf(with.ValidationTarget())
	if target == nil || target.Kind() != reflect.Pointer || target.Elem().Kind() != reflect.Struct {
		return nil, nil, fmt.Errorf("excel: ValidationTarget must return a pointer to a struct, not %v", target)
	}
	prepare, _ := imp.(PrepareForValidation)
	passed := make([]Row, 0, len(rows))
	var failures []Failure
	for _, row := range rows {
		checked := row
		if prepare != nil {
			checked = prepare.PrepareForValidation(row)
		}
		values := checked.Map()
		value := reflect.New(target.Elem())
		if err := checked.Decode(value.Interface()); err != nil {
			attribute := ""
			if decodeErr, ok := errors.AsType[*DecodeError](err); ok {
				attribute = decodeErr.Field
			}
			failures = append(failures, Failure{
				Row: row.number, Attribute: attribute, Values: values,
				Errors: []string{fmt.Sprintf("The %s field is invalid.", strings.ReplaceAll(attribute, "_", " "))},
			})

			continue
		}
		failed, err := validation.Validator{}.Validate(ctx, validation.Input{Target: value.Interface(), Data: dataOf(values)})
		if err != nil {
			return nil, nil, err
		}
		if len(failed) == 0 {
			passed = append(passed, row)

			continue
		}
		for _, field := range failed {
			failures = append(failures, Failure{Row: row.number, Attribute: field.Field, Errors: field.Messages, Values: values})
		}
	}

	return passed, failures, nil
}

// dataOf returns a row's values as validation reads request data: present
// unless empty, with numbers as JSON decodes them.
func dataOf(values map[string]any) map[string]any {
	present := make(map[string]any, len(values))
	for key, v := range values {
		if v != nil && v != "" {
			present[key] = v
		}
	}
	data, err := json.Marshal(present)
	if err != nil {
		return present
	}
	var out map[string]any
	if json.Unmarshal(data, &out) != nil {
		return present
	}

	return out
}
