package excel

import (
	"bufio"
	"bytes"
	"fmt"
	"io"
	"strings"
	"unicode/utf8"

	"github.com/xuri/excelize/v2"
	"golang.org/x/text/encoding"
	"golang.org/x/text/encoding/htmlindex"
	"golang.org/x/text/encoding/unicode"
	"golang.org/x/text/transform"
)

// writers write a workbook as each type.
var writers = map[Type]func(w io.Writer, f *excelize.File, csv CSVSettings) error{
	XLSX: func(w io.Writer, f *excelize.File, _ CSVSettings) error { return f.Write(w) },
	CSV:  writeCSV,
	TSV:  writeCSV,
	ODS:  writeODS,
	HTML: writeHTML,
}

// writeCSV writes the first sheet of f as PhpSpreadsheet's CSV writer
// writes it: every value enclosed, each row as wide as the widest.
func writeCSV(w io.Writer, f *excelize.File, settings CSVSettings) error {
	if settings.ExcelCompatibility {
		settings.UseBOM, settings.IncludeSeparatorLine = true, true
		settings.Enclosure, settings.Delimiter, settings.LineEnding = `"`, ";", "\r\n"
	}
	settings.Delimiter = cmpString(settings.Delimiter, ",")
	settings.LineEnding = cmpString(settings.LineEnding, "\n")

	out, err := encodeTo(w, settings.OutputEncoding)
	if err != nil {
		return err
	}
	buffered := bufio.NewWriter(out)
	if settings.UseBOM {
		buffered.WriteString("\uFEFF")
	}
	if settings.IncludeSeparatorLine {
		buffered.WriteString("sep=" + settings.Delimiter + settings.LineEnding)
	}
	sheet := f.GetSheetName(0)
	rows, err := f.GetRows(sheet)
	if err != nil {
		return err
	}
	width := 0
	for _, row := range rows {
		width = max(width, len(row))
	}
	enclose := func(value string) string {
		if settings.Enclosure == "" {
			return value
		}

		return settings.Enclosure + strings.ReplaceAll(value, settings.Enclosure, settings.Enclosure+settings.Enclosure) + settings.Enclosure
	}
	for r, row := range rows {
		for c := range width {
			if c > 0 {
				buffered.WriteString(settings.Delimiter)
			}
			value := ""
			if c < len(row) {
				value = row[c]
			}
			if value == "" {
				cell, _ := excelize.CoordinatesToCellName(c+1, r+1)
				if formula, _ := f.GetCellFormula(sheet, cell); formula != "" {
					value = "=" + formula
				}
			}
			buffered.WriteString(enclose(value))
		}
		buffered.WriteString(settings.LineEnding)
	}
	if err := buffered.Flush(); err != nil {
		return err
	}
	if closer, ok := out.(io.Closer); ok && out != w {
		return closer.Close()
	}

	return nil
}

func cmpString(s, fallback string) string {
	if s == "" {
		return fallback
	}

	return s
}

// encodingOf returns the character set named name, or nil for UTF-8.
func encodingOf(name string) (encoding.Encoding, error) {
	switch strings.ToUpper(strings.ReplaceAll(name, "_", "-")) {
	case "", "UTF-8", "UTF8", "GUESS":
		return nil, nil
	case "UTF-16LE":
		return unicode.UTF16(unicode.LittleEndian, unicode.IgnoreBOM), nil
	case "UTF-16BE":
		return unicode.UTF16(unicode.BigEndian, unicode.IgnoreBOM), nil
	}
	enc, err := htmlindex.Get(name)
	if err != nil {
		return nil, fmt.Errorf("excel: the character set %q isn't known", name)
	}

	return enc, nil
}

// encodeTo returns a writer that writes to w in the character set named
// name.
func encodeTo(w io.Writer, name string) (io.Writer, error) {
	enc, err := encodingOf(name)
	if err != nil || enc == nil {
		return w, err
	}

	return transform.NewWriter(w, enc.NewEncoder()), nil
}

// decode returns data as UTF-8 text: from the character set named name,
// else from the one its byte order mark names, else as it is.
func decode(data []byte, name string) ([]byte, error) {
	enc, err := encodingOf(name)
	if err != nil {
		return nil, err
	}
	if enc == nil {
		switch {
		case bytes.HasPrefix(data, []byte{0xEF, 0xBB, 0xBF}):
			return data[3:], nil
		case bytes.HasPrefix(data, []byte{0xFF, 0xFE}):
			enc, data = unicode.UTF16(unicode.LittleEndian, unicode.IgnoreBOM), data[2:]
		case bytes.HasPrefix(data, []byte{0xFE, 0xFF}):
			enc, data = unicode.UTF16(unicode.BigEndian, unicode.IgnoreBOM), data[2:]
		default:
			return data, nil
		}
	}
	decoded, _, err := transform.Bytes(enc.NewDecoder(), data)
	if err != nil {
		return nil, err
	}

	return bytes.TrimPrefix(decoded, []byte("\uFEFF")), nil
}

// csvSource is a CSV file read into rows of values.
type csvSource struct {
	rows [][]any
}

// readCSV reads a CSV file as PhpSpreadsheet's CSV reader does: values that
// look like numbers become numbers, empty values are nil, and a sep= first
// line sets the delimiter. An empty delimiter is guessed.
func readCSV(data []byte, settings CSVSettings) (*csvSource, error) {
	text, err := decode(data, settings.InputEncoding)
	if err != nil {
		return nil, err
	}
	content := string(text)
	first, rest, _ := strings.Cut(content, "\n")
	if line := strings.TrimRight(first, "\r"); strings.HasPrefix(line, "sep=") && utf8.RuneCountInString(line) == 5 {
		settings.Delimiter, content = line[4:], rest
	}
	if settings.Delimiter == "" {
		settings.Delimiter = guessDelimiter(content)
	}
	records := parseCSV(content, settings)
	src := &csvSource{rows: make([][]any, len(records))}
	for i, record := range records {
		row := make([]any, len(record))
		for j, value := range record {
			if value != "" {
				row[j], _ = bind(value)
			}
		}
		src.rows[i] = row
	}

	return src, nil
}

// guessDelimiter returns the delimiter that the first line of content holds
// most of, of those PhpSpreadsheet guesses between.
func guessDelimiter(content string) string {
	first, _, _ := strings.Cut(content, "\n")
	best, count := ",", 0
	for _, candidate := range []string{",", ";", "\t", "|", ":"} {
		if n := strings.Count(first, candidate); n > count {
			best, count = candidate, n
		}
	}

	return best
}

// parseCSV splits content into records, with values enclosed by the
// enclosure, which a doubled enclosure or the escape character escapes.
func parseCSV(content string, settings CSVSettings) [][]string {
	delimiter := settings.Delimiter
	enclosure, escape := settings.Enclosure, settings.EscapeCharacter
	var records [][]string
	var record []string
	var value strings.Builder
	quoted, inQuotes, started := false, false, false
	endValue := func() {
		record = append(record, value.String())
		value.Reset()
		quoted, started = false, false
	}
	endRecord := func() {
		endValue()
		records = append(records, record)
		record = nil
	}
	for i := 0; i < len(content); {
		rest := content[i:]
		if inQuotes {
			switch {
			case escape != "" && escape != enclosure && strings.HasPrefix(rest, escape+enclosure):
				value.WriteString(escape + enclosure)
				i += len(escape) + len(enclosure)
			case strings.HasPrefix(rest, enclosure+enclosure):
				value.WriteString(enclosure)
				i += 2 * len(enclosure)
			case strings.HasPrefix(rest, enclosure):
				inQuotes = false
				i += len(enclosure)
			default:
				_, size := utf8.DecodeRuneInString(rest)
				value.WriteString(rest[:size])
				i += size
			}

			continue
		}
		switch {
		case enclosure != "" && !started && strings.HasPrefix(rest, enclosure):
			inQuotes, quoted, started = true, true, true
			i += len(enclosure)
		case strings.HasPrefix(rest, delimiter):
			endValue()
			i += len(delimiter)
		case rest[0] == '\r' && strings.HasPrefix(rest, "\r\n"):
			endRecord()
			i += 2
		case rest[0] == '\n' || rest[0] == '\r':
			endRecord()
			i++
		default:
			_, size := utf8.DecodeRuneInString(rest)
			if !quoted {
				value.WriteString(rest[:size])
			}
			started = true
			i += size
		}
	}
	if started || len(record) > 0 || value.Len() > 0 {
		endRecord()
	}

	return records
}
