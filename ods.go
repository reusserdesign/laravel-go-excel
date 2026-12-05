package excel

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"regexp"
	"strconv"
	"strings"
	"time"

	"github.com/xuri/excelize/v2"
)

const odsMimetype = "application/vnd.oasis.opendocument.spreadsheet"

const odsManifest = `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
 <manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>
 <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>
`

// writeODS writes each sheet of f as an OpenDocument spreadsheet: numbers,
// booleans and text, without styles.
func writeODS(w io.Writer, f *excelize.File, _ CSVSettings) error {
	var content bytes.Buffer
	content.WriteString(`<?xml version="1.0" encoding="UTF-8"?>` + "\n" +
		`<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ` +
		`xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ` +
		`xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2">` +
		`<office:body><office:spreadsheet>`)
	for _, name := range f.GetSheetList() {
		rows, err := f.GetRows(name, excelize.Options{RawCellValue: true})
		if err != nil {
			return err
		}
		content.WriteString(`<table:table table:name="` + escapeXML(name) + `">`)
		for r, row := range rows {
			content.WriteString("<table:table-row>")
			for c, raw := range row {
				cell, _ := excelize.CoordinatesToCellName(c+1, r+1)
				if raw == "" {
					formula, _ := f.GetCellFormula(name, cell)
					if formula == "" {
						content.WriteString("<table:table-cell/>")

						continue
					}
					raw = "=" + formula
				}
				typ, err := f.GetCellType(name, cell)
				if err != nil {
					return err
				}
				switch {
				case typ == excelize.CellTypeBool:
					value := "false"
					if raw == "1" || strings.EqualFold(raw, "true") {
						value = "true"
					}
					fmt.Fprintf(&content, `<table:table-cell office:value-type="boolean" office:boolean-value="%s"><text:p>%s</text:p></table:table-cell>`, value, strings.ToUpper(value))
				case (typ == excelize.CellTypeNumber || typ == excelize.CellTypeUnset) && numeric.MatchString(raw):
					fmt.Fprintf(&content, `<table:table-cell office:value-type="float" office:value="%s"><text:p>%s</text:p></table:table-cell>`, raw, raw)
				default:
					content.WriteString(`<table:table-cell office:value-type="string">`)
					for line := range strings.SplitSeq(raw, "\n") {
						content.WriteString("<text:p>" + escapeXML(line) + "</text:p>")
					}
					content.WriteString("</table:table-cell>")
				}
			}
			content.WriteString("</table:table-row>")
		}
		if len(rows) == 0 {
			content.WriteString("<table:table-row><table:table-cell/></table:table-row>")
		}
		content.WriteString("</table:table>")
	}
	content.WriteString("</office:spreadsheet></office:body></office:document-content>")

	archive := zip.NewWriter(w)
	mimetype, err := archive.CreateHeader(&zip.FileHeader{Name: "mimetype", Method: zip.Store})
	if err != nil {
		return err
	}
	if _, err := io.WriteString(mimetype, odsMimetype); err != nil {
		return err
	}
	for _, file := range []struct{ name, body string }{
		{"META-INF/manifest.xml", odsManifest},
		{"content.xml", content.String()},
	} {
		part, err := archive.Create(file.name)
		if err != nil {
			return err
		}
		if _, err := io.WriteString(part, file.body); err != nil {
			return err
		}
	}

	return archive.Close()
}

func escapeXML(s string) string {
	var b strings.Builder
	_ = xml.EscapeText(&b, []byte(s))

	return b.String()
}

// odsSource is an OpenDocument spreadsheet read into sheets of rows.
type odsSource struct {
	names []string
	rows  [][][]any
}

// maxRepeat caps how many times one repeated row or cell is copied, as
// files repeat empty rows to the end of the sheet.
const maxRepeat = 10000

// readODS reads an OpenDocument spreadsheet's content.xml. Numbers become
// float64 or int64, booleans bool, dates and times Excel serial numbers, and
// text strings.
func readODS(data []byte) (*odsSource, error) {
	archive, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, fmt.Errorf("excel: the file isn't an OpenDocument spreadsheet: %w", err)
	}
	file, err := archive.Open("content.xml")
	if err != nil {
		return nil, fmt.Errorf("excel: the file isn't an OpenDocument spreadsheet: %w", err)
	}
	defer file.Close()

	src := &odsSource{}
	decoder := xml.NewDecoder(file)
	var (
		rows                  [][]any
		row                   []any
		rowRepeat, cellRepeat int
		cellValue             any
		text                  strings.Builder
		paragraphs            int
		inCell                bool
		pendingEmptyRows      int
	)
	attr := func(e xml.StartElement, local string) string {
		for _, a := range e.Attr {
			if a.Name.Local == local {
				return a.Value
			}
		}

		return ""
	}
	repeat := func(e xml.StartElement, local string) int {
		n, err := strconv.Atoi(attr(e, local))
		if err != nil || n < 1 {
			return 1
		}

		return min(n, maxRepeat)
	}
	for {
		token, err := decoder.Token()
		if err == io.EOF {
			break
		}
		if err != nil {
			return nil, err
		}
		switch t := token.(type) {
		case xml.StartElement:
			switch t.Name.Local {
			case "table":
				if t.Name.Space == "urn:oasis:names:tc:opendocument:xmlns:table:1.0" {
					src.names = append(src.names, attr(t, "name"))
					rows, pendingEmptyRows = nil, 0
				}
			case "table-row":
				row, rowRepeat = nil, repeat(t, "number-rows-repeated")
			case "table-cell", "covered-table-cell":
				inCell, cellRepeat = true, repeat(t, "number-columns-repeated")
				text.Reset()
				paragraphs = 0
				cellValue = odsValue(attr(t, "value-type"), t, attr)
			case "p":
				if inCell {
					if paragraphs > 0 {
						text.WriteByte('\n')
					}
					paragraphs++
				}
			case "s":
				if inCell {
					text.WriteString(strings.Repeat(" ", repeat(t, "c")))
				}
			case "tab":
				if inCell {
					text.WriteByte('\t')
				}
			case "line-break":
				if inCell {
					text.WriteByte('\n')
				}
			}
		case xml.CharData:
			if inCell {
				text.Write(t)
			}
		case xml.EndElement:
			switch t.Name.Local {
			case "table-cell", "covered-table-cell":
				value := cellValue
				if value == nil && text.Len() > 0 {
					value = text.String()
				}
				for range cellRepeat {
					row = append(row, value)
				}
				inCell = false
			case "table-row":
				for len(row) > 0 && row[len(row)-1] == nil {
					row = row[:len(row)-1]
				}
				if len(row) == 0 {
					pendingEmptyRows += rowRepeat

					continue
				}
				for range min(pendingEmptyRows, maxRepeat) {
					rows = append(rows, nil)
				}
				pendingEmptyRows = 0
				for range rowRepeat {
					rows = append(rows, row)
				}
			case "table":
				if t.Name.Space == "urn:oasis:names:tc:opendocument:xmlns:table:1.0" {
					src.rows = append(src.rows, rows)
				}
			}
		}
	}

	return src, nil
}

var odsDuration = regexp.MustCompile(`^-?P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?$`)

// odsValue returns the value an ODS cell's attributes give it, or nil for
// text, which comes from its paragraphs.
func odsValue(valueType string, e xml.StartElement, attr func(xml.StartElement, string) string) any {
	switch valueType {
	case "float", "percentage", "currency":
		raw := attr(e, "value")
		if v, formula := bind(raw); !formula {
			if _, ok := v.(string); !ok {
				return v
			}
		}
		if f, err := strconv.ParseFloat(raw, 64); err == nil {
			return f
		}
	case "boolean":
		return attr(e, "boolean-value") == "true"
	case "date":
		raw := attr(e, "date-value")
		for _, layout := range []string{"2006-01-02T15:04:05.999999999", "2006-01-02T15:04:05", "2006-01-02"} {
			if t, err := time.Parse(layout, raw); err == nil {
				return DateTimeToExcel(t)
			}
		}
	case "time":
		m := odsDuration.FindStringSubmatch(attr(e, "time-value"))
		if m == nil {
			return nil
		}
		num := func(s string) float64 {
			f, _ := strconv.ParseFloat(s, 64)
			return f
		}

		return num(m[1]) + (num(m[2])*3600+num(m[3])*60+num(m[4]))/86400
	}

	return nil
}
