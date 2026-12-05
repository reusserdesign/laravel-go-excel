package excel

import (
	"bytes"
	"context"
	"fmt"
	"strconv"
	"strings"
	"unicode/utf8"

	"github.com/xuri/excelize/v2"

	"go.laravel.com/view"
)

// Style is a cell style, as excelize describes it: font, fill, border,
// alignment, number format and protection.
type Style = excelize.Style

// Sheet is a sheet of an export's workbook, for [WithStyles] and the sheet
// events. Change it through Workbook, an excelize workbook.
type Sheet struct {
	// Workbook is the workbook the sheet is in.
	Workbook *excelize.File
	// Name is the sheet's name.
	Name string

	// next is the row the next appended row is written to.
	next int
	// startColumn is the column rows start in.
	startColumn int
}

// HighestRow returns the number of the sheet's last row with a value.
func (s *Sheet) HighestRow() int {
	rows, err := s.Workbook.GetRows(s.Name)
	if err != nil {
		return 0
	}

	return len(rows)
}

// HighestColumn returns the letter of the sheet's last column with a value,
// or A.
func (s *Sheet) HighestColumn() string {
	cols, err := s.Workbook.GetCols(s.Name)
	if err != nil || len(cols) == 0 {
		return "A"
	}
	name, _ := excelize.ColumnNumberToName(len(cols))

	return name
}

// Append writes rows below the sheet's last appended row.
func (s *Sheet) Append(rows ...[]any) error {
	return s.append(rows, true)
}

func (s *Sheet) append(rows [][]any, strict bool) error {
	for _, row := range rows {
		values := make([]any, len(row))
		var formulas []int
		for i, raw := range row {
			value := cellValue(raw)
			if !strict && looselyNull(value) {
				continue
			}
			if str, ok := value.(string); ok {
				var formula bool
				if value, formula = bind(str); formula {
					formulas = append(formulas, i)
					value = nil
				}
			}
			values[i] = value
		}
		start, err := excelize.CoordinatesToCellName(s.startColumn, s.next)
		if err != nil {
			return err
		}
		if err := s.Workbook.SetSheetRow(s.Name, start, &values); err != nil {
			return err
		}
		for _, i := range formulas {
			cell, _ := excelize.CoordinatesToCellName(s.startColumn+i, s.next)
			if err := s.Workbook.SetCellFormula(s.Name, cell, cellValue(row[i]).(string)[1:]); err != nil {
				return err
			}
		}
		s.next++
	}

	return nil
}

// write returns export written as typ.
func (e *Excel) write(ctx context.Context, export any, typ Type) ([]byte, error) {
	if _, ok := writers[typ]; !ok {
		return nil, fmt.Errorf("%w: %s can't be written", ErrUnsupportedType, typ)
	}
	f, err := e.build(ctx, export)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	return e.output(ctx, export, f, typ)
}

// build fills a workbook with export's sheets.
func (e *Excel) build(ctx context.Context, export any) (*excelize.File, error) {
	f, err := e.open(ctx, export)
	if err != nil {
		return nil, err
	}
	for i, sheetExport := range sheetsOf(export) {
		sheet, err := e.addSheet(ctx, f, i, sheetExport)
		if err != nil {
			f.Close()
			return nil, err
		}
		if err := e.fill(ctx, sheet, sheetExport); err != nil {
			f.Close()
			return nil, err
		}
		if err := e.close(ctx, sheet, sheetExport); err != nil {
			f.Close()
			return nil, err
		}
	}

	return f, nil
}

// sheetsOf returns the exports of export's sheets.
func sheetsOf(export any) []any {
	if multiple, ok := export.(WithMultipleSheets); ok {
		return multiple.Sheets()
	}

	return []any{export}
}

// open creates export's workbook, with its properties, and raises
// BeforeExport.
func (e *Excel) open(ctx context.Context, export any) (*excelize.File, error) {
	f := excelize.NewFile()
	props := e.config.Exports.Properties
	if with, ok := export.(WithProperties); ok {
		props = props.merge(with.Properties())
	}
	if props != (Properties{}) {
		err := f.SetDocProps(&excelize.DocProperties{
			Creator:        props.Creator,
			LastModifiedBy: props.LastModifiedBy,
			Title:          props.Title,
			Description:    props.Description,
			Subject:        props.Subject,
			Keywords:       props.Keywords,
			Category:       props.Category,
		})
		if err == nil && props.Company != "" {
			err = f.SetAppProps(&excelize.AppProperties{Company: props.Company})
		}
		if err != nil {
			f.Close()
			return nil, err
		}
	}
	event := &BeforeExport{Export: export, Workbook: f}
	if err := raise(ctx, e.listenersOf(export), func(l Events) func(context.Context, *BeforeExport) error { return l.BeforeExport }, event); err != nil {
		f.Close()
		return nil, err
	}

	return f, nil
}

// addSheet adds the sheet at index i, named by its export's title, and
// raises BeforeSheet.
func (e *Excel) addSheet(ctx context.Context, f *excelize.File, i int, export any) (*Sheet, error) {
	name := "Worksheet"
	if i > 0 {
		name = "Worksheet " + strconv.Itoa(i)
	}
	if titled, ok := export.(WithTitle); ok && titled.Title() != "" {
		name = titled.Title()
	}
	if i == 0 {
		if err := f.SetSheetName(f.GetSheetName(0), name); err != nil {
			return nil, err
		}
	} else if _, err := f.NewSheet(name); err != nil {
		return nil, err
	}
	sheet := &Sheet{Workbook: f, Name: name, next: 1, startColumn: 1}
	if start, ok := export.(WithCustomStartCell); ok {
		col, row, err := excelize.CellNameToCoordinates(start.StartCell())
		if err != nil {
			return nil, err
		}
		sheet.startColumn, sheet.next = col, row
	}
	event := &BeforeSheet{Export: export, Sheet: sheet}
	if err := raise(ctx, e.listenersOf(export), func(l Events) func(context.Context, *BeforeSheet) error { return l.BeforeSheet }, event); err != nil {
		return nil, err
	}

	return sheet, nil
}

// strict reports whether export's zero values are written, rather than
// left empty as PHP's loose null comparison leaves them.
func (e *Excel) strict(export any) bool {
	if with, ok := export.(WithStrictNullComparison); ok {
		return with.StrictNullComparison()
	}

	return e.config.Exports.StrictNullComparison
}

// fill writes a sheet's headings and rows, or its view's table.
func (e *Excel) fill(ctx context.Context, sheet *Sheet, export any) error {
	if from, ok := export.(FromView); ok {
		return e.fillFromView(ctx, sheet, from)
	}
	if err := e.writeHeadings(sheet, export); err != nil {
		return err
	}

	return e.fillRows(ctx, sheet, export)
}

// fillRows writes the rows of a sheet whose source isn't a view.
func (e *Excel) fillRows(ctx context.Context, sheet *Sheet, export any) error {
	strict := e.strict(export)
	appendItem := func(item any) error {
		rows, err := mapItem(ctx, export, item)
		if err != nil {
			return err
		}

		return sheet.append(rows, strict)
	}
	switch from := export.(type) {
	case FromQuery:
		query := from.Query(ctx)
		size := e.chunkSize(export)
		for offset := 0; ; offset += size {
			items, err := query.Page(ctx, offset, size)
			if err != nil {
				return err
			}
			for _, item := range items {
				if err := appendItem(item); err != nil {
					return err
				}
			}
			if len(items) < size {
				return nil
			}
		}
	case FromCollection:
		items, err := from.Collection(ctx)
		if err != nil {
			return err
		}
		for _, item := range items {
			if err := appendItem(item); err != nil {
				return err
			}
		}
	case FromArray:
		rows, err := from.Array(ctx)
		if err != nil {
			return err
		}
		for _, row := range rows {
			if err := appendItem(row); err != nil {
				return err
			}
		}
	case FromIterator:
		for item, err := range from.Iterator(ctx) {
			if err != nil {
				return err
			}
			if err := appendItem(item); err != nil {
				return err
			}
		}
	default:
		return ErrNoSource
	}

	return nil
}

// writeHeadings writes the export's headings, if it has some.
func (e *Excel) writeHeadings(sheet *Sheet, export any) error {
	with, ok := export.(WithHeadings)
	if !ok {
		return nil
	}

	return sheet.append(rowsOf(with.Headings()), true)
}

// chunkSize returns how many rows a page of export's query holds.
func (e *Excel) chunkSize(export any) int {
	if custom, ok := export.(WithCustomChunkSize); ok && custom.ChunkSize() > 0 {
		return custom.ChunkSize()
	}

	return e.config.Exports.ChunkSize
}

// mapItem returns the rows an item of export's source becomes.
func mapItem(ctx context.Context, export any, item any) ([][]any, error) {
	if mapping, ok := export.(WithMapping); ok {
		mapped, err := mapping.Map(ctx, item)
		if err != nil {
			return nil, err
		}

		return rowsOf(mapped), nil
	}

	return [][]any{Cells(item)}, nil
}

// rowsOf returns row as rows: its items when each is a []any, as Laravel
// Excel takes an array of arrays for several rows, else row itself.
func rowsOf(row []any) [][]any {
	if len(row) == 0 {
		return nil
	}
	rows := make([][]any, 0, len(row))
	for _, item := range row {
		inner, ok := item.([]any)
		if !ok {
			return [][]any{row}
		}
		rows = append(rows, inner)
	}

	return rows
}

// fillFromView writes the first table of the export's rendered view.
func (e *Excel) fillFromView(ctx context.Context, sheet *Sheet, from FromView) error {
	name, data := from.View(ctx)
	rendered, err := view.Render(ctx, name, data)
	if err != nil {
		return err
	}
	table, err := parseTable(rendered)
	if err != nil {
		return err
	}

	return table.writeTo(sheet)
}

// close formats, sizes and styles a filled sheet, and raises AfterSheet.
func (e *Excel) close(ctx context.Context, sheet *Sheet, export any) error {
	f := sheet.Workbook
	if formats, ok := export.(WithColumnFormatting); ok {
		for ref, format := range formats.ColumnFormats() {
			if err := styleRange(sheet, ref, Style{CustomNumFmt: &format}); err != nil {
				return err
			}
		}
	}
	if auto, ok := export.(ShouldAutoSize); ok && auto.ShouldAutoSize() {
		if err := autoSize(sheet); err != nil {
			return err
		}
	}
	if widths, ok := export.(WithColumnWidths); ok {
		for col, width := range widths.ColumnWidths() {
			if err := f.SetColWidth(sheet.Name, col, col, width); err != nil {
				return err
			}
		}
	}
	if styled, ok := export.(WithStyles); ok {
		styles, err := styled.Styles(sheet)
		if err != nil {
			return err
		}
		for ref, style := range styles {
			if err := styleRange(sheet, ref, style); err != nil {
				return err
			}
		}
	}
	if pane, ok := export.(WithFreezePane); ok && pane.FreezePane() != "" {
		col, row, err := excelize.CellNameToCoordinates(pane.FreezePane())
		if err != nil {
			return err
		}
		err = f.SetPanes(sheet.Name, &excelize.Panes{
			Freeze: true, XSplit: col - 1, YSplit: row - 1, TopLeftCell: pane.FreezePane(), ActivePane: "bottomRight",
		})
		if err != nil {
			return err
		}
	}
	if tab, ok := export.(WithTabColor); ok && tab.TabColor() != "" {
		color := strings.TrimPrefix(tab.TabColor(), "#")
		if err := f.SetSheetProps(sheet.Name, &excelize.SheetPropsOptions{TabColorRGB: &color}); err != nil {
			return err
		}
	}
	event := &AfterSheet{Export: export, Sheet: sheet}

	return raise(ctx, e.listenersOf(export), func(l Events) func(context.Context, *AfterSheet) error { return l.AfterSheet }, event)
}

// autoSize widens each column of sheet to its widest shown value.
func autoSize(sheet *Sheet) error {
	rows, err := sheet.Workbook.GetRows(sheet.Name)
	if err != nil {
		return err
	}
	var widths []int
	for _, row := range rows {
		for i, value := range row {
			for len(widths) <= i {
				widths = append(widths, 0)
			}
			longest := 0
			for line := range strings.SplitSeq(value, "\n") {
				longest = max(longest, utf8.RuneCountInString(line))
			}
			widths[i] = max(widths[i], longest)
		}
	}
	for i, chars := range widths {
		if chars == 0 {
			continue
		}
		col, _ := excelize.ColumnNumberToName(i + 1)
		width := min(float64(chars)*1.1+2, 255)
		if err := sheet.Workbook.SetColWidth(sheet.Name, col, col, width); err != nil {
			return err
		}
	}

	return nil
}

// output writes f as typ.
func (e *Excel) output(ctx context.Context, export any, f *excelize.File, typ Type) ([]byte, error) {
	event := &BeforeWriting{Export: export, Workbook: f}
	if err := raise(ctx, e.listenersOf(export), func(l Events) func(context.Context, *BeforeWriting) error { return l.BeforeWriting }, event); err != nil {
		return nil, err
	}
	var buf bytes.Buffer
	if err := writers[typ](&buf, f, e.csvSettings(export, typ, false)); err != nil {
		return nil, err
	}

	return buf.Bytes(), nil
}

// csvSettings returns the CSV settings of subject, an export or import of
// typ.
func (e *Excel) csvSettings(subject any, typ Type, importing bool) CSVSettings {
	settings := e.config.Exports.CSV
	if importing {
		settings = e.config.Imports.CSV
	}
	if typ == TSV {
		settings.Delimiter = "\t"
	}
	if custom, ok := subject.(WithCustomCsvSettings); ok {
		settings = settings.merge(custom.CsvSettings())
	}

	return settings
}
