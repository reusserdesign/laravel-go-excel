package excel

import (
	"fmt"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
)

// styleRange merges style into the style of each cell ref covers: a row
// number ("1"), rows ("2:4"), a column ("B"), columns ("B:D"), a cell ("B2")
// or a range ("A1:C3"). Whole rows and columns cover the sheet's used cells.
func styleRange(sheet *Sheet, ref string, style Style) error {
	fromCol, fromRow, toCol, toRow, err := bounds(sheet, ref)
	if err != nil {
		return err
	}
	f := sheet.Workbook
	merged := map[int]int{}
	for row := fromRow; row <= toRow; row++ {
		for col := fromCol; col <= toCol; col++ {
			cell, err := excelize.CoordinatesToCellName(col, row)
			if err != nil {
				return err
			}
			current, err := f.GetCellStyle(sheet.Name, cell)
			if err != nil {
				return err
			}
			id, ok := merged[current]
			if !ok {
				base, err := f.GetStyle(current)
				if err != nil {
					return err
				}
				combined := mergeStyle(base, style)
				if id, err = f.NewStyle(&combined); err != nil {
					return err
				}
				merged[current] = id
			}
			if err := f.SetCellStyle(sheet.Name, cell, cell, id); err != nil {
				return err
			}
		}
	}

	return nil
}

// bounds returns the first and last column and row that ref covers.
func bounds(sheet *Sheet, ref string) (fromCol, fromRow, toCol, toRow int, err error) {
	ref = strings.ToUpper(strings.TrimSpace(ref))
	from, to, isRange := strings.Cut(ref, ":")
	if !isRange {
		to = from
	}
	used := func() (cols, rows int) {
		rowsOf, _ := sheet.Workbook.GetRows(sheet.Name)
		for _, row := range rowsOf {
			cols = max(cols, len(row))
		}

		return max(cols, 1), max(len(rowsOf), 1)
	}
	switch {
	case isDigits(from) && isDigits(to):
		fromRow, _ = strconv.Atoi(from)
		toRow, _ = strconv.Atoi(to)
		cols, _ := used()

		return 1, fromRow, cols, toRow, nil
	case isLetters(from) && isLetters(to):
		if fromCol, err = excelize.ColumnNameToNumber(from); err != nil {
			return
		}
		if toCol, err = excelize.ColumnNameToNumber(to); err != nil {
			return
		}
		_, rows := used()

		return fromCol, 1, toCol, rows, nil
	}
	if fromCol, fromRow, err = excelize.CellNameToCoordinates(from); err != nil {
		return 0, 0, 0, 0, fmt.Errorf("excel: %q isn't a row, column, cell or range: %w", ref, err)
	}
	if toCol, toRow, err = excelize.CellNameToCoordinates(to); err != nil {
		return 0, 0, 0, 0, fmt.Errorf("excel: %q isn't a row, column, cell or range: %w", ref, err)
	}

	return min(fromCol, toCol), min(fromRow, toRow), max(fromCol, toCol), max(fromRow, toRow), nil
}

func isDigits(s string) bool {
	return s != "" && strings.Trim(s, "0123456789") == ""
}

func isLetters(s string) bool {
	return s != "" && strings.Trim(s, "ABCDEFGHIJKLMNOPQRSTUVWXYZ") == ""
}

// mergeStyle returns base with what over sets in place of base's.
func mergeStyle(base *Style, over Style) Style {
	var out Style
	if base != nil {
		out = *base
	}
	if over.Border != nil {
		out.Border = over.Border
	}
	if over.Fill.Type != "" {
		out.Fill = over.Fill
	}
	if over.Font != nil {
		font := excelize.Font{}
		if out.Font != nil {
			font = *out.Font
		}
		o := over.Font
		font.Bold = font.Bold || o.Bold
		font.Italic = font.Italic || o.Italic
		font.Strike = font.Strike || o.Strike
		if o.Underline != "" {
			font.Underline = o.Underline
		}
		if o.Family != "" {
			font.Family = o.Family
		}
		if o.Size != 0 {
			font.Size = o.Size
		}
		if o.Color != "" {
			font.Color = o.Color
		}
		if o.ColorIndexed != 0 {
			font.ColorIndexed = o.ColorIndexed
		}
		if o.ColorTheme != nil {
			font.ColorTheme = o.ColorTheme
		}
		if o.ColorTint != 0 {
			font.ColorTint = o.ColorTint
		}
		if o.VertAlign != "" {
			font.VertAlign = o.VertAlign
		}
		out.Font = &font
	}
	if over.Alignment != nil {
		out.Alignment = over.Alignment
	}
	if over.Protection != nil {
		out.Protection = over.Protection
	}
	if over.NumFmt != 0 {
		out.NumFmt, out.CustomNumFmt = over.NumFmt, nil
	}
	if over.CustomNumFmt != nil {
		out.CustomNumFmt = over.CustomNumFmt
	}
	if over.DecimalPlaces != nil {
		out.DecimalPlaces = over.DecimalPlaces
	}
	out.NegRed = out.NegRed || over.NegRed

	return out
}
