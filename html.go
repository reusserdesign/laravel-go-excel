package excel

import (
	"bytes"
	"fmt"
	"html"
	"io"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
	nethtml "golang.org/x/net/html"
	"golang.org/x/net/html/atom"
)

// table is an HTML table's cells, laid out on a grid.
type table struct {
	rows   [][]tableCell
	merges [][2]string
}

type tableCell struct {
	value  string
	header bool
	set    bool
}

// parseTables returns the tables of an HTML document, leaving out tables
// inside tables.
func parseTables(document []byte) ([]*table, error) {
	root, err := nethtml.Parse(bytes.NewReader(document))
	if err != nil {
		return nil, err
	}
	var tables []*table
	var walk func(n *nethtml.Node)
	walk = func(n *nethtml.Node) {
		if n.Type == nethtml.ElementNode && n.DataAtom == atom.Table {
			tables = append(tables, layOut(n))

			return
		}
		for c := n.FirstChild; c != nil; c = c.NextSibling {
			walk(c)
		}
	}
	walk(root)

	return tables, nil
}

// parseTable returns the first table of an HTML document, or an empty one.
func parseTable(document []byte) (*table, error) {
	tables, err := parseTables(document)
	if err != nil || len(tables) == 0 {
		return &table{}, err
	}

	return tables[0], nil
}

// layOut places a table element's cells on a grid, as colspan and rowspan
// spread them.
func layOut(n *nethtml.Node) *table {
	t := &table{}
	var trs []*nethtml.Node
	var collect func(n *nethtml.Node)
	collect = func(n *nethtml.Node) {
		for c := n.FirstChild; c != nil; c = c.NextSibling {
			if c.Type != nethtml.ElementNode {
				continue
			}
			switch c.DataAtom {
			case atom.Tr:
				trs = append(trs, c)
			case atom.Thead, atom.Tbody, atom.Tfoot:
				collect(c)
			}
		}
	}
	collect(n)

	cell := func(row, col int) *tableCell {
		for len(t.rows) <= row {
			t.rows = append(t.rows, nil)
		}
		for len(t.rows[row]) <= col {
			t.rows[row] = append(t.rows[row], tableCell{})
		}

		return &t.rows[row][col]
	}
	for r, tr := range trs {
		col := 0
		for c := tr.FirstChild; c != nil; c = c.NextSibling {
			if c.Type != nethtml.ElementNode || (c.DataAtom != atom.Td && c.DataAtom != atom.Th) {
				continue
			}
			for cell(r, col).set {
				col++
			}
			colspan, rowspan := span(c, "colspan"), span(c, "rowspan")
			for dr := range rowspan {
				for dc := range colspan {
					cell(r+dr, col+dc).set = true
				}
			}
			target := cell(r, col)
			target.value, target.header = text(c), c.DataAtom == atom.Th
			if colspan > 1 || rowspan > 1 {
				from, _ := excelize.CoordinatesToCellName(col+1, r+1)
				to, _ := excelize.CoordinatesToCellName(col+colspan, r+rowspan)
				t.merges = append(t.merges, [2]string{from, to})
			}
			col += colspan
		}
	}

	return t
}

func span(n *nethtml.Node, name string) int {
	for _, attr := range n.Attr {
		if attr.Key == name {
			if v, err := strconv.Atoi(strings.TrimSpace(attr.Val)); err == nil && v > 0 {
				return min(v, 1000)
			}
		}
	}

	return 1
}

// text returns a node's text, with runs of white space as one space, and a
// line break for each br.
func text(n *nethtml.Node) string {
	var b strings.Builder
	var walk func(n *nethtml.Node)
	walk = func(n *nethtml.Node) {
		switch {
		case n.Type == nethtml.TextNode:
			b.WriteString(n.Data)
		case n.Type == nethtml.ElementNode && n.DataAtom == atom.Br:
			b.WriteByte(0)
		}
		for c := n.FirstChild; c != nil; c = c.NextSibling {
			walk(c)
		}
	}
	walk(n)
	lines := strings.Split(b.String(), "\x00")
	for i, line := range lines {
		lines[i] = strings.Join(strings.Fields(line), " ")
	}

	return strings.TrimSpace(strings.Join(lines, "\n"))
}

// writeTo writes the table's cells to sheet from A1, with th cells bold.
func (t *table) writeTo(sheet *Sheet) error {
	f := sheet.Workbook
	bold := 0
	for r, row := range t.rows {
		values := make([]any, len(row))
		for c, cell := range row {
			if cell.value != "" {
				values[c], _ = bind(cell.value)
			}
		}
		start, _ := excelize.CoordinatesToCellName(1, r+1)
		if err := f.SetSheetRow(sheet.Name, start, &values); err != nil {
			return err
		}
		for c, cell := range row {
			if !cell.header {
				continue
			}
			if bold == 0 {
				var err error
				if bold, err = f.NewStyle(&Style{Font: &excelize.Font{Bold: true}}); err != nil {
					return err
				}
			}
			name, _ := excelize.CoordinatesToCellName(c+1, r+1)
			if err := f.SetCellStyle(sheet.Name, name, name, bold); err != nil {
				return err
			}
		}
	}
	for _, merge := range t.merges {
		if err := f.MergeCell(sheet.Name, merge[0], merge[1]); err != nil {
			return err
		}
	}
	sheet.next = len(t.rows) + 1

	return nil
}

// writeHTML writes each sheet of f as a table of its shown values.
func writeHTML(w io.Writer, f *excelize.File, _ CSVSettings) error {
	var b strings.Builder
	b.WriteString("<!DOCTYPE html>\n<html>\n<head>\n<meta charset=\"utf-8\">\n</head>\n<body>\n")
	for _, name := range f.GetSheetList() {
		rows, err := f.GetRows(name)
		if err != nil {
			return err
		}
		fmt.Fprintf(&b, "<table data-sheet=\"%s\">\n", html.EscapeString(name))
		for _, row := range rows {
			b.WriteString("<tr>")
			for _, value := range row {
				b.WriteString("<td>")
				b.WriteString(strings.ReplaceAll(html.EscapeString(value), "\n", "<br>"))
				b.WriteString("</td>")
			}
			b.WriteString("</tr>\n")
		}
		b.WriteString("</table>\n")
	}
	b.WriteString("</body>\n</html>\n")
	_, err := io.WriteString(w, b.String())

	return err
}
