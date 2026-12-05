package excel

import (
	"slices"
	"testing"
	"time"

	"github.com/xuri/excelize/v2"
)

func TestBindTakesNumbersAsPhpSpreadsheetDoes(t *testing.T) {
	for in, want := range map[string]any{
		"42": int64(42), "-7": int64(-7), "3.5": 3.5, ".5": 0.5, "1e3": 1000.0, "0": int64(0), "0.25": 0.25,
		"007": "007", "+31 6": "+31 6", "12abc": "12abc", "": "", "1,000": "1,000",
	} {
		if got, formula := bind(in); got != want || formula {
			t.Errorf("bind(%q) = %#v, %v, want %#v", in, got, formula, want)
		}
	}
	if _, formula := bind("=SUM(A1:A2)"); !formula {
		t.Error("=SUM(A1:A2) isn't a formula")
	}
	if _, formula := bind("="); formula {
		t.Error("= alone is a formula")
	}
}

func TestExcelDates(t *testing.T) {
	for serial, want := range map[float64]time.Time{
		1:       time.Date(1900, 1, 1, 0, 0, 0, 0, time.UTC),
		59:      time.Date(1900, 2, 28, 0, 0, 0, 0, time.UTC),
		61:      time.Date(1900, 3, 1, 0, 0, 0, 0, time.UTC),
		46023.5: time.Date(2026, 1, 1, 12, 0, 0, 0, time.UTC),
	} {
		if got := ExcelToDateTime(serial); !got.Equal(want) {
			t.Errorf("ExcelToDateTime(%v) = %v, want %v", serial, got, want)
		}
		if got := DateTimeToExcel(want); got != serial {
			t.Errorf("DateTimeToExcel(%v) = %v, want %v", want, got, serial)
		}
	}
}

func TestParseCSV(t *testing.T) {
	settings := CSVSettings{Delimiter: ",", Enclosure: `"`, EscapeCharacter: `\`}
	got := parseCSV("a,\"b,\"\"c\"\"\",\"line\nbreak\"\r\n,\"x\\\"y\"\nlast", settings)
	want := [][]string{{"a", `b,"c"`, "line\nbreak"}, {"", `x\"y`}, {"last"}}
	if !slices.EqualFunc(got, want, slices.Equal) {
		t.Errorf("parseCSV = %q, want %q", got, want)
	}
	single := parseCSV("'a;b';c\n", CSVSettings{Delimiter: ";", Enclosure: "'"})
	if !slices.EqualFunc(single, [][]string{{"a;b", "c"}}, slices.Equal) {
		t.Errorf("parseCSV with ' = %q", single)
	}
	if d := guessDelimiter("a;b;c\n1,2"); d != ";" {
		t.Errorf("guessDelimiter = %q", d)
	}
}

func TestSlugHeading(t *testing.T) {
	for in, want := range map[string]string{
		"First Name": "first_name", "E-mail": "e_mail", "Email@": "email_at", "Prénom": "prenom",
		"  Total (EUR) ": "total_eur", "": "3", "#": "3",
	} {
		if got := slugHeading(in, 3); got != want {
			t.Errorf("slugHeading(%q) = %q, want %q", in, got, want)
		}
	}
}

type cellsUser struct {
	ID      int64
	Name    string
	private string
	Hidden  string `json:"-"`
	When    time.Time
	Nested  struct{ A int }
}

func TestCells(t *testing.T) {
	when := time.Date(2026, 1, 2, 0, 0, 0, 0, time.UTC)
	got := Cells(cellsUser{ID: 1, Name: "Taylor", private: "x", Hidden: "y", When: when})
	if len(got) != 4 || got[0] != int64(1) || got[1] != "Taylor" || got[2] != when {
		t.Errorf("Cells(struct) = %#v", got)
	}
	if got := Cells(map[string]any{"b": 2, "a": 1}); !slices.Equal(got, []any{1, 2}) {
		t.Errorf("Cells(map) = %v", got)
	}
	if got := Cells([]int{1, 2}); !slices.Equal(got, []any{1, 2}) {
		t.Errorf("Cells(slice) = %v", got)
	}
	if got := Cells("x"); !slices.Equal(got, []any{"x"}) {
		t.Errorf("Cells(scalar) = %v", got)
	}
	if got := cellValue(&struct{ A int }{1}); got != `{"A":1}` {
		t.Errorf("cellValue(struct) = %v", got)
	}
}

func TestRowAccessorsAndDecode(t *testing.T) {
	row := NewRow(2, []any{"Taylor", int64(42), 3.5, "yes", 46023.0, "2026-01-02", nil}, []string{"name", "age", "score", "admin", "joined", "born", "empty"})
	if row.String("age") != "42" || row.Int("score") != 3 || row.Float("age") != 42 || !row.Bool("admin") || row.Bool("empty") {
		t.Errorf("accessors: %v", row.Map())
	}
	if !row.Time("joined").Equal(time.Date(2026, 1, 1, 0, 0, 0, 0, time.UTC)) || row.Time("born").Day() != 2 || !row.Time("name").IsZero() {
		t.Error("Time didn't read dates")
	}
	if !row.Has("empty") || row.Has("missing") || row.Get("missing") != nil {
		t.Error("Has and Get disagree")
	}
	changed := row.With("age", int64(43)).With("extra", "x")
	if changed.Int("age") != 43 || changed.String("extra") != "x" || row.Int("age") != 42 {
		t.Error("With changed the original, or didn't change the copy")
	}

	var target struct {
		Name   string    `json:"name"`
		Age    int       `json:"age"`
		Score  float32   `json:"score"`
		Admin  bool      `json:"admin"`
		Joined time.Time `json:"joined"`
		Born   *time.Time
		Label  string `json:"score_label"`
	}
	if err := row.Decode(&target); err != nil {
		t.Fatal(err)
	}
	if target.Name != "Taylor" || target.Age != 42 || target.Score != 3.5 || !target.Admin || target.Joined.Year() != 2026 || target.Born == nil {
		t.Errorf("decoded %+v", target)
	}
	var bad struct {
		Age int `json:"score"`
	}
	if err, ok := row.Decode(&bad).(*DecodeError); !ok || err.Field != "score" {
		t.Errorf("Decode of 3.5 into an int = %v", err)
	}

	positional := NewRow(1, []any{"a", "b"}, nil)
	if positional.Get("1") != "b" || positional.Get("x") != nil || !slices.Equal(positional.Values(), []any{"a", "b"}) {
		t.Errorf("positional = %v", positional.Map())
	}
	if data, _ := positional.MarshalJSON(); string(data) != `["a","b"]` {
		t.Errorf("json = %s", data)
	}
	if data, _ := NewRow(1, []any{1}, []string{"a"}).MarshalJSON(); string(data) != `{"a":1}` {
		t.Errorf("json = %s", data)
	}
}

func TestMergeStyleKeepsWhatIsSet(t *testing.T) {
	format := "0.00"
	base := &Style{CustomNumFmt: &format}
	merged := mergeStyle(base, Style{Font: &excelize.Font{Bold: true}})
	if merged.CustomNumFmt == nil || merged.Font == nil || !merged.Font.Bold {
		t.Errorf("merged = %+v", merged)
	}
}

func TestDetectTypes(t *testing.T) {
	cfg := Config{ExtensionDetector: map[string]Type{"xlsx": XLSX, "csv": CSV}}
	if typ, err := cfg.detect("Report.XLSX", ""); typ != XLSX || err != nil {
		t.Errorf("detect = %v, %v", typ, err)
	}
	if typ, _ := cfg.detect("report.txt", CSV); typ != CSV {
		t.Errorf("detect with As = %v", typ)
	}
	if _, err := cfg.detect("report.txt", ""); err == nil {
		t.Error("an unknown extension was detected")
	}
}
