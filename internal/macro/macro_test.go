package macro

import (
	"bytes"
	"context"
	"io"
	"os"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"
	"testing"
	"time"

	"github.com/onohiroki/go-mrbc/mrbc"
	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
	"github.com/xuri/excelize/v2"
)

func runTestMacro(t *testing.T, src string, wb *json2xlsx.Workbook, opts Options) error {
	t.Helper()
	if opts.Stdout == nil {
		opts.Stdout = io.Discard
	}
	if opts.Stderr == nil {
		opts.Stderr = io.Discard
	}
	ctx, cancel := context.WithTimeout(context.Background(), 60*time.Second)
	defer cancel()
	return RunSource(ctx, "test_macro.rb", []byte(src), wb, opts)
}

func emptyWorkbook() *json2xlsx.Workbook {
	return &json2xlsx.Workbook{}
}

func findStyle(t *testing.T, wb *json2xlsx.Workbook, id int) json2xlsx.Style {
	t.Helper()
	for _, style := range wb.Styles {
		if style.ID == id {
			return style
		}
	}
	t.Fatalf("style id %d not found", id)
	return json2xlsx.Style{}
}

func TestRunSourceSetAndFormat(t *testing.T) {
	wb := emptyWorkbook()
	src := `
sheet "Report"
set "A1", "Title", bold: true, size: 16, color: "FFFFFF", fill: "1F4E78", align: :center, valign: :center
set "B2", 1234.5, num_fmt: "#,##0.00"
set "C3", true
formula "D4", "SUM(B2:B2)"
merge "A1:D1"
col_width "A", 20
row_height 1, 30
freeze_panes row: 2
`
	if err := runTestMacro(t, src, wb, Options{}); err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	if len(wb.Sheets) != 1 {
		t.Fatalf("sheets = %d, want 1", len(wb.Sheets))
	}
	sh := wb.Sheets[0]
	if sh.Name != "Report" {
		t.Errorf("sheet name = %q, want Report", sh.Name)
	}

	a1 := sh.Cells["A1"]
	if a1.T != "s" || a1.V != "Title" {
		t.Errorf("A1 = %+v, want string Title", a1)
	}
	if a1.S == 0 {
		t.Fatal("A1 style id is zero")
	}
	style := findStyle(t, wb, a1.S)
	if style.Font == nil || !style.Font.Bold || style.Font.Size != 16 || style.Font.Color != "FFFFFF" {
		t.Errorf("A1 font = %+v", style.Font)
	}
	if style.Fill == nil || len(style.Fill.Color) != 1 || style.Fill.Color[0] != "1F4E78" {
		t.Errorf("A1 fill = %+v", style.Fill)
	}
	if style.Alignment == nil || style.Alignment.Horizontal != "center" || style.Alignment.Vertical != "center" {
		t.Errorf("A1 alignment = %+v", style.Alignment)
	}

	b2 := sh.Cells["B2"]
	if b2.T != "n" || b2.V != 1234.5 || b2.Z != "#,##0.00" {
		t.Errorf("B2 = %+v", b2)
	}
	if c3 := sh.Cells["C3"]; c3.T != "b" || c3.V != true {
		t.Errorf("C3 = %+v", c3)
	}
	if d4 := sh.Cells["D4"]; d4.T != "f" || d4.F != "SUM(B2:B2)" {
		t.Errorf("D4 = %+v", d4)
	}

	if len(sh.Merges) != 1 || sh.Merges[0].Range != "A1:D1" {
		t.Errorf("merges = %+v", sh.Merges)
	}
	if len(sh.Cols) != 1 || sh.Cols[0].Col != "A" || sh.Cols[0].Width != 20 {
		t.Errorf("cols = %+v", sh.Cols)
	}
	if len(sh.RowDims) != 1 || sh.RowDims[0].Row != 1 || sh.RowDims[0].Height != 30 {
		t.Errorf("rowDims = %+v", sh.RowDims)
	}
	if sh.Freeze == nil || sh.Freeze.Row != 2 {
		t.Errorf("freeze = %+v", sh.Freeze)
	}
}

func TestRunSourceUsesFirstSheetWhenSheetNotCalled(t *testing.T) {
	wb := &json2xlsx.Workbook{
		Sheets: []json2xlsx.Sheet{{
			Name:  "Data",
			Cells: map[string]json2xlsx.Cell{"A1": {T: "s", V: "old"}},
		}},
	}
	if err := runTestMacro(t, `set "A1", "new"`, wb, Options{}); err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	if got := wb.Sheets[0].Cells["A1"]; got.V != "new" {
		t.Errorf("A1 = %+v, want new", got)
	}
}

func TestRunSourceStyleMergesExistingFormat(t *testing.T) {
	wb := emptyWorkbook()
	src := `
sheet "S"
set "A1", "x", fill: "FF0000", bold: true
border "A1:A1", style: "thin", color: "000000"
`
	if err := runTestMacro(t, src, wb, Options{}); err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	cell := wb.Sheets[0].Cells["A1"]
	style := findStyle(t, wb, cell.S)
	if style.Fill == nil || len(style.Fill.Color) != 1 || style.Fill.Color[0] != "FF0000" {
		t.Errorf("fill was not preserved: %+v", style.Fill)
	}
	if style.Font == nil || !style.Font.Bold {
		t.Errorf("bold was not preserved: %+v", style.Font)
	}
	if len(style.Border) != 1 || style.Border[0].Style != "thin" || style.Border[0].Color != "000000" {
		t.Errorf("border = %+v", style.Border)
	}
}

func TestRunSourceStyleRangeReusesStyle(t *testing.T) {
	wb := emptyWorkbook()
	src := `
sheet "S"
set "A1", 1
set "A2", 2
style "A1:A2", fill: "FFF2CC", bold: true
`
	if err := runTestMacro(t, src, wb, Options{}); err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	a1 := wb.Sheets[0].Cells["A1"]
	a2 := wb.Sheets[0].Cells["A2"]
	if a1.S == 0 || a1.S != a2.S {
		t.Errorf("style ids = %d, %d; want shared non-zero id", a1.S, a2.S)
	}
	if len(wb.Styles) != 1 {
		t.Errorf("styles = %d, want 1", len(wb.Styles))
	}
}

func TestRunSourceValueGetter(t *testing.T) {
	wb := emptyWorkbook()
	src := `
sheet "S"
set "B3", 120000
set "C3", value("B3") * 2
set "D3", value("Z99")
`
	if err := runTestMacro(t, src, wb, Options{}); err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	if got := wb.Sheets[0].Cells["C3"].V; got != int64(240000) {
		t.Errorf("C3 = %#v, want int64(240000)", got)
	}
	if got := wb.Sheets[0].Cells["D3"].V; got != nil {
		t.Errorf("D3 = %#v, want nil", got)
	}
}

func TestRunSourceSheetIsCaseInsensitive(t *testing.T) {
	wb := emptyWorkbook()
	if err := runTestMacro(t, "sheet \"Data\"\nsheet \"data\"\nset \"A1\", 1", wb, Options{}); err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	if len(wb.Sheets) != 1 {
		t.Fatalf("sheets = %d, want 1", len(wb.Sheets))
	}
}

func TestRunSourceInvalidReference(t *testing.T) {
	err := runTestMacro(t, `sheet "S"`+"\n"+`set "A0", 1`, emptyWorkbook(), Options{})
	if err == nil {
		t.Fatal("expected error")
	}
	if !strings.Contains(err.Error(), `invalid cell reference "A0"`) {
		t.Errorf("error = %v", err)
	}
	if !strings.Contains(err.Error(), "test_macro.rb:2") {
		t.Errorf("error does not contain macro location: %v", err)
	}
}

func TestRunSourceRuntimeError(t *testing.T) {
	err := runTestMacro(t, `raise "boom"`, emptyWorkbook(), Options{})
	if err == nil {
		t.Fatal("expected error")
	}
	if !strings.Contains(err.Error(), "boom") || !strings.Contains(err.Error(), "test_macro.rb:1") {
		t.Errorf("error = %v", err)
	}
}

func TestRunSourceStyleRangeTooLarge(t *testing.T) {
	err := runTestMacro(t, "sheet \"S\"\nstyle \"A1:XFD1048576\", fill: \"FF0000\"", emptyWorkbook(), Options{})
	if err == nil {
		t.Fatal("expected error")
	}
	if !strings.Contains(err.Error(), "covers") || !strings.Contains(err.Error(), "cells") {
		t.Errorf("error = %v", err)
	}
}

func TestRunSourceInstructionLimit(t *testing.T) {
	err := runTestMacro(t, "while true\nend", emptyWorkbook(), Options{MaxInstructions: 1000, MaxTime: time.Second})
	if err == nil {
		t.Fatal("expected error")
	}
	if !strings.Contains(err.Error(), "instruction limit") {
		t.Errorf("error = %v", err)
	}
}

func TestRunFileMRB(t *testing.T) {
	src := []byte("new_workbook\nsheet \"S\"\nset \"A1\", \"from bytecode\"\nto_csv\n")
	irep, err := mrbc.Compile(context.Background(), src, mrbc.Options{FilePath: "macro.rb"})
	if err != nil {
		t.Fatalf("compile: %v", err)
	}
	data, err := mrbc.Dump(irep)
	if err != nil {
		t.Fatalf("dump: %v", err)
	}
	path := filepath.Join(t.TempDir(), "macro.mrb")
	if err := os.WriteFile(path, data, 0o644); err != nil {
		t.Fatalf("write: %v", err)
	}

	var stdout, stderr bytes.Buffer
	if err := RunFile(context.Background(), path, Options{Stdout: &stdout, Stderr: &stderr}); err != nil {
		t.Fatalf("RunFile: %v", err)
	}
	if !strings.Contains(stdout.String(), "from bytecode") {
		t.Errorf("stdout = %q", stdout.String())
	}
}

func TestRunFileUnsupportedExtension(t *testing.T) {
	path := filepath.Join(t.TempDir(), "macro.txt")
	if err := os.WriteFile(path, []byte("puts 1"), 0o644); err != nil {
		t.Fatalf("write: %v", err)
	}
	err := RunFile(context.Background(), path, Options{Stdout: io.Discard, Stderr: io.Discard})
	if err == nil || !strings.Contains(err.Error(), "unsupported file extension") {
		t.Fatalf("error = %v", err)
	}
}

func writeTestFile(t *testing.T, dir, name, content string) string {
	t.Helper()
	path := filepath.Join(dir, name)
	if err := os.WriteFile(path, []byte(content), 0o644); err != nil {
		t.Fatalf("write %s: %v", name, err)
	}
	return path
}

func TestRunSourceLoadJSONToXLSX(t *testing.T) {
	dir := t.TempDir()
	writeTestFile(t, dir, "input.json", `{"name":"Data","cells":{"A1":{"t":"s","v":"before"}}}`)

	src := `
load "input.json"
set "A1", "after"
to_xlsx "out.xlsx"
`
	var stdout, stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: &stdout, Stderr: &stderr, WorkDir: dir,
	})
	if err != nil {
		t.Fatalf("RunSource: %v\nstderr: %s", err, stderr.String())
	}

	f, err := excelize.OpenFile(filepath.Join(dir, "out.xlsx"))
	if err != nil {
		t.Fatalf("open output: %v", err)
	}
	defer f.Close()
	if value, _ := f.GetCellValue("Data", "A1"); value != "after" {
		t.Errorf("A1 = %q, want after", value)
	}
}

func TestRunSourceLoadXLSXToJSON(t *testing.T) {
	dir := t.TempDir()
	var input bytes.Buffer
	if err := json2xlsx.Convert(strings.NewReader(`{"name":"Data","cells":{"A1":{"t":"s","v":"before"}}}`), &input, json2xlsx.ConvertOptions{}); err != nil {
		t.Fatalf("create input xlsx: %v", err)
	}
	writeTestFile(t, dir, "input.xlsx", input.String())

	src := `
load "input.xlsx"
set "A1", "after"
to_json "out.json"
`
	var stdout, stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: &stdout, Stderr: &stderr, WorkDir: dir,
	})
	if err != nil {
		t.Fatalf("RunSource: %v\nstderr: %s", err, stderr.String())
	}
	data, err := os.ReadFile(filepath.Join(dir, "out.json"))
	if err != nil {
		t.Fatalf("read json: %v", err)
	}
	if !strings.Contains(string(data), `"after"`) {
		t.Errorf("json output does not contain after: %s", data)
	}
}

func TestRunSourceLoadReplacesCurrentWorkbook(t *testing.T) {
	dir := t.TempDir()
	writeTestFile(t, dir, "input.json", `{"name":"Data","cells":{"A1":{"t":"s","v":"before"}}}`)

	src := `
sheet "Old"
load "input.json"
set "A1", "after"
to_xlsx "out.xlsx"
`
	var stdout, stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: &stdout, Stderr: &stderr, WorkDir: dir,
	})
	if err != nil {
		t.Fatalf("RunSource: %v\nstderr: %s", err, stderr.String())
	}

	f, err := excelize.OpenFile(filepath.Join(dir, "out.xlsx"))
	if err != nil {
		t.Fatalf("open output: %v", err)
	}
	defer f.Close()
	sheets := f.GetSheetList()
	if len(sheets) != 1 || sheets[0] != "Data" {
		t.Errorf("sheets = %v, want [Data]", sheets)
	}
	if value, _ := f.GetCellValue("Data", "A1"); value != "after" {
		t.Errorf("A1 = %q, want after", value)
	}
}

func TestRunSourceMultipleOutputs(t *testing.T) {
	dir := t.TempDir()
	src := `
new_workbook
sheet "S"
set "A1", "hello"
set "B2", 42
to_xlsx "out.xlsx"
to_json "out.json"
to_md "out.md"
to_html "out.html"
to_csv "out.csv"
`
	var stdout, stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: &stdout, Stderr: &stderr, WorkDir: dir,
	})
	if err != nil {
		t.Fatalf("RunSource: %v\nstderr: %s", err, stderr.String())
	}
	checks := map[string]string{
		"out.json": "hello",
		"out.md":   "hello",
		"out.html": "hello",
		"out.csv":  "hello",
	}
	for name, want := range checks {
		data, err := os.ReadFile(filepath.Join(dir, name))
		if err != nil {
			t.Fatalf("read %s: %v", name, err)
		}
		if !strings.Contains(string(data), want) {
			t.Errorf("%s does not contain %q: %s", name, want, data)
		}
	}
	f, err := excelize.OpenFile(filepath.Join(dir, "out.xlsx"))
	if err != nil {
		t.Errorf("open out.xlsx: %v", err)
	} else {
		_ = f.Close()
	}
}

func TestRunSourceStdoutAndStderr(t *testing.T) {
	src := `
new_workbook
sheet "S"
set "A1", "hello"
puts "diagnostic"
to_md
`
	var stdout, stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: &stdout, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	if !strings.Contains(stdout.String(), "hello") {
		t.Errorf("stdout = %q, want hello", stdout.String())
	}
	if !strings.Contains(stderr.String(), "diagnostic") {
		t.Errorf("stderr = %q, want diagnostic", stderr.String())
	}
	if strings.Contains(stdout.String(), "diagnostic") {
		t.Errorf("diagnostic leaked into stdout: %q", stdout.String())
	}
}

func TestRunSourceLoadStdin(t *testing.T) {
	src := `
load "-"
to_csv
`
	var stdout, stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdin:  strings.NewReader(`[["a","b"],[1,2]]`),
		Stdout: &stdout,
		Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v\nstderr: %s", err, stderr.String())
	}
	if got := strings.TrimSpace(stdout.String()); got != "a,b\n1,2" {
		t.Errorf("stdout = %q", got)
	}
}

func TestRunSourceUnknownStyleOption(t *testing.T) {
	src := `
new_workbook
sheet "S"
set "A1", 1, boldd: true
`
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{Stdout: io.Discard, Stderr: io.Discard})
	if err == nil {
		t.Fatal("expected error")
	}
	if !strings.Contains(err.Error(), "unknown field") || !strings.Contains(err.Error(), "boldd") {
		t.Errorf("error = %v", err)
	}
}

func TestRunSourceInvalidDateMode(t *testing.T) {
	dir := t.TempDir()
	src := `
new_workbook
sheet "S"
set "A1", 1
to_json "out.json", date_mode: :bogus
`
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: io.Discard, WorkDir: dir,
	})
	if err == nil || !strings.Contains(err.Error(), "invalid date_mode") {
		t.Fatalf("error = %v", err)
	}
}

func TestRunSourceLoadMissingFile(t *testing.T) {
	src := `load "does-not-exist.xlsx"`
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{Stdout: io.Discard, Stderr: io.Discard})
	if err == nil || !strings.Contains(err.Error(), "open does-not-exist.xlsx") {
		t.Fatalf("error = %v", err)
	}
}

func TestRunSourceReplaceExt(t *testing.T) {
	src := `
puts replace_ext("a.json", ".xlsx")
puts replace_ext("dir/a.json", "xlsx")
puts replace_ext("a", ".xlsx")
puts replace_ext("dir/.env", ".xlsx")
puts replace_ext("dir\\a.json", ".xlsx")
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard,
		Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "a.xlsx\ndir/a.xlsx\na.xlsx\ndir/.env.xlsx\ndir\\a.xlsx"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("replace_ext output = %q, want %q", got, want)
	}
}

func TestRunSourceRegexpSubAndGsub(t *testing.T) {
	src := `
name = "report.final.json"
puts name.sub(/\.json\z/, ".xlsx")
puts name.gsub(/\./, "-")
puts "a1b2".gsub(/(\d)/, '<\1>')
puts "a1b2".gsub(/\d/) { |m| (m.to_i * 2).to_s }
t = "a1b2"
t.gsub!(/\d/, "#")
puts t
puts "abc".sub("b", "X")
puts "a-b-c".gsub("-", "+")
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "report.final.xlsx\nreport-final-json\na<1>b<2>\na2b4\na#b#\naXc\na+b+c"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("regexp output = %q, want %q", got, want)
	}
}

func TestRunSourceSandboxDeniesCapabilities(t *testing.T) {
	cases := []struct {
		name string
		src  string
		want string
	}{
		{"eval", `eval("1 + 1")`, "capability denied: eval"},
		{"require", `require "json"`, "capability denied: require"},
		{"file", `File.read("README.md")`, "capability denied: file-read"},
	}
	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			err := runTestMacro(t, tc.src, emptyWorkbook(), Options{})
			if err == nil {
				t.Fatal("expected error")
			}
			if !strings.Contains(err.Error(), tc.want) {
				t.Errorf("error = %v, want %q", err, tc.want)
			}
		})
	}
}

func TestRunSourceFiberLimit(t *testing.T) {
	src := strconv.Itoa(DefaultMaxFibers+1) + ".times { Fiber.new { 1 } }"
	err := runTestMacro(t, src, emptyWorkbook(), Options{})
	if err == nil || !strings.Contains(err.Error(), "fiber limit") {
		t.Fatalf("error = %v, want fiber limit", err)
	}
}

func TestRunSourceEnumeratorLimit(t *testing.T) {
	src := strconv.Itoa(DefaultMaxEnumerators+1) + ".times { e = [1].each; e.next }"
	err := runTestMacro(t, src, emptyWorkbook(), Options{})
	if err == nil || !strings.Contains(err.Error(), "enumerator limit") {
		t.Fatalf("error = %v, want enumerator limit", err)
	}
}

func TestRunSourceCurrentSheetState(t *testing.T) {
	src := `
puts current_sheet.nil?
puts sheet_names.length
puts current_sheet_info.nil?

sheet "Report"
puts current_sheet
puts sheet_names.join(",")
info = current_sheet_info
puts "#{info["name"]}|#{info["index"]}|#{info["rows"]}|#{info["cols"]}|#{info["cells"]}|#{info["empty"]}"

set "A1", "x"
set "B2", 1, bold: true
info = current_sheet_info
puts "#{info["rows"]}|#{info["cols"]}|#{info["cells"]}|#{info["empty"]}"
style "C3", bold: true
info = current_sheet_info
puts "#{info["rows"]}|#{info["cols"]}|#{info["cells"]}|#{info["empty"]}"

sheet "Data"
puts current_sheet
puts sheet_names.join(",")
info = current_sheet_info
puts "#{info["rows"]}|#{info["cols"]}|#{info["cells"]}|#{info["empty"]}"

sheet "Report"
puts current_sheet
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "true\n0\ntrue\nReport\nReport\nReport|1|0|0|0|true\n2|2|2|false\n3|3|2|false\nData\nReport,Data\n0|0|0|true\nReport"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("sheet state output = %q, want %q", got, want)
	}
}

func TestRunSourceCurrentSheetAfterLoad(t *testing.T) {
	dir := t.TempDir()
	input := `{"version":"0.2","book":{"sheetOrder":["One","Two"],"sheets":{"One":{"cells":{"A1":{"t":"s","v":"one"}}},"Two":{"cells":{"A1":{"t":"s","v":"two"}}}}}}`
	writeTestFile(t, dir, "input.json", input)

	src := `
load "input.json"
puts current_sheet
puts sheet_names.join(",")
puts current_sheet_info["name"]
puts current_sheet_info["cells"]
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr, WorkDir: dir,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "One\nOne,Two\nOne\n1"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("sheet state after load = %q, want %q", got, want)
	}
}

func TestRunSourceWorkbookJSONMatchesToJSON(t *testing.T) {
	dir := t.TempDir()
	src := `
new_workbook
sheet "First"
set "A1", "Name", bold: true
set "B1", "Score"
set "A2", "Alice"
set "B2", 10
set "A3", "Bob, Jr."
set "B3", 20
sheet "Second"
set "A1", "other"
to_json "book.json"
puts(read_json("book.json") == workbook_json)
puts(current_json["book"]["sheets"].key?("First"))
puts(current_json["book"]["sheets"].key?("Second"))
puts(current_json(book: false)["name"])

new_workbook
sheet "Only"
set "A1", "x"
set "B2", 2
to_json "one.json"
puts(current_json == read_json("one.json"))
to_json "one_flat.json", book: false
puts(current_json(book: false) == read_json("one_flat.json"))
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr, WorkDir: dir,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "true\nfalse\ntrue\nSecond\ntrue\ntrue"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("current/workbook JSON output = %q, want %q", got, want)
	}
}

func TestRunSourceCurrentCSVMarkdownAndHTML(t *testing.T) {
	src := `
new_workbook
sheet "Data"
set "A1", "Name"
set "B1", "Score"
set "A2", "Alice"
set "B2", 10
set "A3", "Bob, Jr."
set "B3", 20
rows = current_csv
puts rows.length
puts rows[1][0]
puts rows[2][0]
puts rows[1][1]
hashes = current_csv(headers: true)
puts hashes[1]["Name"]
puts hashes[1]["Score"]
sel = current_csv(range: "A1:A2")
puts sel.length
puts sel[1][0]

sheet "Empty"
puts current_csv.length

sheet "Other"
set "A1", "other"
sheet "Data"
md = current_md
puts md.include?("Alice")
puts md.include?("Bob, Jr.")
puts md.include?("other")
html = current_html
puts html.include?("Alice")
puts html.include?("other")
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "3\nAlice\nBob, Jr.\n10\nBob, Jr.\n20\n2\nAlice\n0\ntrue\ntrue\nfalse\ntrue\nfalse"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("current CSV/MD/HTML output = %q, want %q", got, want)
	}
}

func TestRunSourceCellInfo(t *testing.T) {
	src := `
new_workbook
sheet "S"
set "A1", "x", bold: true, num_fmt: "@"
set "B2", 10
formula "C3", "B2*2"
style "D4", italic: true
puts cell("A1")["v"]
puts cell("A1")["z"]
puts cell("A1")["style"]["font"]["bold"]
puts cell("B2")["v"]
puts cell("C3")["t"]
puts cell("C3")["f"]
puts cell("D4")["style"]["font"]["italic"]
puts cell("Z9").nil?
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "x\n@\ntrue\n10\nf\nB2*2\ntrue\ntrue"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("cell info output = %q, want %q", got, want)
	}
}

func TestRunSourceRangeValues(t *testing.T) {
	src := `
new_workbook
sheet "S"
set "A1", "x"
set "C2", 10
rows = range_values("A1:C3")
puts rows.length
puts rows[0][0]
puts rows[0][1].nil?
puts rows[0][2].nil?
puts rows[1][2]
puts range_values.length
puts range_values[1][2]

sheet "Empty"
puts range_values.length
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "3\nx\ntrue\ntrue\n10\n2\n10\n0"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("range values output = %q, want %q", got, want)
	}
}

func TestRunSourceRangeValuesLimit(t *testing.T) {
	src := "new_workbook\nsheet \"S\"\nrange_values(\"A1:XFD1048576\")"
	err := runTestMacro(t, src, emptyWorkbook(), Options{})
	if err == nil || !strings.Contains(err.Error(), "too many cells") {
		t.Fatalf("error = %v, want too many cells", err)
	}
}

func TestRunSourceLayoutInfo(t *testing.T) {
	src := `
new_workbook
sheet "S"
merge "A1:B2"
col_width "A", 20
row_height 1, 30
freeze_panes row: 2
puts merges.join(",")
puts col_widths[0]["col"]
puts col_widths[0]["width"].to_i
puts row_heights[0]["row"]
puts row_heights[0]["height"].to_i
puts freeze_info["row"]
puts freeze_info["col"]
freeze_panes row: 0, col: 0
puts freeze_info.nil?
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "A1:B2\nA\n20\n1\n30\n2\n0\ntrue"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("layout output = %q, want %q", got, want)
	}
}

func TestRunSourceNamedSheetInfo(t *testing.T) {
	src := `
new_workbook
sheet "Data"
set "A1", "x"
puts sheet?("data")
puts sheet?("Missing")
info = sheet_info("DATA")
puts info["name"]
puts info["index"]
puts info["cells"]
puts current_sheet

sheet "Other"
puts sheet_info("Data")["name"]
puts current_sheet
puts sheet_info("Missing").nil?
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "true\nfalse\nData\n1\n1\nData\nData\nOther\ntrue"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("sheet info output = %q, want %q", got, want)
	}
}

func TestRunSourceSetRangeAndAppendRows(t *testing.T) {
	src := `
new_workbook
sheet "S"
set_range "B2", [["Name", "Score"], ["Alice", 10], ["Bob", 20]],
          bold: true, num_fmt: "@"
puts range_values("B2:C4").length
puts cell("B2")["v"]
puts cell("C3")["v"]
puts cell("C3")["style"]["font"]["bold"]
puts cell("C3")["z"]

set_range "E1:F2", [[1, 2], [3, 4]]
puts cell("F2")["v"]

append_rows [["Carol", 30], ["Dave", 40]], italic: true
puts cell("A5")["v"]
puts cell("B5")["v"]
puts cell("B5")["style"]["font"]["italic"]
puts cell("C6").nil?
puts range_values.length
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "3\nName\n10\ntrue\n@\n4\nCarol\n30\ntrue\ntrue\n6"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("set_range output = %q, want %q", got, want)
	}
}

func TestRunSourceSetRangeErrors(t *testing.T) {
	cases := []struct {
		name string
		src  string
		want string
	}{
		{
			"range too small",
			"new_workbook\nsheet \"S\"\nset_range \"A1:B1\", [[1, 2], [3, 4]]",
			"do not fit",
		},
		{
			"non scalar",
			"new_workbook\nsheet \"S\"\nset_range \"A1\", [[[1]]]",
			"unsupported cell value type",
		},
	}
	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			err := runTestMacro(t, tc.src, emptyWorkbook(), Options{})
			if err == nil || !strings.Contains(err.Error(), tc.want) {
				t.Fatalf("error = %v, want %q", err, tc.want)
			}
		})
	}
}

func TestRunSourceInsertDeleteRowsAndCols(t *testing.T) {
	src := `
new_workbook
sheet "S"
set "A1", "a1"
set "A2", "a2"
set "B1", "b1"
set "B2", "b2"
merge "A1:A2"

insert_rows 2, 1
puts cell("A1")["v"]
puts cell("A3")["v"]
puts cell("A2").nil?
puts merges.join(",")

delete_rows 2, 1
puts cell("A2")["v"]
puts merges.join(",")

insert_cols "B", 1
puts cell("C1")["v"]
puts cell("B1").nil?

delete_cols "B", 1
puts cell("B1")["v"]
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "a1\na2\ntrue\nA1:A3\na2\nA1:A2\nb1\ntrue\nb1"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("row/col output = %q, want %q", got, want)
	}
}

func TestRunSourceRowInsertRequiresForce(t *testing.T) {
	src := `
new_workbook
sheet "S"
set "A1", 1
formula "B1", "A1*2"
insert_rows 2, 1
`
	err := runTestMacro(t, src, emptyWorkbook(), Options{})
	if err == nil || !strings.Contains(err.Error(), "pass force: true") {
		t.Fatalf("error = %v, want force recommendation", err)
	}
}

func TestRunSourceRowInsertWithForce(t *testing.T) {
	src := `
new_workbook
sheet "S"
set "A1", 1
formula "B1", "A1*2"
insert_rows 2, 1, force: true
puts cell("B1")["f"]
puts cell("B2").nil?
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	output := stderr.String()
	if !strings.Contains(output, "formula and chart references are not adjusted") {
		t.Errorf("missing force warning: %q", output)
	}
	if !strings.Contains(output, "A1*2\ntrue") {
		t.Errorf("output = %q, want formula and blank row", output)
	}
}

func TestRunSourceHideRowsAndCols(t *testing.T) {
	src := `
new_workbook
sheet "S"
set "A1", "x"
set "A2", "y"
set "B1", "z"
hide_rows 2
row = row_heights.find { |r| r["row"] == 2 }
puts row["hidden"]
hide_rows 2, hidden: false
puts row_heights.find { |r| r["row"] == 2 }.nil?

hide_cols "B"
col = col_widths.find { |c| c["col"] == "B" }
puts col["hidden"]
hide_cols "B", hidden: false
puts col_widths.find { |c| c["col"] == "B" }.nil?
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "true\ntrue\ntrue\ntrue"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("hide output = %q, want %q", got, want)
	}
}

func TestRunSourceHiddenRowsColsRoundTrip(t *testing.T) {
	dir := t.TempDir()
	src := `
new_workbook
sheet "S"
set "A1", "x"
set "A2", "y"
set "B1", "z"
hide_rows 2
hide_rows 6
hide_cols "B"
hide_cols "D"
to_xlsx "out.xlsx"
load "out.xlsx"
puts row_heights.find { |r| r["row"] == 2 }["hidden"]
puts row_heights.find { |r| r["row"] == 6 }["hidden"]
puts col_widths.find { |c| c["col"] == "B" }["hidden"]
puts col_widths.find { |c| c["col"] == "D" }["hidden"]
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr, WorkDir: dir,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "true\ntrue\ntrue\ntrue"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("hidden roundtrip = %q, want %q", got, want)
	}
}

func TestRunSourceTables(t *testing.T) {
	src := `
new_workbook
sheet "S"
set_range "A1", [["Name", "Score"], ["Alice", 10], ["Bob", 20]]
add_table "A1:B3", name: "Sales"
puts tables.length
puts tables[0]["name"]
puts tables[0]["range"]
remove_table "sales"
puts tables.length
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "1\nSales\nA1:B3\n0"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("table output = %q, want %q", got, want)
	}
}

func TestRunSourceConditionalFormats(t *testing.T) {
	src := `
new_workbook
sheet "S"
set_range "A1", [["Score"], [5], [10]]
add_conditional_format "A2:A3", {
  "type" => "cell",
  "criteria" => "greaterThan",
  "value" => "5",
  "style" => {"fill" => {"type" => "pattern", "pattern" => 1, "color" => ["FFC7CE"]}}
}
puts conditional_formats.length
puts conditional_formats[0]["range"]
puts conditional_formats[0]["rules"][0]["criteria"]
remove_conditional_formats "A2:A3"
puts conditional_formats.length
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "1\nA2:A3\ngreater than\n0"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("conditional format output = %q, want %q", got, want)
	}
}

func TestRunSourceCharts(t *testing.T) {
	src := `
new_workbook
sheet "Data"
set_range "A1", [["Month", "Sales"], ["Jan", 10], ["Feb", 20]]
add_chart "bar", anchor: "D2", cat: "A2:A3", val: "B2:B3",
          title: "Sales", name: "2026"
puts charts.length
puts charts[0]["ct"]
puts charts[0]["anchor"]
puts charts[0]["ser"][0]["name"]
puts charts[0]["ser"][0]["cat"]
remove_chart "chart1"
puts charts.length
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "1\nbar\nD2\n2026\n'Data'!A2:A3\n0"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("chart output = %q, want %q", got, want)
	}
}

func TestRunSourceFeatureRangesShift(t *testing.T) {
	src := `
new_workbook
sheet "Data"
set_range "A1", [["Month", "Sales"], ["Jan", 10], ["Feb", 20]]
add_table "A1:B3", name: "Sales"
add_conditional_format "A2:A3", {
  "type" => "cell", "criteria" => "greaterThan", "value" => "5",
  "style" => {"fill" => {"type" => "pattern", "pattern" => 1, "color" => ["FFC7CE"]}}
}
add_chart "bar", anchor: "D2", cat: "A2:A3", val: "B2:B3"

insert_rows 2, 1, force: true
puts tables[0]["range"]
puts conditional_formats[0]["range"]
puts charts[0]["anchor"]

delete_rows 2, 1, force: true
puts tables[0]["range"]
puts conditional_formats[0]["range"]
puts charts[0]["anchor"]
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	output := stderr.String()
	for _, want := range []string{
		"A1:B4", "A3:A4", "D3",
		"A1:B3", "A2:A3", "D2",
	} {
		if !strings.Contains(output, want) {
			t.Errorf("output = %q, missing %q", output, want)
		}
	}
}

func TestRunSourceFeatureRoundTrip(t *testing.T) {
	dir := t.TempDir()
	src := `
new_workbook
sheet "Data"
set_range "A1", [["Month", "Sales"], ["Jan", 10], ["Feb", 20]]
add_table "A1:B3", name: "Sales"
add_conditional_format "A2:A3", {
  "type" => "cell", "criteria" => "greaterThan", "value" => "5",
  "style" => {"fill" => {"type" => "pattern", "pattern" => 1, "color" => ["FFC7CE"]}}
}
add_chart "bar", anchor: "D2", cat: "A2:A3", val: "B2:B3", title: "Sales"
to_xlsx "out.xlsx"
load "out.xlsx"
puts tables.length
puts conditional_formats.length
puts charts.length
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr, WorkDir: dir,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "1\n1\n1"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("feature roundtrip = %q, want %q", got, want)
	}
}

func TestRunSourceLinkAndUnlink(t *testing.T) {
	src := `
new_workbook
sheet "S"
set "A1", "site"
link "A1", "https://example.com", tooltip: "Example"
puts cell("A1")["v"]
puts cell("A1")["l"]["target"]
puts cell("A1")["l"]["tooltip"]
link "B2", "https://example.org"
puts cell("B2")["l"]
unlink "A1"
puts cell("A1")["l"].nil?
puts cell("A1")["v"]
unlink "B2"
puts cell("B2").nil?
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "site\nhttps://example.com\nExample\nhttps://example.org\ntrue\nsite\ntrue"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("link output = %q, want %q", got, want)
	}
}

func TestRunSourceWriteText(t *testing.T) {
	dir := t.TempDir()
	src := `write_text "note.txt", "hello"`
	if err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: io.Discard, WorkDir: dir,
	}); err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	data, err := os.ReadFile(filepath.Join(dir, "note.txt"))
	if err != nil {
		t.Fatalf("read note.txt: %v", err)
	}
	if string(data) != "hello" {
		t.Errorf("note.txt = %q, want hello", data)
	}

	err = RunSource(context.Background(), "test_macro.rb", []byte(`write_text "../outside.txt", "x"`), nil, Options{
		Stdout: io.Discard, Stderr: io.Discard, WorkDir: dir,
	})
	if err == nil || !strings.Contains(err.Error(), "outside the allowed directories") {
		t.Fatalf("error = %v, want path rejection", err)
	}
}

func TestRunSourceClearAndCopyRange(t *testing.T) {
	src := `
new_workbook
sheet "S"
set "A1", "x", bold: true
link "A1", "https://example.com"
set "B1", "y", italic: true
merge "A1:B1"

clear_range "A1", mode: :values
puts cell("A1")["v"].nil?
puts cell("A1")["style"]["font"]["bold"]
puts cell("A1")["l"]

clear_range "A1", mode: :styles
puts cell("A1")["style"].nil?
puts cell("A1")["l"]

clear_range "A1"
puts cell("A1").nil?
unmerge "A1"
puts merges.length

set "C1", "src", bold: true
link "C1", "https://example.org"
copy_range "C1", "E1"
puts cell("E1")["v"]
puts cell("E1")["style"]["font"]["bold"]
puts cell("E1")["l"]

set "F1", 5
copy_range "D2", "F1"
puts cell("F1").nil?
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "true\ntrue\nhttps://example.com\ntrue\nhttps://example.com\ntrue\n0\nsrc\ntrue\nhttps://example.org\ntrue"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("clear/copy output = %q, want %q", got, want)
	}
}

func TestRunSourceCopyRangeError(t *testing.T) {
	err := runTestMacro(t, "new_workbook\nsheet \"S\"\ncopy_range \"A1:B1\", \"C1:D2\"", emptyWorkbook(), Options{})
	if err == nil || !strings.Contains(err.Error(), "must match") {
		t.Fatalf("error = %v, want size mismatch", err)
	}
}

func TestRunSourceRenameCurrentSheet(t *testing.T) {
	src := `
new_workbook
sheet "Old"
set "A1", "x"
rename_sheet "Old", "New"
puts current_sheet
set "A2", "y"
puts cell("A2")["v"]
puts sheet?("Old")
puts sheet_names.join(",")
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "New\ny\nfalse\nNew"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("rename output = %q, want %q", got, want)
	}
}

func TestRunSourceDeleteAndMoveSheets(t *testing.T) {
	src := `
new_workbook
sheet "A"
set "A1", "a"
sheet "B"
set "A1", "b"
sheet "C"
set "A1", "c"
puts sheet_names.join(",")

rename_sheet "B", "Bee"
puts sheet_names.join(",")
puts current_sheet

delete_sheet "A"
puts sheet_names.join(",")
puts current_sheet

move_sheet "Bee", 2
puts sheet_names.join(",")
puts current_sheet

move_sheet "C", 2
puts sheet_names.join(",")
puts current_sheet

delete_sheet "C"
puts current_sheet
puts sheet_names.join(",")
puts cell("A1")["v"]
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "A,B,C\nA,Bee,C\nC\nBee,C\nC\nC,Bee\nC\nBee,C\nC\nBee\nBee\nb"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("sheet operations output = %q, want %q", got, want)
	}
}

func TestRunSourceSheetOperationErrors(t *testing.T) {
	cases := []struct {
		name string
		src  string
		want string
	}{
		{
			"rename duplicate",
			"new_workbook\nsheet \"A\"\nsheet \"B\"\nrename_sheet \"B\", \"A\"",
			"already exists",
		},
		{
			"delete missing",
			"new_workbook\nsheet \"A\"\ndelete_sheet \"Missing\"",
			"not found",
		},
		{
			"move out of range",
			"new_workbook\nsheet \"A\"\nmove_sheet \"A\", 2",
			"out of range",
		},
	}
	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			err := runTestMacro(t, tc.src, emptyWorkbook(), Options{})
			if err == nil || !strings.Contains(err.Error(), tc.want) {
				t.Fatalf("error = %v, want %q", err, tc.want)
			}
		})
	}
}

func TestRunSourceCellAndRangeCompute(t *testing.T) {
	src := `
new_workbook
sheet "S"
set "A1", 5
formula "B1", "A1*2"
puts cell("B1")["v"].nil?
computed = cell("B1", compute: true)
puts computed["v"]
puts range_values("A1:B1", compute: true)[0][1]
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	want := "true\n10\n10.0"
	if got := strings.TrimSpace(stderr.String()); got != want {
		t.Errorf("compute output = %q, want %q", got, want)
	}
}

func TestRunSourceCurrentJSONRequiresSheet(t *testing.T) {
	err := runTestMacro(t, `current_json`, emptyWorkbook(), Options{})
	if err == nil || !strings.Contains(err.Error(), "no sheet selected") {
		t.Fatalf("error = %v, want no sheet selected", err)
	}
}

func TestRunSourceReadJSONToCells(t *testing.T) {
	dir := t.TempDir()
	data := "\xEF\xBB\xBF" + `{"items":[{"name":"Alice","score":10},{"name":"Bob","score":20}]}`
	writeTestFile(t, dir, "data.json", data)

	src := `
new_workbook
sheet "S"
set "A1", "Name"
set "B1", "Score"
data = read_json("data.json")
data["items"].each_with_index do |item, i|
  row = i + 2
  set "A#{row}", item["name"]
  set "B#{row}", item["score"]
end
to_csv
`
	var stdout, stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: &stdout, Stderr: &stderr, WorkDir: dir,
	})
	if err != nil {
		t.Fatalf("RunSource: %v\nstderr: %s", err, stderr.String())
	}
	want := "Name,Score\nAlice,10\nBob,20\n"
	if got := stdout.String(); got != want {
		t.Errorf("CSV = %q, want %q", got, want)
	}
}

func TestRunSourceReadCSVHeaders(t *testing.T) {
	dir := t.TempDir()
	writeTestFile(t, dir, "data.csv", `name,score,note
Alice,10,"likes, comma"
"Bob, Jr.",20,ok
`)

	src := `
new_workbook
sheet "S"
set "A1", "Name"
set "B1", "Score"
set "C1", "Note"
rows = read_csv("data.csv", headers: true)
rows.each_with_index do |row, i|
  r = i + 2
  set "A#{r}", row["name"]
  set "B#{r}", row["score"]
  set "C#{r}", row["note"]
end
to_csv
`
	var stdout, stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: &stdout, Stderr: &stderr, WorkDir: dir,
	})
	if err != nil {
		t.Fatalf("RunSource: %v\nstderr: %s", err, stderr.String())
	}
	want := "Name,Score,Note\nAlice,10,\"likes, comma\"\n\"Bob, Jr.\",20,ok\n"
	if got := stdout.String(); got != want {
		t.Errorf("CSV = %q, want %q", got, want)
	}
}

func TestRunSourceReadCSVArraysFromStdin(t *testing.T) {
	src := `
new_workbook
sheet "S"
rows = read_csv("-")
rows.each_with_index do |row, i|
  r = i + 1
  set "A#{r}", row[0]
  set "B#{r}", row[1]
end
to_csv
`
	var stdout, stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdin:  strings.NewReader("a,b\n1,2\n"),
		Stdout: &stdout,
		Stderr: &stderr,
	})
	if err != nil {
		t.Fatalf("RunSource: %v\nstderr: %s", err, stderr.String())
	}
	if got, want := stdout.String(), "a,b\n1,2\n"; got != want {
		t.Errorf("CSV = %q, want %q", got, want)
	}
}

func TestRunSourceReadTextBOM(t *testing.T) {
	dir := t.TempDir()
	writeTestFile(t, dir, "note.txt", "\xEF\xBB\xBFhello")
	src := `puts read_text("note.txt")`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr, WorkDir: dir,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	if got := strings.TrimSpace(stderr.String()); got != "hello" {
		t.Errorf("read_text = %q, want hello", got)
	}
}

func TestRunSourceReadInvalidJSON(t *testing.T) {
	dir := t.TempDir()
	writeTestFile(t, dir, "bad.json", `{"items":[`)
	src := `read_json("bad.json")`
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: io.Discard, WorkDir: dir,
	})
	if err == nil {
		t.Fatal("expected error")
	}
	if !strings.Contains(err.Error(), "test_macro.rb:1") {
		t.Errorf("error does not contain macro location: %v", err)
	}
}

func TestRunSourceReadCSVInvalidSeparator(t *testing.T) {
	dir := t.TempDir()
	writeTestFile(t, dir, "data.csv", "a,b\n1,2\n")
	src := `read_csv("data.csv", col_sep: "::")`
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: io.Discard, WorkDir: dir,
	})
	if err == nil || !strings.Contains(err.Error(), "col_sep") {
		t.Fatalf("error = %v", err)
	}
}

func TestRunSourceReadMissingFile(t *testing.T) {
	src := `read_text("does-not-exist.txt")`
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: io.Discard,
	})
	if err == nil || !strings.Contains(err.Error(), "open does-not-exist.txt") {
		t.Fatalf("error = %v", err)
	}
}

func TestReadAllLimited(t *testing.T) {
	if _, err := readAllLimited(strings.NewReader("12345678901"), 10); err == nil || !strings.Contains(err.Error(), "too large") {
		t.Fatalf("error = %v", err)
	}
	if data, err := readAllLimited(strings.NewReader("1234567890"), 10); err != nil || string(data) != "1234567890" {
		t.Fatalf("data = %q, err = %v", data, err)
	}
}

func TestCSVValueRowLimit(t *testing.T) {
	var b strings.Builder
	for i := 0; i <= maxCSVRows; i++ {
		b.WriteString("x\n")
	}
	_, err := csvValue([]byte(b.String()), ",")
	if err == nil || !strings.Contains(err.Error(), "too many rows") {
		t.Fatalf("error = %v", err)
	}
}

func TestRunSourceAllowDirDefaultCwd(t *testing.T) {
	dir := t.TempDir()
	src := `
new_workbook
sheet "S"
set "A1", "allowed"
to_md "out.md"
`
	var stderr bytes.Buffer
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: &stderr, WorkDir: dir,
	})
	if err != nil {
		t.Fatalf("RunSource: %v", err)
	}
	if _, err := os.Stat(filepath.Join(dir, "out.md")); err != nil {
		t.Fatalf("expected output under work dir: %v", err)
	}

	err = RunSource(context.Background(), "test_macro.rb", []byte(`
new_workbook
sheet "S"
set "A1", "outside"
to_md "../outside.md"
`), nil, Options{Stdout: io.Discard, Stderr: io.Discard, WorkDir: dir})
	if err == nil || !strings.Contains(err.Error(), "outside the allowed directories") {
		t.Fatalf("error = %v, want path rejection", err)
	}
}

func TestRunSourceAllowDirExplicitExcludesWorkDir(t *testing.T) {
	workDir := t.TempDir()
	otherDir := t.TempDir()
	src := `
new_workbook
sheet "S"
set "A1", "x"
to_md "out.md"
`
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: io.Discard,
		WorkDir: workDir, AllowDirs: []string{otherDir},
	})
	if err == nil || !strings.Contains(err.Error(), "outside the allowed directories") {
		t.Fatalf("error = %v, want work dir rejection", err)
	}

	if err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: io.Discard,
		WorkDir: workDir, AllowDirs: []string{"."},
	}); err != nil {
		t.Fatalf("RunSource with --allow-dir .: %v", err)
	}
	if _, err := os.Stat(filepath.Join(workDir, "out.md")); err != nil {
		t.Fatalf("expected output under work dir: %v", err)
	}
}

func TestRunSourceAllowDirMultiple(t *testing.T) {
	workDir := t.TempDir()
	dataDir := t.TempDir()
	dataFile := filepath.Join(dataDir, "data.txt")
	if err := os.WriteFile(dataFile, []byte("from-data-dir"), 0o644); err != nil {
		t.Fatalf("write data: %v", err)
	}
	src := `
new_workbook
sheet "S"
set "A1", read_text(` + strconv.Quote(dataFile) + `)
to_md "out.md"
`
	if err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: io.Discard,
		WorkDir: workDir, AllowDirs: []string{workDir, dataDir},
	}); err != nil {
		t.Fatalf("RunSource: %v", err)
	}
}

func TestRunSourceAllowDirSymlinkEscape(t *testing.T) {
	if runtime.GOOS == "windows" {
		t.Skip("symlink creation is not generally available on Windows")
	}
	allowed := t.TempDir()
	outside := t.TempDir()
	secret := filepath.Join(outside, "secret.txt")
	if err := os.WriteFile(secret, []byte("secret"), 0o644); err != nil {
		t.Fatalf("write secret: %v", err)
	}
	if err := os.Symlink(secret, filepath.Join(allowed, "link.txt")); err != nil {
		t.Fatalf("symlink: %v", err)
	}

	src := `puts read_text("link.txt")`
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: io.Discard, WorkDir: allowed,
	})
	if err == nil || !strings.Contains(err.Error(), "outside the allowed directories") {
		t.Fatalf("error = %v, want symlink escape rejection", err)
	}
}

func TestRunSourceAllowDirRejectsPicturePath(t *testing.T) {
	dir := t.TempDir()
	outside := t.TempDir()
	secret := filepath.Join(outside, "secret.png")
	if err := os.WriteFile(secret, []byte("not really a png"), 0o644); err != nil {
		t.Fatalf("write secret: %v", err)
	}
	input := `{"name":"S","cells":{"A1":{"t":"s","v":"x"}},"pictures":[{"cell":"A1","path":` + strconv.Quote(secret) + `}]}`
	writeTestFile(t, dir, "input.json", input)

	src := `load "input.json"`
	err := RunSource(context.Background(), "test_macro.rb", []byte(src), nil, Options{
		Stdout: io.Discard, Stderr: io.Discard, WorkDir: dir,
	})
	if err == nil || !strings.Contains(err.Error(), "outside the allowed directories") {
		t.Fatalf("error = %v, want picture path rejection", err)
	}
}

func TestRunSourceAllowDirMissing(t *testing.T) {
	err := RunSource(context.Background(), "test_macro.rb", []byte(`new_workbook`), nil, Options{
		Stdout: io.Discard, Stderr: io.Discard,
		AllowDirs: []string{"does-not-exist"},
	})
	if err == nil || !strings.Contains(err.Error(), "allow-dir") {
		t.Fatalf("error = %v", err)
	}
}
