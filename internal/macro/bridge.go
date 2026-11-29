package macro

import (
	"bytes"
	"context"
	"encoding/json"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"unicode/utf8"

	"github.com/onohiroki/go-mrbvm/mrbvm"
	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
	"github.com/xuri/excelize/v2"
)

// bridge applies JSON operations produced by prelude.rb to the current workbook.
type bridge struct {
	wb            *json2xlsx.Workbook
	sheetIndex    int
	nextStyleID   int
	styleCache    map[string]int
	stdin         io.Reader
	stdout        io.Writer
	stderr        io.Writer
	workDir       string
	policy        *pathPolicy
	sourceBaseDir string
}

func newBridge(wb *json2xlsx.Workbook, opts Options) (*bridge, error) {
	workDir := opts.WorkDir
	if workDir == "" {
		cwd, err := os.Getwd()
		if err != nil {
			return nil, fmt.Errorf("get working directory: %w", err)
		}
		workDir = cwd
	}
	absWorkDir, err := filepath.Abs(workDir)
	if err != nil {
		return nil, fmt.Errorf("resolve work directory: %w", err)
	}
	policy, err := newPathPolicy(absWorkDir, opts.AllowDirs)
	if err != nil {
		return nil, err
	}

	b := &bridge{
		stdin:   opts.stdin(),
		stdout:  opts.stdout(),
		stderr:  opts.stderr(),
		workDir: absWorkDir,
		policy:  policy,
	}
	b.reset(wb)
	b.sourceBaseDir = b.baseDir()
	return b, nil
}

func (b *bridge) reset(wb *json2xlsx.Workbook) {
	b.wb = wb
	b.sheetIndex = -1
	if len(wb.Sheets) > 0 {
		b.sheetIndex = 0
	}
	b.nextStyleID = 1
	for _, st := range wb.Styles {
		if st.ID >= b.nextStyleID {
			b.nextStyleID = st.ID + 1
		}
	}
	b.styleCache = make(map[string]int)
}

func (b *bridge) baseDir() string {
	return b.workDir
}

// opBase carries the fields common to every operation. It is embedded in each
// concrete op so that strict JSON decoding accepts "op" and "sheet".
type opBase struct {
	Op    string `json:"op"`
	Sheet string `json:"sheet"`
}

type sheetOp struct {
	opBase
	Name string `json:"name"`
}

type setOp struct {
	opBase
	Ref   string          `json:"ref"`
	Value json.RawMessage `json:"value"`
	Opts  styleOptions    `json:"opts"`
}

type formulaOp struct {
	opBase
	Ref  string       `json:"ref"`
	Expr string       `json:"expr"`
	Opts styleOptions `json:"opts"`
}

type styleOp struct {
	opBase
	Range string       `json:"range"`
	Opts  styleOptions `json:"opts"`
}

type rangeOp struct {
	opBase
	Range string `json:"range"`
}

type colWidthOp struct {
	opBase
	Col   string  `json:"col"`
	Width float64 `json:"width"`
}

type rowHeightOp struct {
	opBase
	Row    int     `json:"row"`
	Height float64 `json:"height"`
}

type freezeOp struct {
	opBase
	Row int `json:"row"`
	Col int `json:"col"`
}

type refOp struct {
	opBase
	Ref string `json:"ref"`
}

type loadOp struct {
	opBase
	Path      string `json:"path"`
	DataJSON  bool   `json:"data_json"`
	TableJSON bool   `json:"table_json"`
}

type readOp struct {
	opBase
	Path   string `json:"path"`
	Format string `json:"format"`
	ColSep string `json:"col_sep"`
}

type newWorkbookOp struct {
	opBase
}

type outputOp struct {
	opBase
	Format string        `json:"format"`
	Path   string        `json:"path"`
	Opts   outputOptions `json:"opts"`
}

type renderOp struct {
	opBase
	Format   string        `json:"format"`
	Workbook bool          `json:"workbook"`
	Opts     outputOptions `json:"opts"`
}

type sheetStateOp struct {
	opBase
}

type layoutOp struct {
	opBase
}

type sheetInfoOp struct {
	opBase
	Name string `json:"name"`
}

type setRangeOp struct {
	opBase
	Range  string          `json:"range"`
	Values json.RawMessage `json:"values"`
	Opts   styleOptions    `json:"opts"`
}

type appendRowsOp struct {
	opBase
	Values json.RawMessage `json:"values"`
	Opts   styleOptions    `json:"opts"`
}

type linkOp struct {
	opBase
	Ref     string `json:"ref"`
	Target  string `json:"target"`
	Tooltip string `json:"tooltip"`
}

type unlinkOp struct {
	opBase
	Ref string `json:"ref"`
}

type writeTextOp struct {
	opBase
	Path string `json:"path"`
	Text string `json:"text"`
}

type clearRangeOp struct {
	opBase
	Range string `json:"range"`
	Mode  string `json:"mode"`
}

type unmergeOp struct {
	opBase
	Range string `json:"range"`
}

type copyRangeOp struct {
	opBase
	From string `json:"from"`
	To   string `json:"to"`
}

type insertRowsOp struct {
	opBase
	At    int  `json:"at"`
	Count int  `json:"count"`
	Force bool `json:"force"`
}

type deleteRowsOp struct {
	opBase
	At    int  `json:"at"`
	Count int  `json:"count"`
	Force bool `json:"force"`
}

type insertColsOp struct {
	opBase
	At    string `json:"at"`
	Count int    `json:"count"`
	Force bool   `json:"force"`
}

type deleteColsOp struct {
	opBase
	At    string `json:"at"`
	Count int    `json:"count"`
	Force bool   `json:"force"`
}

type hideRowsOp struct {
	opBase
	From   int  `json:"from"`
	To     int  `json:"to"`
	Hidden bool `json:"hidden"`
}

type hideColsOp struct {
	opBase
	From   string `json:"from"`
	To     string `json:"to"`
	Hidden bool   `json:"hidden"`
}

type addTableOp struct {
	opBase
	Range         string `json:"range"`
	Name          string `json:"name"`
	Style         string `json:"style"`
	HeaderRow     *bool  `json:"header_row"`
	BandedRows    *bool  `json:"banded_rows"`
	BandedColumns bool   `json:"banded_columns"`
	FirstColumn   bool   `json:"first_column"`
	LastColumn    bool   `json:"last_column"`
}

type removeTableOp struct {
	opBase
	Name string `json:"name"`
}

type addConditionalFormatOp struct {
	opBase
	Range string          `json:"range"`
	Rules json.RawMessage `json:"rules"`
}

type removeConditionalFormatsOp struct {
	opBase
	Range string `json:"range"`
}

type addChartOp struct {
	opBase
	Type   string          `json:"type"`
	Anchor string          `json:"anchor"`
	Title  string          `json:"title"`
	Name   string          `json:"name"`
	Cat    string          `json:"cat"`
	Val    string          `json:"val"`
	Series json.RawMessage `json:"series"`
	Width  float64         `json:"width"`
	Height float64         `json:"height"`
	ID     string          `json:"id"`
}

type removeChartOp struct {
	opBase
	ID string `json:"id"`
}

type renameSheetOp struct {
	opBase
	OldName string `json:"old_name"`
	NewName string `json:"new_name"`
}

type deleteSheetOp struct {
	opBase
	Name string `json:"name"`
}

type moveSheetOp struct {
	opBase
	Name  string `json:"name"`
	Index int    `json:"index"`
}

type cellInfoOp struct {
	opBase
	Ref     string `json:"ref"`
	Compute bool   `json:"compute"`
}

type rangeValuesOp struct {
	opBase
	Range   string `json:"range"`
	Compute bool   `json:"compute"`
}

type outputOptions struct {
	Compute         bool   `json:"compute"`
	AutoFit         bool   `json:"autofit"`
	DateMode        string `json:"date_mode"`
	Book            *bool  `json:"book"`
	ImageMode       string `json:"image_mode"`
	OverwriteImages bool   `json:"overwrite_images"`
	Mode            string `json:"mode"`
	FirstRowHeader  bool   `json:"first_row_header"`
	Compact         bool   `json:"compact"`
	Range           string `json:"range"`
	Grid            bool   `json:"grid"`
	Sheet           string `json:"sheet"`
	SheetIndex      int    `json:"sheet_index"`
}

type styleOptions struct {
	Bold        *bool    `json:"bold"`
	Italic      *bool    `json:"italic"`
	Size        *float64 `json:"size"`
	Font        string   `json:"font"`
	Color       string   `json:"color"`
	Fill        string   `json:"fill"`
	Align       string   `json:"align"`
	VAlign      string   `json:"valign"`
	Wrap        *bool    `json:"wrap"`
	NumFmt      string   `json:"num_fmt"`
	Border      string   `json:"border"`
	BorderColor string   `json:"border_color"`
}

const (
	maxStyleRangeCells int64 = 100_000
	maxStyleCount            = 60_000
)

func (o styleOptions) empty() bool {
	return o.Bold == nil && o.Italic == nil && o.Size == nil &&
		o.Font == "" && o.Color == "" && o.Fill == "" &&
		o.Align == "" && o.VAlign == "" && o.Wrap == nil &&
		o.NumFmt == "" && o.Border == ""
}

func (o styleOptions) hasFormat() bool {
	return o.Bold != nil || o.Italic != nil || o.Size != nil ||
		o.Font != "" || o.Color != "" || o.Fill != "" ||
		o.Align != "" || o.VAlign != "" || o.Wrap != nil ||
		o.Border != ""
}

// apply is the __j2x_apply host function.
func (b *bridge) apply(_ context.Context, s *mrbvm.State, args []mrbvm.Value) (mrbvm.Value, error) {
	if len(args) != 1 {
		return b.raise(s, fmt.Errorf("__j2x_apply expects exactly one argument"))
	}
	raw := args[0].String()

	var env opBase
	if err := decodeJSON([]byte(raw), &env); err != nil {
		return b.raise(s, fmt.Errorf("invalid macro operation: %w", err))
	}
	if env.Sheet != "" {
		if err := b.selectSheet(env.Sheet); err != nil {
			return b.raise(s, err)
		}
	}

	switch env.Op {
	case "sheet":
		var op sheetOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.selectSheet(op.Name); err != nil {
			return b.raise(s, err)
		}
	case "rename_sheet":
		var op renameSheetOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.renameSheet(op.OldName, op.NewName); err != nil {
			return b.raise(s, err)
		}
	case "delete_sheet":
		var op deleteSheetOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.deleteSheet(op.Name); err != nil {
			return b.raise(s, err)
		}
	case "move_sheet":
		var op moveSheetOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.moveSheet(op.Name, op.Index); err != nil {
			return b.raise(s, err)
		}
	case "insert_rows":
		var op insertRowsOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.insertRows(op.At, op.Count, op.Force); err != nil {
			return b.raise(s, err)
		}
	case "delete_rows":
		var op deleteRowsOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.deleteRows(op.At, op.Count, op.Force); err != nil {
			return b.raise(s, err)
		}
	case "insert_cols":
		var op insertColsOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.insertCols(op.At, op.Count, op.Force); err != nil {
			return b.raise(s, err)
		}
	case "delete_cols":
		var op deleteColsOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.deleteCols(op.At, op.Count, op.Force); err != nil {
			return b.raise(s, err)
		}
	case "hide_rows":
		var op hideRowsOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.hideRows(op.From, op.To, op.Hidden); err != nil {
			return b.raise(s, err)
		}
	case "hide_cols":
		var op hideColsOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.hideCols(op.From, op.To, op.Hidden); err != nil {
			return b.raise(s, err)
		}
	case "add_table":
		var op addTableOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.addTable(op); err != nil {
			return b.raise(s, err)
		}
	case "remove_table":
		var op removeTableOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.removeTable(op.Name); err != nil {
			return b.raise(s, err)
		}
	case "tables":
		var op sheetStateOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		value, err := b.tablesJSON()
		if err != nil {
			return b.raise(s, err)
		}
		return mrbvm.StringValue(value), nil
	case "add_conditional_format":
		var op addConditionalFormatOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.addConditionalFormat(op); err != nil {
			return b.raise(s, err)
		}
	case "remove_conditional_formats":
		var op removeConditionalFormatsOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.removeConditionalFormats(op.Range); err != nil {
			return b.raise(s, err)
		}
	case "conditional_formats":
		var op sheetStateOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		value, err := b.conditionalFormatsJSON()
		if err != nil {
			return b.raise(s, err)
		}
		return mrbvm.StringValue(value), nil
	case "add_chart":
		var op addChartOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.addChart(op); err != nil {
			return b.raise(s, err)
		}
	case "remove_chart":
		var op removeChartOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.removeChart(op.ID); err != nil {
			return b.raise(s, err)
		}
	case "charts":
		var op sheetStateOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		value, err := b.chartsJSON()
		if err != nil {
			return b.raise(s, err)
		}
		return mrbvm.StringValue(value), nil
	case "set":
		var op setOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.set(op); err != nil {
			return b.raise(s, err)
		}
	case "set_range":
		var op setRangeOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.setRange(op); err != nil {
			return b.raise(s, err)
		}
	case "append_rows":
		var op appendRowsOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.appendRows(op); err != nil {
			return b.raise(s, err)
		}
	case "link":
		var op linkOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.link(op); err != nil {
			return b.raise(s, err)
		}
	case "unlink":
		var op unlinkOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.unlink(op.Ref); err != nil {
			return b.raise(s, err)
		}
	case "write_text":
		var op writeTextOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.writeText(op.Path, op.Text); err != nil {
			return b.raise(s, err)
		}
	case "clear_range":
		var op clearRangeOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.clearRange(op); err != nil {
			return b.raise(s, err)
		}
	case "unmerge":
		var op unmergeOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.unmerge(op.Range); err != nil {
			return b.raise(s, err)
		}
	case "copy_range":
		var op copyRangeOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.copyRange(op); err != nil {
			return b.raise(s, err)
		}
	case "formula":
		var op formulaOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.formula(op); err != nil {
			return b.raise(s, err)
		}
	case "style":
		var op styleOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.applyRangeStyle(op); err != nil {
			return b.raise(s, err)
		}
	case "merge":
		var op rangeOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.merge(op); err != nil {
			return b.raise(s, err)
		}
	case "col_width":
		var op colWidthOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.colWidth(op); err != nil {
			return b.raise(s, err)
		}
	case "row_height":
		var op rowHeightOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.rowHeight(op); err != nil {
			return b.raise(s, err)
		}
	case "freeze":
		var op freezeOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.freeze(op); err != nil {
			return b.raise(s, err)
		}
	case "get":
		var op refOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		value, err := b.get(op.Ref)
		if err != nil {
			return b.raise(s, err)
		}
		return value, nil
	case "load":
		var op loadOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.load(op); err != nil {
			return b.raise(s, err)
		}
	case "read":
		var op readOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		value, err := b.read(op)
		if err != nil {
			return b.raise(s, err)
		}
		return value, nil
	case "new_workbook":
		var op newWorkbookOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		b.newWorkbook()
	case "output":
		var op outputOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		if err := b.output(op); err != nil {
			return b.raise(s, err)
		}
	case "render":
		var op renderOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		value, err := b.render(op)
		if err != nil {
			return b.raise(s, err)
		}
		return value, nil
	case "sheet_state":
		var op sheetStateOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		state, err := b.sheetStateJSON()
		if err != nil {
			return b.raise(s, err)
		}
		return mrbvm.StringValue(state), nil
	case "cell_info":
		var op cellInfoOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		value, err := b.cellInfo(op.Ref, op.Compute)
		if err != nil {
			return b.raise(s, err)
		}
		return value, nil
	case "range_values":
		var op rangeValuesOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		value, err := b.rangeValues(op.Range, op.Compute)
		if err != nil {
			return b.raise(s, err)
		}
		return value, nil
	case "layout":
		var op layoutOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		value, err := b.layoutJSON()
		if err != nil {
			return b.raise(s, err)
		}
		return mrbvm.StringValue(value), nil
	case "sheet_info":
		var op sheetInfoOp
		if err := decodeJSONStrict([]byte(raw), &op); err != nil {
			return b.raise(s, err)
		}
		value, err := b.sheetInfoJSON(op.Name)
		if err != nil {
			return b.raise(s, err)
		}
		return mrbvm.StringValue(value), nil
	default:
		return b.raise(s, fmt.Errorf("unknown macro operation %q", env.Op))
	}
	return mrbvm.Nil, nil
}

func (b *bridge) raise(s *mrbvm.State, err error) (mrbvm.Value, error) {
	return mrbvm.Nil, s.Raise(nil, err.Error())
}

func decodeJSON(data []byte, v any) error {
	dec := json.NewDecoder(bytes.NewReader(data))
	dec.UseNumber()
	return dec.Decode(v)
}

func decodeJSONStrict(data []byte, v any) error {
	dec := json.NewDecoder(bytes.NewReader(data))
	dec.UseNumber()
	dec.DisallowUnknownFields()
	return dec.Decode(v)
}

func (b *bridge) selectSheet(name string) error {
	name = strings.TrimSpace(name)
	if err := validateSheetName(name); err != nil {
		return err
	}
	for i := range b.wb.Sheets {
		if strings.EqualFold(b.wb.Sheets[i].Name, name) {
			b.sheetIndex = i
			return nil
		}
	}
	b.wb.Sheets = append(b.wb.Sheets, json2xlsx.Sheet{
		Name:  name,
		Cells: make(map[string]json2xlsx.Cell),
	})
	b.sheetIndex = len(b.wb.Sheets) - 1
	return nil
}

func validateSheetName(name string) error {
	if name == "" {
		return fmt.Errorf("sheet name must not be empty")
	}
	if utf8.RuneCountInString(name) > 31 {
		return fmt.Errorf("sheet name %q is longer than 31 characters", name)
	}
	if strings.ContainsAny(name, `[]:*?/\`) {
		return fmt.Errorf("sheet name %q contains an invalid character", name)
	}
	if strings.HasPrefix(name, "'") || strings.HasSuffix(name, "'") {
		return fmt.Errorf("sheet name %q must not start or end with an apostrophe", name)
	}
	return nil
}

func (b *bridge) currentSheet() (*json2xlsx.Sheet, error) {
	if b.sheetIndex < 0 || b.sheetIndex >= len(b.wb.Sheets) {
		return nil, fmt.Errorf(`no sheet selected; call sheet("name") or load a workbook first`)
	}
	return &b.wb.Sheets[b.sheetIndex], nil
}

func (b *bridge) formula(op formulaOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	axis, err := normalizeAxis(op.Ref)
	if err != nil {
		return err
	}
	expr := strings.TrimSpace(op.Expr)
	expr = strings.TrimPrefix(expr, "=")
	if expr == "" {
		return fmt.Errorf("cell %s: formula is empty", axis)
	}

	cell, _ := b.lookupCell(sh, axis)
	cell.T = "f"
	cell.F = expr
	cell.V = nil

	if err := b.applyStyle(&cell, op.Opts); err != nil {
		return fmt.Errorf("cell %s: %w", axis, err)
	}
	storeCell(sh, axis, cell)
	return nil
}

func (b *bridge) applyRangeStyle(op styleOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	rng, err := json2xlsx.ParseCellRange(op.Range)
	if err != nil {
		return err
	}
	if op.Opts.empty() {
		return nil
	}
	cells := int64(rng.MaxRow-rng.MinRow+1) * int64(rng.MaxCol-rng.MinCol+1)
	if cells > maxStyleRangeCells {
		return fmt.Errorf("style range %q covers %d cells (max %d)", op.Range, cells, maxStyleRangeCells)
	}
	for row := rng.MinRow; row <= rng.MaxRow; row++ {
		for col := rng.MinCol; col <= rng.MaxCol; col++ {
			axis, err := excelize.CoordinatesToCellName(col, row)
			if err != nil {
				return err
			}
			cell, _ := b.lookupCell(sh, axis)
			if err := b.applyStyle(&cell, op.Opts); err != nil {
				return fmt.Errorf("cell %s: %w", axis, err)
			}
			storeCell(sh, axis, cell)
		}
	}
	return nil
}

func (b *bridge) applyStyle(cell *json2xlsx.Cell, opts styleOptions) error {
	if opts.empty() {
		return nil
	}
	if opts.NumFmt != "" {
		cell.Z = opts.NumFmt
	}
	if !opts.hasFormat() {
		return nil
	}

	base := json2xlsx.Style{}
	if cell.S != 0 {
		if existing := b.findStyle(cell.S); existing != nil {
			base = cloneStyle(*existing)
		}
	}
	base.ID = 0

	if opts.Bold != nil || opts.Italic != nil || opts.Size != nil || opts.Font != "" || opts.Color != "" {
		if base.Font == nil {
			base.Font = &json2xlsx.Font{}
		}
		if opts.Bold != nil {
			base.Font.Bold = *opts.Bold
		}
		if opts.Italic != nil {
			base.Font.Italic = *opts.Italic
		}
		if opts.Size != nil {
			base.Font.Size = *opts.Size
		}
		if opts.Font != "" {
			base.Font.Name = opts.Font
		}
		if opts.Color != "" {
			base.Font.Color = opts.Color
		}
	}
	if opts.Fill != "" {
		base.Fill = &json2xlsx.Fill{
			Type:    "pattern",
			Pattern: 1,
			Color:   []string{opts.Fill},
		}
	}
	if opts.Align != "" || opts.VAlign != "" || opts.Wrap != nil {
		if base.Alignment == nil {
			base.Alignment = &json2xlsx.Alignment{}
		}
		if opts.Align != "" {
			base.Alignment.Horizontal = opts.Align
		}
		if opts.VAlign != "" {
			base.Alignment.Vertical = opts.VAlign
		}
		if opts.Wrap != nil {
			base.Alignment.WrapText = *opts.Wrap
		}
	}
	if opts.Border != "" {
		color := opts.BorderColor
		if color == "" {
			color = "000000"
		}
		base.Border = []json2xlsx.Border{{Style: opts.Border, Color: color}}
	}

	key := styleCacheKey(cell.S, opts)
	if id, ok := b.styleCache[key]; ok {
		cell.S = id
		return nil
	}
	if b.nextStyleID > maxStyleCount {
		return fmt.Errorf("too many styles (max %d)", maxStyleCount)
	}

	base.ID = b.nextStyleID
	b.nextStyleID++
	b.wb.Styles = append(b.wb.Styles, base)
	b.styleCache[key] = base.ID
	cell.S = base.ID
	return nil
}

func (b *bridge) findStyle(id int) *json2xlsx.Style {
	for i := range b.wb.Styles {
		if b.wb.Styles[i].ID == id {
			return &b.wb.Styles[i]
		}
	}
	return nil
}

func cloneStyle(s json2xlsx.Style) json2xlsx.Style {
	out := s
	if s.Fill != nil {
		fill := *s.Fill
		fill.Color = append([]string(nil), s.Fill.Color...)
		out.Fill = &fill
	}
	if s.Font != nil {
		font := *s.Font
		out.Font = &font
	}
	if s.Alignment != nil {
		alignment := *s.Alignment
		out.Alignment = &alignment
	}
	if s.Border != nil {
		out.Border = append([]json2xlsx.Border(nil), s.Border...)
	}
	return out
}

func styleCacheKey(base int, opts styleOptions) string {
	data, err := json.Marshal(opts)
	if err != nil {
		return strconv.Itoa(base)
	}
	return strconv.Itoa(base) + "|" + string(data)
}

func (b *bridge) merge(op rangeOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	rng, err := json2xlsx.ParseCellRange(op.Range)
	if err != nil {
		return err
	}
	if rng.MinRow == rng.MaxRow && rng.MinCol == rng.MaxCol {
		return fmt.Errorf("merge range %q must cover at least two cells", op.Range)
	}
	canonical, err := canonicalRange(rng)
	if err != nil {
		return err
	}
	for _, m := range sh.Merges {
		if strings.EqualFold(m.Range, canonical) {
			return nil
		}
	}
	sh.Merges = append(sh.Merges, json2xlsx.Merge{Range: canonical})
	return nil
}

func canonicalRange(rng json2xlsx.CellRange) (string, error) {
	min, err := excelize.CoordinatesToCellName(rng.MinCol, rng.MinRow)
	if err != nil {
		return "", err
	}
	max, err := excelize.CoordinatesToCellName(rng.MaxCol, rng.MaxRow)
	if err != nil {
		return "", err
	}
	return min + ":" + max, nil
}

func (b *bridge) colWidth(op colWidthOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	name := strings.ToUpper(strings.TrimSpace(op.Col))
	index, err := excelize.ColumnNameToNumber(name)
	if err != nil || index <= 0 {
		return fmt.Errorf("invalid column %q", op.Col)
	}
	if op.Width <= 0 {
		return fmt.Errorf("column %s: width must be positive", name)
	}
	for i := range sh.Cols {
		if strings.EqualFold(sh.Cols[i].Col, name) {
			sh.Cols[i].Col = name
			sh.Cols[i].Width = op.Width
			return nil
		}
	}
	sh.Cols = append(sh.Cols, json2xlsx.ColInfo{Col: name, Width: op.Width})
	return nil
}

func (b *bridge) rowHeight(op rowHeightOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	if op.Row < 1 || op.Row > 1048576 {
		return fmt.Errorf("invalid row %d", op.Row)
	}
	if op.Height <= 0 {
		return fmt.Errorf("row %d: height must be positive", op.Row)
	}
	for i := range sh.RowDims {
		if sh.RowDims[i].Row == op.Row {
			sh.RowDims[i].Height = op.Height
			return nil
		}
	}
	sh.RowDims = append(sh.RowDims, json2xlsx.RowInfo{Row: op.Row, Height: op.Height})
	return nil
}

func (b *bridge) freeze(op freezeOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	if op.Row < 0 || op.Row > 1048575 {
		return fmt.Errorf("invalid freeze row %d", op.Row)
	}
	if op.Col < 0 || op.Col > 16383 {
		return fmt.Errorf("invalid freeze column %d", op.Col)
	}
	if op.Row == 0 && op.Col == 0 {
		sh.Freeze = nil
		return nil
	}
	sh.Freeze = &json2xlsx.FreezePane{Row: op.Row, Col: op.Col}
	return nil
}

func (b *bridge) get(ref string) (mrbvm.Value, error) {
	sh, err := b.currentSheet()
	if err != nil {
		return mrbvm.Nil, err
	}
	axis, err := normalizeAxis(ref)
	if err != nil {
		return mrbvm.Nil, err
	}
	cell, ok := b.lookupCell(sh, axis)
	if !ok {
		return mrbvm.Nil, nil
	}
	return valueToRuby(cell.V), nil
}

func (b *bridge) lookupCell(sh *json2xlsx.Sheet, axis string) (json2xlsx.Cell, bool) {
	if sh.Cells != nil {
		if cell, ok := sh.Cells[axis]; ok {
			return cell, true
		}
	}
	col, row, err := excelize.CellNameToCoordinates(axis)
	if err != nil || row < 1 || col < 1 {
		return json2xlsx.Cell{}, false
	}
	if row-1 < len(sh.Rows) && col-1 < len(sh.Rows[row-1]) {
		value := sh.Rows[row-1][col-1]
		if value != nil {
			return json2xlsx.Cell{T: inferCellType(value), V: value}, true
		}
	}
	return json2xlsx.Cell{}, false
}

func storeCell(sh *json2xlsx.Sheet, axis string, cell json2xlsx.Cell) {
	if sh.Cells == nil {
		sh.Cells = make(map[string]json2xlsx.Cell)
	}
	sh.Cells[axis] = cell
}

func clearRowValue(sh *json2xlsx.Sheet, axis string) {
	col, row, err := excelize.CellNameToCoordinates(axis)
	if err != nil || row < 1 || col < 1 {
		return
	}
	if row-1 < len(sh.Rows) && col-1 < len(sh.Rows[row-1]) {
		sh.Rows[row-1][col-1] = nil
	}
}

func normalizeAxis(ref string) (string, error) {
	raw := strings.TrimSpace(ref)
	col, row, err := excelize.CellNameToCoordinates(strings.ToUpper(raw))
	if err != nil || col < 1 || row < 1 {
		return "", fmt.Errorf("invalid cell reference %q", ref)
	}
	axis, err := excelize.CoordinatesToCellName(col, row)
	if err != nil {
		return "", fmt.Errorf("invalid cell reference %q", ref)
	}
	return axis, nil
}

func decodeCellValue(raw json.RawMessage) (any, string, bool, error) {
	if len(raw) == 0 {
		return nil, "", true, nil
	}
	var value any
	if err := decodeJSON(raw, &value); err != nil {
		return nil, "", false, err
	}
	switch v := value.(type) {
	case nil:
		return nil, "", true, nil
	case string:
		return v, "s", false, nil
	case bool:
		return v, "b", false, nil
	case json.Number:
		if i, err := v.Int64(); err == nil {
			return i, "n", false, nil
		}
		f, err := v.Float64()
		if err != nil {
			return nil, "", false, fmt.Errorf("invalid number %q", v.String())
		}
		return f, "n", false, nil
	default:
		return nil, "", false, fmt.Errorf("unsupported cell value type %T", v)
	}
}

func inferCellType(value any) string {
	switch value.(type) {
	case bool:
		return "b"
	case int, int8, int16, int32, int64,
		uint, uint8, uint16, uint32, uint64,
		float32, float64, json.Number:
		return "n"
	default:
		return "s"
	}
}

func valueToRuby(value any) mrbvm.Value {
	switch v := value.(type) {
	case nil:
		return mrbvm.Nil
	case string:
		return mrbvm.StringValue(v)
	case bool:
		return mrbvm.BoolValue(v)
	case int:
		return mrbvm.IntValue(int64(v))
	case int64:
		return mrbvm.IntValue(v)
	case float32:
		return mrbvm.FloatValue(float64(v))
	case float64:
		return mrbvm.FloatValue(v)
	case json.Number:
		if i, err := v.Int64(); err == nil {
			return mrbvm.IntValue(i)
		}
		if f, err := v.Float64(); err == nil {
			return mrbvm.FloatValue(f)
		}
	}
	return mrbvm.StringValue(fmt.Sprint(value))
}
