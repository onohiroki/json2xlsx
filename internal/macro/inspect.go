package macro

import (
	"encoding/json"
	"fmt"
	"strings"

	"github.com/onohiroki/go-mrbvm/mrbvm"
	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
	"github.com/xuri/excelize/v2"
)

const maxRangeReadCells = 100_000

type cellInfoPayload struct {
	T     string           `json:"t,omitempty"`
	V     any              `json:"v,omitempty"`
	F     string           `json:"f,omitempty"`
	Z     string           `json:"z,omitempty"`
	L     any              `json:"l,omitempty"`
	Style *json2xlsx.Style `json:"style,omitempty"`
}

type freezePayload struct {
	Row int `json:"row"`
	Col int `json:"col"`
}

type layoutPayload struct {
	Merges     []string            `json:"merges"`
	ColWidths  []json2xlsx.ColInfo `json:"col_widths"`
	RowHeights []json2xlsx.RowInfo `json:"row_heights"`
	Freeze     *freezePayload      `json:"freeze"`
}

func (b *bridge) cellInfo(ref string, compute bool) (mrbvm.Value, error) {
	sh, err := b.currentSheet()
	if err != nil {
		return mrbvm.Nil, err
	}
	if compute {
		b.evaluateFormulas()
	}
	axis, err := normalizeAxis(ref)
	if err != nil {
		return mrbvm.Nil, err
	}
	cell, ok := b.lookupCell(sh, axis)
	if !ok {
		return mrbvm.Nil, nil
	}
	info := cellInfoPayload{
		T: cell.T,
		V: cell.V,
		F: cell.F,
		Z: cell.Z,
		L: cell.L,
	}
	if cell.S != 0 {
		if style := b.findStyle(cell.S); style != nil {
			copied := *style
			copied.ID = 0
			info.Style = &copied
		}
	}
	data, err := json.Marshal(info)
	if err != nil {
		return mrbvm.Nil, err
	}
	return mrbvm.StringValue(string(data)), nil
}

func (b *bridge) rangeValues(rangeStr string, compute bool) (mrbvm.Value, error) {
	sh, err := b.currentSheet()
	if err != nil {
		return mrbvm.Nil, err
	}
	if compute {
		b.evaluateFormulas()
	}

	var rng json2xlsx.CellRange
	if strings.TrimSpace(rangeStr) == "" {
		rows, cols, _ := inspectSheet(*sh)
		if rows == 0 || cols == 0 {
			return mrbvm.ArrayValue([]mrbvm.Value{}), nil
		}
		rng = json2xlsx.CellRange{MinCol: 1, MinRow: 1, MaxCol: cols, MaxRow: rows}
	} else {
		rng, err = json2xlsx.ParseCellRange(rangeStr)
		if err != nil {
			return mrbvm.Nil, err
		}
	}

	width := rng.MaxCol - rng.MinCol + 1
	height := rng.MaxRow - rng.MinRow + 1
	if int64(width)*int64(height) > maxRangeReadCells {
		return mrbvm.Nil, fmt.Errorf("range %s has too many cells (max %d)", rangeStr, maxRangeReadCells)
	}

	rows := make([]mrbvm.Value, 0, height)
	for r := rng.MinRow; r <= rng.MaxRow; r++ {
		row := make([]mrbvm.Value, 0, width)
		for c := rng.MinCol; c <= rng.MaxCol; c++ {
			axis, err := excelize.CoordinatesToCellName(c, r)
			if err != nil {
				return mrbvm.Nil, err
			}
			cell, ok := b.lookupCell(sh, axis)
			if !ok {
				row = append(row, mrbvm.Nil)
				continue
			}
			row = append(row, valueToRuby(cell.V))
		}
		rows = append(rows, mrbvm.ArrayValue(row))
	}
	return mrbvm.ArrayValue(rows), nil
}

func (b *bridge) layoutJSON() (string, error) {
	sh, err := b.currentSheet()
	if err != nil {
		return "", err
	}
	payload := layoutPayload{
		Merges:     make([]string, 0, len(sh.Merges)),
		ColWidths:  make([]json2xlsx.ColInfo, 0, len(sh.Cols)),
		RowHeights: make([]json2xlsx.RowInfo, 0, len(sh.RowDims)),
	}
	if sh.Freeze != nil {
		payload.Freeze = &freezePayload{Row: sh.Freeze.Row, Col: sh.Freeze.Col}
	}
	for _, merge := range sh.Merges {
		payload.Merges = append(payload.Merges, merge.Range)
	}
	payload.ColWidths = append(payload.ColWidths, sh.Cols...)
	payload.RowHeights = append(payload.RowHeights, sh.RowDims...)
	data, err := json.Marshal(payload)
	if err != nil {
		return "", err
	}
	return string(data), nil
}

func (b *bridge) evaluateFormulas() {
	for _, msg := range json2xlsx.EvalWorkbookFormulas(b.wb) {
		b.warn(msg)
	}
}

func (b *bridge) sheetInfoJSON(name string) (string, error) {
	sh, index, ok := b.findSheetByName(name)
	if !ok {
		return "null", nil
	}
	data, err := json.Marshal(sheetInfoAt(sh, index))
	if err != nil {
		return "", err
	}
	return string(data), nil
}
