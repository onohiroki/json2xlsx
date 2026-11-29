package macro

import (
	"encoding/json"

	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
	"github.com/xuri/excelize/v2"
)

type sheetInfo struct {
	Name  string `json:"name"`
	Index int    `json:"index"`
	Rows  int    `json:"rows"`
	Cols  int    `json:"cols"`
	Cells int    `json:"cells"`
	Empty bool   `json:"empty"`
}

type sheetStatePayload struct {
	Current *string    `json:"current"`
	Info    *sheetInfo `json:"info"`
	Sheets  []string   `json:"sheets"`
}

// sheetStateJSON returns the current sheet name, its shape, and all sheet
// names as JSON for the prelude to parse into Ruby values.
func (b *bridge) sheetStateJSON() (string, error) {
	names := make([]string, len(b.wb.Sheets))
	for i := range b.wb.Sheets {
		names[i] = json2xlsx.EffectiveSheetName(b.wb.Sheets[i], i)
	}

	state := sheetStatePayload{Sheets: names}
	if b.sheetIndex >= 0 && b.sheetIndex < len(b.wb.Sheets) {
		name := names[b.sheetIndex]
		rows, cols, cells := inspectSheet(b.wb.Sheets[b.sheetIndex])
		state.Current = &name
		state.Info = &sheetInfo{
			Name:  name,
			Index: b.sheetIndex + 1,
			Rows:  rows,
			Cols:  cols,
			Cells: cells,
			Empty: cells == 0,
		}
	}

	data, err := json.Marshal(state)
	if err != nil {
		return "", err
	}
	return string(data), nil
}

func inspectSheet(sh json2xlsx.Sheet) (rows, cols, cells int) {
	cellAxes := make(map[string]struct{}, len(sh.Cells))
	for axis, cell := range sh.Cells {
		col, row, err := excelize.CellNameToCoordinates(axis)
		if err != nil {
			continue
		}
		if col > cols {
			cols = col
		}
		if row > rows {
			rows = row
		}
		cellAxes[axis] = struct{}{}
		if cell.V != nil || cell.F != "" {
			cells++
		}
	}
	for r, row := range sh.Rows {
		if len(row) > cols {
			cols = len(row)
		}
		if r+1 > rows {
			rows = r + 1
		}
		for c, value := range row {
			if value == nil {
				continue
			}
			axis, err := excelize.CoordinatesToCellName(c+1, r+1)
			if err != nil {
				continue
			}
			if _, overridden := cellAxes[axis]; overridden {
				continue
			}
			cells++
		}
	}
	return rows, cols, cells
}
