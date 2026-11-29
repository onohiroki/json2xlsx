package macro

import (
	"bytes"
	"encoding/json"
	"fmt"
	"strings"

	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
	"github.com/xuri/excelize/v2"
)

const maxRangeWriteCells = 100_000

func (b *bridge) set(op setOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	axis, err := normalizeAxis(op.Ref)
	if err != nil {
		return err
	}
	value, _, _, err := decodeCellValue(op.Value)
	if err != nil {
		return fmt.Errorf("cell %s: %w", axis, err)
	}
	return b.applyCellValue(sh, axis, value, op.Opts)
}

func (b *bridge) setRange(op setRangeOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	rows, err := decodeRows(op.Values)
	if err != nil {
		return err
	}
	if len(rows) == 0 {
		return nil
	}
	rng, err := json2xlsx.ParseCellRange(op.Range)
	if err != nil {
		return err
	}
	if strings.Contains(op.Range, ":") {
		height := rng.MaxRow - rng.MinRow + 1
		width := rng.MaxCol - rng.MinCol + 1
		if len(rows) > height {
			return fmt.Errorf("set_range: %d rows do not fit in %s (max %d rows)", len(rows), op.Range, height)
		}
		for i, row := range rows {
			if len(row) > width {
				return fmt.Errorf("set_range: row %d has %d columns and does not fit in %s (max %d columns)", i+1, len(row), op.Range, width)
			}
		}
	}
	return b.writeRows(sh, rng.MinCol, rng.MinRow, rows, op.Opts)
}

func (b *bridge) appendRows(op appendRowsOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	rows, err := decodeRows(op.Values)
	if err != nil {
		return err
	}
	if len(rows) == 0 {
		return nil
	}
	usedRows, _, _ := inspectSheet(*sh)
	return b.writeRows(sh, 1, usedRows+1, rows, op.Opts)
}

func decodeRows(raw json.RawMessage) ([][]any, error) {
	trimmed := bytes.TrimSpace(raw)
	if len(trimmed) == 0 || bytes.Equal(trimmed, []byte("null")) {
		return nil, nil
	}
	var rows [][]any
	if err := decodeJSON(raw, &rows); err != nil {
		return nil, fmt.Errorf("values must be an array of rows: %w", err)
	}
	return rows, nil
}

func (b *bridge) writeRows(sh *json2xlsx.Sheet, startCol, startRow int, rows [][]any, opts styleOptions) error {
	cells := 0
	for _, row := range rows {
		cells += len(row)
	}
	if cells > maxRangeWriteCells {
		return fmt.Errorf("too many cells to write (max %d)", maxRangeWriteCells)
	}
	for r, row := range rows {
		for c, value := range row {
			axis, err := excelize.CoordinatesToCellName(startCol+c, startRow+r)
			if err != nil {
				return err
			}
			if err := b.applyCellValue(sh, axis, value, opts); err != nil {
				return err
			}
		}
	}
	return nil
}

func (b *bridge) applyCellValue(sh *json2xlsx.Sheet, axis string, value any, opts styleOptions) error {
	normalized, typ, err := normalizeCellValue(value)
	if err != nil {
		return fmt.Errorf("cell %s: %w", axis, err)
	}
	cell, _ := b.lookupCell(sh, axis)
	if value == nil {
		if opts.empty() {
			delete(sh.Cells, axis)
			clearRowValue(sh, axis)
			return nil
		}
		cell.T = ""
		cell.V = nil
		cell.F = ""
	} else {
		cell.T = typ
		cell.V = normalized
		cell.F = ""
	}
	if err := b.applyStyle(&cell, opts); err != nil {
		return fmt.Errorf("cell %s: %w", axis, err)
	}
	storeCell(sh, axis, cell)
	return nil
}

func normalizeCellValue(value any) (any, string, error) {
	switch v := value.(type) {
	case nil:
		return nil, "", nil
	case string:
		return v, "s", nil
	case bool:
		return v, "b", nil
	case json.Number:
		if i, err := v.Int64(); err == nil {
			return i, "n", nil
		}
		if f, err := v.Float64(); err == nil {
			return f, "n", nil
		}
		return nil, "", fmt.Errorf("invalid number %q", v)
	case int:
		return int64(v), "n", nil
	case int8:
		return int64(v), "n", nil
	case int16:
		return int64(v), "n", nil
	case int32:
		return int64(v), "n", nil
	case int64:
		return v, "n", nil
	case uint:
		return int64(v), "n", nil
	case uint8:
		return int64(v), "n", nil
	case uint16:
		return int64(v), "n", nil
	case uint32:
		return int64(v), "n", nil
	case uint64:
		return int64(v), "n", nil
	case float32:
		return float64(v), "n", nil
	case float64:
		return v, "n", nil
	default:
		return nil, "", fmt.Errorf("unsupported cell value type %T", value)
	}
}
