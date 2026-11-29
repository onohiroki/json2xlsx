package macro

import (
	"fmt"
	"io"
	"strings"

	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
	"github.com/xuri/excelize/v2"
)

func (b *bridge) link(op linkOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	target := strings.TrimSpace(op.Target)
	if target == "" {
		return fmt.Errorf("link target is required")
	}
	axis, err := normalizeAxis(op.Ref)
	if err != nil {
		return err
	}
	cell, _ := b.lookupCell(sh, axis)
	if op.Tooltip != "" {
		cell.L = map[string]any{"target": target, "tooltip": op.Tooltip}
	} else {
		cell.L = target
	}
	storeCell(sh, axis, cell)
	return nil
}

func (b *bridge) unlink(ref string) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	axis, err := normalizeAxis(ref)
	if err != nil {
		return err
	}
	cell, ok := b.lookupCell(sh, axis)
	if !ok {
		return nil
	}
	cell.L = nil
	if cellEmpty(cell) {
		delete(sh.Cells, axis)
		clearRowValue(sh, axis)
		return nil
	}
	storeCell(sh, axis, cell)
	return nil
}

func (b *bridge) writeText(path, text string) error {
	path = strings.TrimSpace(path)
	if path == "" {
		return fmt.Errorf("write_text path is required")
	}
	return b.writeFile(path, func(w io.Writer) error {
		_, err := io.WriteString(w, text)
		return err
	})
}

func (b *bridge) clearRange(op clearRangeOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	mode := strings.ToLower(strings.TrimSpace(op.Mode))
	if mode == "" {
		mode = "all"
	}
	switch mode {
	case "all", "values", "styles":
	default:
		return fmt.Errorf("invalid clear_range mode %q (expected all, values, or styles)", op.Mode)
	}
	rng, err := json2xlsx.ParseCellRange(op.Range)
	if err != nil {
		return err
	}
	if rangeCellCount(rng) > maxRangeWriteCells {
		return fmt.Errorf("clear_range %s has too many cells (max %d)", op.Range, maxRangeWriteCells)
	}

	for r := rng.MinRow; r <= rng.MaxRow; r++ {
		for c := rng.MinCol; c <= rng.MaxCol; c++ {
			axis, err := excelize.CoordinatesToCellName(c, r)
			if err != nil {
				return err
			}
			cell, ok := b.lookupCell(sh, axis)
			if !ok {
				continue
			}
			switch mode {
			case "all":
				delete(sh.Cells, axis)
				clearRowValue(sh, axis)
			case "values":
				cell.T = ""
				cell.V = nil
				cell.F = ""
				if cellEmpty(cell) {
					delete(sh.Cells, axis)
					clearRowValue(sh, axis)
				} else {
					storeCell(sh, axis, cell)
				}
			case "styles":
				cell.S = 0
				cell.Z = ""
				if cellEmpty(cell) {
					delete(sh.Cells, axis)
					clearRowValue(sh, axis)
				} else {
					storeCell(sh, axis, cell)
				}
			}
		}
	}
	return nil
}

func (b *bridge) unmerge(rangeStr string) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	target, err := json2xlsx.ParseCellRange(rangeStr)
	if err != nil {
		return err
	}
	merges := sh.Merges[:0]
	for _, merge := range sh.Merges {
		mergeRange, err := json2xlsx.ParseCellRange(merge.Range)
		if err != nil {
			merges = append(merges, merge)
			continue
		}
		if rangesIntersect(mergeRange, target) {
			continue
		}
		merges = append(merges, merge)
	}
	sh.Merges = merges
	return nil
}

func (b *bridge) copyRange(op copyRangeOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	src, err := json2xlsx.ParseCellRange(op.From)
	if err != nil {
		return err
	}
	dst, err := json2xlsx.ParseCellRange(op.To)
	if err != nil {
		return err
	}
	width := src.MaxCol - src.MinCol + 1
	height := src.MaxRow - src.MinRow + 1
	if strings.Contains(op.To, ":") {
		dstWidth := dst.MaxCol - dst.MinCol + 1
		dstHeight := dst.MaxRow - dst.MinRow + 1
		if width != dstWidth || height != dstHeight {
			return fmt.Errorf("copy_range destination %s must match source %s size", op.To, op.From)
		}
	} else {
		dst.MaxCol = dst.MinCol + width - 1
		dst.MaxRow = dst.MinRow + height - 1
	}
	if rangeCellCount(src) > maxRangeWriteCells {
		return fmt.Errorf("copy_range %s has too many cells (max %d)", op.From, maxRangeWriteCells)
	}

	type copiedCell struct {
		exists bool
		cell   json2xlsx.Cell
	}
	snapshot := make([][]copiedCell, height)
	for r := 0; r < height; r++ {
		snapshot[r] = make([]copiedCell, width)
		for c := 0; c < width; c++ {
			axis, err := excelize.CoordinatesToCellName(src.MinCol+c, src.MinRow+r)
			if err != nil {
				return err
			}
			cell, ok := b.lookupCell(sh, axis)
			snapshot[r][c] = copiedCell{exists: ok, cell: cell}
		}
	}

	for r := 0; r < height; r++ {
		for c := 0; c < width; c++ {
			axis, err := excelize.CoordinatesToCellName(dst.MinCol+c, dst.MinRow+r)
			if err != nil {
				return err
			}
			copied := snapshot[r][c]
			if copied.exists {
				storeCell(sh, axis, copied.cell)
				continue
			}
			delete(sh.Cells, axis)
			clearRowValue(sh, axis)
		}
	}
	return nil
}

func cellEmpty(cell json2xlsx.Cell) bool {
	return cell.T == "" && cell.V == nil && cell.F == "" &&
		cell.Z == "" && cell.S == 0 && cell.L == nil
}

func rangeCellCount(rng json2xlsx.CellRange) int64 {
	return int64(rng.MaxCol-rng.MinCol+1) * int64(rng.MaxRow-rng.MinRow+1)
}

func rangesIntersect(a, b json2xlsx.CellRange) bool {
	return a.MinCol <= b.MaxCol && b.MinCol <= a.MaxCol &&
		a.MinRow <= b.MaxRow && b.MinRow <= a.MaxRow
}
