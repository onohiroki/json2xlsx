package macro

import (
	"fmt"
	"sort"
	"strings"

	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
	"github.com/xuri/excelize/v2"
)

const (
	maxExcelRows = 1_048_576
	maxExcelCols = 16_384
	maxHideCells = 100_000
)

func (b *bridge) insertRows(at, count int, force bool) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	if count < 1 {
		return fmt.Errorf("insert_rows count must be positive")
	}
	if at < 1 || at+count-1 > maxExcelRows {
		return fmt.Errorf("insert_rows row %d + %d is out of range", at, count)
	}
	rows, _, _ := inspectSheet(*sh)
	if rows+count > maxExcelRows {
		return fmt.Errorf("insert_rows would exceed the maximum row count")
	}
	if err := b.checkStructural(force, "insert_rows"); err != nil {
		return err
	}
	b.shiftSheetRows(sh, at, count, true)
	b.syncBookSheets()
	return nil
}

func (b *bridge) deleteRows(at, count int, force bool) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	if count < 1 {
		return fmt.Errorf("delete_rows count must be positive")
	}
	if at < 1 || at > maxExcelRows || count > maxExcelRows-at+1 {
		return fmt.Errorf("delete_rows row %d + %d is out of range", at, count)
	}
	if err := b.checkStructural(force, "delete_rows"); err != nil {
		return err
	}
	b.shiftSheetRows(sh, at, count, false)
	b.syncBookSheets()
	return nil
}

func (b *bridge) insertCols(at string, count int, force bool) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	col, err := columnNumber(at)
	if err != nil {
		return err
	}
	if count < 1 {
		return fmt.Errorf("insert_cols count must be positive")
	}
	if col+count-1 > maxExcelCols {
		return fmt.Errorf("insert_cols column %s + %d is out of range", at, count)
	}
	_, cols, _ := inspectSheet(*sh)
	if cols+count > maxExcelCols {
		return fmt.Errorf("insert_cols would exceed the maximum column count")
	}
	if err := b.checkStructural(force, "insert_cols"); err != nil {
		return err
	}
	b.shiftSheetCols(sh, col, count, true)
	b.syncBookSheets()
	return nil
}

func (b *bridge) deleteCols(at string, count int, force bool) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	col, err := columnNumber(at)
	if err != nil {
		return err
	}
	if count < 1 {
		return fmt.Errorf("delete_cols count must be positive")
	}
	if col > maxExcelCols || count > maxExcelCols-col+1 {
		return fmt.Errorf("delete_cols column %s + %d is out of range", at, count)
	}
	if err := b.checkStructural(force, "delete_cols"); err != nil {
		return err
	}
	b.shiftSheetCols(sh, col, count, false)
	b.syncBookSheets()
	return nil
}

func (b *bridge) hideRows(from, to int, hidden bool) error {
	if from < 1 || to < 1 || from > maxExcelRows || to > maxExcelRows {
		return fmt.Errorf("hide_rows range %d..%d is out of range", from, to)
	}
	if from > to {
		from, to = to, from
	}
	if to-from+1 > maxHideCells {
		return fmt.Errorf("hide_rows range has too many rows (max %d)", maxHideCells)
	}
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	for row := from; row <= to; row++ {
		idx := -1
		for i := range sh.RowDims {
			if sh.RowDims[i].Row == row {
				idx = i
				break
			}
		}
		if hidden {
			if idx < 0 {
				sh.RowDims = append(sh.RowDims, json2xlsx.RowInfo{Row: row, Hidden: true})
			} else {
				sh.RowDims[idx].Hidden = true
			}
			continue
		}
		if idx >= 0 {
			sh.RowDims[idx].Hidden = false
			if sh.RowDims[idx].Height == 0 {
				sh.RowDims = append(sh.RowDims[:idx], sh.RowDims[idx+1:]...)
			}
		}
	}
	sort.Slice(sh.RowDims, func(i, j int) bool { return sh.RowDims[i].Row < sh.RowDims[j].Row })
	return nil
}

func (b *bridge) hideCols(from, to string, hidden bool) error {
	fromCol, err := columnNumber(from)
	if err != nil {
		return err
	}
	toCol, err := columnNumber(to)
	if err != nil {
		return err
	}
	if fromCol > toCol {
		fromCol, toCol = toCol, fromCol
	}
	if toCol-fromCol+1 > maxHideCells {
		return fmt.Errorf("hide_cols range has too many columns (max %d)", maxHideCells)
	}
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	for col := fromCol; col <= toCol; col++ {
		name, err := excelize.ColumnNumberToName(col)
		if err != nil {
			return err
		}
		idx := -1
		for i := range sh.Cols {
			if strings.EqualFold(sh.Cols[i].Col, name) {
				idx = i
				break
			}
		}
		if hidden {
			if idx < 0 {
				sh.Cols = append(sh.Cols, json2xlsx.ColInfo{Col: name, Hidden: true})
			} else {
				sh.Cols[idx].Hidden = true
			}
			continue
		}
		if idx >= 0 {
			sh.Cols[idx].Hidden = false
			if sh.Cols[idx].Width == 0 {
				sh.Cols = append(sh.Cols[:idx], sh.Cols[idx+1:]...)
			}
		}
	}
	sort.Slice(sh.Cols, func(i, j int) bool {
		ci, _ := excelize.ColumnNameToNumber(sh.Cols[i].Col)
		cj, _ := excelize.ColumnNameToNumber(sh.Cols[j].Col)
		return ci < cj
	})
	return nil
}

func (b *bridge) checkStructural(force bool, op string) error {
	has := false
	for i := range b.wb.Sheets {
		for _, cell := range b.wb.Sheets[i].Cells {
			if cell.F != "" {
				has = true
				break
			}
		}
		if has {
			break
		}
	}
	if b.wb.Book != nil && len(b.wb.Book.Charts) > 0 {
		has = true
	}
	if has && !force {
		return fmt.Errorf("%s: workbook contains formulas or charts whose references are not adjusted; pass force: true", op)
	}
	if has {
		b.warn(fmt.Sprintf("%s: formula and chart references are not adjusted", op))
	}
	return nil
}

func (b *bridge) shiftSheetRows(sh *json2xlsx.Sheet, at, count int, insert bool) {
	shiftCellRows(sh, at, count, insert)
	shiftRowsData(sh, at, count, insert)
	shiftRowDims(sh, at, count, insert)
	shiftMergesRows(sh, at, count, insert)
	shiftTablesRows(sh, at, count, insert)
	shiftConditionalFormatsRows(sh, at, count, insert)
	shiftSparklinesRows(sh, at, count, insert)
	shiftPicturesRows(sh, at, count, insert)
	shiftAutoFilterRows(sh, at, count, insert)
	shiftChartAnchorsRows(b, sh, at, count, insert)

	if sh.Freeze != nil {
		if insert {
			if at <= sh.Freeze.Row {
				sh.Freeze.Row += count
			}
		} else {
			end := at + count - 1
			switch {
			case sh.Freeze.Row > end:
				sh.Freeze.Row -= count
			case sh.Freeze.Row >= at:
				sh.Freeze.Row = at - 1
			}
			if sh.Freeze.Row < 0 {
				sh.Freeze.Row = 0
			}
			if sh.Freeze.Row == 0 && sh.Freeze.Col == 0 {
				sh.Freeze = nil
			}
		}
	}
}

func (b *bridge) shiftSheetCols(sh *json2xlsx.Sheet, at, count int, insert bool) {
	shiftCellCols(sh, at, count, insert)
	shiftColsData(sh, at, count, insert)
	shiftColDims(sh, at, count, insert)
	shiftMergesCols(sh, at, count, insert)
	shiftTablesCols(sh, at, count, insert)
	shiftConditionalFormatsCols(sh, at, count, insert)
	shiftSparklinesCols(sh, at, count, insert)
	shiftPicturesCols(sh, at, count, insert)
	shiftAutoFilterCols(sh, at, count, insert)
	shiftChartAnchorsCols(b, sh, at, count, insert)

	if sh.Freeze != nil {
		if insert {
			if at <= sh.Freeze.Col {
				sh.Freeze.Col += count
			}
		} else {
			end := at + count - 1
			switch {
			case sh.Freeze.Col > end:
				sh.Freeze.Col -= count
			case sh.Freeze.Col >= at:
				sh.Freeze.Col = at - 1
			}
			if sh.Freeze.Col < 0 {
				sh.Freeze.Col = 0
			}
			if sh.Freeze.Row == 0 && sh.Freeze.Col == 0 {
				sh.Freeze = nil
			}
		}
	}
}

func shiftCellRows(sh *json2xlsx.Sheet, at, count int, insert bool) {
	if sh.Cells == nil {
		return
	}
	cells := make(map[string]json2xlsx.Cell, len(sh.Cells))
	for axis, cell := range sh.Cells {
		col, row, err := excelize.CellNameToCoordinates(axis)
		if err != nil {
			cells[axis] = cell
			continue
		}
		newRow, keep := shiftPosition(row, at, count, insert)
		if !keep {
			continue
		}
		newAxis, err := excelize.CoordinatesToCellName(col, newRow)
		if err != nil {
			continue
		}
		cells[newAxis] = cell
	}
	sh.Cells = cells
}

func shiftCellCols(sh *json2xlsx.Sheet, at, count int, insert bool) {
	if sh.Cells == nil {
		return
	}
	cells := make(map[string]json2xlsx.Cell, len(sh.Cells))
	for axis, cell := range sh.Cells {
		col, row, err := excelize.CellNameToCoordinates(axis)
		if err != nil {
			cells[axis] = cell
			continue
		}
		newCol, keep := shiftPosition(col, at, count, insert)
		if !keep {
			continue
		}
		newAxis, err := excelize.CoordinatesToCellName(newCol, row)
		if err != nil {
			continue
		}
		cells[newAxis] = cell
	}
	sh.Cells = cells
}

func shiftRowsData(sh *json2xlsx.Sheet, at, count int, insert bool) {
	if insert {
		if len(sh.Rows) < at {
			return
		}
		idx := at - 1
		added := make([][]interface{}, count)
		sh.Rows = append(sh.Rows[:idx], append(added, sh.Rows[idx:]...)...)
		return
	}
	start := at - 1
	if start >= len(sh.Rows) {
		return
	}
	end := start + count
	if end > len(sh.Rows) {
		end = len(sh.Rows)
	}
	sh.Rows = append(sh.Rows[:start], sh.Rows[end:]...)
}

func shiftColsData(sh *json2xlsx.Sheet, at, count int, insert bool) {
	// Rows store columns as slices; shift each row's values.
	for r := range sh.Rows {
		row := sh.Rows[r]
		if insert {
			if len(row) < at {
				continue
			}
			idx := at - 1
			added := make([]interface{}, count)
			sh.Rows[r] = append(row[:idx], append(added, row[idx:]...)...)
			continue
		}
		start := at - 1
		if start >= len(row) {
			continue
		}
		end := start + count
		if end > len(row) {
			end = len(row)
		}
		sh.Rows[r] = append(row[:start], row[end:]...)
	}
}

func shiftRowDims(sh *json2xlsx.Sheet, at, count int, insert bool) {
	dims := sh.RowDims[:0]
	for _, rd := range sh.RowDims {
		newRow, keep := shiftPosition(rd.Row, at, count, insert)
		if !keep {
			continue
		}
		rd.Row = newRow
		dims = append(dims, rd)
	}
	sh.RowDims = dims
}

func shiftColDims(sh *json2xlsx.Sheet, at, count int, insert bool) {
	cols := sh.Cols[:0]
	for _, c := range sh.Cols {
		col, err := excelize.ColumnNameToNumber(c.Col)
		if err != nil {
			cols = append(cols, c)
			continue
		}
		newCol, keep := shiftPosition(col, at, count, insert)
		if !keep {
			continue
		}
		name, err := excelize.ColumnNumberToName(newCol)
		if err != nil {
			continue
		}
		c.Col = name
		cols = append(cols, c)
	}
	sh.Cols = cols
}

func shiftPosition(pos, at, count int, insert bool) (int, bool) {
	if insert {
		if pos >= at {
			return pos + count, true
		}
		return pos, true
	}
	end := at + count - 1
	if pos >= at && pos <= end {
		return 0, false
	}
	if pos > end {
		return pos - count, true
	}
	return pos, true
}

func shiftMergesRows(sh *json2xlsx.Sheet, at, count int, insert bool) {
	merges := sh.Merges[:0]
	for _, merge := range sh.Merges {
		rng, err := json2xlsx.ParseCellRange(merge.Range)
		if err != nil {
			merges = append(merges, merge)
			continue
		}
		rng, keep := shiftRangeRows(rng, at, count, insert)
		if !keep {
			continue
		}
		merge.Range = rangesString(rng)
		merges = append(merges, merge)
	}
	sh.Merges = merges
}

func shiftMergesCols(sh *json2xlsx.Sheet, at, count int, insert bool) {
	merges := sh.Merges[:0]
	for _, merge := range sh.Merges {
		rng, err := json2xlsx.ParseCellRange(merge.Range)
		if err != nil {
			merges = append(merges, merge)
			continue
		}
		rng, keep := shiftRangeCols(rng, at, count, insert)
		if !keep {
			continue
		}
		merge.Range = rangesString(rng)
		merges = append(merges, merge)
	}
	sh.Merges = merges
}

func shiftTablesRows(sh *json2xlsx.Sheet, at, count int, insert bool) {
	tables := sh.Tables[:0]
	for _, table := range sh.Tables {
		rng, err := json2xlsx.ParseCellRange(table.Range)
		if err != nil {
			tables = append(tables, table)
			continue
		}
		rng, keep := shiftRangeRows(rng, at, count, insert)
		if !keep {
			continue
		}
		table.Range = rangesString(rng)
		tables = append(tables, table)
	}
	sh.Tables = tables
}

func shiftTablesCols(sh *json2xlsx.Sheet, at, count int, insert bool) {
	tables := sh.Tables[:0]
	for _, table := range sh.Tables {
		rng, err := json2xlsx.ParseCellRange(table.Range)
		if err != nil {
			tables = append(tables, table)
			continue
		}
		rng, keep := shiftRangeCols(rng, at, count, insert)
		if !keep {
			continue
		}
		table.Range = rangesString(rng)
		tables = append(tables, table)
	}
	sh.Tables = tables
}

func shiftConditionalFormatsRows(sh *json2xlsx.Sheet, at, count int, insert bool) {
	formats := sh.ConditionalFormats[:0]
	for _, format := range sh.ConditionalFormats {
		rng, err := json2xlsx.ParseCellRange(format.Range)
		if err != nil {
			formats = append(formats, format)
			continue
		}
		rng, keep := shiftRangeRows(rng, at, count, insert)
		if !keep {
			continue
		}
		format.Range = rangesString(rng)
		formats = append(formats, format)
	}
	sh.ConditionalFormats = formats
}

func shiftConditionalFormatsCols(sh *json2xlsx.Sheet, at, count int, insert bool) {
	formats := sh.ConditionalFormats[:0]
	for _, format := range sh.ConditionalFormats {
		rng, err := json2xlsx.ParseCellRange(format.Range)
		if err != nil {
			formats = append(formats, format)
			continue
		}
		rng, keep := shiftRangeCols(rng, at, count, insert)
		if !keep {
			continue
		}
		format.Range = rangesString(rng)
		formats = append(formats, format)
	}
	sh.ConditionalFormats = formats
}

func shiftSparklinesRows(sh *json2xlsx.Sheet, at, count int, insert bool) {
	sparklines := sh.Sparklines[:0]
	for _, sparkline := range sh.Sparklines {
		location, err1 := json2xlsx.ParseCellRange(sparkline.Location)
		data, err2 := json2xlsx.ParseCellRange(sparkline.Range)
		if err1 != nil || err2 != nil {
			sparklines = append(sparklines, sparkline)
			continue
		}
		location, keep1 := shiftRangeRows(location, at, count, insert)
		data, keep2 := shiftRangeRows(data, at, count, insert)
		if !keep1 || !keep2 {
			continue
		}
		sparkline.Location = cellString(location.MinCol, location.MinRow)
		sparkline.Range = rangesString(data)
		sparklines = append(sparklines, sparkline)
	}
	sh.Sparklines = sparklines
}

func shiftSparklinesCols(sh *json2xlsx.Sheet, at, count int, insert bool) {
	sparklines := sh.Sparklines[:0]
	for _, sparkline := range sh.Sparklines {
		location, err1 := json2xlsx.ParseCellRange(sparkline.Location)
		data, err2 := json2xlsx.ParseCellRange(sparkline.Range)
		if err1 != nil || err2 != nil {
			sparklines = append(sparklines, sparkline)
			continue
		}
		location, keep1 := shiftRangeCols(location, at, count, insert)
		data, keep2 := shiftRangeCols(data, at, count, insert)
		if !keep1 || !keep2 {
			continue
		}
		sparkline.Location = cellString(location.MinCol, location.MinRow)
		sparkline.Range = rangesString(data)
		sparklines = append(sparklines, sparkline)
	}
	sh.Sparklines = sparklines
}

func shiftPicturesRows(sh *json2xlsx.Sheet, at, count int, insert bool) {
	pictures := sh.Pictures[:0]
	for _, picture := range sh.Pictures {
		rng, err := json2xlsx.ParseCellRange(picture.Cell)
		if err != nil {
			pictures = append(pictures, picture)
			continue
		}
		rng, keep := shiftRangeRows(rng, at, count, insert)
		if !keep {
			continue
		}
		picture.Cell = cellString(rng.MinCol, rng.MinRow)
		pictures = append(pictures, picture)
	}
	sh.Pictures = pictures
}

func shiftPicturesCols(sh *json2xlsx.Sheet, at, count int, insert bool) {
	pictures := sh.Pictures[:0]
	for _, picture := range sh.Pictures {
		rng, err := json2xlsx.ParseCellRange(picture.Cell)
		if err != nil {
			pictures = append(pictures, picture)
			continue
		}
		rng, keep := shiftRangeCols(rng, at, count, insert)
		if !keep {
			continue
		}
		picture.Cell = cellString(rng.MinCol, rng.MinRow)
		pictures = append(pictures, picture)
	}
	sh.Pictures = pictures
}

func shiftAutoFilterRows(sh *json2xlsx.Sheet, at, count int, insert bool) {
	sh.AutoFilter = shiftAutoFilter(sh.AutoFilter, func(v any) (any, bool) {
		switch ref := v.(type) {
		case string:
			rng, err := json2xlsx.ParseCellRange(ref)
			if err != nil {
				return v, true
			}
			rng, keep := shiftRangeRows(rng, at, count, insert)
			if !keep {
				return nil, false
			}
			return rangesString(rng), true
		case map[string]any:
			rawRef, ok := ref["ref"].(string)
			if !ok {
				return v, true
			}
			rng, err := json2xlsx.ParseCellRange(rawRef)
			if err != nil {
				return v, true
			}
			rng, keep := shiftRangeRows(rng, at, count, insert)
			if !keep {
				return nil, false
			}
			copied := make(map[string]any, len(ref))
			for key, value := range ref {
				copied[key] = value
			}
			copied["ref"] = rangesString(rng)
			return copied, true
		default:
			return v, true
		}
	})
}

func shiftAutoFilterCols(sh *json2xlsx.Sheet, at, count int, insert bool) {
	sh.AutoFilter = shiftAutoFilter(sh.AutoFilter, func(v any) (any, bool) {
		switch ref := v.(type) {
		case string:
			rng, err := json2xlsx.ParseCellRange(ref)
			if err != nil {
				return v, true
			}
			rng, keep := shiftRangeCols(rng, at, count, insert)
			if !keep {
				return nil, false
			}
			return rangesString(rng), true
		case map[string]any:
			rawRef, ok := ref["ref"].(string)
			if !ok {
				return v, true
			}
			rng, err := json2xlsx.ParseCellRange(rawRef)
			if err != nil {
				return v, true
			}
			rng, keep := shiftRangeCols(rng, at, count, insert)
			if !keep {
				return nil, false
			}
			copied := make(map[string]any, len(ref))
			for key, value := range ref {
				copied[key] = value
			}
			copied["ref"] = rangesString(rng)
			return copied, true
		default:
			return v, true
		}
	})
}

func shiftAutoFilter(value any, shift func(any) (any, bool)) any {
	shifted, keep := shift(value)
	if !keep {
		return nil
	}
	return shifted
}

func shiftChartAnchorsRows(b *bridge, sh *json2xlsx.Sheet, at, count int, insert bool) {
	shiftChartAnchors(b, sh, func(rng json2xlsx.CellRange) (json2xlsx.CellRange, bool) {
		return shiftRangeRows(rng, at, count, insert)
	})
}

func shiftChartAnchorsCols(b *bridge, sh *json2xlsx.Sheet, at, count int, insert bool) {
	shiftChartAnchors(b, sh, func(rng json2xlsx.CellRange) (json2xlsx.CellRange, bool) {
		return shiftRangeCols(rng, at, count, insert)
	})
}

func shiftChartAnchors(b *bridge, sh *json2xlsx.Sheet, shift func(json2xlsx.CellRange) (json2xlsx.CellRange, bool)) {
	if b.wb.Book == nil || len(b.wb.Book.Charts) == 0 {
		return
	}
	sheetName := json2xlsx.EffectiveSheetName(*sh, b.sheetIndex)
	charts := b.wb.Book.Charts[:0]
	for _, chart := range b.wb.Book.Charts {
		if !strings.EqualFold(chart.Sheet, sheetName) || strings.TrimSpace(chart.Anchor) == "" {
			charts = append(charts, chart)
			continue
		}
		rng, err := json2xlsx.ParseCellRange(chart.Anchor)
		if err != nil {
			charts = append(charts, chart)
			continue
		}
		rng, keep := shift(rng)
		if !keep {
			continue
		}
		chart.Anchor = cellString(rng.MinCol, rng.MinRow)
		charts = append(charts, chart)
	}
	b.wb.Book.Charts = charts
}

func shiftRangeRows(rng json2xlsx.CellRange, at, count int, insert bool) (json2xlsx.CellRange, bool) {
	if insert {
		if rng.MinRow >= at {
			rng.MinRow += count
		}
		if rng.MaxRow >= at {
			rng.MaxRow += count
		}
		return rng, true
	}
	end := at + count - 1
	if rng.MaxRow < at {
		return rng, true
	}
	if rng.MinRow > end {
		rng.MinRow -= count
		rng.MaxRow -= count
		return rng, true
	}
	if rng.MinRow >= at && rng.MaxRow <= end {
		return rng, false
	}
	newMin := rng.MinRow
	if newMin >= at {
		newMin = at
	}
	newMax := rng.MaxRow
	if newMax > end {
		newMax -= count
	} else {
		newMax = at - 1
	}
	if newMin > newMax {
		return rng, false
	}
	rng.MinRow = newMin
	rng.MaxRow = newMax
	return rng, true
}

func shiftRangeCols(rng json2xlsx.CellRange, at, count int, insert bool) (json2xlsx.CellRange, bool) {
	if insert {
		if rng.MinCol >= at {
			rng.MinCol += count
		}
		if rng.MaxCol >= at {
			rng.MaxCol += count
		}
		return rng, true
	}
	end := at + count - 1
	if rng.MaxCol < at {
		return rng, true
	}
	if rng.MinCol > end {
		rng.MinCol -= count
		rng.MaxCol -= count
		return rng, true
	}
	if rng.MinCol >= at && rng.MaxCol <= end {
		return rng, false
	}
	newMin := rng.MinCol
	if newMin >= at {
		newMin = at
	}
	newMax := rng.MaxCol
	if newMax > end {
		newMax -= count
	} else {
		newMax = at - 1
	}
	if newMin > newMax {
		return rng, false
	}
	rng.MinCol = newMin
	rng.MaxCol = newMax
	return rng, true
}

func rangesString(rng json2xlsx.CellRange) string {
	return cellString(rng.MinCol, rng.MinRow) + ":" + cellString(rng.MaxCol, rng.MaxRow)
}

func cellString(col, row int) string {
	name, err := excelize.CoordinatesToCellName(col, row)
	if err != nil {
		return ""
	}
	return name
}

func columnNumber(col string) (int, error) {
	col = strings.ToUpper(strings.TrimSpace(col))
	num, err := excelize.ColumnNameToNumber(col)
	if err != nil || num < 1 || num > maxExcelCols {
		return 0, fmt.Errorf("invalid column %q", col)
	}
	return num, nil
}
