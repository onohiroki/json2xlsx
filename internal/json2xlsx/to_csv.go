package json2xlsx

import (
	"bufio"
	"bytes"
	"encoding/csv"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"strings"

	"github.com/xuri/excelize/v2"
)

type csvKeyValue struct {
	Key   string
	Value *string
}

func ToCSV(r io.Reader, w io.Writer, sheetName string, sheetIndex int, dataJSON bool, compute bool) error {
	return ToCSVRange(r, w, sheetName, sheetIndex, dataJSON, compute, "")
}

// ToCSVRange は --range 付きの CSV 変換．rangeStr が空なら全体を出力する．
// range はシートのセル入力 (XLSX / Workbook JSON) にのみ適用される．
func ToCSVRange(r io.Reader, w io.Writer, sheetName string, sheetIndex int, dataJSON bool, compute bool, rangeStr string) error {
	return ToCSVWithFormat(r, w, sheetName, sheetIndex, dataJSON, false, compute, rangeStr)
}

// ToCSVWorkbook はパース済みの Workbook を CSV に変換する．
// compute が true の場合は数式を評価してキャッシュ値を埋める．
func ToCSVWorkbook(wb *Workbook, w io.Writer, sheetName string, sheetIndex int, compute bool, rangeStr string) error {
	var rng *CellRange
	if strings.TrimSpace(rangeStr) != "" {
		parsed, err := ParseCellRange(rangeStr)
		if err != nil {
			return err
		}
		rng = &parsed
	}
	if compute {
		for _, msg := range EvalWorkbookFormulas(wb) {
			fmt.Fprintln(os.Stderr, msg)
		}
	}
	return convertWorkbookObjectToCSV(*wb, w, nil, sheetName, sheetIndex, rng)
}

// ToCSVWithFormat は data JSON / table JSON を指定して CSV に変換する．
func ToCSVWithFormat(r io.Reader, w io.Writer, sheetName string, sheetIndex int, dataJSON, tableJSON, compute bool, rangeStr string) error {
	if dataJSON && tableJSON {
		return fmt.Errorf("--data-json and --table-json cannot be used together")
	}
	var rng *CellRange
	if strings.TrimSpace(rangeStr) != "" {
		parsed, err := ParseCellRange(rangeStr)
		if err != nil {
			return err
		}
		rng = &parsed
	}

	br := bufio.NewReader(r)
	isXLSX, err := inputIsXLSX(br)
	if err != nil {
		return fmt.Errorf("read input: %w", err)
	}

	if isXLSX {
		res, err := ReadWorkbook(br, dataJSON)
		if err != nil {
			return err
		}
		var formulaWarnings []string
		if compute {
			formulaWarnings = EvalWorkbookFormulas(res.Workbook)
		}
		if err := convertWorkbookObjectToCSV(*res.Workbook, w, nil, sheetName, sheetIndex, rng); err != nil {
			return err
		}
		for _, msg := range formulaWarnings {
			fmt.Fprintln(os.Stderr, msg)
		}
		return nil
	}

	data, err := io.ReadAll(br)
	if err != nil {
		return fmt.Errorf("read input: %w", err)
	}

	if tableJSON {
		wb, err := UnmarshalTableJSON(data)
		if err != nil {
			return err
		}
		var formulaWarnings []string
		if compute {
			formulaWarnings = EvalWorkbookFormulas(wb)
		}
		if err := convertWorkbookObjectToCSV(*wb, w, data, sheetName, sheetIndex, rng); err != nil {
			return err
		}
		for _, msg := range formulaWarnings {
			fmt.Fprintln(os.Stderr, msg)
		}
		return nil
	}

	if dataJSON {
		wb, err := UnmarshalWorkbook(data, true)
		if err != nil {
			return err
		}
		if err := convertWorkbookObjectToCSV(*wb, w, data, sheetName, sheetIndex, rng); err != nil {
			return err
		}
		return nil
	}

	isWorkbook, trimmed, err := detectCSVInputFormat(data)
	if err != nil {
		return err
	}

	if isWorkbook {
		formulaWarnings, err := convertWorkbookToCSV(trimmed, w, sheetName, sheetIndex, compute, rng)
		if err != nil {
			return err
		}
		for _, msg := range formulaWarnings {
			fmt.Fprintln(os.Stderr, msg)
		}
		return nil
	}

	return convertArrayOfObjectsToCSV(trimmed, w)
}

func convertArrayOfObjectsToCSV(data []byte, w io.Writer) error {
	dec := json.NewDecoder(bytes.NewReader(data))
	dec.UseNumber()

	t, err := dec.Token()
	if err != nil {
		return fmt.Errorf("parse json: %w", err)
	}
	delim, ok := t.(json.Delim)
	if !ok || delim != '[' {
		return fmt.Errorf("expected JSON array, got %v", t)
	}

	var allKeys []string
	keySet := make(map[string]bool)
	var rows [][]csvKeyValue

	for dec.More() {
		t, err := dec.Token()
		if err != nil {
			return fmt.Errorf("parse object: %w", err)
		}
		delim, ok := t.(json.Delim)
		if !ok || delim != '{' {
			return fmt.Errorf("expected JSON object, got %v", t)
		}

		var row []csvKeyValue
		for dec.More() {
			key, err := dec.Token()
			if err != nil {
				return fmt.Errorf("parse key: %w", err)
			}
			k, ok := key.(string)
			if !ok {
				return fmt.Errorf("expected string key, got %v", key)
			}

			var raw interface{}
			if err := dec.Decode(&raw); err != nil {
				return fmt.Errorf("parse value for key %q: %w", k, err)
			}

			val, err := normalizeCSVValue(k, raw)
			if err != nil {
				return err
			}

			row = append(row, csvKeyValue{Key: k, Value: val})
		}

		t, err = dec.Token()
		if err != nil {
			return fmt.Errorf("parse object end: %w", err)
		}
		delim, ok = t.(json.Delim)
		if !ok || delim != '}' {
			return fmt.Errorf("expected end of JSON object, got %v", t)
		}

		if len(row) == 0 {
			continue
		}

		if allKeys == nil {
			for _, kv := range row {
				allKeys = append(allKeys, kv.Key)
				keySet[kv.Key] = true
			}
		} else {
			for _, kv := range row {
				if !keySet[kv.Key] {
					allKeys = append(allKeys, kv.Key)
					keySet[kv.Key] = true
				}
			}
		}
		rows = append(rows, row)
	}

	t, err = dec.Token()
	if err != nil {
		return fmt.Errorf("parse json: %w", err)
	}
	delim, ok = t.(json.Delim)
	if !ok || delim != ']' {
		return fmt.Errorf("expected end of array, got %v", t)
	}

	if len(rows) == 0 {
		return errors.New("empty input: no data rows found")
	}
	if len(allKeys) == 0 {
		return errors.New("empty input: no columns found")
	}

	csvw := csv.NewWriter(w)

	if err := csvw.Write(allKeys); err != nil {
		return fmt.Errorf("write csv header: %w", err)
	}

	for _, row := range rows {
		record := make([]string, len(allKeys))
		for i, key := range allKeys {
			for _, kv := range row {
				if kv.Key == key {
					if kv.Value != nil {
						record[i] = *kv.Value
					}
					break
				}
			}
		}
		if err := csvw.Write(record); err != nil {
			return fmt.Errorf("write csv row: %w", err)
		}
	}

	csvw.Flush()
	return csvw.Error()
}

func detectCSVInputFormat(data []byte) (isWorkbook bool, trimmed []byte, err error) {
	trimmed = bytes.TrimLeft(data, " \t\r\n")
	if len(trimmed) == 0 {
		return false, nil, errors.New("empty input")
	}
	trimmed = trimBOM(trimmed)
	trimmed = bytes.TrimLeft(trimmed, " \t\r\n")
	if len(trimmed) == 0 {
		return false, nil, errors.New("empty input")
	}

	switch trimmed[0] {
	case '[':
		return false, trimmed, nil
	case '{':
		return true, trimmed, nil
	default:
		lineEnd := bytes.IndexAny(trimmed, "\r\n")
		if lineEnd < 0 {
			return false, nil, errors.New("unsupported input: expected JSON array starting with '[' or xlsx-cli sheet name followed by JSON array")
		}
		rest := bytes.TrimLeft(trimmed[lineEnd+1:], " \t\r\n")
		if len(rest) == 0 {
			return false, nil, errors.New("unsupported input: expected xlsx-cli JSON array after sheet name")
		}
		if rest[0] == '{' {
			return true, rest, nil
		}
		if rest[0] != '[' {
			return false, nil, errors.New("unsupported input: expected xlsx-cli JSON array after sheet name")
		}
		return false, rest, nil
	}
}

func convertWorkbookToCSV(data []byte, w io.Writer, sheetName string, sheetIndex int, compute bool, rng *CellRange) ([]string, error) {
	wb, err := UnmarshalWorkbook(data, false)
	if err != nil {
		return nil, fmt.Errorf("parse workbook json: %w", err)
	}
	normalizeDateCells(wb)
	var formulaWarnings []string
	if compute {
		formulaWarnings = EvalWorkbookFormulas(wb)
	}
	if err := convertWorkbookObjectToCSV(*wb, w, data, sheetName, sheetIndex, rng); err != nil {
		return nil, err
	}
	return formulaWarnings, nil
}

func convertWorkbookObjectToCSV(wb Workbook, w io.Writer, data []byte, sheetName string, sheetIndex int, rng *CellRange) error {
	sh, err := resolveSheet(wb, sheetName, sheetIndex)
	if err != nil {
		return err
	}
	if len(sh.Cells) == 0 && len(sh.Rows) == 0 && data != nil {
		if cells := guessCellMapFromData(data); len(cells) > 0 {
			sh.Cells = cells
		}
	}
	if len(sh.Cells) == 0 && len(sh.Rows) == 0 {
		return errors.New("empty input: no cells found")
	}

	cg, ok, err := BuildCellGridRange(sh, rng)
	if err != nil {
		return err
	}
	if !ok {
		return errors.New("empty input: no valid cells found")
	}

	var hasWarning bool
	grid := cellGridToCSVRows(cg, &hasWarning)
	if err := writeCSVRecords(w, grid); err != nil {
		return fmt.Errorf("write csv row: %w", err)
	}
	if hasWarning {
		fmt.Fprintln(os.Stderr, warnFormulaOnlyCSV())
	}
	return nil
}

func writeCSVRecords(w io.Writer, records [][]string) error {
	csvw := csv.NewWriter(w)
	for _, record := range records {
		if err := csvw.Write(record); err != nil {
			return err
		}
	}
	csvw.Flush()
	return csvw.Error()
}

func resolveSheet(wb Workbook, sheetName string, sheetIndex int) (Sheet, error) {
	switch {
	case sheetName != "":
		for i, s := range wb.Sheets {
			if s.Name == sheetName || effectiveSheetName(s, i) == sheetName {
				return s, nil
			}
		}
		return Sheet{}, fmt.Errorf("sheet %q not found", sheetName)

	case sheetIndex > 0:
		idx := sheetIndex - 1
		if idx < len(wb.Sheets) {
			return wb.Sheets[idx], nil
		}
		return Sheet{}, fmt.Errorf("sheet index %d not found", sheetIndex)

	case len(wb.Sheets) > 0:
		return wb.Sheets[0], nil

	default:
		return Sheet{}, nil
	}
}

func guessCellMapFromData(data []byte) map[string]Cell {
	var m map[string]interface{}
	json.Unmarshal(data, &m)

	for _, v := range m {
		sheet, ok := v.(map[string]interface{})
		if !ok {
			continue
		}
		isCells := true
		for k := range sheet {
			if _, _, err := excelize.CellNameToCoordinates(k); err != nil {
				isCells = false
				break
			}
		}
		if isCells && len(sheet) > 0 {
			cellData, _ := json.Marshal(sheet)
			var cells map[string]Cell
			json.Unmarshal(cellData, &cells)
			return cells
		}
	}
	return nil
}

func normalizeCSVValue(key string, raw interface{}) (*string, error) {
	switch v := raw.(type) {
	case nil:
		return nil, nil
	case string:
		vv := v
		return &vv, nil
	case json.Number:
		vv := v.String()
		return &vv, nil
	default:
		return nil, fmt.Errorf("unsupported value for key %q: expected string, number, or null, got %T", key, raw)
	}
}
