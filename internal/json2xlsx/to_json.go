package json2xlsx

import (
	"bytes"
	"encoding/json"
	"fmt"
	"io"
	"strconv"
	"strings"
	"time"

	"github.com/xuri/excelize/v2"
)

// ToJSONOptions は to-json の出力オプション。
type ToJSONOptions struct {
	// DateMode は日時セル (t=d) の出力モード。未指定時は DateModeSerial。
	DateMode DateMode
	// WrapWithBook は book ラッパー形式 (version + book) で出力する。
	// true の場合、chartsheet のグラフ情報も charts 配列に含める。
	WrapWithBook bool
	// ImageMode は画像の出力モード (base64 or file)。未指定時は base64。
	ImageMode ImageMode
	// BaseDir は画像ファイル出力時の基準ディレクトリ（ImageMode=file 時のみ使用）。
	BaseDir string
	// OverwriteImages は image_mode=file の既存画像を置き換える。
	// 既定は false。false で既存画像がある場合は ImageExistsError を返す。
	OverwriteImages bool

	// images は ToJSONWithOptionsStaged が内部で設定する。
	images *StagedImages
}

// ToJSON は XLSX を読み込み、json2xlsx 互換 JSON (セルマップ形式) を out に書き出す。
func ToJSON(r io.Reader, out io.Writer) error {
	return ToJSONWithOptions(r, out, ToJSONOptions{DateMode: DateModeSerial})
}

// ToJSONWithOptions はオプション付きで XLSX を json2xlsx 互換 JSON に変換する。
// image_mode=file の場合は JSON の書き込み後に画像をコミットする。
// JSON 書き込み後に追加の処理が失敗し得る呼び出し側は
// ToJSONWithOptionsStaged を使い，Commit/Rollback を制御すること。
func ToJSONWithOptions(r io.Reader, out io.Writer, opts ToJSONOptions) error {
	stager, err := ToJSONWithOptionsStaged(r, out, opts)
	if err != nil {
		return err
	}
	if stager == nil {
		return nil
	}
	defer stager.Cleanup()
	if err := stager.Commit(); err != nil {
		return err
	}
	return stager.Finalize()
}

// ToJSONWithOptionsStaged は JSON を out に書き出し，画像は一時ディレクトリに
// ステージする。呼び出し側は JSON の最終書き込みが成功した後に Commit，
// 失敗した場合に Rollback を呼ぶ。
func ToJSONWithOptionsStaged(r io.Reader, out io.Writer, opts ToJSONOptions) (*StagedImages, error) {
	if opts.DateMode == "" {
		opts.DateMode = DateModeSerial
	}
	if opts.ImageMode == "" {
		opts.ImageMode = ImageModeBase64
	}

	var stager *StagedImages
	if opts.ImageMode == ImageModeFile {
		var err error
		stager, err = newStagedImages(opts.BaseDir, opts.OverwriteImages)
		if err != nil {
			return nil, err
		}
		opts.images = stager
	}

	cleanup := func() {
		if stager != nil {
			_ = stager.Cleanup()
		}
	}

	data, err := io.ReadAll(r)
	if err != nil {
		cleanup()
		return nil, fmt.Errorf("read input: %w", err)
	}
	f, err := excelize.OpenReader(bytes.NewReader(data))
	if err != nil {
		cleanup()
		return nil, fmt.Errorf("open xlsx: %w", err)
	}
	defer func() { _ = f.Close() }()

	wb, err := extractWorkbookWithOptions(f, opts)
	if err != nil {
		cleanup()
		return nil, err
	}

	enc := json.NewEncoder(out)
	enc.SetIndent("", "  ")
	enc.SetEscapeHTML(false)
	if err := enc.Encode(&wb); err != nil {
		cleanup()
		return nil, fmt.Errorf("encode json: %w", err)
	}
	return stager, nil
}

// sheetJSON は単一シート出力用の補助構造体 (ref を含む)。
// Sheet 型に ref フィールドを追加してもよいが、JSON 出力を簡潔に保つために
// Cells map のキー集合から導出する方針も可能。ここでは Sheet をそのまま使う。

// extractWorkbook は excelize で開いた XLSX から Workbook 構造を抽出する。
// ToJSON と ToMarkdown (XLSX 経路) の両方で再利用される。
func extractWorkbook(f *excelize.File) (Workbook, error) {
	return extractWorkbookWithOptions(f, ToJSONOptions{DateMode: DateModeSerial})
}

func extractWorkbookWithOptions(f *excelize.File, opts ToJSONOptions) (Workbook, error) {
	sc := newStyleCollector()

	// chartsheet 名を事前検出
	chartSheetNames, _ := listChartsheetNames(f)

	sheetNames := f.GetSheetList()
	sheets := make([]Sheet, 0, len(sheetNames))
	for _, name := range sheetNames {
		if chartSheetNames[name] {
			continue // chartsheet はスキップ（セルデータなし）
		}
		if strings.HasPrefix(name, "_xlsx") {
			continue // 内部的な補助シートはスキップ
		}
		sh, err := extractSheet(f, name, sc, opts)
		if err != nil {
			return Workbook{}, fmt.Errorf("extract sheet %q: %w", name, err)
		}
		sheets = append(sheets, sh)
	}

	var wb Workbook
	wb.Styles = sc.styles

	if opts.WrapWithBook {
		// book ラッパー形式で出力
		book := &Book{
			Sheets: make(map[string]Sheet, len(sheets)),
			Styles: sc.styles,
		}
		book.SheetOrder = make([]string, 0, len(sheets))
		for _, sh := range sheets {
			book.Sheets[sh.Name] = sh
			book.SheetOrder = append(book.SheetOrder, sh.Name)
		}
		// chartsheet からグラフを抽出
		charts, err := extractChartsheets(f)
		if err != nil {
			return Workbook{}, fmt.Errorf("extract chartsheets: %w", err)
		}

		// 埋め込みグラフを抽出
		embeddedCharts, err := extractEmbeddedCharts(f)
		if err != nil {
			return Workbook{}, fmt.Errorf("extract embedded charts: %w", err)
		}
		charts = append(charts, embeddedCharts...)

		if len(charts) > 0 {
			book.Charts = charts
		}
		wb.Version = "0.2"
		wb.Book = book
		return wb, nil
	}

	if len(sheets) == 1 {
		sh := sheets[0]
		wb.Name = sh.Name
		wb.Cells = sh.Cells
		wb.Cols = sh.Cols
		wb.RowDims = sh.RowDims
		wb.Merges = sh.Merges
		wb.Freeze = sh.Freeze
		wb.AutoFilter = sh.AutoFilter
		wb.Tables = sh.Tables
		wb.Sparklines = sh.Sparklines
		wb.ConditionalFormats = sh.ConditionalFormats
		wb.Pictures = sh.Pictures
		wb.Background = sh.Background
	} else {
		wb.Sheets = sheets
	}
	return wb, nil
}

func extractSheet(f *excelize.File, name string, sc *styleCollector, opts ToJSONOptions) (Sheet, error) {
	sh := Sheet{Name: name, Cells: map[string]Cell{}}

	// GetCols でシート全体の最大列数を取得する（グラフシートなどでは失敗するためエラーは無視）。
	// Rows().Columns() は値のあるセルまでしか返さないため、スタイルのみの空セルを見逃さないために必要。
	var maxCol int
	if allCols, err := f.GetCols(name); err == nil {
		maxCol = len(allCols)
	}

	rows, err := f.Rows(name)
	if err != nil {
		return sh, err
	}
	defer func() { _ = rows.Close() }()

	rowIdx := 0
	for rows.Next() {
		rowIdx++
		cols, err := rows.Columns()
		if err != nil {
			return sh, err
		}
		for colIdx := 1; colIdx <= len(cols); colIdx++ {
			axis, err := excelize.CoordinatesToCellName(colIdx, rowIdx)
			if err != nil {
				return sh, err
			}
			cell, ok, err := extractCell(f, name, axis, sc, opts)
			if err != nil {
				return sh, err
			}
			if ok {
				sh.Cells[axis] = cell
			}
		}
		// Rows().Columns() で取得できなかったスタイルのみの空セルを補完する。
		for colIdx := len(cols) + 1; colIdx <= maxCol; colIdx++ {
			axis, err := excelize.CoordinatesToCellName(colIdx, rowIdx)
			if err != nil {
				return sh, err
			}
			cell, ok, err := extractCell(f, name, axis, sc, opts)
			if err != nil {
				return sh, err
			}
			if ok {
				sh.Cells[axis] = cell
			}
		}
	}

	// merges
	if mcs, err := f.GetMergeCells(name); err == nil {
		for _, m := range mcs {
			sh.Merges = append(sh.Merges, Merge{Range: m.GetStartAxis() + ":" + m.GetEndAxis()})
		}
	}

	// cols (デフォルト幅と異なるものだけ抽出)
	// 出現したセルから列集合を導出
	colSet := map[int]struct{}{}
	for axis := range sh.Cells {
		c, _, err := excelize.CellNameToCoordinates(axis)
		if err == nil {
			colSet[c] = struct{}{}
		}
	}
	const defaultColWidth = 9.140625
	for c := range colSet {
		colName, err := excelize.ColumnNumberToName(c)
		if err != nil {
			continue
		}
		w, err := f.GetColWidth(name, colName)
		if err != nil {
			continue
		}
		visible, err := f.GetColVisible(name, colName)
		if err != nil {
			visible = true
		}
		info := ColInfo{Col: colName, Hidden: !visible}
		if w > 0 && w != defaultColWidth {
			info.Width = w
		}
		if info.Width > 0 || info.Hidden {
			sh.Cols = append(sh.Cols, info)
		}
	}

	// rowDims
	rowSet := map[int]struct{}{}
	for axis := range sh.Cells {
		_, rIdx, err := excelize.CellNameToCoordinates(axis)
		if err == nil {
			rowSet[rIdx] = struct{}{}
		}
	}
	for r := range rowSet {
		h, err := f.GetRowHeight(name, r)
		if err != nil {
			continue
		}
		visible, err := f.GetRowVisible(name, r)
		if err != nil {
			visible = true
		}
		// excelize はデフォルト行高を返すため、明示設定されたかの判定は厳密にはできない。
		// ここではデフォルト 15.0 と一致する場合スキップする簡易判定。
		info := RowInfo{Row: r, Hidden: !visible}
		if h > 0 && h != 15.0 {
			info.Height = h
		}
		if info.Height > 0 || info.Hidden {
			sh.RowDims = append(sh.RowDims, info)
		}
	}

	// freeze panes
	if panes, err := f.GetPanes(name); err == nil && panes.Freeze {
		if panes.YSplit > 0 || panes.XSplit > 0 {
			sh.Freeze = &FreezePane{Row: panes.YSplit, Col: panes.XSplit}
		}
	}

	// tables
	if tbls, err := f.GetTables(name); err == nil {
		for _, t := range tbls {
			tbl := Table{
				Range:         t.Range,
				Name:          t.Name,
				StyleName:     t.StyleName,
				BandedColumns: t.ShowColumnStripes,
				FirstColumn:   t.ShowFirstColumn,
				LastColumn:    t.ShowLastColumn,
			}
			if t.ShowHeaderRow != nil {
				tbl.HeaderRow = t.ShowHeaderRow
			}
			if t.ShowRowStripes != nil {
				tbl.BandedRows = t.ShowRowStripes
			}
			sh.Tables = append(sh.Tables, tbl)
		}
	}

	// dxf (微分書式) を styles.xml から解析 (条件付き書式の style 解決用)
	dxfs, _ := parseDxfs(f)

	// conditional formatting
	if cfs, err := f.GetConditionalFormats(name); err == nil {
		for sqref, rules := range cfs {
			cf := ConditionalFormat{Range: sqref}
			for _, r := range rules {
				rule := condFmtOptToRule(r)
				if r.Format >= 0 && r.Format < len(dxfs) && condFmtTypeUsesDxf(r.Type) {
					if s := dxfToStyle(&dxfs[r.Format]); s != nil {
						rule.Style = s
					}
				}
				cf.Rules = append(cf.Rules, rule)
			}
			sh.ConditionalFormats = append(sh.ConditionalFormats, cf)
		}
	}

	// autoFilter (ワークシート XML を直接解析)
	if ref, err := extractAutoFilterFromSheet(f, name); err == nil && ref != "" {
		sh.AutoFilter = ref
	}

	// sparklines (拡張 Lst を解析)
	if sls, err := extractSparklinesFromSheet(f, name); err == nil {
		sh.Sparklines = sls
	}

	// pictures
	pics, err := extractPicturesFromSheet(f, name, opts.ImageMode, opts.images)
	if err != nil {
		return sh, err
	}
	sh.Pictures = pics

	// background
	bg, err := extractSheetBackground(f, name, opts.ImageMode, opts.images)
	if err != nil {
		return sh, err
	}
	sh.Background = bg

	return sh, nil
}

func extractCell(f *excelize.File, sheet, axis string, sc *styleCollector, opts ToJSONOptions) (Cell, bool, error) {
	formula, err := f.GetCellFormula(sheet, axis)
	if err != nil {
		return Cell{}, false, err
	}
	ct, err := f.GetCellType(sheet, axis)
	if err != nil {
		return Cell{}, false, err
	}
	rawVal, err := f.GetCellValue(sheet, axis, excelize.Options{RawCellValue: true})
	if err != nil {
		return Cell{}, false, err
	}

	// 空セル判定: 数式も値もスタイルもなし → スキップ
	excelizeStyleID, _ := f.GetCellStyle(sheet, axis)
	if formula == "" && rawVal == "" && excelizeStyleID == 0 {
		return Cell{}, false, nil
	}

	cell := Cell{}

	// スタイル
	var isDateFmt bool
	if excelizeStyleID != 0 {
		jsonID, dateFmt, err := sc.collect(f, excelizeStyleID)
		if err != nil {
			return Cell{}, false, err
		}
		cell.S = jsonID
		isDateFmt = dateFmt
	}

	// ハイパーリンク
	if ok, linkTarget, err := f.GetCellHyperLink(sheet, axis); err == nil && ok {
		cell.L = linkTarget
	}

	// 型と値
	switch {
	case formula != "":
		cell.T = "f"
		cell.F = formula
		if rawVal != "" {
			cell.V = parseScalar(rawVal)
		}
	case ct == excelize.CellTypeBool:
		cell.T = "b"
		cell.V = rawVal == "1" || strings.EqualFold(rawVal, "true")
	case ct == excelize.CellTypeNumber, ct == excelize.CellTypeUnset:
		if rawVal == "" {
			// スタイルだけのセル
			if cell.S == 0 {
				return Cell{}, false, nil
			}
		} else if isDateFmt {
			cell.T = "d"
			cell.V = resolveDateCellValue(f, sheet, axis, rawVal, opts)
		} else {
			cell.T = "n"
			cell.V = parseScalar(rawVal)
		}
	case ct == excelize.CellTypeDate:
		cell.T = "d"
		cell.V = resolveDateCellValue(f, sheet, axis, rawVal, opts)
	default: // 文字列系
		cell.T = "s"
		cell.V = normalizeNewlines(rawVal)
	}

	return cell, true, nil
}

func resolveDateCellValue(f *excelize.File, sheet, axis, rawVal string, opts ToJSONOptions) interface{} {
	switch opts.DateMode {
	case DateModeDisplay:
		if displayed, err := f.GetCellValue(sheet, axis); err == nil && displayed != "" {
			return normalizeNewlines(displayed)
		}
		return rawVal
	case DateModeRFC3339:
		if serial, err := strconv.ParseFloat(rawVal, 64); err == nil {
			if t, err := excelize.ExcelDateToTime(serial, false); err == nil {
				return t.UTC().Format(time.RFC3339)
			}
		}
		return rawVal
	case DateModeSerial:
		if serial, err := strconv.ParseFloat(rawVal, 64); err == nil {
			return serial
		}
		return rawVal
	default:
		return rawVal
	}
}

// parseScalar は数値文字列なら数値、真偽値文字列なら bool、それ以外は文字列として返す。
func parseScalar(s string) interface{} {
	if i, err := strconv.ParseInt(s, 10, 64); err == nil {
		return i
	}
	if fv, err := strconv.ParseFloat(s, 64); err == nil {
		return fv
	}
	return s
}
