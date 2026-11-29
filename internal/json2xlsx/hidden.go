package json2xlsx

import (
	"encoding/xml"

	"github.com/xuri/excelize/v2"
)

const worksheetRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"

// applyHiddenColumns adds hidden column ranges that have no cells. Excelize's
// column APIs only expose columns with data, so the worksheet XML is needed for
// fully empty hidden columns.
func applyHiddenColumns(f *excelize.File, sheetName string, sh *Sheet) {
	path, ok := worksheetPath(f, sheetName)
	if !ok {
		return
	}
	raw, ok := f.Pkg.Load(path)
	if !ok {
		return
	}
	var ws struct {
		Cols []struct {
			Min    int  `xml:"min,attr"`
			Max    int  `xml:"max,attr"`
			Hidden bool `xml:"hidden,attr"`
		} `xml:"cols>col"`
	}
	if err := xml.Unmarshal(raw.([]byte), &ws); err != nil {
		return
	}
	index := make(map[int]int, len(sh.Cols))
	for i := range sh.Cols {
		if n, err := excelize.ColumnNameToNumber(sh.Cols[i].Col); err == nil {
			index[n] = i
		}
	}
	for _, col := range ws.Cols {
		if !col.Hidden {
			continue
		}
		min, max := col.Min, col.Max
		if min < 1 {
			min = 1
		}
		if max > 16_384 {
			max = 16_384
		}
		for n := min; n <= max; n++ {
			if i, ok := index[n]; ok {
				sh.Cols[i].Hidden = true
				continue
			}
			name, err := excelize.ColumnNumberToName(n)
			if err != nil {
				continue
			}
			sh.Cols = append(sh.Cols, ColInfo{Col: name, Hidden: true})
			index[n] = len(sh.Cols) - 1
		}
	}
}

func worksheetPath(f *excelize.File, sheetName string) (string, bool) {
	rels, err := loadChartRels(f, "xl/_rels/workbook.xml.rels")
	if err != nil || rels == nil {
		return "", false
	}
	entries, err := loadSheetEntries(f)
	if err != nil {
		return "", false
	}
	for _, entry := range entries {
		if entry.Name != sheetName {
			continue
		}
		for _, rel := range rels.Relationships {
			if rel.ID == entry.ID && rel.Type == worksheetRelationshipType {
				return resolveRelPath("xl/workbook.xml", rel.Target), true
			}
		}
	}
	return "", false
}
