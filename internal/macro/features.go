package macro

import (
	"bytes"
	"encoding/json"
	"fmt"
	"regexp"
	"strings"

	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
)

var tableNamePattern = regexp.MustCompile(`^[A-Za-z_][A-Za-z0-9_.]*$`)

var chartTypes = map[string]struct{}{
	"col": {}, "bar": {}, "line": {}, "area": {},
	"pie": {}, "doughnut": {}, "scatter": {}, "radar": {},
}

func (b *bridge) addTable(op addTableOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	rng, err := json2xlsx.ParseCellRange(op.Range)
	if err != nil {
		return err
	}
	tableRange := rangesString(rng)
	for i := range sh.Tables {
		existing, err := json2xlsx.ParseCellRange(sh.Tables[i].Range)
		if err == nil && rangesIntersect(existing, rng) {
			return fmt.Errorf("table range %s overlaps table %q", op.Range, sh.Tables[i].Name)
		}
	}

	name := strings.TrimSpace(op.Name)
	if name == "" {
		name = b.nextTableName()
	} else {
		if !tableNamePattern.MatchString(name) {
			return fmt.Errorf("invalid table name %q", name)
		}
		if b.tableNameExists(name) {
			return fmt.Errorf("table %q already exists", name)
		}
	}
	style := strings.TrimSpace(op.Style)
	if style == "" {
		style = "TableStyleMedium2"
	}
	headerRow := true
	if op.HeaderRow != nil {
		headerRow = *op.HeaderRow
	}
	bandedRows := true
	if op.BandedRows != nil {
		bandedRows = *op.BandedRows
	}
	sh.Tables = append(sh.Tables, json2xlsx.Table{
		Range:         tableRange,
		Name:          name,
		StyleName:     style,
		BandedRows:    &bandedRows,
		BandedColumns: op.BandedColumns,
		FirstColumn:   op.FirstColumn,
		LastColumn:    op.LastColumn,
		HeaderRow:     &headerRow,
	})
	return nil
}

func (b *bridge) removeTable(name string) error {
	name = strings.TrimSpace(name)
	if name == "" {
		return fmt.Errorf("table name is required")
	}
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	tables := sh.Tables[:0]
	found := false
	for _, table := range sh.Tables {
		if strings.EqualFold(table.Name, name) {
			found = true
			continue
		}
		tables = append(tables, table)
	}
	if !found {
		return fmt.Errorf("table %q not found", name)
	}
	sh.Tables = tables
	return nil
}

func (b *bridge) tablesJSON() (string, error) {
	sh, err := b.currentSheet()
	if err != nil {
		return "", err
	}
	tables := sh.Tables
	if tables == nil {
		tables = []json2xlsx.Table{}
	}
	data, err := json.Marshal(tables)
	if err != nil {
		return "", err
	}
	return string(data), nil
}

func (b *bridge) nextTableName() string {
	for i := 1; ; i++ {
		name := fmt.Sprintf("Table%d", i)
		if !b.tableNameExists(name) {
			return name
		}
	}
}

func (b *bridge) tableNameExists(name string) bool {
	for i := range b.wb.Sheets {
		for _, table := range b.wb.Sheets[i].Tables {
			if strings.EqualFold(table.Name, name) {
				return true
			}
		}
	}
	return false
}

func (b *bridge) addConditionalFormat(op addConditionalFormatOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	rng, err := json2xlsx.ParseCellRange(op.Range)
	if err != nil {
		return err
	}
	var rules []json2xlsx.ConditionalRule
	if err := decodeJSONStrict(op.Rules, &rules); err != nil {
		return fmt.Errorf("conditional format rules: %w", err)
	}
	if len(rules) == 0 {
		return fmt.Errorf("conditional format rules must not be empty")
	}
	for i := range rules {
		ruleType := strings.TrimSpace(rules[i].Type)
		if ruleType == "" {
			return fmt.Errorf("conditional format rule %d: type is required", i+1)
		}
		rules[i].Criteria = normalizeConditionalCriteria(rules[i].Criteria)
		switch ruleType {
		case "2_color_scale", "3_color_scale", "data_bar", "iconSet":
		default:
			if rules[i].Style == nil {
				return fmt.Errorf("conditional format rule %d: style is required for %s rules", i+1, ruleType)
			}
		}
	}
	sh.ConditionalFormats = append(sh.ConditionalFormats, json2xlsx.ConditionalFormat{
		Range: rangesString(rng),
		Rules: rules,
	})
	return nil
}

func (b *bridge) removeConditionalFormats(rangeStr string) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	rangeStr = strings.TrimSpace(rangeStr)
	if rangeStr == "" {
		sh.ConditionalFormats = nil
		return nil
	}
	target, err := json2xlsx.ParseCellRange(rangeStr)
	if err != nil {
		return err
	}
	formats := sh.ConditionalFormats[:0]
	for _, format := range sh.ConditionalFormats {
		rng, err := json2xlsx.ParseCellRange(format.Range)
		if err != nil {
			formats = append(formats, format)
			continue
		}
		if rangesIntersect(rng, target) {
			continue
		}
		formats = append(formats, format)
	}
	sh.ConditionalFormats = formats
	return nil
}

func normalizeConditionalCriteria(criteria string) string {
	switch strings.ToLower(strings.TrimSpace(criteria)) {
	case "greaterthan":
		return "greater than"
	case "greaterthanorequal":
		return "greater than or equal to"
	case "lessthan":
		return "less than"
	case "lessthanorequal":
		return "less than or equal to"
	case "notequal":
		return "not equal to"
	case "equal":
		return "equal to"
	case "beginswith":
		return "begins with"
	case "endswith":
		return "ends with"
	case "contains":
		return "containing"
	case "notcontains":
		return "not containing"
	case "notbetween":
		return "not between"
	case "last7days":
		return "last 7 days"
	case "lastmonth":
		return "last month"
	case "lastweek":
		return "last week"
	case "nextmonth":
		return "continue month"
	case "nextweek":
		return "continue week"
	case "thismonth":
		return "this month"
	case "thisweek":
		return "this week"
	default:
		return criteria
	}
}

func (b *bridge) conditionalFormatsJSON() (string, error) {
	sh, err := b.currentSheet()
	if err != nil {
		return "", err
	}
	formats := sh.ConditionalFormats
	if formats == nil {
		formats = []json2xlsx.ConditionalFormat{}
	}
	data, err := json.Marshal(formats)
	if err != nil {
		return "", err
	}
	return string(data), nil
}

func (b *bridge) addChart(op addChartOp) error {
	sh, err := b.currentSheet()
	if err != nil {
		return err
	}
	chartType := strings.ToLower(strings.TrimSpace(op.Type))
	if _, ok := chartTypes[chartType]; !ok {
		return fmt.Errorf("unsupported chart type %q", op.Type)
	}
	anchor, err := normalizeAxis(op.Anchor)
	if err != nil {
		return err
	}
	sheetName := json2xlsx.EffectiveSheetName(*sh, b.sheetIndex)

	var series []json2xlsx.ChartSeries
	rawSeries := bytes.TrimSpace(op.Series)
	if len(rawSeries) > 0 && !bytes.Equal(rawSeries, []byte("null")) {
		if err := decodeJSONStrict(op.Series, &series); err != nil {
			return fmt.Errorf("chart series: %w", err)
		}
	} else {
		if strings.TrimSpace(op.Cat) == "" || strings.TrimSpace(op.Val) == "" {
			return fmt.Errorf("add_chart requires cat and val, or a series array")
		}
		series = []json2xlsx.ChartSeries{{
			Name: op.Name,
			Cat:  op.Cat,
			Val:  op.Val,
		}}
	}
	if len(series) == 0 {
		return fmt.Errorf("add_chart requires at least one series")
	}
	for i := range series {
		if series[i].Cat == "" && series[i].Val == "" &&
			(series[i].XVal == nil || *series[i].XVal == "") &&
			(series[i].YVal == nil || *series[i].YVal == "") {
			return fmt.Errorf("chart series %d has no category or value range", i+1)
		}
		series[i].Cat = quoteSheetRef(sheetName, series[i].Cat)
		series[i].Val = quoteSheetRef(sheetName, series[i].Val)
		if series[i].XVal != nil {
			value := quoteSheetRef(sheetName, *series[i].XVal)
			series[i].XVal = &value
		}
		if series[i].YVal != nil {
			value := quoteSheetRef(sheetName, *series[i].YVal)
			series[i].YVal = &value
		}
		if series[i].Bubble != nil {
			value := quoteSheetRef(sheetName, *series[i].Bubble)
			series[i].Bubble = &value
		}
	}

	id := strings.TrimSpace(op.ID)
	if id == "" {
		id = b.nextChartID()
	} else if b.chartIDExists(id) {
		return fmt.Errorf("chart %q already exists", id)
	}

	if b.wb.Book == nil {
		b.wb.Book = &json2xlsx.Book{}
	}
	chart := json2xlsx.Chart{
		ID:     id,
		T:      "chart",
		Mode:   "embedded",
		Ct:     chartType,
		Sheet:  sheetName,
		Anchor: anchor,
		Ser:    series,
	}
	if op.Title != "" {
		chart.Title = &json2xlsx.ChartTitle{Tx: op.Title}
	}
	if op.Width > 0 || op.Height > 0 {
		chart.Dim = &json2xlsx.ChartDim{W: op.Width, H: op.Height}
	}
	b.wb.Book.Charts = append(b.wb.Book.Charts, chart)
	b.syncBookSheets()
	return nil
}

func (b *bridge) removeChart(id string) error {
	id = strings.TrimSpace(id)
	if id == "" {
		return fmt.Errorf("chart id is required")
	}
	if b.wb.Book == nil || len(b.wb.Book.Charts) == 0 {
		return fmt.Errorf("chart %q not found", id)
	}
	charts := b.wb.Book.Charts[:0]
	found := false
	for _, chart := range b.wb.Book.Charts {
		if strings.EqualFold(chart.ID, id) {
			found = true
			continue
		}
		charts = append(charts, chart)
	}
	if !found {
		return fmt.Errorf("chart %q not found", id)
	}
	b.wb.Book.Charts = charts
	return nil
}

func (b *bridge) chartsJSON() (string, error) {
	sh, err := b.currentSheet()
	if err != nil {
		return "", err
	}
	charts := []json2xlsx.Chart{}
	if b.wb.Book != nil {
		name := json2xlsx.EffectiveSheetName(*sh, b.sheetIndex)
		for _, chart := range b.wb.Book.Charts {
			if strings.EqualFold(chart.Sheet, name) {
				charts = append(charts, chart)
			}
		}
	}
	data, err := json.Marshal(charts)
	if err != nil {
		return "", err
	}
	return string(data), nil
}

func (b *bridge) nextChartID() string {
	for i := 1; ; i++ {
		id := fmt.Sprintf("chart%d", i)
		if !b.chartIDExists(id) {
			return id
		}
	}
}

func (b *bridge) chartIDExists(id string) bool {
	if b.wb.Book == nil {
		return false
	}
	for _, chart := range b.wb.Book.Charts {
		if strings.EqualFold(chart.ID, id) {
			return true
		}
	}
	return false
}

func quoteSheetRef(sheet, ref string) string {
	ref = strings.TrimSpace(ref)
	if ref == "" || strings.Contains(ref, "!") {
		return ref
	}
	return "'" + strings.ReplaceAll(sheet, "'", "''") + "'!" + ref
}
