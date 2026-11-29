package macro

import (
	"bytes"
	"fmt"
	"strings"

	"github.com/onohiroki/go-mrbvm/mrbvm"
	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
)

// render converts workbook data in memory and returns it to the macro instead
// of writing it to stdout or a file.
func (b *bridge) render(op renderOp) (mrbvm.Value, error) {
	format := strings.ToLower(strings.TrimSpace(op.Format))
	switch format {
	case "json", "csv", "md", "html":
	default:
		return mrbvm.Nil, fmt.Errorf("unknown render format %q (expected json, csv, md, or html)", op.Format)
	}
	if op.Workbook && format != "json" {
		return mrbvm.Nil, fmt.Errorf("workbook mode is only supported for json")
	}

	wb := b.wb
	if !op.Workbook {
		current, err := b.currentSheetWorkbook()
		if err != nil {
			return mrbvm.Nil, err
		}
		wb = current
	}

	switch format {
	case "json":
		data, err := b.renderJSON(wb, op.Opts)
		if err != nil {
			return mrbvm.Nil, err
		}
		return mrbvm.StringValue(data), nil
	case "csv":
		return b.renderCSV(wb, op.Opts)
	case "md":
		data, err := b.renderMarkdown(wb, op.Opts)
		if err != nil {
			return mrbvm.Nil, err
		}
		return mrbvm.StringValue(data), nil
	case "html":
		data, err := b.renderHTML(wb, op.Opts)
		if err != nil {
			return mrbvm.Nil, err
		}
		return mrbvm.StringValue(data), nil
	}
	return mrbvm.Nil, nil
}

// currentSheetWorkbook returns a read-only view containing only the selected
// sheet. The sheet and style data are shared with the current workbook.
func (b *bridge) currentSheetWorkbook() (*json2xlsx.Workbook, error) {
	sh, err := b.currentSheet()
	if err != nil {
		return nil, err
	}
	return &json2xlsx.Workbook{
		Sheets: []json2xlsx.Sheet{*sh},
		Styles: b.wb.Styles,
	}, nil
}

func (b *bridge) renderJSON(wb *json2xlsx.Workbook, opts outputOptions) (string, error) {
	toOpts, err := jsonOptions(opts)
	if err != nil {
		return "", err
	}
	if toOpts.ImageMode == json2xlsx.ImageModeFile {
		return "", fmt.Errorf("image_mode :file is not supported for in-memory JSON")
	}
	data, err := b.workbookXLSXFor(wb, opts.Compute)
	if err != nil {
		return "", err
	}
	var buf bytes.Buffer
	if err := json2xlsx.ToJSONWithOptions(bytes.NewReader(data), &buf, toOpts); err != nil {
		return "", err
	}
	return buf.String(), nil
}

func (b *bridge) renderCSV(wb *json2xlsx.Workbook, opts outputOptions) (mrbvm.Value, error) {
	if len(wb.Sheets) == 0 || sheetHasNoData(&wb.Sheets[0]) {
		return mrbvm.ArrayValue([]mrbvm.Value{}), nil
	}
	var buf bytes.Buffer
	if err := json2xlsx.ToCSVWorkbook(wb, &buf, "", 0, opts.Compute, opts.Range); err != nil {
		return mrbvm.Nil, err
	}
	return csvValue(buf.Bytes(), ",")
}

func (b *bridge) renderMarkdown(wb *json2xlsx.Workbook, opts outputOptions) (string, error) {
	mdOpts, err := markdownOptions(opts, b.warn)
	if err != nil {
		return "", err
	}
	var buf bytes.Buffer
	if err := json2xlsx.ToMarkdownWorkbook(wb, &buf, mdOpts); err != nil {
		return "", err
	}
	return buf.String(), nil
}

func (b *bridge) renderHTML(wb *json2xlsx.Workbook, opts outputOptions) (string, error) {
	htmlOpts, err := htmlOptions(opts, b.warn)
	if err != nil {
		return "", err
	}
	var buf bytes.Buffer
	if err := json2xlsx.ToHTMLWorkbook(wb, &buf, htmlOpts); err != nil {
		return "", err
	}
	return buf.String(), nil
}

func sheetHasNoData(sh *json2xlsx.Sheet) bool {
	for _, cell := range sh.Cells {
		if cell.V != nil || cell.F != "" {
			return false
		}
	}
	for _, row := range sh.Rows {
		for _, value := range row {
			if value != nil {
				return false
			}
		}
	}
	return true
}
