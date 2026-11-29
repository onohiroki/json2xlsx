package macro

import (
	"fmt"
	"strings"

	"github.com/onohiroki/json2xlsx/internal/json2xlsx"
)

func (b *bridge) renameSheet(oldName, newName string) error {
	oldName = strings.TrimSpace(oldName)
	newName = strings.TrimSpace(newName)
	_, idx, ok := b.findSheetByName(oldName)
	if !ok {
		return fmt.Errorf("sheet %q not found", oldName)
	}
	if err := validateSheetName(newName); err != nil {
		return err
	}
	for i := range b.wb.Sheets {
		if i == idx {
			continue
		}
		if strings.EqualFold(json2xlsx.EffectiveSheetName(b.wb.Sheets[i], i), newName) {
			return fmt.Errorf("sheet %q already exists", newName)
		}
	}

	oldEffective := json2xlsx.EffectiveSheetName(b.wb.Sheets[idx], idx)
	b.wb.Sheets[idx].Name = newName
	if b.wb.Book != nil {
		for i := range b.wb.Book.Charts {
			if strings.EqualFold(b.wb.Book.Charts[i].Sheet, oldEffective) {
				b.wb.Book.Charts[i].Sheet = newName
			}
		}
	}
	b.syncBookSheets()
	return nil
}

func (b *bridge) deleteSheet(name string) error {
	_, idx, ok := b.findSheetByName(name)
	if !ok {
		return fmt.Errorf("sheet %q not found", strings.TrimSpace(name))
	}
	deletedName := json2xlsx.EffectiveSheetName(b.wb.Sheets[idx], idx)
	if b.wb.Book != nil {
		charts := b.wb.Book.Charts[:0]
		for _, chart := range b.wb.Book.Charts {
			if strings.EqualFold(chart.Sheet, deletedName) {
				continue
			}
			charts = append(charts, chart)
		}
		b.wb.Book.Charts = charts
	}

	b.wb.Sheets = append(b.wb.Sheets[:idx], b.wb.Sheets[idx+1:]...)
	switch {
	case b.sheetIndex == idx:
		if len(b.wb.Sheets) == 0 {
			b.sheetIndex = -1
		} else if idx >= len(b.wb.Sheets) {
			b.sheetIndex = len(b.wb.Sheets) - 1
		}
	case b.sheetIndex > idx:
		b.sheetIndex--
	}
	b.syncBookSheets()
	return nil
}

func (b *bridge) moveSheet(name string, index int) error {
	_, idx, ok := b.findSheetByName(name)
	if !ok {
		return fmt.Errorf("sheet %q not found", strings.TrimSpace(name))
	}
	if index < 1 || index > len(b.wb.Sheets) {
		return fmt.Errorf("sheet index %d out of range (1..%d)", index, len(b.wb.Sheets))
	}

	currentName := ""
	if b.sheetIndex >= 0 && b.sheetIndex < len(b.wb.Sheets) {
		currentName = json2xlsx.EffectiveSheetName(b.wb.Sheets[b.sheetIndex], b.sheetIndex)
	}
	sheet := b.wb.Sheets[idx]
	b.wb.Sheets = append(b.wb.Sheets[:idx], b.wb.Sheets[idx+1:]...)
	insert := index - 1
	b.wb.Sheets = append(b.wb.Sheets, json2xlsx.Sheet{})
	copy(b.wb.Sheets[insert+1:], b.wb.Sheets[insert:])
	b.wb.Sheets[insert] = sheet

	b.sheetIndex = -1
	if currentName != "" {
		for i := range b.wb.Sheets {
			if strings.EqualFold(json2xlsx.EffectiveSheetName(b.wb.Sheets[i], i), currentName) {
				b.sheetIndex = i
				break
			}
		}
	}
	b.syncBookSheets()
	return nil
}

// syncBookSheets keeps the book wrapper's sheet index in sync with the
// normalized Sheets slice while retaining chart data.
func (b *bridge) syncBookSheets() {
	if b.wb.Book == nil {
		return
	}
	book := b.wb.Book
	book.Sheets = make(map[string]json2xlsx.Sheet, len(b.wb.Sheets))
	book.SheetOrder = make([]string, 0, len(b.wb.Sheets))
	for i := range b.wb.Sheets {
		name := json2xlsx.EffectiveSheetName(b.wb.Sheets[i], i)
		sheet := b.wb.Sheets[i]
		sheet.Name = name
		book.Sheets[name] = sheet
		book.SheetOrder = append(book.SheetOrder, name)
	}
}
