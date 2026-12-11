// Package gr_xlsx provides a simplified API for creating and styling Excel
// workbooks.
//
// It offers a higher-level interface for common spreadsheet operations such
// as adding sheets, writing cell values, applying fonts and fill colors,
// adjusting column widths, and saving workbooks to disk.
package gr_xlsx

import (
	"fmt"
	"strings"

	"github.com/xuri/excelize/v2"
)

// XLSXFile represents an in-memory XLSX workbook.
// Contains many sheets.
type XLSXFile struct {
	Sheets []XLSXSheet
}

// XLSXSheet represents a single in-memory XLSX sheet.
type XLSXSheet struct {
	Name   string
	Titles []string
	Rows   []XLSXRow
}

// XLSXRow represents a single in-memory XLSX row.
type XLSXRow struct {
	Fields []string
}

// ParseFile reads a XLSX file from disk and stores the results in the XLSXFile type.
// The returned XLSXFile contains all the Sheet and Row data from the input file.
// Returns an error if the file doesn't exist or the parser fails to read the data.
func ParseFile(filePath string) (*XLSXFile, error) {
	f, err := excelize.OpenFile(filePath)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	out := &XLSXFile{}

	for _, name := range f.GetSheetList() {
		rows, err := f.GetRows(name)
		if err != nil {
			return nil, fmt.Errorf("%s: %w", name, err)
		}

		sheet := XLSXSheet{Name: name}
		if len(rows) > 0 {
			sheet.Titles = rows[0]
			sheet.Rows = make([]XLSXRow, 0, len(rows)-1)
			for _, r := range rows[1:] {
				sheet.Rows = append(sheet.Rows, XLSXRow{Fields: r})
			}
		}
		out.Sheets = append(out.Sheets, sheet)
	}
	return out, nil
}

// FindSheet finds a sheet with a given name, comparing case-insensitively.
// Returns nil if none is found.
func (file *XLSXFile) FindSheet(name string) *XLSXSheet {
	for i := range file.Sheets {
		if strings.EqualFold(file.Sheets[i].Name, name) {
			return &file.Sheets[i]
		}
	}
	return nil
}

// LookupSheet finds a sheet with a given name, comparing case-insensitively.
// Also returns true or false if found.
func (file *XLSXFile) LookupSheet(name string) (*XLSXSheet, bool) {
	if s := file.FindSheet(name); s != nil {
		return s, true
	}
	return nil, false
}

// First returns the first sheet of the file.
// Returns nil if no sheet exists.
func (file *XLSXFile) First() *XLSXSheet {
	if len(file.Sheets) == 0 {
		return nil
	}
	return &file.Sheets[0]
}

// FindTitleIndex finds the first index of the given header.
// Matching is case-insensitive.
// Returns -1 if title isn't present in the sheet.
func (sheet *XLSXSheet) FindTitleIndex(title string) int {
	for i, s := range sheet.Titles {
		if strings.EqualFold(s, title) {
			return i
		}
	}
	return -1
}

// FindTitleIndexes finds all indexes of the given header.
// Matching is case-insensitive.
// Returns an empty list if title isn't present in the sheet.
func (sheet *XLSXSheet) FindTitleIndexes(title string) []int {
	var result []int
	for i, s := range sheet.Titles {
		if strings.EqualFold(s, title) {
			result = append(result, i)
		}
	}
	return result
}

// FindTitleIndexContains returns the index of the first title that contains the
// given substring, comparing case-insensitively.
// Returns -1 if no title contains the substring.
func (sheet *XLSXSheet) FindTitleIndexContains(substr string) int {
	substr = strings.ToLower(substr)
	for i, s := range sheet.Titles {
		if strings.Contains(strings.ToLower(s), substr) {
			return i
		}
	}
	return -1
}

// FindTitleIndexesContains finds all indexes of titles that contain the given
// substring, comparing case-insensitively.
// Returns an empty list if no title contains the substring.
func (sheet *XLSXSheet) FindTitleIndexesContains(substr string) []int {
	substr = strings.ToLower(substr)
	var result []int
	for i, s := range sheet.Titles {
		if strings.Contains(strings.ToLower(s), substr) {
			result = append(result, i)
		}
	}
	return result
}

// GetRow safely gets a row.
// Returns the row at the given index or an empty row if nothing is found.
func (sheet *XLSXSheet) GetRow(index int) XLSXRow {
	if index < 0 || index >= len(sheet.Rows) {
		return XLSXRow{}
	}
	return sheet.Rows[index]
}

// LookupRow safely gets a row.
// Returns the row at the given index or an empty row if nothing is found.
// Also returns true or false if found.
func (sheet *XLSXSheet) LookupRow(index int) (XLSXRow, bool) {
	if index < 0 || index >= len(sheet.Rows) {
		return XLSXRow{}, false
	}
	return sheet.Rows[index], true
}

// GetField safely gets a field.
// Returns the string at the given index or an empty string if nothing is found.
func (row *XLSXRow) GetField(index int) string {
	if index < 0 || index >= len(row.Fields) {
		return ""
	}
	return row.Fields[index]
}

// LookupField safely gets a field.
// Returns the string at the given index or an empty string if nothing is found.
// Also returns true or false if found.
func (row *XLSXRow) LookupField(index int) (string, bool) {
	if index < 0 || index >= len(row.Fields) {
		return "", false
	}
	return row.Fields[index], true
}

// FieldAt safely gets a field at a given row and field index.
// Returns the string at the given indexes or an empty string if nothing is found.
func (sheet *XLSXSheet) FieldAt(rowIndex, fieldIndex int) string {
	v, _ := sheet.LookupFieldAt(rowIndex, fieldIndex)
	return v
}

// LookupFieldAt safely gets a field at a given row and field index.
// Returns the string at the given indexes or an empty string if nothing is found.
// Also returns true or false if found.
func (sheet *XLSXSheet) LookupFieldAt(rowIndex, fieldIndex int) (string, bool) {
	row, ok := sheet.LookupRow(rowIndex)
	if !ok {
		return "", false
	}
	return row.LookupField(fieldIndex)
}

// TitleAt returns the title at index, or "" if out of range.
func (sheet *XLSXSheet) TitleAt(index int) string {
	t, _ := sheet.LookupTitleAt(index)
	return t
}

// LookupTitleAt safely gets a title at a given index.
// Returns the title or "" if out of range.
// Also returns true or false if found.
func (sheet *XLSXSheet) LookupTitleAt(index int) (string, bool) {
	if index < 0 || index >= len(sheet.Titles) {
		return "", false
	}
	return sheet.Titles[index], true
}

// SheetNames returns the names of all sheets in order.
func (file *XLSXFile) SheetNames() []string {
	names := make([]string, len(file.Sheets))
	for i, s := range file.Sheets {
		names[i] = s.Name
	}
	return names
}

// RowCount returns the number of rows in the sheet, not including the header.
func (sheet *XLSXSheet) RowCount() int {
	return len(sheet.Rows)
}

// ColCount returns the number of columns in the sheet.
func (sheet *XLSXSheet) ColCount() int {
	return len(sheet.Titles)
}

// SheetCount returns the number of sheets in the workbook.
func (file *XLSXFile) SheetCount() int {
	return len(file.Sheets)
}
