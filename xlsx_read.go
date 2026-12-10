// Package gr_xlsx provides a simplified API for creating and styling Excel
// workbooks.
//
// It offers a higher-level interface for common spreadsheet operations such
// as adding sheets, writing cell values, applying fonts and fill colors,
// adjusting column widths, and saving workbooks to disk.
package gr_xlsx

import (
	"strings"

	"github.com/xuri/excelize/v2"
)

// XLSXFile represents an in-memory XLSX workbook
// Contains many sheets
type XLSXFile struct {
	Sheets []XLSXSheet
}

// XLSXSheet represents an single in-memory XLSX sheet
type XLSXSheet struct {
	Name   string
	Titles []string
	Rows   []XLSXRow
}

// XLSXRow represents an single in-memory XLSX row
type XLSXRow struct {
	Fields []string
}

// ParseFile reads a XLSX file from disk and stores the results in the XLSXFile type.
// The returned XLSXFile contains a all the Sheet and Row data from the input file.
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
			return nil, err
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

// FindSheet finds a sheet with a given name and returns it.
// Returns nil if none is found.
func (file *XLSXFile) FindSheet(name string) *XLSXSheet {
	for i := range file.Sheets {
		if file.Sheets[i].Name == name {
			return &file.Sheets[i]
		}
	}
	return nil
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
// Returns -1 if title isn't present in the sheet.
func (sheet *XLSXSheet) FindTitleIndex(title string) int {
	for i, s := range sheet.Titles {
		if s == title {
			return i
		}
	}
	return -1
}

// FindTitleIndexs finds all indexs of the given header.
// Returns an empty list if title isn't present in the sheet.
func (sheet *XLSXSheet) FindTitleIndexs(title string) []int {
	var result []int
	for i, s := range sheet.Titles {
		if s == title {
			result = append(result, i)
		}
	}
	return result
}

// FindTitleIndexContains returns the index of the first title that contains the given substring.
// Returns -1 if no title contains the substring.
func (sheet *XLSXSheet) FindTitleIndexContains(substr string) int {
	for i, s := range sheet.Titles {
		if strings.Contains(s, substr) {
			return i
		}
	}
	return -1
}

// FindTitleIndexsContains finds all indexes of titles that contain the given substring.
// Returns an empty list if no title contains the substring.
func (sheet *XLSXSheet) FindTitleIndexsContains(substr string) []int {
	var result []int
	for i, s := range sheet.Titles {
		if strings.Contains(s, substr) {
			result = append(result, i)
		}
	}
	return result
}

// RowCount returns the number of rows in the sheet, not including the header.
func (sheet *XLSXSheet) RowCount() int {
	return len(sheet.Rows)
}

// RowCount returns the number of columns in the sheet.
func (sheet *XLSXSheet) ColCount() int {
	return len(sheet.Titles)
}
