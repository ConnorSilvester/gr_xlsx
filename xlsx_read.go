package gr_xlsx

import (
	"github.com/xuri/excelize/v2"
)

type XLSXFile struct {
	Sheets []XLSXSheet
}

type XLSXSheet struct {
	Name   string
	Titles []string
	Rows   []XLSXRow
}

type XLSXRow struct {
	Fields []string
}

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

func (file *XLSXFile) FindSheet(name string) *XLSXSheet {
	for i := range file.Sheets {
		if file.Sheets[i].Name == name {
			return &file.Sheets[i]
		}
	}
	return nil
}

func (file *XLSXFile) First() *XLSXSheet {
	if len(file.Sheets) == 0 {
		return nil
	}
	return &file.Sheets[0]
}

func (sheet *XLSXSheet) FindTitleIndex(title string) int {
	for i, s := range sheet.Titles {
		if s == title {
			return i
		}
	}
	return -1
}

func (sheet *XLSXSheet) FindTitleIndexs(title string) []int {
	var result []int
	for i, s := range sheet.Titles {
		if s == title {
			result = append(result, i)
		}
	}
	return result
}

func (sheet *XLSXSheet) RowCount() int {
	return len(sheet.Rows)
}

func (sheet *XLSXSheet) ColCount() int {
	return len(sheet.Titles)
}
