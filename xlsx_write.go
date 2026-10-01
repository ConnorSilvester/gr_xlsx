// Package gr_xlsx provides a simplified API for creating and styling Excel
// workbooks.
//
// It offers a higher-level interface for common spreadsheet operations such
// as adding sheets, writing cell values, applying fonts and fill colors,
// adjusting column widths, and saving workbooks to disk.
package gr_xlsx

import (
	"strconv"

	"github.com/xuri/excelize/v2"
)

// Workbook represents an in-memory Excel workbook. Use New to create one,
// then call the various Set/Add methods to populate it, and finally Save to
// write it to disk. A Workbook must be closed with Close when it is no
// longer needed to release its resources.
type Workbook struct {
	file *excelize.File
}

// Style represents a complete cell style
type Style struct {
	Font Font
	Fill Fill
}

// Fill describes the background fill of a cell.
type Fill struct {
	Color string
}

// Font describes the text formatting of a cell.
type Font struct {
	Color string
	Bold  bool
}

// colRef converts a 1-based column number into its spreadsheet letter
// reference (e.g. 1 → "A", 26 → "Z", 27 → "AA").
func colRef(n int) string {
	var out []byte
	for n > 0 {
		n--
		out = append([]byte{byte('A' + n%26)}, out...)
		n /= 26
	}
	return string(out)
}

// toExcelizeStyle converts a Style into the internal representation used
// when applying styles to a cell.
func toExcelizeStyle(s Style) *excelize.Style {
	return &excelize.Style{
		Font: &excelize.Font{
			Color: s.Font.Color,
			Bold:  s.Font.Bold,
		},
		Fill: excelize.Fill{
			Type:    "pattern",
			Pattern: 1,
			Color:   []string{s.Fill.Color},
		},
	}
}

// New creates and returns a new, empty Workbook.
//
// The returned Workbook contains a single default sheet. Call Close when
// you are finished with it to release its resources.
func New() *Workbook {
	workbook := &Workbook{}
	workbook.file = excelize.NewFile()

	return workbook
}

// Close releases the resources held by the Workbook. It should be called
// once the Workbook is no longer needed, typically via defer immediately after New.
func (w *Workbook) Close() error {
	w.file.Close()

	return nil
}

// AddSheet adds a new sheet with the given name to the Workbook.
// It returns an error if a sheet with that name already exists.
func (w *Workbook) AddSheet(name string) error {
	_, err := w.file.NewSheet(name)

	return err
}

// SetSheetName renames the sheet called from to to.
// It returns an error if no sheet named from exists.
func (w *Workbook) SetSheetName(from string, to string) error {
	return w.file.SetSheetName(from, to)
}

// DeleteSheet removes the sheet with the given name from the Workbook.
// It returns an error if no sheet exists
func (w *Workbook) DeleteSheet(name string) error {
	return w.file.DeleteSheet(name)
}

// Save writes the Workbook to the file at filePath, creating the file if
// it does not exist and overwriting it if it does.
// The path should end in ".xlsx".
func (w *Workbook) Save(filePath string) error {
	return w.file.SaveAs(filePath)
}

// SetCellValue writes value to the cell at the given 1-based column and row on the named sheet.
// So col 1 row 1 targets cell "A1".
func (w *Workbook) SetCellValue(sheet string, col int, row int, value any) error {
	cell := colRef(col) + strconv.Itoa(row)
	return w.file.SetCellValue(sheet, cell, value)
}

// SetCellStyle sets the style of the cell at the given 1-based column and row on the named sheet.
// So col 1 row 1 targets cell "A1".
func (w *Workbook) SetCellStyle(sheet string, col, row int, style Style) error {
	cell := colRef(col) + strconv.Itoa(row)

	id, err := w.file.NewStyle(toExcelizeStyle(style))
	if err != nil {
		return err
	}

	return w.file.SetCellStyle(sheet, cell, cell, id)
}

// SetColWidth sets the width of the cell at the given 1-based column index on the named sheet.
// So col 1 would target cell "A".
// Width is measured in Excels character-width units.
func (w *Workbook) SetColWidth(sheet string, col int, width float64) error {
	cell := colRef(col)
	return w.file.SetColWidth(sheet, cell, cell, width)
}

// SetColWidthRange sets the width of the all cells at the given 1-based,
// start column and end column on the named sheet.
// So col 1, 3 targets cells "A" to "C".
// Width is measured in Excels character-width units.
func (w *Workbook) SetColWidthRange(sheet string, startCol int, endCol int, width float64) error {
	startCell := colRef(startCol)
	endCell := colRef(endCol)
	return w.file.SetColWidth(sheet, startCell, endCell, width)
}

// SetActiveSheet makes the named sheet the one that is selected when the Workbook is opened.
// It returns an error if no sheet with that name exists.
func (w *Workbook) SetActiveSheet(sheet string) error {
	index, err := w.file.GetSheetIndex(sheet)
	w.file.SetActiveSheet(index)
	return err
}

// FreezeHeaders makes the named sheet headers frozen, meaning they are always displayed.
// It returns an error if no sheet with that name exists.
func (w *Workbook) FreezeHeaders(sheet string) error {
	err := w.file.SetPanes(sheet, &excelize.Panes{
		Freeze:      true,
		YSplit:      1,
		TopLeftCell: "A2",
		ActivePane:  "bottomLeft",
		Selection: []excelize.Selection{
			{SQRef: "A2", ActiveCell: "A2", Pane: "bottomLeft"},
		},
	})
	return err
}

// SetHeaders populates the top row of the named sheet with the given headers.
// It returns an error if no sheet with that name exists.
func (w *Workbook) SetHeaders(sheet string, headers []string) error {
	for i, s := range headers {
		cell := colRef(i+1) + "1"
		err := w.file.SetCellValue(sheet, cell, s)
		if err != nil {
			return err
		}
	}
	return nil
}
