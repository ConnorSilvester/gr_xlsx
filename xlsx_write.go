package gr_xlsx

import (
	"strconv"

	"github.com/xuri/excelize/v2"
)

type Workbook struct {
	file *excelize.File
}

type Style struct {
	Font Font
	Fill Fill
}

type Fill struct {
	Color string
}

type Font struct {
	Color string
	Bold  bool
}

func colRef(n int) string {
	var out []byte
	for n > 0 {
		n--
		out = append([]byte{byte('A' + n%26)}, out...)
		n /= 26
	}
	return string(out)
}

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

func New() *Workbook {
	workbook := &Workbook{}
	workbook.file = excelize.NewFile()

	return workbook
}

func (w *Workbook) Close() error {
	w.file.Close()

	return nil
}

func (w *Workbook) AddSheet(name string) error {
	_, err := w.file.NewSheet(name)

	return err
}

func (w *Workbook) SetSheetName(from string, to string) error {
	return w.file.SetSheetName(from, to)
}

func (w *Workbook) DeleteSheet(name string) error {
	return w.file.DeleteSheet(name)
}

func (w *Workbook) Save(filePath string) error {
	return w.file.SaveAs(filePath)
}

func (w *Workbook) SetCellValue(sheet string, col int, row int, value any) error {
	cell := colRef(col) + strconv.Itoa(row)
	return w.file.SetCellValue(sheet, cell, value)
}

func (w *Workbook) SetCellStyle(sheet string, col, row int, style Style) error {
	cell := colRef(col) + strconv.Itoa(row)

	id, err := w.file.NewStyle(toExcelizeStyle(style))
	if err != nil {
		return err
	}

	return w.file.SetCellStyle(sheet, cell, cell, id)
}

func (w *Workbook) SetColWidth(sheet string, col int, width float64) error {
	cell := colRef(col)
	return w.file.SetColWidth(sheet, cell, cell, width)
}

func (w *Workbook) SetColWidthRange(sheet string, startCol int, endCol int, width float64) error {
	startCell := colRef(startCol)
	endCell := colRef(endCol)
	return w.file.SetColWidth(sheet, startCell, endCell, width)
}

func (w *Workbook) SetActiveSheet(sheet string) error {
	index, err := w.file.GetSheetIndex(sheet)
	w.file.SetActiveSheet(index)
	return err
}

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
