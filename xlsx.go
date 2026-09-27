package gr_xlsx

import (
	"github.com/xuri/excelize/v2"
)

type Workbook struct {
	file *excelize.File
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
