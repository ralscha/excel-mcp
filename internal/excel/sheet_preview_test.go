package excel

import (
	"github.com/xuri/excelize/v2"
	"path/filepath"
	"testing"
)

func TestSparseSheetUsedRangeAndFirstRow(t *testing.T) {
	p := filepath.Join(t.TempDir(), "sparse.xlsx")
	f := excelize.NewFile()
	if _, err := f.NewSheet("empty"); err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellFormula("Sheet1", "C5", "1+1"); err != nil {
		t.Fatal(err)
	}
	if err := f.SetCellStr("Sheet1", "E8", "text"); err != nil {
		t.Fatal(err)
	}
	if err := f.SaveAs(p); err != nil {
		t.Fatal(err)
	}
	f.Close()
	m, err := GetWorkbookMetadata(p, true)
	if err != nil {
		t.Fatal(err)
	}
	if m.Sheets[0].UsedRange != "C5:E8" || m.Sheets[0].Range != "A1:E8" || m.Sheets[1].UsedRange != "" {
		t.Fatalf("bounds = %+v", m.Sheets)
	}
	row, err := FirstPopulatedRow(p, "Sheet1")
	if err != nil || row.Row != 5 || len(row.Cells) != 3 || row.Cells[2] != "=1+1" {
		t.Fatalf("row=%+v err=%v", row, err)
	}
	row, err = FirstPopulatedRow(p, "empty")
	if err != nil || row.Row != 0 || len(row.Cells) > 0 {
		t.Fatalf("empty row=%+v err=%v", row, err)
	}
}
