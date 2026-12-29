// Run as a named test file from the pinned Excelize module. No floating dependency.
package workload_test

import (
	"bytes"
	"fmt"
	"os"
	"path/filepath"
	"strconv"
	"testing"

	"github.com/xuri/excelize/v2"
)

func writeWorkbook(t testing.TB, rows int) *bytes.Buffer {
	f := excelize.NewFile()
	defer func() {
		if err := f.Close(); err != nil {
			t.Fatal(err)
		}
	}()
	for row := 1; row <= rows; row++ {
		for col := 1; col <= 16; col++ {
			cell, err := excelize.CoordinatesToCellName(col, row)
			if err != nil {
				t.Fatal(err)
			}
			var value any
			if col%4 == 0 {
				value = row * col
			} else {
				value = fmt.Sprintf("R%dC%d", row, col)
			}
			if err := f.SetCellValue("Sheet1", cell, value); err != nil {
				t.Fatal(err)
			}
		}
	}
	buffer, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	return buffer
}

func verify(t *testing.T, path string, rows int) {
	t.Helper()
	f, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer func() {
		if err := f.Close(); err != nil {
			t.Error(err)
		}
	}()
	if sheets := f.GetSheetList(); len(sheets) != 1 || sheets[0] != "Sheet1" {
		t.Fatalf("%s: unexpected sheets %v", path, sheets)
	}
	data, err := f.GetRows("Sheet1", excelize.Options{RawCellValue: true})
	if err != nil || len(data) != rows {
		t.Fatalf("%s: got %d rows, expected %d, err=%v", path, len(data), rows, err)
	}
	for i, row := range data {
		if len(row) != 16 {
			t.Fatalf("%s: row %d contains %d cells", path, i+1, len(row))
		}
		for j, value := range row {
			cell, err := excelize.CoordinatesToCellName(j+1, i+1)
			if err != nil {
				t.Fatal(err)
			}
			kind, err := f.GetCellType("Sheet1", cell)
			if err != nil {
				t.Fatal(err)
			}
			want := fmt.Sprintf("R%dC%d", i+1, j+1)
			valid := kind == excelize.CellTypeSharedString || kind == excelize.CellTypeInlineString
			if (j+1)%4 == 0 {
				want = strconv.Itoa((i + 1) * (j + 1))
				// An omitted OOXML type attribute also denotes a number.
				valid = kind == excelize.CellTypeNumber || kind == excelize.CellTypeUnset
			}
			if !valid || value != want {
				t.Fatalf("%s %s: expected %q, got %q (type %v)", path, cell, want, value, kind)
			}
		}
	}
	t.Logf("verified %s", path)
}

func TestWorkbookInterop(t *testing.T) {
	dir := os.Getenv("WORKLOAD_DIR")
	if dir == "" {
		t.Fatal("WORKLOAD_DIR must contain the exported .NET workbooks")
	}
	for _, rows := range []int{128, 1024} {
		suffix := fmt.Sprintf("-%dx16.xlsx", rows)
		buffer := writeWorkbook(t, rows)
		if err := os.WriteFile(filepath.Join(dir, "Excelize-Go"+suffix), buffer.Bytes(), 0o600); err != nil {
			t.Fatal(err)
		}
		for _, name := range []string{"Excelize-Go", "Excelze.Net", "ClosedXML", "XLibur", "OpenXmlSdk"} {
			verify(t, filepath.Join(dir, name+suffix), rows)
		}
	}
}

func BenchmarkWorkbook(b *testing.B) {
	for _, rows := range []int{128, 1024} {
		b.Run(fmt.Sprintf("%dx16", rows), func(b *testing.B) {
			b.ReportAllocs()
			var size int
			for b.Loop() {
				size = writeWorkbook(b, rows).Len()
			}
			b.ReportMetric(float64(size), "xlsx-bytes/op")
		})
	}
}
