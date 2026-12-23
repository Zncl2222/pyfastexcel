package core

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestNoColorUsesDefaultCellFill(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	for _, color := range []interface{}{nil, "DDDDDD"} {
		fill := cellFillStyle(map[string]interface{}{
			"Type": "pattern", "Pattern": float64(1), "Color": color,
		})
		if color == nil && fill.Type != "" {
			t.Fatalf("uncolored pattern has type %q", fill.Type)
		}
		if color != nil && (fill.Type != "pattern" || len(fill.Color) != 1 || fill.Color[0] != color) {
			t.Fatalf("explicit fill changed: %#v", fill)
		}
		if _, err := f.NewStyle(&excelize.Style{Fill: fill}); err != nil {
			t.Fatal(err)
		}
	}
	buf, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	book, err := zip.NewReader(bytes.NewReader(buf.Bytes()), int64(buf.Len()))
	if err != nil {
		t.Fatal(err)
	}
	var styles struct {
		Fills []struct {
			Pattern  *struct{} `xml:"patternFill"`
			Gradient *struct{} `xml:"gradientFill"`
		} `xml:"fills>fill"`
	}
	src, err := book.Open("xl/styles.xml")
	if err != nil {
		t.Fatal(err)
	}
	defer src.Close()
	if err := xml.NewDecoder(src).Decode(&styles); err != nil {
		t.Fatal(err)
	}
	if len(styles.Fills) < 3 {
		t.Fatal("missing explicit fill")
	}
	for i, fill := range styles.Fills {
		if fill.Pattern == nil && fill.Gradient == nil {
			t.Fatalf("empty fill %d", i)
		}
	}
}
