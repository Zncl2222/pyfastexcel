package core

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"math"
	"os"
	"runtime"
	"strconv"
	"unicode/utf8"

	"github.com/vmihailenco/msgpack/v5"
	"github.com/vmihailenco/msgpack/v5/msgpcode"
	"github.com/xuri/excelize/v2"
)

// The regular writer still owns all uncommon Excel escaping, validation
// diagnostics and feature-rich sheets. A retry always uses a fresh workbook
// and happens before committing any bytes to the destination.
var errUseStreamWriter = errors.New("use excelize row writer")

type directSheet struct {
	count int
	plain bool
	rows  []byte
}

func (ew *ExcelWriter) canStreamXML(w wireConfiguration) bool {
	n := len(ew.SheetOrder)
	if n == 0 || (n > 1 && len(w.SheetOffsets) != n) || len(ew.WireRowStream) < 65536 ||
		os.Getenv("PYFASTEXCEL_SEQUENTIAL") != "" || os.Getenv("PYFASTEXCEL_DISABLE_DIRECT") != "" {
		return false
	}
	large := false
	for i, key := range ew.SheetOrder {
		if i != 0 && key == "Sheet1" {
			return false
		}
		data := ew.Content[key.(string)].(map[string]interface{})
		if data["SheetVisible"] != true || data["WriterEngine"] != "StreamWriter" {
			return false
		}
		for _, k := range []string{"Data", "Table", "PivotTable", "Chart", "Comment", "GroupedRow", "GroupedCol"} {
			if v, ok := data[k].([]interface{}); !ok || len(v) > 0 {
				return false
			}
		}
		if v, ok := data["Height"].(map[string]interface{}); !ok || len(v) > 0 {
			return false
		}
		large = large || w.RowCounts[i] >= 1024
	}
	return large
}

func (ew *ExcelWriter) prepareDirectSheets(w wireConfiguration, plain []bool) error {
	ew.direct = make(map[string]directSheet, len(ew.SheetOrder))
	for i, key := range ew.SheetOrder {
		name := key.(string)
		if i == 0 && name != "Sheet1" {
			if err := ew.File.SetSheetName("Sheet1", name); err != nil {
				return err
			}
		} else if _, err := ew.File.NewSheet(name); err != nil {
			return err
		}
		sw, _, err := ew.prepareStreamWrite(name, ew.Content[name].(map[string]interface{}))
		if err != nil {
			return err
		}
		if err := sw.Flush(); err != nil {
			return err
		}
		if err := ew.File.SetSheetVisible(name, true); err != nil {
			return err
		}
		var start int64
		end := int64(len(ew.WireRowStream))
		if len(w.SheetOffsets) > 0 {
			start = w.SheetOffsets[i]
		}
		if i+1 < len(w.SheetOffsets) {
			end = w.SheetOffsets[i+1]
		}
		part := fmt.Sprintf("xl/worksheets/sheet%d.xml", i+1)
		ew.direct[part] = directSheet{count: w.RowCounts[i], plain: plain[i], rows: ew.WireRowStream[start:end]}
	}
	// Stream part creation order is deterministic only for new sheets.
	ids := ew.File.GetSheetMap()
	for i, key := range ew.SheetOrder {
		if ids[i+1] != key.(string) {
			return errUseStreamWriter
		}
	}
	return nil
}

// Ask excelize for the metadata and the blank worksheet. Stream only the
// rows into the final ZIP. The other members are copied without recompressing.
func (ew *ExcelWriter) streamXML(output io.Writer) (err error) {
	buf, err := ew.File.WriteToBuffer()
	if err != nil {
		return err
	}
	src, err := zip.NewReader(bytes.NewReader(buf.Bytes()), int64(buf.Len()))
	if err != nil {
		return err
	}
	dst := workbookZip(output)
	defer func() { err = errors.Join(err, dst.Close()) }()
	// Only the worksheet members use Create. The template's other
	// members use Copy and retain their original compressed bytes.
	workers := min(3, runtime.GOMAXPROCS(0)-1)
	if workers >= 2 && customCompressor == nil && os.Getenv("PYFASTEXCEL_SERIAL_ZIP") == "" && len(ew.WireRowStream) >= 1<<20 {
		dst.RegisterCompressor(zip.Deflate, func(out io.Writer) (io.WriteCloser, error) {
			return newParallelDeflater(out, workers)
		})
	}
	found := 0
	for _, entry := range src.File {
		sheet, ok := ew.direct[entry.Name]
		if !ok {
			if err := dst.Copy(entry); err != nil {
				return err
			}
			continue
		}
		found++
		file, err := entry.Open()
		if err != nil {
			return err
		}
		template, readErr := io.ReadAll(file)
		if err := errors.Join(readErr, file.Close()); err != nil {
			return err
		}
		marker := []byte("<sheetData></sheetData>")
		if bytes.Count(template, marker) != 1 {
			return errUseStreamWriter
		}
		cut := bytes.Index(template, marker) + len("<sheetData>")
		// Create uses the same default member header as excelize. Do not
		// re-encode the zero DOS timestamp from the parsed source header.
		member, err := dst.Create(entry.Name)
		if err != nil {
			return err
		}
		if _, err = member.Write(template[:cut]); err != nil {
			return err
		}
		if err = ew.directRows(member, sheet); err != nil {
			return err
		}
		if _, err = member.Write(template[cut:]); err != nil {
			return err
		}
	}
	if found != len(ew.direct) {
		return errUseStreamWriter
	}
	return nil
}

func styleAttr(n int) string {
	if n == 0 {
		return ""
	}
	return ` s="` + strconv.Itoa(n) + `"`
}

func (ew *ExcelWriter) directRows(out io.Writer, sheet directSheet) error {
	input := bytes.NewReader(sheet.rows)
	dec := msgpack.NewDecoder(input)
	attr := make([]string, len(ew.WireStyleIDs))
	for i, id := range ew.WireStyleIDs {
		attr[i] = styleAttr(id)
	}
	defaultAttr := styleAttr(ew.StyleIDs["DEFAULT_STYLE"])
	var cols []string
	var digits [12]byte
	buf := make([]byte, 0, 256<<10)
	var cell scalarXML
	for row := 1; row <= sheet.count; row++ {
		width, err := dec.DecodeArrayLen()
		if err != nil || width < 0 || width > maxExcelCols {
			return errUseStreamWriter
		}
		for len(cols) < width {
			col, err := excelize.ColumnNumberToName(len(cols) + 1)
			if err != nil {
				return err
			}
			cols = append(cols, `<c r="`+col)
		}
		nr := strconv.AppendInt(digits[:0], int64(row), 10)
		buf = append(buf, `<row r="`...)
		buf = append(buf, nr...)
		buf = append(buf, `">`...)
		for col := 0; col < width; col++ {
			if len(buf) >= 192<<10 {
				if _, err := out.Write(buf); err != nil {
					return err
				}
				buf = buf[:0]
			}
			code, err := dec.PeekCode()
			if err != nil {
				return errUseStreamWriter
			}
			if code == msgpcode.Nil {
				if err := dec.DecodeNil(); err != nil {
					return errUseStreamWriter
				}
				continue
			}
			style := ""
			if !sheet.plain {
				length, err := dec.DecodeArrayLen()
				if err != nil || (length != 2 && length != 0) {
					return errUseStreamWriter
				}
				if length == 0 {
					style = defaultAttr
					cell.kind = msgpcode.Str8
					cell.text = cell.text[:0]
				} else {
					if err := cell.read(dec); err != nil {
						return errUseStreamWriter
					}
					code, err := dec.PeekCode()
					if err != nil || !isIntegerCode(code) {
						return errUseStreamWriter
					}
					id, err := dec.DecodeUint64()
					if err != nil || id >= uint64(len(attr)) {
						return errUseStreamWriter
					}
					style = attr[id]
				}
			} else if err := cell.read(dec); err != nil {
				return errUseStreamWriter
			}
			buf = append(buf, cols[col]...)
			buf = append(buf, nr...)
			buf = append(buf, '"')
			buf = append(buf, style...)
			buf, err = cell.appendTo(buf, !sheet.plain && !ew.literalStrings)
			if err != nil {
				return err
			}
		}
		buf = append(buf, `</row>`...)
	}
	if input.Len() != 0 {
		return fmt.Errorf("unexpected trailing PFX2 row data: %w", errUseStreamWriter)
	}
	_, err := out.Write(buf)
	return err
}

// Decode directly into reusable storage. Keep the same scalar whitelist as
// decodeWireScalar and let msgpack handle the lengths and integer formats.
type scalarXML struct {
	kind    byte
	number  uint64
	real    float64
	text    []byte
	escaped bytes.Buffer
}

func (v *scalarXML) read(d *msgpack.Decoder) error {
	c, err := d.PeekCode()
	if err != nil {
		return err
	}
	v.kind = c
	switch {
	case c == msgpcode.Nil:
		return d.DecodeNil()
	case c == msgpcode.True || c == msgpcode.False:
		_, err = d.DecodeBool()
	case isIntegerCode(c):
		v.number, err = d.DecodeUint64()
	case c == msgpcode.Double || c == msgpcode.Float:
		v.real, err = d.DecodeFloat64()
		if math.IsInf(v.real, 0) || math.IsNaN(v.real) {
			return errUseStreamWriter
		}
	case msgpcode.IsString(c):
		n, e := d.DecodeBytesLen()
		if e != nil || n < 0 || n > excelize.TotalCellChars {
			return errUseStreamWriter
		}
		if cap(v.text) < n {
			v.text = make([]byte, n, max(n, 64))
		}
		v.text = v.text[:n]
		err = d.ReadFull(v.text)
	default:
		return errUseStreamWriter
	}
	return err
}

func (v *scalarXML) appendTo(buf []byte, styled bool) ([]byte, error) {
	switch v.kind {
	case msgpcode.Nil:
		return append(buf, `></c>`...), nil
	case msgpcode.True:
		return append(buf, ` t="b"><v>1</v></c>`...), nil
	case msgpcode.False:
		return append(buf, ` t="b"><v>0</v></c>`...), nil
	case msgpcode.Float, msgpcode.Double:
		buf = append(buf, `><v>`...)
		buf = strconv.AppendFloat(buf, v.real, 'f', -1, 64)
	default:
		if msgpcode.IsString(v.kind) {
			return v.appendText(buf, styled)
		}
		buf = append(buf, `><v>`...)
		if v.kind == msgpcode.Uint64 {
			buf = strconv.AppendUint(buf, v.number, 10)
		} else {
			buf = strconv.AppendInt(buf, int64(v.number), 10)
		}
	}
	return append(buf, `</v></c>`...), nil
}

func xmlSpace(b byte) bool { return b == ' ' || b == '\n' || b == '\t' || b == '\r' }

func (v *scalarXML) appendText(buf []byte, styled bool) ([]byte, error) {
	text := v.text
	formula := styled && len(text) > 0 && text[0] == '='
	if formula {
		text = text[1:]
		if len(text) == 0 {
			return append(buf, `></c>`...), nil
		}
	} else if bytes.Contains(text, []byte("_x")) {
		return nil, errUseStreamWriter
	}
	// Excelize 2.11 checks boundary whitespace before XML escaping.
	preserve := len(text) != 0 && (xmlSpace(text[0]) || xmlSpace(text[len(text)-1]))
	if !utf8.Valid(text) {
		return nil, errUseStreamWriter
	}
	for _, b := range text {
		if b < ' ' || b == '&' || b == '<' || b == '>' || b == '"' || b == '\'' || b == 0xef {
			v.escaped.Reset()
			if formula {
				if err := xml.EscapeText(&v.escaped, text); err != nil {
					return nil, err
				}
			} else {
				enc := xml.NewEncoder(&v.escaped)
				if err := enc.EncodeToken(xml.CharData(text)); err != nil {
					return nil, err
				}
				if err := enc.Flush(); err != nil {
					return nil, err
				}
			}
			text = v.escaped.Bytes()
			break
		}
	}
	if formula {
		buf = append(buf, ` t="str"><f>`...)
		buf = append(buf, text...)
		return append(buf, `</f></c>`...), nil
	}
	buf = append(buf, ` t="inlineStr"><is><t`...)
	if preserve {
		buf = append(buf, ` xml:space="preserve"`...)
	}
	buf = append(buf, '>')
	buf = append(buf, text...)
	return append(buf, `</t></is></c>`...), nil
}
