package core

import (
	"archive/zip"
	"bytes"
	"compress/flate"
	"crypto/rand"
	"errors"
	"fmt"
	"io"
	"math"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"sync"
	"testing"

	"github.com/vmihailenco/msgpack/v5"
)

func directTestInput(t *testing.T, plain bool, extra any) []byte {
	t.Helper()
	values := []any{
		"", "=", "=A2+1", "=IF(A1<2,\"<a&b>\",\"'\")", " 台北 \t", "x\n", "\r\n中文", "é😉𐐀", " &<'\"> ",
		"\t", "\x01", "\uFFFF", "\uFFFE", nil, true, false, int64(math.MinInt64), int32(-1),
		float32(1.25), float64(1e-60), math.Copysign(0, -1), int8(-33), int16(-700), uint64(math.MaxUint64), uint32(math.MaxUint32),
		127, 128, 255, 256, 99999, 0, 1, 2, 3, 11.765, extra,
	}
	if !plain {
		for i, x := range values {
			values[i] = []any{x, i % 2}
		}
		values = append(values, nil, []any{})
	}
	rows := make([]any, 1040)
	for i := range rows {
		rows[i] = values
	}
	rows[12] = []any{}
	rows[16] = values[:1]
	raw := newPFX2TestPayload(t, "StreamWriter", plain, rows, nil)
	return mutatePFX2TestMetadata(t, raw, func(m map[string]any) {
		data := m["content"].(map[string]any)["Sheet1"].(map[string]any)
		data["GroupedRow"] = []any{}
		data["GroupedCol"] = []any{}
	})
}

func unpackDirect(t *testing.T, data []byte) map[string][]byte {
	t.Helper()
	z, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	out := map[string][]byte{}
	for _, f := range z.File {
		r, err := f.Open()
		if err != nil {
			t.Fatal(err)
		}
		out[f.Name], err = io.ReadAll(r)
		if err != nil {
			t.Fatal(err)
		}
		if err := r.Close(); err != nil {
			t.Fatal(err)
		}
	}
	return out
}

func TestDirectMatchesExcelize(t *testing.T) {
	for _, plain := range []bool{false, true} {
		t.Run(fmt.Sprintf("plain=%t", plain), func(t *testing.T) {
			t.Setenv("PYFASTEXCEL_DISABLE_DIRECT", "")
			t.Setenv("PYFASTEXCEL_SEQUENTIAL", "")
			input := directTestInput(t, plain, "蔡")
			w, build, err := prepareWorkbookPayload(input)
			if err != nil {
				t.Fatal(err)
			}
			defer w.File.Close()
			w.allowDirect = true
			if err := build(); err != nil || len(w.direct) != 1 {
				t.Fatalf("expected direct writer, err %v", err)
			}
			got, err := w.writeToBytes()
			if err != nil {
				t.Fatal(err)
			}
			want, err := writeExcelV2(input, false)
			if err != nil {
				t.Fatal(err)
			}
			expected := unpackDirect(t, want)
			result := unpackDirect(t, got)
			if !reflect.DeepEqual(expected, result) {
				for name, part := range expected {
					if bytes.Equal(part, result[name]) {
						continue
					}
					for i := 0; i < min(len(part), len(result[name])); i++ {
						if part[i] != result[name][i] {
							t.Fatalf("%s at %d: want %q, got %q", name, i, part[i:min(i+100, len(part))], result[name][i:min(i+100, len(result[name]))])
						}
					}
					t.Fatalf("%s length mismatch", name)
				}
				t.Fatal("extra part")
			}
		})
	}
}

func TestDirectFallbackAndErrorCleanup(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("TMPDIR", dir)
	t.Setenv("PYFASTEXCEL_DISABLE_DIRECT", "")
	t.Setenv("PYFASTEXCEL_SEQUENTIAL", "")
	root, err := os.OpenRoot(dir)
	if err != nil {
		t.Fatal(err)
	}
	defer root.Close()
	const filename = "old.xlsx"
	target := filepath.Join(dir, filename)
	input := directTestInput(t, false, "_x0041_")
	if _, err := writeExcelV2(input, true); !errors.Is(err, errUseStreamWriter) {
		t.Fatalf("missing fallback %v", err)
	}
	want, err := writeExcelV2(input, false)
	if err != nil {
		t.Fatal(err)
	}
	retried, err := WriteExcelV2(input)
	if err != nil || !reflect.DeepEqual(unpackDirect(t, retried), unpackDirect(t, want)) {
		t.Fatalf("byte export retry did not match excelize: %v", err)
	}
	if err := WriteExcelV2ToFile(input, target); err != nil {
		t.Fatal(err)
	}
	got, err := root.ReadFile(filename)
	if err != nil || !reflect.DeepEqual(unpackDirect(t, got), unpackDirect(t, want)) {
		t.Fatal("retry did not match excelize")
	}
	valid := directTestInput(t, false, "ok")
	invalid := []byte{}
	for _, bad := range [][]byte{valid[:len(valid)-5], append(bytes.Clone(valid), 0xc0), append(bytes.Clone(valid[:len(valid)-1]), 0xc1), append(bytes.Clone(valid[:len(valid)-1]), 0xff)} {
		if err := WriteExcelV2ToFile(bad, target); err == nil {
			t.Fatal("accepted malformed rows")
		}
		invalid, err = root.ReadFile(filename)
		if err != nil || !bytes.Equal(invalid, got) {
			t.Fatal("destination changed on failure")
		}
	}
	files, err := os.ReadDir(dir)
	if err != nil || len(files) != 1 {
		t.Fatalf("leaked temp files %v %v", files, err)
	}
}

type failedDeflateOutput struct{}

func (failedDeflateOutput) Write([]byte) (int, error) { return 0, io.ErrClosedPipe }

func TestParallelDeflateBoundaries(t *testing.T) {
	input := make([]byte, 5*deflateBlockSize+13)
	if _, err := rand.Read(input); err != nil {
		t.Fatal(err)
	}
	for _, n := range []int{0, 1, deflateBlockSize - 1, deflateBlockSize, deflateBlockSize + 1, len(input)} {
		var dst bytes.Buffer
		w, err := newParallelDeflater(&dst, 3)
		if err != nil {
			t.Fatal(err)
		}
		for i := 0; i < n; i += 52471 {
			p := input[i:min(i+52471, n)]
			count, err := w.Write(p)
			if err != nil || count != len(p) {
				t.Fatalf("write %d: %v", n, err)
			}
		}
		if err := w.Close(); err != nil {
			t.Fatal(err)
		}
		r := flate.NewReader(&dst)
		result, err := io.ReadAll(r)
		if err != nil || !bytes.Equal(result, input[:n]) || dst.Len() != 0 {
			t.Fatalf("invalid output %d: %v", n, err)
		}
		if err := r.Close(); err != nil {
			t.Fatal(err)
		}
	}
	w, err := newParallelDeflater(failedDeflateOutput{}, 2)
	if err != nil {
		t.Fatal(err)
	}
	if _, err = w.Write(input); !errors.Is(err, io.ErrClosedPipe) {
		t.Fatalf("write error %v", err)
	}
	if err = w.Close(); !errors.Is(err, io.ErrClosedPipe) {
		t.Fatalf("close error %v", err)
	}
}

func TestDirectConcurrentExports(t *testing.T) {
	raw := directTestInput(t, false, strings.Repeat("測", 320))
	var wg sync.WaitGroup
	for i := 0; i < 3; i++ {
		wg.Add(1)
		go func() {
			defer wg.Done()
			data, err := WriteExcelV2(raw)
			if err != nil {
				t.Error(err)
				return
			}
			if len(unpackDirect(t, data)["xl/worksheets/sheet1.xml"]) == 0 {
				t.Error("worksheet missing")
			}
		}()
	}
	wg.Wait()
}

func TestDirectRenamedSheetsMatchStreamWriter(t *testing.T) {
	t.Setenv("PYFASTEXCEL_DISABLE_DIRECT", "")
	t.Setenv("PYFASTEXCEL_SEQUENTIAL", "")
	input := newMultiSheetPFX2Payload(t, multiSheetTestRows(3, 1400), nil)
	input = mutatePFX2TestMetadata(t, input, func(m map[string]any) {
		content := m["content"].(map[string]any)
		for _, data := range content {
			sheet := data.(map[string]any)
			sheet["GroupedRow"] = []any{}
			sheet["GroupedCol"] = []any{}
		}
		content["Summary"] = content["Sheet1"]
		delete(content, "Sheet1")
		m["sheet_order"].([]any)[0] = "Summary"
	})
	w, build, err := prepareWorkbookPayload(input)
	if err != nil {
		t.Fatal(err)
	}
	defer w.File.Close()
	w.allowDirect = true
	if err := build(); err != nil || len(w.direct) != 3 {
		t.Fatalf("expected three direct worksheets, got %d: %v", len(w.direct), err)
	}
	got, err := w.writeToBytes()
	if err != nil {
		t.Fatal(err)
	}
	want, err := writeExcelV2(input, false)
	if err != nil {
		t.Fatal(err)
	}
	if !reflect.DeepEqual(unpackDirect(t, got), unpackDirect(t, want)) {
		t.Fatal("renamed multi-sheet export differs from the stream writer")
	}
}

func TestDirectSheetEligibility(t *testing.T) {
	t.Setenv("PYFASTEXCEL_DISABLE_DIRECT", "")
	t.Setenv("PYFASTEXCEL_SEQUENTIAL", "")
	sheet := newStreamWriterSheet([]any{}, []any{})
	sheet["GroupedRow"] = []any{}
	sheet["GroupedCol"] = []any{}
	w := ExcelWriter{
		SheetOrder:    []any{"Summary", "Details"},
		Content:       map[string]any{"Summary": sheet, "Details": sheet},
		WireRowStream: make([]byte, 65536),
	}
	cfg := wireConfiguration{RowCounts: []int{1024, 1}, SheetOffsets: []int64{0, 65534}}
	if !w.canStreamXML(cfg) {
		t.Fatal("ordinary visible sheets should use direct output")
	}
	for key, value := range map[string]any{"SheetVisible": false, "Height": map[string]any{"1": 30}} {
		prev := sheet[key]
		sheet[key] = value
		if w.canStreamXML(cfg) {
			t.Fatalf("direct output would ignore %s", key)
		}
		sheet[key] = prev
	}
	w.SheetOrder[1] = "Sheet1"
	if w.canStreamXML(cfg) {
		t.Fatal("a displaced default sheet requires the stream writer")
	}
}

func TestDirectRowsFallback(t *testing.T) {
	w := ExcelWriter{WireStyleIDs: []int{0}}
	for name, row := range map[string][]byte{
		"missing row":   nil,
		"missing cell":  {0x91},
		"missing value": {0x91, 0x92},
		"missing style": {0x91, 0x92, 1},
		"unknown style": {0x91, 0x92, 1, 1},
	} {
		if err := w.directRows(io.Discard, directSheet{count: 1, rows: row}); !errors.Is(err, errUseStreamWriter) {
			t.Errorf("%s: expected fallback, got %v", name, err)
		}
	}
	for _, value := range []any{math.Inf(1), math.NaN(), strings.Repeat("a", 32768), string([]byte{0xff}), []int{1}} {
		rows, err := msgpack.Marshal([]any{value})
		if err != nil {
			t.Fatal(err)
		}
		if err := w.directRows(io.Discard, directSheet{count: 1, rows: rows, plain: true}); !errors.Is(err, errUseStreamWriter) {
			t.Errorf("%T: expected fallback, got %v", value, err)
		}
	}
}

func TestDirectWriteFailure(t *testing.T) {
	w := ExcelWriter{}
	row, err := msgpack.Marshal([]any{strings.Repeat("a", 30000)})
	if err != nil {
		t.Fatal(err)
	}
	sheet := directSheet{count: 10, plain: true, rows: bytes.Repeat(row, 10)}
	if err := w.directRows(failedDeflateOutput{}, sheet); !errors.Is(err, io.ErrClosedPipe) {
		t.Fatalf("lost mid-sheet output error: %v", err)
	}
}

type shortDeflateOutput struct{}

func (shortDeflateOutput) Write([]byte) (int, error) { return 0, nil }

func TestParallelDeflateShortTrailer(t *testing.T) {
	w, err := newParallelDeflater(shortDeflateOutput{}, 2)
	if err != nil {
		t.Fatal(err)
	}
	if err := w.Close(); !errors.Is(err, io.ErrShortWrite) {
		t.Fatalf("lost trailer write error: %v", err)
	}
}

func TestRejectNonBooleanLiteralMode(t *testing.T) {
	input := newPFX2TestPayload(t, "StreamWriter", true, []any{[]any{"=1+1"}}, nil)
	input = mutatePFX2TestMetadata(t, input, func(m map[string]any) {
		m["_pyfastexcel_literal_strings"] = "false"
	})
	if _, err := WriteExcelV2(input); err == nil || !strings.Contains(err.Error(), "must be boolean") {
		t.Fatalf("wrong literal mode error: %v", err)
	}
}
