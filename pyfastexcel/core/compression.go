package core

import (
	"archive/zip"
	"fmt"
	"io"
	"os"
	"strconv"
	"sync"

	"github.com/xuri/excelize/v2"
)

// Unset uses the standard library. Large direct worksheets may use
// parallel level-7 DEFLATE with a fresh dictionary per MiB. A setting
// from 1 through 9 selects klauspost/compress in a fast-zip build.
const zipLevelEnvVar = "PYFASTEXCEL_ZIP_LEVEL"

var configureZipOnce sync.Once
var customCompressor zip.Compressor

// configureZipCompression applies PYFASTEXCEL_ZIP_LEVEL once per process.
// Only a factory is shared. Writers and compressors belong to a single ZIP.
func configureZipCompression() {
	configureZipOnce.Do(func() {
		raw := os.Getenv(zipLevelEnvVar)
		if raw == "" {
			return
		}
		level, err := strconv.Atoi(raw)
		if err != nil || level < 1 || level > 9 {
			fmt.Fprintf(
				os.Stderr,
				"pyfastexcel: ignoring %s=%q (expected an integer from 1 to 9)\n",
				zipLevelEnvVar,
				raw,
			)
			return
		}
		if !fastZipSupported {
			fmt.Fprintf(
				os.Stderr,
				"pyfastexcel: %s is set but this native library was built without fast-zip support\n",
				zipLevelEnvVar,
			)
			return
		}
		customCompressor = fastZipCompressor(level)
	})
}

// Never replace archive/zip's process-wide registry or disable linker checks.
func workbookZip(w io.Writer) *zip.Writer {
	out := zip.NewWriter(w)
	if customCompressor != nil {
		out.RegisterCompressor(zip.Deflate, customCompressor)
	}
	return out
}

func newWorkbookFile() *excelize.File {
	f := excelize.NewFile()
	if customCompressor != nil {
		f.SetZipWriter(func(w io.Writer) excelize.ZipWriter { return workbookZip(w) })
	}
	return f
}
