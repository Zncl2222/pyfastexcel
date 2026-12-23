//go:build pfx_fastzip

package core

import (
	"archive/zip"
	"io"

	kpflate "github.com/klauspost/compress/flate"
)

const fastZipSupported = true

func fastZipCompressor(level int) zip.Compressor {
	return func(out io.Writer) (io.WriteCloser, error) {
		return kpflate.NewWriter(out, level)
	}
}
