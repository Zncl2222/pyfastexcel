package core

import (
	"bytes"
	"compress/flate"
	"io"
)

// A Flush ends on a byte boundary with BFINAL unset. Concatenate the
// independent blocks in input order, then finish with one empty stored
// block (RFC 1951). zip.Writer owns CRC32 and both size counters.
// No shared dictionary: history restarts once per MiB.
const deflateBlockSize = 1 << 20

type flateBlock struct {
	data       []byte
	compressed bytes.Buffer
	encoder    *flate.Writer
	done       chan error
}

func (b *flateBlock) run() {
	b.compressed.Reset()
	b.encoder.Reset(&b.compressed)
	_, err := b.encoder.Write(b.data)
	if err == nil {
		err = b.encoder.Flush()
	}
	b.done <- err
}

type parallelDeflater struct {
	out           io.Writer
	pending, free []*flateBlock
	current       *flateBlock
	err           error
}

func newParallelDeflater(out io.Writer, workers int) (*parallelDeflater, error) {
	w := &parallelDeflater{out: out}
	for i := 0; i < workers; i++ {
		// Go 1.27 uses a faster, lower-ratio codec for levels 1-6.
		// Level 7 keeps repetitive XLSX rows close to their previous size.
		enc, err := flate.NewWriter(io.Discard, 7)
		if err != nil {
			return nil, err
		}
		w.free = append(w.free, &flateBlock{data: make([]byte, 0, deflateBlockSize), encoder: enc, done: make(chan error, 1)})
	}
	return w, nil
}

func (w *parallelDeflater) drainOne() {
	b := w.pending[0]
	w.pending = w.pending[1:]
	err := <-b.done
	if w.err == nil {
		w.err = err
	}
	if w.err == nil {
		_, w.err = b.compressed.WriteTo(w.out)
	}
	b.data = b.data[:0]
	w.free = append(w.free, b)
}

func (w *parallelDeflater) submit() {
	b := w.current
	w.pending = append(w.pending, b)
	w.current = nil
	go b.run()
}

func (w *parallelDeflater) Write(p []byte) (int, error) {
	n := len(p)
	for len(p) > 0 {
		if w.current == nil {
			if len(w.free) == 0 {
				w.drainOne()
			}
			if w.err != nil {
				return n - len(p), w.err
			}
			i := len(w.free) - 1
			w.current = w.free[i]
			w.free = w.free[:i]
		}
		b := w.current
		take := min(len(p), cap(b.data)-len(b.data))
		b.data = append(b.data, p[:take]...)
		p = p[take:]
		if len(b.data) == cap(b.data) {
			w.submit()
		}
	}
	return n, nil
}

func (w *parallelDeflater) Close() error {
	if w.current != nil {
		w.submit()
	}
	for len(w.pending) > 0 {
		w.drainOne()
	}
	if w.err == nil {
		n, err := w.out.Write([]byte{1, 0, 0, 255, 255})
		if err == nil && n != 5 {
			return io.ErrShortWrite
		}
		return err
	}
	return w.err
}
