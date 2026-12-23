package main

import "testing"

func TestExport(t *testing.T) {
	testExport(t)
}

func TestExportV2(t *testing.T) {
	testExportV2(t)
}

func TestV2ErrorBounds(t *testing.T) {
	testV2ErrorBounds(t)
}

func TestExportToFileV2(t *testing.T) {
	testExportToFileV2(t)
}

func TestLiteralStringCapability(t *testing.T) {
	if SupportsLiteralStrings() != 1 {
		t.Fatal("Python cannot enable literal mode without the native capability")
	}
}
