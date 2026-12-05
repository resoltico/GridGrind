package main

import (
	"errors"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestArchiveWritesUseTheRetainedExtractionDirectory(t *testing.T) {
	parent := t.TempDir()
	stage := filepath.Join(parent, "stage")
	if err := os.Mkdir(stage, 0o700); err != nil {
		t.Fatal(err)
	}
	root, err := os.OpenRoot(stage)
	if err != nil {
		t.Fatal(err)
	}
	defer root.Close()
	retained := filepath.Join(parent, "retained")
	if err := os.Rename(stage, retained); err != nil {
		t.Fatal(err)
	}
	if err := os.Mkdir(stage, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := writeMember(root, strings.NewReader(""), "package", true, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := writeMember(root, strings.NewReader("retained bytes"), "package/witness", false, 0o644); err != nil {
		t.Fatal(err)
	}
	if err := writeMember(root, strings.NewReader("other bytes"), "package/witness", false, 0o644); !errors.Is(err, os.ErrExist) {
		t.Fatalf("exclusive create did not refuse an occupied entry: %v", err)
	}
	if data, err := os.ReadFile(filepath.Join(retained, "package", "witness")); err != nil || string(data) != "retained bytes" {
		t.Fatalf("retained extraction directory got %q: %v", data, err)
	}
	if _, err := os.Stat(filepath.Join(stage, "package")); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("write changed the replacement directory: %v", err)
	}
}
