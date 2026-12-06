//go:build darwin || linux

package main

import (
	"errors"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestFrozenArchiveUsesProtectedTemporaryParent(t *testing.T) {
	unsafe := filepath.Join(physicalTempDir(t), "unsafe")
	if err := os.Mkdir(unsafe, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := os.Chmod(unsafe, 0o777); err != nil {
		t.Fatal(err)
	}
	t.Setenv("TMPDIR", unsafe)
	if frozen, err := newFrozenArchive(); err == nil {
		frozen.Close()
		t.Fatal("accepted an unprotected temporary parent")
	}
	if entries, err := os.ReadDir(unsafe); err != nil || len(entries) != 0 {
		t.Fatalf("writing before refusal left entries %v: %v", entries, err)
	}
	if err := os.Chmod(unsafe, 0o777|os.ModeSticky); err != nil {
		t.Fatal(err)
	}
	frozen, err := newFrozenArchive()
	if err != nil {
		t.Fatalf("refused a trusted sticky temporary parent: %v", err)
	}
	defer frozen.Close()
	if _, err := frozen.WriteString("only the handle exposes this archive"); err != nil {
		t.Fatal(err)
	}
	if entries, err := os.ReadDir(unsafe); err != nil || len(entries) != 0 {
		t.Fatalf("frozen archive is named in scratch directory: %v, %v", entries, err)
	}
}

func TestArchiveWritesUseRetainedExtractionDirectory(t *testing.T) {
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
	reader := extractor{root: root, prefix: "package", members: make(map[string]bool), remaining: 16}
	if err := reader.member("package/", true, 0o755, 0, strings.NewReader("")); err != nil {
		t.Fatal(err)
	}
	if err := reader.member("package/witness", false, 0o644, 14, strings.NewReader("retained bytes")); err != nil {
		t.Fatal(err)
	}
	// The old name can resolve to a different directory without changing
	// which object receives writes. Confirm the filesystem no-clobber
	// boundary independently of the extractor's duplicate-name check.
	if existing, err := root.OpenFile("witness", os.O_CREATE|os.O_WRONLY|os.O_EXCL, 0o644); !errors.Is(err, os.ErrExist) {
		if existing != nil {
			existing.Close()
		}
		t.Fatalf("exclusive create did not refuse an occupied entry: %v", err)
	}
	if data, err := os.ReadFile(filepath.Join(retained, "witness")); err != nil || string(data) != "retained bytes" {
		t.Fatalf("retained extraction directory got %q: %v", data, err)
	}
	if _, err := os.Stat(filepath.Join(stage, "witness")); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("write changed the replacement directory: %v", err)
	}
	if err := reader.member("package/too-large", false, 0o644, 3, strings.NewReader("big")); err == nil {
		t.Fatal("accepted a member beyond the expansion budget")
	}
}
