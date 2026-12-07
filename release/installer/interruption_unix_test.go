//go:build darwin || linux

package main

import (
	"context"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestRecoverEmptyCandidateBeforeJournal(t *testing.T) {
	for _, operation := range []string{"install", "uninstall"} {
		t.Run(operation, func(t *testing.T) {
			l := testLocations(t)
			pkg := makeFixture(t, "0.91.0", "original")
			installFixture(t, l, pkg)
			stranded, err := os.MkdirTemp(l.transactionWork(), ".stage-*")
			if err != nil {
				t.Fatal(err)
			}
			if operation == "install" {
				installFixture(t, l, pkg)
				requireVersion(t, l, "0.91.0")
			} else if err := run(context.Background(), []string{"uninstall", "--data-dir", l.data}, io.Discard); err != nil {
				t.Fatal(err)
			}
			if _, err := os.Lstat(stranded); !os.IsNotExist(err) {
				t.Fatalf("uncommitted candidate remains: %v", err)
			}
		})
	}
}

func TestUnknownStageOutsideOrWithContentsIsPreserved(t *testing.T) {
	for _, outside := range []bool{false, true} {
		l := testLocations(t)
		pkg := makeFixture(t, "0.91.0", "original")
		installFixture(t, l, pkg)
		parent := l.transactionWork()
		if outside {
			parent = l.scratch()
		}
		dir, err := os.MkdirTemp(parent, ".stage-*")
		if err != nil {
			t.Fatal(err)
		}
		if !outside {
			if err := os.WriteFile(filepath.Join(dir, "foreign"), []byte("caller"), 0o600); err != nil {
				t.Fatal(err)
			}
		}
		if _, err := runFixture(t, l, pkg); err == nil || !strings.Contains(err.Error(), "cannot verify GridGrind work") {
			t.Fatalf("outside=%v: unproved work was not refused: %v", outside, err)
		}
		if _, err := os.Lstat(dir); err != nil {
			t.Fatalf("outside=%v: unproved work was changed: %v", outside, err)
		}
	}
}

func TestInstallResumesPublishedBootstrapAndPreservesUnprovedSibling(t *testing.T) {
	l := testLocations(t)
	for _, path := range []string{l.data, l.bin} {
		if err := prepareDirectory(path, true); err != nil {
			t.Fatal(err)
		}
	}
	unproved := filepath.Join(filepath.Dir(l.data), bootstrapPrefix+"caller")
	if err := os.Mkdir(unproved, 0o700); err != nil {
		t.Fatal(err)
	}
	sentinel := filepath.Join(unproved, "caller")
	if err := os.WriteFile(sentinel, []byte("preserve"), 0o600); err != nil {
		t.Fatal(err)
	}
	dataID, err := fileIdentity(l.data)
	if err != nil {
		t.Fatal(err)
	}
	s := &state{Schema: stateSchema, DataID: dataID, Bin: l.bin, Installed: make(map[string]generation)}
	if err := l.recordBootstrap(s); err != nil {
		t.Fatal(err)
	}
	staged := filepath.Join(filepath.Dir(l.data), s.BootstrapTemp)
	installFixture(t, l, makeFixture(t, "0.91.0", "original"))
	requireVersion(t, l, "0.91.0")
	if _, err := os.Lstat(staged); !os.IsNotExist(err) {
		t.Fatalf("published workspace remains at its staging path: %v", err)
	}
	if got, err := os.ReadFile(sentinel); err != nil || string(got) != "preserve" {
		t.Fatalf("unproved sibling was changed: %q, %v", got, err)
	}
}
