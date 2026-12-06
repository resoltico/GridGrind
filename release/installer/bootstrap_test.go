package main

import (
	"bytes"
	"errors"
	"os"
	"path/filepath"
	"testing"
)

func TestUninstallResumesEitherSideOfBootstrapPublication(t *testing.T) {
	for _, test := range []struct {
		name      string
		inBin     bool
		published bool
	}{
		{name: "parent/before-publication"},
		{name: "parent/after-publication", published: true},
		{name: "bin/before-publication", inBin: true},
		{name: "bin/after-publication", inBin: true, published: true},
	} {
		t.Run(test.name, func(t *testing.T) {
			parent, err := filepath.EvalSymlinks(t.TempDir())
			if err != nil {
				t.Fatal(err)
			}
			l := locations{data: filepath.Join(parent, "data"), bin: filepath.Join(parent, "bin")}
			for _, dir := range []string{l.data, l.bin} {
				if err := prepareDirectory(dir, true); err != nil {
					t.Fatal(err)
				}
			}
			dataID, err := fileIdentity(l.data)
			if err != nil {
				t.Fatal(err)
			}
			s := &state{Schema: stateSchema, DataID: dataID, DataCreated: true,
				Bin: l.bin, Installed: make(map[string]generation)}
			if _, err := l.recordBootstrapAt(s, test.inBin); err != nil {
				t.Fatal(err)
			}
			staged := l.bootstrapPath(s)
			if test.published {
				if err := publishPath(staged, l.scratch(), false); err != nil {
					t.Fatal(err)
				}
			}
			var result bytes.Buffer
			if err := uninstallRelease(l, true, &result); err != nil {
				t.Fatal(err)
			}
			for _, path := range []string{staged, l.data} {
				if _, err := os.Lstat(path); !errors.Is(err, os.ErrNotExist) {
					t.Fatalf("interrupted bootstrap survived uninstall at %q: %v", path, err)
				}
			}
			if _, err := os.Stat(l.bin); err != nil {
				t.Fatalf("existing shared bin directory changed: %v", err)
			}
			if result.String() != "GridGrind was removed.\n" {
				t.Fatalf("unexpected result: %q", &result)
			}
		})
	}
}

func TestBootstrapRefusesForeignDataBeforePublishingScratch(t *testing.T) {
	parent, err := filepath.EvalSymlinks(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	l := locations{data: filepath.Join(parent, "data"), bin: filepath.Join(parent, "bin")}
	for _, dir := range []string{l.data, l.bin} {
		if err := prepareDirectory(dir, true); err != nil {
			t.Fatal(err)
		}
	}
	id, err := fileIdentity(l.data)
	if err != nil {
		t.Fatal(err)
	}
	s := &state{Schema: stateSchema, DataID: id, Bin: l.bin, Installed: make(map[string]generation)}
	if err := l.recordBootstrap(s); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(l.data, "active"), []byte("caller"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := l.finishBootstrap(s); err == nil {
		t.Fatal("foreign content did not stop bootstrap")
	}
	if _, err := os.Lstat(l.scratch()); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("scratch published before refusal: %v", err)
	}
}
