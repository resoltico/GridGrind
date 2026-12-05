package main

import (
	"archive/zip"
	"bytes"
	"crypto/sha256"
	"encoding/json"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
)

func TestMarkedArchiveRefusesBeforeInstallationAndRetainsProvenance(t *testing.T) {
	target := map[string]string{"amd64": "windows-x64", "arm64": "windows-arm64"}[runtime.GOARCH]
	archive := zipBytes(t, packageMembers((identity{Target: target}).machine()))
	pins := identity{target, "1.0.0", int64(len(archive)), fmt.Sprintf("%x", sha256.Sum256(archive)), fmt.Sprintf("%x", sha256.Sum256(jar))}
	source := filepath.Join(t.TempDir(), "candidate.zip")
	if err := os.WriteFile(source, archive, 0o600); err != nil {
		t.Fatal(err)
	}
	verified := false
	if err := withVerifiedFile(source, pins, func(*zip.Reader) error { verified = true; return nil }); err != nil || !verified {
		t.Fatalf("unmarked archive with the same pins did not verify: %v", err)
	}
	marker := source + ":Zone.Identifier"
	provenance := []byte("[ZoneTransfer]\r\nZoneId=3\r\n")
	if err := os.WriteFile(marker, provenance, 0o600); err != nil {
		t.Fatal(err)
	}
	installation := privateTestParent(t)
	encoded, err := json.Marshal(pins)
	if err != nil {
		t.Fatal(err)
	}
	oldPins := packagePins
	packagePins = string(encoded)
	t.Cleanup(func() { packagePins = oldPins })
	if err := runInstall([]string{"-archive", source, "-install-dir", installation}, io.Discard); err == nil || !strings.Contains(err.Error(), "NTFS data streams") {
		t.Fatalf("marked archive did not receive a provenance refusal: %v", err)
	}
	if entries, err := os.ReadDir(installation); err != nil || len(entries) != 0 {
		t.Fatalf("provenance refusal changed the installation parent: %v (%v)", entries, err)
	}
	for path, expected := range map[string][]byte{source: archive, marker: provenance} {
		if data, err := os.ReadFile(path); err != nil || !bytes.Equal(data, expected) {
			t.Fatalf("provenance refusal changed %q: %v", path, err)
		}
	}
}

func TestArchiveSourceRefusesReparsePointsAndAliases(t *testing.T) {
	directory := t.TempDir()
	ordinary := filepath.Join(directory, "ordinary")
	if err := os.Mkdir(ordinary, 0o700); err != nil {
		t.Fatal(err)
	}
	source := filepath.Join(ordinary, "candidate.zip")
	if err := os.WriteFile(source, []byte("ordinary archive"), 0o600); err != nil {
		t.Fatal(err)
	}
	file, err := openArchiveSource(source)
	if err != nil {
		t.Fatalf("ordinary source control refused: %v", err)
	}
	file.Close()
	assertRefused := func(name string) {
		t.Helper()
		if opened, err := openArchiveSource(name); err == nil {
			opened.Close()
			t.Fatalf("accepted nonordinary archive path %q", name)
		}
	}
	leaf := filepath.Join(directory, "link.zip")
	if err := os.Symlink(source, leaf); err != nil {
		t.Fatal(err)
	}
	assertRefused(leaf)
	parent := filepath.Join(directory, "link-parent")
	if err := os.Symlink(ordinary, parent); err != nil {
		t.Fatal(err)
	}
	assertRefused(filepath.Join(parent, "candidate.zip"))
	stream := source + ":alternate"
	if err := os.WriteFile(stream, []byte("ordinary archive"), 0o600); err != nil {
		t.Fatal(err)
	}
	assertRefused(stream)
	assertRefused(ordinary)
	alias := filepath.Join(directory, "alias.zip")
	if err := os.Link(source, alias); err != nil {
		t.Fatal(err)
	}
	assertRefused(source)
	assertRefused(alias)
}
