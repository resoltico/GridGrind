//go:build darwin || linux

package main

import (
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"gridgrind/installer/internal/installlayout"
)

func TestRefusesOccupiedCommand(t *testing.T) {
	l := testLocations(t)
	if err := os.Mkdir(l.bin, 0700); err != nil {
		t.Fatal(err)
	}
	command := l.command()
	const caller = "caller-owned command"
	if err := os.WriteFile(command, []byte(caller), 0700); err != nil {
		t.Fatal(err)
	}
	fixture := makeFixture(t, "0.91.0", "original")
	if _, err := runFixture(t, l, fixture); err == nil || !strings.Contains(err.Error(), "command location is occupied") {
		t.Fatalf("occupied command: %v", err)
	}
	if contents, err := os.ReadFile(command); err != nil || string(contents) != caller {
		t.Fatalf("installer changed the caller command: %q, %v", contents, err)
	}
	if err := os.Remove(command); err != nil {
		t.Fatal(err)
	}
	installFixture(t, l, fixture)
	requireVersion(t, l, "0.91.0")
}

func TestRefusesCopiedInstallationRecord(t *testing.T) {
	original := testLocations(t)
	installFixture(t, original, makeFixture(t, "0.91.0", "original"))
	record, err := os.ReadFile(filepath.Join(original.data, stateName))
	if err != nil {
		t.Fatal(err)
	}
	copy := testLocations(t)
	if err := os.Mkdir(copy.data, 0700); err != nil {
		t.Fatal(err)
	}
	copyRecord := filepath.Join(copy.data, stateName)
	if err := os.WriteFile(copyRecord, record, 0600); err != nil {
		t.Fatal(err)
	}
	if err := run([]string{"uninstall", "--data-dir", copy.data}, io.Discard); err == nil || !strings.Contains(err.Error(), "does not match its installation record") {
		t.Fatalf("copied installation record: %v", err)
	}
	if data, err := os.ReadFile(copyRecord); err != nil || string(data) != string(record) {
		t.Fatalf("refusal changed the copied record: %v", err)
	}
	requireVersion(t, original, "0.91.0")
}

func TestInterruptedRemovalRefusesForeignEntry(t *testing.T) {
	l := testLocations(t)
	fixture := makeFixture(t, "0.91.0", "original")
	installFixture(t, l, fixture)
	record, err := l.read()
	if err != nil {
		t.Fatal(err)
	}
	record.Removing = true
	if err := l.save(record); err != nil {
		t.Fatal(err)
	}
	if err := l.removePublic(record); err != nil {
		t.Fatal(err)
	}
	generation := l.generation(installlayout.Generation(fixture.pins.Version, fixture.pins.ArchiveSHA))
	foreign := filepath.Join(generation, "caller-owned")
	if err := os.WriteFile(foreign, []byte("keep"), 0600); err != nil {
		t.Fatal(err)
	}
	remove := func() error { return run([]string{"uninstall", "--data-dir", l.data}, io.Discard) }
	if err := remove(); err == nil || !strings.Contains(err.Error(), "unowned") {
		t.Fatalf("resumed removal with a foreign entry: %v", err)
	}
	if data, err := os.ReadFile(foreign); err != nil || string(data) != "keep" {
		t.Fatalf("resumed removal changed a foreign file: %q %v", data, err)
	}
	if err := os.Remove(foreign); err != nil {
		t.Fatal(err)
	}
	if err := remove(); err != nil {
		t.Fatal(err)
	}
}
