//go:build darwin || linux

package main

import (
	"encoding/json"
	"os"
	"path/filepath"
	"testing"
)

// Keep this expectation independent of stateSchema. Schema 4 is the first
// publication boundary. Preserve a schema 4 fixture and its reader when
// changing the writer after publication.
func TestSchema4InstallationUpdatesInPlace(t *testing.T) {
	l := testLocations(t)
	installFixture(t, l, makeFixture(t, "0.80.0", "schema-4"))
	path := filepath.Join(l.data, "installation.json")
	record, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	var fixture struct {
		Schema int    `json:"schema"`
		Active string `json:"active"`
	}
	if err := json.Unmarshal(record, &fixture); err != nil {
		t.Fatal(err)
	}
	if fixture.Schema != 4 || fixture.Active == "" {
		t.Fatalf("the upgrade test requires a complete schema 4 installation, got schema %d with active generation %q", fixture.Schema, fixture.Active)
	}
	command, err := fileIdentity(l.command())
	if err != nil {
		t.Fatal(err)
	}
	installFixture(t, l, makeFixture(t, "0.81.0", "update"))
	requireVersion(t, l, "0.81.0")
	updated, err := l.read()
	if err != nil {
		t.Fatal(err)
	}
	if updated.Previous != fixture.Active || updated.Active == fixture.Active {
		t.Fatalf("update did not retain the old active generation: active=%q previous=%q", updated.Active, updated.Previous)
	}
	if id, err := fileIdentity(l.command()); err != nil || id != command {
		t.Fatalf("update replaced the public command: %q, %v", id, err)
	}
}
