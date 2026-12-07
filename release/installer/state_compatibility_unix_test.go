//go:build darwin || linux

package main

import (
	"encoding/json"
	"os"
	"path/filepath"
	"regexp"
	"strings"
	"testing"

	"gridgrind/installer/internal/installlayout"
)

func TestSchema4InstallationUpdatesInPlace(t *testing.T) {
	l := testLocations(t)
	first := makeFixture(t, "0.80.0", "schema-4")
	installFixture(t, l, first)
	record := bindSchema4Record(t, l, first.pins)
	if err := os.WriteFile(filepath.Join(l.data, "installation.json"), record, 0600); err != nil {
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

// The fixture is a complete record captured after running install with
// makeFixture. Bind its paths, object identities and package pins to the
// test's filesystem. The JSON structure comes from the captured record
// independently of the current writer.
func bindSchema4Record(t *testing.T, l locations, pins identity) []byte {
	t.Helper()
	raw, err := os.ReadFile("testdata/schema4-installation.json")
	if err != nil {
		t.Fatal(err)
	}
	generation := l.generation(installlayout.Generation(pins.Version, pins.ArchiveSHA))
	paths := map[string]string{
		"data": l.data, "scratch": l.scratch(), "transaction": l.transactionWork(),
		"generations": l.generation(""), "selector": filepath.Join(l.data, "active"), "command": l.command(),
	}
	values := map[string]string{
		"DATA": l.data, "BIN": l.bin, "ARCHIVE": pins.ArchiveSHA, "JAR": pins.JarSHA, "TARGET": pins.Target,
	}
	pattern := regexp.MustCompile(`@([^@]+)@`)
	return []byte(pattern.ReplaceAllStringFunc(string(raw), func(marker string) string {
		key := strings.Trim(marker, "@")
		value, ok := values[key]
		if !ok {
			kind, name, _ := strings.Cut(key, ":")
			path := paths[name]
			if kind == "ENTRY" {
				path = filepath.Join(generation, name)
			}
			if path == "" {
				t.Fatalf("unknown schema 4 fixture marker %q", marker)
			}
			id, err := fileIdentity(path)
			if err != nil {
				t.Fatal(err)
			}
			value = id
		}
		quoted, err := json.Marshal(value)
		if err != nil {
			t.Fatal(err)
		}
		return string(quoted[1 : len(quoted)-1])
	}))
}
