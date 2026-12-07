//go:build darwin || linux

package main

import (
	"bytes"
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"
)

func TestStateRefusalDoesNotWrite(t *testing.T) {
	fixture := makeFixture(t, "0.80.0", "state-refusal")
	for _, tc := range []struct {
		name, record, diagnosis, remedy string
		recorded                        bool
	}{
		{"older", `{"Schema":3,"Bin":%s}`, "older", "installer that created it", true},
		{"newer", `{"schema":999,"bin":%s}`, "newer", "newer installer", true},
		{"invalid JSON", `{"schema":4,"bin":%s,`, "damaged or unreadable", "by hand", false},
		{"missing fields", `{"schema":4,"bin":%s,"installed":{}}`, "damaged or unreadable", "by hand", true},
	} {
		t.Run(tc.name, func(t *testing.T) {
			l := testLocations(t)
			recorded := filepath.Join(filepath.Dir(l.data), "original", "gridgrind")
			for _, dir := range []string{l.data, filepath.Dir(recorded)} {
				if err := os.Mkdir(dir, 0700); err != nil {
					t.Fatal(err)
				}
			}
			commandContent := "existing command"
			if err := os.WriteFile(recorded, []byte(commandContent), 0600); err != nil {
				t.Fatal(err)
			}
			path := filepath.Join(l.data, stateName)
			record := fmt.Sprintf(tc.record, strconv.Quote(filepath.Dir(recorded)))
			if err := os.WriteFile(path, []byte(record), 0600); err != nil {
				t.Fatal(err)
			}
			for _, action := range []string{"install", "uninstall"} {
				args := []string{action, "--data-dir", l.data, "--bin-dir", l.bin}
				if action == "install" {
					args = append(args, "--archive", fixture.path)
				}
				output, err := installerProcess(t, fixture.pins, args...).CombinedOutput()
				failure, exited := err.(interface{ ExitCode() int })
				if !exited || failure.ExitCode() != 1 {
					t.Errorf("%s exit: %v\n%s", action, err, output)
				}
				command := recorded
				if !tc.recorded {
					command = l.command()
				}
				for _, want := range []string{l.data, command, tc.diagnosis, tc.remedy} {
					if !strings.Contains(string(output), want) {
						t.Errorf("%s missing %q in %s", action, want, output)
					}
				}
				if _, err := os.Lstat(l.bin); !os.IsNotExist(err) {
					t.Errorf("%s changed the requested command directory: %v", action, err)
				}
				if raw, err := os.ReadFile(path); err != nil || string(raw) != record {
					t.Errorf("%s changed the record: %q, %v", action, raw, err)
				}
				if raw, err := os.ReadFile(recorded); err != nil || string(raw) != commandContent {
					t.Errorf("%s changed the recorded command: %q, %v", action, raw, err)
				}
				if entries, err := os.ReadDir(l.data); err != nil || len(entries) != 1 {
					t.Errorf("%s changed the data directory: %v, %v", action, entries, err)
				}
			}
		})
	}
}

func TestDamagedOwnershipDoesNotRemoveInstallation(t *testing.T) {
	fixture := makeFixture(t, "0.80.0", "incomplete-record")
	for _, tc := range []struct {
		field string
		value json.RawMessage
	}{
		{"dataCreated", nil},
		{"switch", nil},
		{"public", nil},
		{"dataCreated", json.RawMessage("null")},
		{"switch", json.RawMessage("{}")},
		{"public", json.RawMessage("null")},
	} {
		t.Run(tc.field+"/"+string(tc.value), func(t *testing.T) {
			l := testLocations(t)
			installFixture(t, l, fixture)
			path := filepath.Join(l.data, stateName)
			record, err := os.ReadFile(path)
			if err != nil {
				t.Fatal(err)
			}
			var fields map[string]json.RawMessage
			if err := json.Unmarshal(record, &fields); err != nil {
				t.Fatal(err)
			}
			if tc.value == nil {
				delete(fields, tc.field)
			} else {
				fields[tc.field] = tc.value
			}
			damaged, err := json.Marshal(fields)
			if err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(path, damaged, 0600); err != nil {
				t.Fatal(err)
			}
			got, err := installerProcess(t, fixture.pins, "uninstall", "--data-dir", l.data).CombinedOutput()
			if failure, ok := err.(interface{ ExitCode() int }); !ok || failure.ExitCode() != 1 || !strings.Contains(string(got), "damaged or unreadable") {
				t.Errorf("uninstall should refuse the damaged record: %v\n%s", err, got)
			}
			if raw, err := os.ReadFile(path); err != nil || !bytes.Equal(raw, damaged) {
				t.Errorf("uninstall changed the installation record: %v", err)
			}
			requireVersion(t, l, "0.80.0")
		})
	}
}

func TestRefusesEarlierCandidateWithSchema4(t *testing.T) {
	l := testLocations(t)
	fixture := makeFixture(t, "0.80.0", "earlier")
	installFixture(t, l, fixture)
	path := filepath.Join(l.data, stateName)
	record, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	var fields map[string]json.RawMessage
	if err := json.Unmarshal(record, &fields); err != nil {
		t.Fatal(err)
	}
	// The earlier published-to-CI candidate wrote schema 4 without a format.
	delete(fields, "format")
	priorRecord, err := json.Marshal(fields)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, priorRecord, 0600); err != nil {
		t.Fatal(err)
	}
	for _, action := range []string{"install", "uninstall"} {
		args := []string{action, "--data-dir", l.data, "--bin-dir", l.bin}
		if action == "install" {
			args = append(args, "--archive", fixture.path)
		}
		out, err := installerProcess(t, fixture.pins, args...).CombinedOutput()
		if failure, ok := err.(interface{ ExitCode() int }); !ok || failure.ExitCode() != 1 {
			t.Errorf("%s must refuse the earlier format: %v\n%s", action, err, out)
		}
		for _, want := range []string{"earlier unpublished state format", l.data, l.command(), "installer that created it"} {
			if !strings.Contains(string(out), want) {
				t.Errorf("%s missing %q in %s", action, want, out)
			}
		}
	}
	if raw, err := os.ReadFile(path); err != nil || !bytes.Equal(raw, priorRecord) {
		t.Errorf("the earlier candidate's state changed: %v", err)
	}
	requireVersion(t, l, "0.80.0")
}
