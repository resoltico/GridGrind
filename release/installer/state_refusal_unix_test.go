//go:build darwin || linux

package main

import (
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
