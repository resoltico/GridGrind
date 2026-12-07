//go:build darwin || linux

package main

import (
	"context"
	"encoding/json"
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
	if entries, err := os.ReadDir(l.data); err == nil && len(entries) != 0 {
		t.Errorf("refused first install left data state: %v", entries)
	} else if err != nil && !os.IsNotExist(err) {
		t.Fatal(err)
	}
	retry := locations{data: l.data, bin: filepath.Join(filepath.Dir(l.bin), "free-bin")}
	installFixture(t, retry, fixture)
	requireVersion(t, retry, "0.91.0")
	if contents, err := os.ReadFile(command); err != nil || string(contents) != caller {
		t.Fatalf("retry changed the caller command: %q, %v", contents, err)
	}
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
	if err := run(context.Background(), []string{"uninstall", "--data-dir", copy.data}, io.Discard); err == nil || !strings.Contains(err.Error(), "does not match its installation record") {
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
	remove := func() error {
		return run(context.Background(), []string{"uninstall", "--data-dir", l.data}, io.Discard)
	}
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

func TestRecoveryPreservesUnprovedScratchAndActiveCommand(t *testing.T) {
	for _, recorded := range []bool{false, true} {
		name := "unrecorded"
		if recorded {
			name = "replacement"
		}
		t.Run(name, func(t *testing.T) {
			l := testLocations(t)
			installFixture(t, l, makeFixture(t, "0.91.0", "original"))
			next := makeFixture(t, "0.92.0", "original")
			parent := l.scratch()
			if recorded {
				parent = l.transactionWork()
			}
			stage, err := os.MkdirTemp(parent, ".stage-*")
			if err != nil {
				t.Fatal(err)
			}
			if recorded {
				record, err := l.read()
				if err != nil {
					t.Fatal(err)
				}
				id, err := fileIdentity(stage)
				if err != nil {
					t.Fatal(err)
				}
				record.Stage = object{filepath.Base(stage), id}
				record.StageTarget = installlayout.Generation(next.pins.Version, next.pins.ArchiveSHA)
				if err := l.save(record); err != nil {
					t.Fatal(err)
				}
				original := filepath.Join(filepath.Dir(l.data), "original-stage")
				if err := os.Rename(stage, original); err != nil {
					t.Fatal(err)
				}
				if err := os.Mkdir(stage, 0o700); err != nil {
					t.Fatal(err)
				}
			}
			const keep = "caller-owned sentinel"
			sentinel := filepath.Join(stage, "caller-owned")
			if err := os.WriteFile(sentinel, []byte(keep), 0600); err != nil {
				t.Fatal(err)
			}
			record := filepath.Join(l.data, stateName)
			before, err := os.ReadFile(record)
			if err != nil {
				t.Fatal(err)
			}
			checkRefusal := func(operation string, err error) {
				t.Helper()
				if err == nil || !strings.Contains(err.Error(), stage) || !strings.Contains(err.Error(), "Move it outside") {
					t.Fatalf("%s did not name the preserved work and the remedy: %v", operation, err)
				}
				if got, err := os.ReadFile(sentinel); err != nil || string(got) != keep {
					t.Fatalf("%s changed the caller-owned file: %q, %v", operation, got, err)
				}
				if got, err := os.ReadFile(record); err != nil || string(got) != string(before) {
					t.Fatalf("%s changed the installation record on refusal: %v", operation, err)
				}
				requireVersion(t, l, "0.91.0")
			}
			_, err = runFixture(t, l, next)
			checkRefusal("install", err)
			checkRefusal("uninstall", run(context.Background(), []string{"uninstall", "--data-dir", l.data}, io.Discard))

			kept := filepath.Join(filepath.Dir(l.data), "saved-work")
			if err := os.Rename(stage, kept); err != nil {
				t.Fatal(err)
			}
			installFixture(t, l, next)
			requireVersion(t, l, "0.92.0")
			if got, err := os.ReadFile(filepath.Join(kept, filepath.Base(sentinel))); err != nil || string(got) != keep {
				t.Fatalf("retry changed the saved caller-owned file: %q, %v", got, err)
			}
		})
	}
}

func TestRecoveryRemovesPartialStage(t *testing.T) {
	for _, operation := range []string{"install", "uninstall"} {
		t.Run(operation, func(t *testing.T) {
			l := testLocations(t)
			installFixture(t, l, makeFixture(t, "0.91.0", "original"))
			next := makeFixture(t, "0.92.0", "original")
			record, err := l.read()
			if err != nil {
				t.Fatal(err)
			}
			stage, err := os.MkdirTemp(l.transactionWork(), ".stage-*")
			if err != nil {
				t.Fatal(err)
			}
			id, err := fileIdentity(stage)
			if err != nil {
				t.Fatal(err)
			}
			record.Stage = object{filepath.Base(stage), id}
			record.StageTarget = installlayout.Generation(next.pins.Version, next.pins.ArchiveSHA)
			if err := l.save(record); err != nil {
				t.Fatal(err)
			}
			partial := filepath.Join(stage, "runtime", "lib")
			if err := os.MkdirAll(partial, 0o700); err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(filepath.Join(partial, "incomplete"), []byte("partial"), 0o600); err != nil {
				t.Fatal(err)
			}
			outside := t.TempDir()
			sentinel := filepath.Join(outside, "keep")
			if err := os.WriteFile(sentinel, []byte("keep"), 0o600); err != nil {
				t.Fatal(err)
			}
			if err := os.Symlink(outside, filepath.Join(partial, "link")); err != nil {
				t.Fatal(err)
			}
			if operation == "install" {
				installFixture(t, l, next)
				requireVersion(t, l, "0.92.0")
			} else if err := run(context.Background(), []string{"uninstall", "--data-dir", l.data}, io.Discard); err != nil {
				t.Fatal(err)
			}
			if _, err := os.Lstat(stage); !os.IsNotExist(err) {
				t.Fatalf("recorded stage survived: %v", err)
			}
			if got, err := os.ReadFile(sentinel); err != nil || string(got) != "keep" {
				t.Fatalf("recovery changed the symlink target: %q, %v", got, err)
			}
		})
	}
}

func TestUninstallRemovesOnlyInstallerCreatedDataDirectory(t *testing.T) {
	for _, existing := range []bool{false, true} {
		t.Run(map[bool]string{false: "created", true: "preexisting"}[existing], func(t *testing.T) {
			l := testLocations(t)
			if existing {
				if err := os.Mkdir(l.data, 0o700); err != nil {
					t.Fatal(err)
				}
			}
			installFixture(t, l, makeFixture(t, "0.91.0", "original"))
			if err := run(context.Background(), []string{"uninstall", "--data-dir", l.data}, io.Discard); err != nil {
				t.Fatal(err)
			}
			_, err := os.Lstat(l.data)
			if existing && err != nil || !existing && !os.IsNotExist(err) {
				t.Fatalf("data directory after removal (preexisting=%t): %v", existing, err)
			}
			if _, err := os.Stat(l.bin); err != nil {
				t.Fatalf("shared bin must remain available: %v", err)
			}
		})
	}
}

func TestLinkedDirectoryRefusalNamesPhysicalPath(t *testing.T) {
	root, err := filepath.EvalSymlinks(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	physical := filepath.Join(root, "physical")
	if err := os.Mkdir(physical, 0o700); err != nil {
		t.Fatal(err)
	}
	link := filepath.Join(root, "linked")
	if err := os.Symlink(physical, link); err != nil {
		t.Fatal(err)
	}
	err = prepareDirectory(filepath.Join(link, "data"), true)
	if err == nil || !strings.Contains(err.Error(), link) || !strings.Contains(err.Error(), physical) ||
		!strings.Contains(err.Error(), "physical path") {
		t.Fatalf("expected linked component and physical path: %v", err)
	}
	if _, err := os.Stat(filepath.Join(physical, "data")); !os.IsNotExist(err) {
		t.Fatalf("installer wrote through a link: %v", err)
	}
}

func TestInstallationRecordWritesCamelCase(t *testing.T) {
	l := testLocations(t)
	installFixture(t, l, makeFixture(t, "0.91.0", "original"))
	raw, err := os.ReadFile(filepath.Join(l.data, stateName))
	if err != nil {
		t.Fatal(err)
	}
	var record map[string]any
	if err := json.Unmarshal(raw, &record); err != nil {
		t.Fatal(err)
	}
	for _, key := range []string{"schema", "dataId", "pathApplied", "installed"} {
		if _, ok := record[key]; !ok {
			t.Errorf("missing %s in %s", key, raw)
		}
	}
	var previous map[string]any
	if err := json.Unmarshal(raw, &previous); err != nil {
		t.Fatal(err)
	}
	previous["schema"] = 1
	legacy, err := json.Marshal(previous)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(l.data, stateName), legacy, 0o600); err != nil {
		t.Fatal(err)
	}
	if _, err := l.read(); err == nil || (!strings.Contains(err.Error(), "older state schema 1") || !strings.Contains(err.Error(), "installer that created it")) {
		t.Fatalf("old schema must be refused: %v", err)
	}
}

func TestUnsafeDataDirectoryDoesNotCreateCommandParents(t *testing.T) {
	l := testLocations(t)
	home := filepath.Join(filepath.Dir(l.data), "home")
	l.bin = filepath.Join(home, ".local", "bin")
	if err := os.Mkdir(l.data, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := os.Chmod(l.data, 0o777); err != nil {
		t.Fatal(err)
	}
	if _, err := runFixture(t, l, makeFixture(t, "0.91.0", "original")); err == nil ||
		!strings.Contains(err.Error(), "unsafe write permissions") {
		t.Fatalf("unsafe installation should be refused: %v", err)
	}
	if _, err := os.Lstat(home); !os.IsNotExist(err) {
		t.Fatalf("refusal created the command directory or its parents: %v", err)
	}
}

func TestTransactionWorkRefusesUnexpectedContentsBeforeCleanup(t *testing.T) {
	l := testLocations(t)
	pkg := makeFixture(t, "0.91.0", "original")
	installFixture(t, l, pkg)
	dir := l.transactionWork()
	for _, name := range []string{".record-interrupted", "caller-owned"} {
		if err := os.WriteFile(filepath.Join(dir, name), []byte("preserve"), 0o600); err != nil {
			t.Fatal(err)
		}
	}
	_, err := runFixture(t, l, pkg)
	if err == nil || !strings.Contains(err.Error(), "caller-owned") {
		t.Fatalf("unexpected work was not refused: %v", err)
	}
	for _, name := range []string{".record-interrupted", "caller-owned"} {
		got, err := os.ReadFile(filepath.Join(dir, name))
		if err != nil || string(got) != "preserve" {
			t.Fatalf("work changed before refusal: %q, %v", got, err)
		}
	}
	requireVersion(t, l, "0.91.0")
}
