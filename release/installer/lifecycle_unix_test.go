//go:build darwin || linux

package main

import (
	"archive/tar"
	"bytes"
	"compress/gzip"
	"context"
	"crypto/sha256"
	"encoding/json"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"testing"

	"gridgrind/installer/internal/installlayout"
)

type fixturePackage struct {
	path string
	pins identity
}

func makeFixture(t *testing.T, version, edition string) fixturePackage {
	java := fmt.Sprintf("#!/bin/sh\nif [ \"$#\" = 5 ]; then printf '%%s\\n' '{\"version\":\"%s\"}'; else printf '%%s\\n' 'GridGrind %s'; fi\n", version, version)
	return makeFixtureWithJava(t, version, edition, java)
}

func makeFixtureWithJava(t *testing.T, version, edition, java string) fixturePackage {
	t.Helper()
	var contents bytes.Buffer
	compressed := gzip.NewWriter(&contents)
	archive := tar.NewWriter(compressed)
	root := "gridgrind-" + version
	jar := "retained fixture JAR " + edition
	writeItem := func(name string, mode int64, kind byte, body string) {
		t.Helper()
		if err := archive.WriteHeader(&tar.Header{Name: name, Typeflag: kind, Size: int64(len(body)), Mode: mode}); err != nil {
			t.Fatal(err)
		}
		if _, err := archive.Write([]byte(body)); err != nil {
			t.Fatal(err)
		}
	}
	writeItem(root, 0755, tar.TypeDir, "")
	writeItem(root+"/bin", 0755, tar.TypeDir, "")
	template, err := os.ReadFile("../portable-posix/gridgrind")
	if err != nil {
		t.Fatal(err)
	}
	writeItem(root+"/bin/gridgrind", 0755, tar.TypeReg, strings.ReplaceAll(string(template), "@JAVA_PATH@", "runtime/bin/java"))
	writeItem(root+"/lib", 0755, tar.TypeDir, "")
	writeItem(root+"/lib/gridgrind.jar", 0644, tar.TypeReg, jar)
	writeItem(root+"/runtime", 0755, tar.TypeDir, "")
	writeItem(root+"/runtime/bin", 0755, tar.TypeDir, "")
	writeItem(root+"/runtime/bin/java", 0755, tar.TypeReg, java)
	if err := archive.Close(); err != nil {
		t.Fatal(err)
	}
	if err := compressed.Close(); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(t.TempDir(), "archive.tar.gz")
	if err := os.WriteFile(path, contents.Bytes(), 0600); err != nil {
		t.Fatal(err)
	}
	return fixturePackage{path, identity{
		Target: hostTarget(), Version: version, Bytes: int64(contents.Len()),
		ArchiveSHA: fmt.Sprintf("%x", sha256.Sum256(contents.Bytes())),
		JarSHA:     fmt.Sprintf("%x", sha256.Sum256([]byte(jar))),
	}}
}

func testLocations(t *testing.T) locations {
	t.Helper()
	root, err := filepath.EvalSymlinks(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	return locations{filepath.Join(root, "data"), filepath.Join(root, "bin")}
}

func runFixture(t *testing.T, l locations, fixture fixturePackage) (string, error) {
	t.Helper()
	pins, err := json.Marshal(fixture.pins)
	if err != nil {
		t.Fatal(err)
	}
	old := packagePins
	packagePins = string(pins)
	defer func() { packagePins = old }()
	var output bytes.Buffer
	err = run(context.Background(), []string{"install", "--archive", fixture.path, "--data-dir", l.data, "--bin-dir", l.bin}, &output)
	return output.String(), err
}

func installFixture(t *testing.T, l locations, fixture fixturePackage) string {
	t.Helper()
	out, err := runFixture(t, l, fixture)
	if err != nil {
		t.Fatal(err)
	}
	return out
}

func requireVersion(t *testing.T, l locations, version string) {
	t.Helper()
	out, err := exec.Command(l.command(), "version").CombinedOutput()
	if err != nil || strings.TrimSpace(string(out)) != "GridGrind "+version {
		t.Fatalf("run GridGrind: %v: %s", err, out)
	}
}

func TestInstallLifecycle(t *testing.T) {
	l := testLocations(t)
	first := makeFixture(t, "0.91.0", "original")
	installFixture(t, l, first)
	requireVersion(t, l, "0.91.0")
	if out := installFixture(t, l, first); !strings.Contains(out, "already installed") {
		t.Fatal(out)
	}
	if _, err := runFixture(t, l, makeFixture(t, first.pins.Version, "different")); err == nil || !strings.Contains(err.Error(), "different bytes") {
		t.Fatalf("version conflict: %v", err)
	}
	for _, version := range []string{"0.92.0", "0.93.0"} {
		installFixture(t, l, makeFixture(t, version, "original"))
		requireVersion(t, l, version)
	}
	entries, err := os.ReadDir(l.generation(""))
	if err != nil || len(entries) != 2 || !strings.HasPrefix(entries[0].Name(), "0.92.0-") || !strings.HasPrefix(entries[1].Name(), "0.93.0-") {
		t.Fatalf("retention: %v %v", entries, err)
	}
	for _, expected := range []string{"GridGrind was removed.\n", "GridGrind is not installed.\n"} {
		var output bytes.Buffer
		if err := run(context.Background(), []string{"uninstall", "--data-dir", l.data}, &output); err != nil || output.String() != expected {
			t.Fatalf("uninstall: %v, %q", err, &output)
		}
	}
}

func TestInterruptedInstall(t *testing.T) {
	l := testLocations(t)
	installFixture(t, l, makeFixture(t, "0.91.0", "original"))
	next := makeFixture(t, "0.92.0", "original")
	record, err := l.read()
	if err != nil {
		t.Fatal(err)
	}
	err = withVerifiedArchive(next.path, next.pins, func(file *os.File, mark []byte) error {
		return l.stage(context.Background(), record, file, next.pins, mark)
	})
	if err != nil {
		t.Fatal(err)
	}
	record.Activating = installlayout.Generation(next.pins.Version, next.pins.ArchiveSHA)
	record.Switch, err = l.newSelector(record.Activating)
	if err != nil {
		t.Fatal(err)
	}
	record.Stage, record.StageTarget = object{}, ""
	if err := l.save(record); err != nil {
		t.Fatal(err)
	}
	requireVersion(t, l, "0.91.0")
	candidateRecord := filepath.Join(filepath.Dir(record.Switch.Temporary), ".record-interrupted")
	if err := os.WriteFile(candidateRecord, []byte(`{"Schema":`), 0o600); err != nil {
		t.Fatal(err)
	}
	t.Setenv("SHELL", "/bin/bash")
	t.Setenv("PATH", "/usr/bin:/bin")
	if out := installFixture(t, l, next); !strings.Contains(out, "export PATH=") {
		t.Fatalf("missing PATH guidance after saved activation: %s", out)
	}
	requireVersion(t, l, "0.92.0")
	t.Setenv("PATH", l.bin+":"+"/usr/bin:/bin")
	if out := installFixture(t, l, next); strings.Contains(out, "export PATH=") {
		t.Fatalf("unexpected guidance when the installed command is first: %s", out)
	}
	if _, err := os.Lstat(candidateRecord); !os.IsNotExist(err) {
		t.Fatalf("interrupted state write survived recovery: %v", err)
	}
}

func TestRetryActivatesGenerationPublishedBeforeActivationRecord(t *testing.T) {
	for _, prior := range []string{"", "0.91.0"} {
		t.Run("prior="+prior, func(t *testing.T) {
			l := testLocations(t)
			if prior == "" {
				for _, path := range []string{l.data, l.bin} {
					if err := prepareDirectory(path, true); err != nil {
						t.Fatal(err)
					}
				}
			} else {
				installFixture(t, l, makeFixture(t, prior, "original"))
			}
			record, err := l.begin(false, false)
			if err != nil {
				t.Fatal(err)
			}
			if err := l.prepareGenerations(record); err != nil {
				t.Fatal(err)
			}
			next := makeFixture(t, "0.92.0", "original")
			if err := withVerifiedArchive(next.path, next.pins, func(file *os.File, mark []byte) error {
				return l.stage(context.Background(), record, file, next.pins, mark)
			}); err != nil {
				t.Fatal(err)
			}
			if prior != "" {
				requireVersion(t, l, prior)
			}
			installFixture(t, l, next)
			requireVersion(t, l, "0.92.0")
		})
	}
}

func TestInterruptedRemoval(t *testing.T) {
	l := testLocations(t)
	installFixture(t, l, makeFixture(t, "0.91.0", "original"))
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
	if err := os.WriteFile(filepath.Join(l.transactionWork(), ".record-interrupted"), []byte("{"), 0o600); err != nil {
		t.Fatal(err)
	}
	var output bytes.Buffer
	if err := run(context.Background(), []string{"uninstall", "--data-dir", l.data}, &output); err != nil || !strings.Contains(output.String(), "resumed and completed") {
		t.Fatalf("%v %q", err, &output)
	}
}

func TestRefusesOldLayout(t *testing.T) {
	for _, name := range []string{".gridgrind-install", ".gridgrind-install.lock"} {
		t.Run(name, func(t *testing.T) {
			l := testLocations(t)
			marker := filepath.Join(l.bin, name)
			if err := os.MkdirAll(marker, 0700); err != nil {
				t.Fatal(err)
			}
			_, err := runFixture(t, l, makeFixture(t, "0.91.0", "original"))
			if err == nil || !strings.Contains(err.Error(), marker) {
				t.Fatalf("old install state: %v", err)
			}
			if runtime.GOOS == "darwin" && !strings.Contains(err.Error(), "install-gridgrind-macos-arm64.sh --uninstall from GridGrind v0.79.0") {
				t.Fatalf("the refusal omits the original uninstall helper: %v", err)
			}
			if runtime.GOOS == "darwin" && name == ".gridgrind-install.lock" && !strings.Contains(err.Error(), "empty lock directory with rmdir") {
				t.Fatalf("the refusal omits the stale lock remedy: %v", err)
			}
			var output bytes.Buffer
			if err := run(context.Background(), []string{"uninstall", "--data-dir", l.data, "--bin-dir", l.bin}, &output); err == nil || !strings.Contains(err.Error(), marker) {
				t.Fatalf("old uninstall state: %v", err)
			}
			if _, err := os.Lstat(l.data); !os.IsNotExist(err) {
				t.Fatalf("installer touched data directory: %v", err)
			}
			if info, err := os.Stat(marker); err != nil || !info.IsDir() {
				t.Fatalf("installer touched old state: %v", err)
			}
		})
	}
}

func TestRefusesForeignEntry(t *testing.T) {
	l := testLocations(t)
	first := makeFixture(t, "0.91.0", "original")
	installFixture(t, l, first)
	foreign := filepath.Join(l.generation(installlayout.Generation(first.pins.Version, first.pins.ArchiveSHA)), "unowned")
	if err := os.WriteFile(foreign, []byte("foreign"), 0600); err != nil {
		t.Fatal(err)
	}
	var output bytes.Buffer
	if err := run(context.Background(), []string{"uninstall", "--data-dir", l.data}, &output); err == nil || !strings.Contains(err.Error(), "unowned") {
		t.Fatalf("foreign removal: %v", err)
	}
	requireVersion(t, l, "0.91.0")
	if bytes, err := os.ReadFile(foreign); err != nil || string(bytes) != "foreign" {
		t.Fatalf("foreign file changed: %q, %v", bytes, err)
	}
}

func TestRefusesUnsafeDirectory(t *testing.T) {
	l := testLocations(t)
	if err := os.Mkdir(l.data, 0700); err != nil {
		t.Fatal(err)
	}
	if err := os.Chmod(l.data, 0777); err != nil {
		t.Fatal(err)
	}
	if _, err := runFixture(t, l, makeFixture(t, "0.91.0", "original")); err == nil || !strings.Contains(err.Error(), "write permissions") {
		t.Fatalf("unsafe directory: %v", err)
	}
}

func TestIdenticalReinstallGuidesShadowedCommand(t *testing.T) {
	l := testLocations(t)
	earlier := filepath.Join(filepath.Dir(l.bin), "earlier")
	if err := os.Mkdir(earlier, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(earlier, "gridgrind"), []byte("#!/bin/sh\necho earlier\n"), 0o700); err != nil {
		t.Fatal(err)
	}
	t.Setenv("SHELL", "/bin/bash")
	t.Setenv("PATH", strings.Join([]string{earlier, l.bin, "/usr/bin", "/bin"}, ":"))
	pkg := makeFixture(t, "0.91.0", "original")
	installFixture(t, l, pkg)
	if out := installFixture(t, l, pkg); !strings.Contains(out, "already installed") || !strings.Contains(out, "export PATH=") {
		t.Fatalf("identical reinstall omitted PATH guidance: %s", out)
	}
}

func TestInstallWithReadOnlyDataParent(t *testing.T) {
	l := testLocations(t)
	parent := filepath.Join(filepath.Dir(l.data), "read-only")
	l.data = filepath.Join(parent, "data")
	if err := os.MkdirAll(l.data, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := os.Chmod(parent, 0o555); err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() {
		if err := os.Chmod(parent, 0o700); err != nil {
			t.Error(err)
		}
	})
	installFixture(t, l, makeFixture(t, "0.91.0", "original"))
	requireVersion(t, l, "0.91.0")
	if err := run(context.Background(), []string{"uninstall", "--data-dir", l.data}, &bytes.Buffer{}); err != nil {
		t.Fatal(err)
	}
	entries, err := os.ReadDir(l.data)
	if err != nil || len(entries) != 0 {
		t.Fatalf("pre-existing data directory after uninstall: %v, %v", entries, err)
	}
}

func TestBootstrapRecoveryUsesRecordedBinBelowReadOnlyDataParent(t *testing.T) {
	l := testLocations(t)
	parent := filepath.Join(filepath.Dir(l.data), "read-only")
	l.data = filepath.Join(parent, "data")
	for _, path := range []string{l.data, l.bin} {
		if err := os.MkdirAll(path, 0o700); err != nil {
			t.Fatal(err)
		}
	}
	if err := os.Chmod(parent, 0o555); err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() {
		if err := os.Chmod(parent, 0o700); err != nil {
			t.Error(err)
		}
	})
	id, err := fileIdentity(l.data)
	if err != nil {
		t.Fatal(err)
	}
	s := &state{Schema: stateSchema, DataID: id, Bin: l.bin, Installed: make(map[string]generation)}
	if err := l.recordBootstrap(s); err != nil {
		t.Fatal(err)
	}
	if os.Geteuid() != 0 && !s.BootstrapInBin {
		t.Fatalf("read-only parent did not select the bin: %+v", s)
	}
	recorded, err := l.read()
	if err != nil {
		t.Fatal(err)
	}
	source := l.bootstrapPath(recorded)
	if source != l.bootstrapPath(s) {
		t.Fatalf("bootstrap source changed after loading the record: %q", source)
	}
	if err := run(context.Background(), []string{"uninstall", "--data-dir", l.data}, &bytes.Buffer{}); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Lstat(source); !os.IsNotExist(err) {
		t.Fatalf("staged workspace survived resumed uninstall: %v", err)
	}
}
