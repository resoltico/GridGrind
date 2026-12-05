package main

import (
	"archive/zip"
	"bytes"
	"crypto/sha256"
	"errors"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"testing"

	"gridgrind/windows-archive/internal/installlayout"
)

func TestQualifiedMarkedStagePreservesTheArchiveZoneAndOwnsItForRemoval(t *testing.T) {
	target := map[string]string{"amd64": "windows-x64", "arm64": "windows-arm64"}[runtime.GOARCH]
	members := packageMembers((identity{Target: target}).machine())
	members = append(members, archiveMember{name: root + "/NOTICE.txt", mode: 0o644, data: []byte("notice fixture")})
	archive := zipBytes(t, members)
	pins := identity{target, "1.0.0", int64(len(archive)), fmt.Sprintf("%x", sha256.Sum256(archive)), fmt.Sprintf("%x", sha256.Sum256(jar))}
	source := t.TempDir()
	marked := filepath.Join(source, "marked.zip")
	unmarked := filepath.Join(source, "unmarked.zip")
	marker := []byte("[ZoneTransfer]\r\nZoneId=3\r\nHostUrl=https://example.test/portable.zip\r\n")
	for path, data := range map[string][]byte{marked: archive, unmarked: archive, marked + zoneStream: marker} {
		if err := os.WriteFile(path, data, 0o600); err != nil {
			t.Fatal(err)
		}
	}
	install := func(directory, source string) error {
		t.Helper()
		return withQualifiedSource(source, pins, true, func(open *zip.Reader, acquired []byte) error {
			_, err := installPackageWithProvenance(directory, pins, open, acquired)
			return err
		})
	}
	assertBytes := func(path string, expected []byte) {
		t.Helper()
		if actual, err := os.ReadFile(path); err != nil || !bytes.Equal(actual, expected) {
			t.Fatalf("bytes differ for %q: %v", path, err)
		}
	}
	assertAbsent := func(path string) {
		t.Helper()
		if _, err := os.Lstat(path); !errors.Is(err, os.ErrNotExist) {
			t.Fatalf("path survived removal or was not inspectable: %q, %v", path, err)
		}
	}
	assertNoZone := func(path string) {
		t.Helper()
		if _, err := os.ReadFile(path + zoneStream); !errors.Is(err, os.ErrNotExist) {
			t.Fatalf("unexpected zone on %q: %v", path, err)
		}
	}

	directory := privateTestParent(t)
	foreignSource := marked + ":caller-notes"
	if err := os.WriteFile(foreignSource, []byte("keep"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := install(directory, marked); err == nil || !strings.Contains(err.Error(), "unowned NTFS data stream") {
		t.Fatalf("archive with a zone and foreign ADS was accepted: %v", err)
	}
	assertBytes(foreignSource, []byte("keep"))
	assertAbsent(filepath.Join(directory, installlayout.State))
	if err := os.Remove(foreignSource); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(marked+zoneStream, bytes.Repeat([]byte{'x'}, 65_537), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := install(directory, marked); err == nil || !strings.Contains(err.Error(), "zone data stream length") {
		t.Fatalf("archive with an oversized mark was accepted: %v", err)
	}
	assertAbsent(filepath.Join(directory, installlayout.State))
	if err := os.WriteFile(marked+zoneStream, marker, 0o600); err != nil {
		t.Fatal(err)
	}
	if err := install(directory, marked); err != nil {
		t.Fatal(err)
	}
	assertBytes(marked, archive)
	assertBytes(marked+zoneStream, marker)
	public := filepath.Join(directory, installlayout.Launcher)
	state := filepath.Join(directory, installlayout.State)
	generation := filepath.Join(state, installlayout.Generations, root)
	for _, asset := range []string{public, filepath.Join(generation, "bin", installlayout.Launcher),
		filepath.Join(generation, "runtime", "bin", "java.exe"), filepath.Join(generation, "runtime", "bin", "server", "jvm.dll"),
		filepath.Join(generation, "lib", "gridgrind.jar"), filepath.Join(generation, "NOTICE.txt")} {
		assertBytes(asset+zoneStream, marker)
	}
	for _, record := range []string{filepath.Join(state, installlayout.Owner), filepath.Join(state, installlayout.Active),
		filepath.Join(generation, installlayout.Receipt)} {
		assertNoZone(record)
	}
	if err := install(directory, marked); err != nil {
		t.Fatalf("reinstall with identical provenance changed the acquisition: %v", err)
	}
	if err := install(directory, unmarked); err == nil || !strings.Contains(err.Error(), "different zone provenance") {
		t.Fatalf("an unmarked archive replaced marked state: %v", err)
	}
	assertBytes(public+zoneStream, marker)

	ordinary := privateTestParent(t)
	if err := install(ordinary, unmarked); err != nil {
		t.Fatal(err)
	}
	if err := install(ordinary, marked); err == nil || !strings.Contains(err.Error(), "different zone provenance") {
		t.Fatalf("a marked archive activated an unmarked generation: %v", err)
	}
	assertNoZone(filepath.Join(ordinary, installlayout.Launcher))
	if err := uninstallPackage(ordinary); err != nil {
		t.Fatal(err)
	}

	modified := filepath.Join(generation, "lib", "gridgrind.jar") + zoneStream
	changed := bytes.Replace(marker, []byte("ZoneId=3"), []byte("ZoneId=1"), 1)
	if err := os.WriteFile(modified, changed, 0o600); err != nil {
		t.Fatal(err)
	}
	if err := uninstallPackage(directory); err == nil || !strings.Contains(err.Error(), "zone data stream changed") {
		t.Fatalf("uninstall did not refuse modified zone evidence: %v", err)
	}
	assertBytes(modified, changed)
	assertBytes(public+zoneStream, marker)
	assertAbsent(filepath.Join(directory, installlayout.Removal))
	if err := os.WriteFile(modified, marker, 0o600); err != nil {
		t.Fatal(err)
	}
	foreign := filepath.Join(generation, "NOTICE.txt") + ":caller-notes"
	if err := os.WriteFile(foreign, []byte("keep"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := uninstallPackage(directory); err == nil || !strings.Contains(err.Error(), "unowned NTFS data stream") {
		t.Fatalf("uninstall did not refuse a foreign ADS: %v", err)
	}
	assertBytes(foreign, []byte("keep"))
	assertAbsent(filepath.Join(directory, installlayout.Removal))
	if err := os.Remove(foreign); err != nil {
		t.Fatal(err)
	}
	if err := uninstallPackage(directory); err != nil {
		t.Fatal(err)
	}
	assertAbsent(public)
	assertAbsent(state)
	assertBytes(marked, archive)
	assertBytes(marked+zoneStream, marker)
}

func testSealedMarkedArchive(t *testing.T, installer, archive, generation string) {
	t.Helper()
	source := filepath.Join(t.TempDir(), "marked.zip")
	input, err := os.Open(archive)
	if err != nil {
		t.Fatal(err)
	}
	output, err := os.OpenFile(source, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
	if err != nil {
		input.Close()
		t.Fatal(err)
	}
	_, copyErr := io.Copy(output, input)
	if err := errors.Join(copyErr, input.Close(), output.Close()); err != nil {
		t.Fatal(err)
	}
	mark := []byte("[ZoneTransfer]\r\nZoneId=3\r\nHostUrl=https://example.test/portable.zip\r\n")
	if err := os.WriteFile(source+zoneStream, mark, 0o600); err != nil {
		t.Fatal(err)
	}
	directory := privateTestParent(t)
	data, err := exec.Command(installer, "install", "-archive", source, "-install-dir", directory).CombinedOutput()
	if err != nil {
		t.Fatalf("the sealed installer refused the marked ZIP: %v\n%s", err, data)
	}
	launcher := strings.TrimSpace(string(data))
	java := filepath.Join(directory, installlayout.State, installlayout.Generations, generation, "runtime", "bin", "java.exe")
	for _, path := range []string{source, launcher, java} {
		got, err := os.ReadFile(path + zoneStream)
		if err != nil || !bytes.Equal(got, mark) {
			t.Fatalf("the mark was not preserved on %q: %v", path, err)
		}
	}
	data, err = exec.Command(installer, "uninstall", "-install-dir", directory).CombinedOutput()
	if err != nil {
		t.Fatalf("the sealed installer could not remove the marked installation: %v\n%s", err, data)
	}
	if _, err := os.Lstat(launcher); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("the marked launcher survived uninstall: %v", err)
	}
}
