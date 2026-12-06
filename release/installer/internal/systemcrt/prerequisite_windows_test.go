package systemcrt

import (
	"debug/pe"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"golang.org/x/sys/windows"
)

func TestSystemDirectoryPrerequisite(t *testing.T) {
	directory, err := windows.GetSystemDirectory()
	if err != nil {
		t.Fatal(err)
	}
	var process, native uint16
	if err := windows.IsWow64Process2(windows.CurrentProcess(), &process, &native); err != nil {
		t.Fatal(err)
	}
	if process != pe.IMAGE_FILE_MACHINE_UNKNOWN {
		t.Fatal("the test must run natively")
	}
	if err := checkDirectory(directory, native, "14.0.0"); err != nil {
		t.Fatalf("the qualification host needs the native prerequisite: %v", err)
	}
	if err := checkDirectory(directory, native, "14.65535.65535"); err == nil || !strings.Contains(err.Error(), "system msvcp140.dll is") {
		t.Fatalf("an installed but insufficient version was not refused: %v", err)
	}
	wrong := uint16(pe.IMAGE_FILE_MACHINE_AMD64)
	if native == wrong {
		wrong = pe.IMAGE_FILE_MACHINE_ARM64
	}
	if err := checkDirectory(directory, wrong, "14.0.0"); err == nil || !strings.Contains(err.Error(), "wrong machine type") {
		t.Fatalf("a DLL for the wrong machine was not refused: %v", err)
	}
}

func TestMissingSystemRuntimeNeverSearchesPath(t *testing.T) {
	decoy := t.TempDir()
	if err := os.WriteFile(filepath.Join(decoy, "msvcp140.dll"), []byte("inert DLL decoy"), 0o600); err != nil {
		t.Fatal(err)
	}
	t.Setenv("Path", decoy)
	system := t.TempDir()
	if err := checkDirectory(system, pe.IMAGE_FILE_MACHINE_AMD64, "14.44.35230"); err == nil || !strings.Contains(err.Error(), "cannot open system msvcp140.dll") {
		t.Fatalf("missing system prerequisite was not refused: %v", err)
	}
	if entries, err := os.ReadDir(system); err != nil || len(entries) != 0 {
		t.Fatalf("the prerequisite check changed the installation state: %v, %v", entries, err)
	}
}
