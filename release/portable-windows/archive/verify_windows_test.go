package main

import (
	"bytes"
	"crypto/sha256"
	"encoding/json"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
	"unsafe"

	"golang.org/x/sys/windows"
)

func TestNativeExecutablePELayout(t *testing.T) {
	name, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	data, err := os.ReadFile(name)
	if err != nil {
		t.Fatal(err)
	}
	machine := map[string]uint16{"amd64": 0x8664, "arm64": 0xaa64}[runtime.GOARCH]
	members := packageMembers(machine)
	members[2].data = data
	if err := check(zipBytes(t, members), machine, jar); err != nil {
		t.Fatal(err)
	}
}

func TestSealedInstallerPublishesOnceOnNativeNTFS(t *testing.T) {
	user, err := windows.GetCurrentProcessToken().GetTokenUser()
	if err != nil {
		t.Fatal(err)
	}
	sid := user.User.Sid.String()
	security, err := windows.SecurityDescriptorFromString("O:" + sid + "D:P(A;OICI;FA;;;" + sid + ")(A;OICI;FA;;;SY)")
	if err != nil {
		t.Fatal(err)
	}
	directory := filepath.Join(t.TempDir(), "owned")
	destination, err := windows.UTF16PtrFromString(directory)
	if err != nil {
		t.Fatal(err)
	}
	attrs := windows.SecurityAttributes{SecurityDescriptor: security}
	attrs.Length = uint32(unsafe.Sizeof(attrs))
	if err := windows.CreateDirectory(destination, &attrs); err != nil {
		t.Fatal(err)
	}
	facts := map[string]struct {
		target  string
		machine uint16
	}{"amd64": {"windows-x64", 0x8664}, "arm64": {"windows-arm64", 0xaa64}}[runtime.GOARCH]
	members := packageMembers(facts.machine)
	self, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	members[2].data, err = os.ReadFile(self)
	if err != nil {
		t.Fatal(err)
	}
	archive := zipBytes(t, members)
	archivePath := filepath.Join(t.TempDir(), "trial.zip")
	if err := os.WriteFile(archivePath, archive, 0o600); err != nil {
		t.Fatal(err)
	}
	pins := identity{facts.target, "1.0.0", int64(len(archive)), fmt.Sprintf("%x", sha256.Sum256(archive)), fmt.Sprintf("%x", sha256.Sum256(jar))}
	encoded, err := json.Marshal(pins)
	if err != nil {
		t.Fatal(err)
	}
	oldPins := packagePins
	defer func() { packagePins = oldPins }()
	packagePins = string(encoded)
	args := []string{"install", "-archive", archivePath, "-install-dir", directory}
	var output bytes.Buffer
	if err := run(args, &output); err != nil {
		t.Fatal(err)
	}
	launcher := filepath.Join(directory, root, "bin", "gridgrind.exe")
	if strings.TrimSpace(output.String()) != launcher {
		t.Fatalf("reported launcher %q, want %q", output.String(), launcher)
	}
	if output, err := exec.Command(launcher, "-test.run=^$").CombinedOutput(); err != nil {
		t.Fatalf("starting installed executable: %v\n%s", err, output)
	}
	if err := run(args, io.Discard); err == nil || !strings.Contains(err.Error(), "installation already exists") {
		t.Fatalf("duplicate install returned %v", err)
	}
	remaining, err := os.ReadDir(directory)
	if err != nil || len(remaining) != 1 || remaining[0].Name() != root {
		t.Fatalf("unexpected entries after a refused install: %v, %v", remaining, err)
	}
	installedJar, err := os.ReadFile(filepath.Join(directory, root, "lib", "gridgrind.jar"))
	if err != nil || !bytes.Equal(installedJar, jar) {
		t.Fatalf("installed JAR differs: %v", err)
	}
}
