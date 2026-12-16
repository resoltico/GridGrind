package main

import (
	"bytes"
	"context"
	"crypto/rand"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"strconv"
	"strings"
	"syscall"
	"testing"
	"time"
	"unsafe"

	"golang.org/x/sys/windows"
	"golang.org/x/sys/windows/registry"
	"gridgrind/installer/internal/installlayout"
)

func createWithACL(t *testing.T, path, acl string) {
	t.Helper()
	account, err := currentAccount()
	if err != nil {
		t.Fatal(err)
	}
	sid := account.String()
	security, err := windows.SecurityDescriptorFromString("O:" + sid + "D:P(A;OICI;FA;;;" + sid + ")(A;OICI;FA;;;SY)" + acl)
	if err != nil {
		t.Fatal(err)
	}
	name, err := windows.UTF16PtrFromString(path)
	if err != nil {
		t.Fatal(err)
	}
	attributes := windows.SecurityAttributes{Length: uint32(unsafe.Sizeof(windows.SecurityAttributes{})), SecurityDescriptor: security}
	if err := windows.CreateDirectory(name, &attributes); err != nil {
		t.Fatal(err)
	}
}

func TestWindowsTrustedSystemOwner(t *testing.T) {
	account, err := currentAccount()
	if err != nil {
		t.Fatal(err)
	}
	for name, trusted := range map[string]bool{
		"S-1-5-80-956008885-3418522649-1831038044-1853292631-2271478464": true,
		"S-1-5-80-0": false, // All services
	} {
		sid, err := windows.StringToSid(name)
		if err != nil {
			t.Fatal(err)
		}
		if trustedPrincipal(sid, account) != trusted {
			t.Fatalf("unexpected trust for system service SID %s", name)
		}
	}
}

func TestWindowsFrozenArchiveIsPrivateAndRemovedOnClose(t *testing.T) {
	frozen, err := newFrozenArchive()
	if err != nil {
		t.Fatal(err)
	}
	defer frozen.Close()
	account, err := currentAccount()
	if err != nil {
		t.Fatal(err)
	}
	security, err := windows.GetSecurityInfo(windows.Handle(frozen.Fd()), windows.SE_FILE_OBJECT,
		windows.OWNER_SECURITY_INFORMATION|windows.DACL_SECURITY_INFORMATION)
	if err != nil {
		t.Fatal(err)
	}
	owner, _, err := security.Owner()
	if err != nil || owner == nil || !owner.Equals(account) {
		t.Fatalf("private archive file must belong to the current account: %v", err)
	}
	control, _, err := security.Control()
	if err != nil || control&windows.SE_DACL_PROTECTED == 0 {
		t.Fatalf("private archive file must have a protected DACL: %v", err)
	}
	if err := frozen.Close(); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Lstat(frozen.Name()); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("private archive file survived close: %v", err)
	}
}

func TestWindowsDirectoryAuthority(t *testing.T) {
	root := t.TempDir()
	data := filepath.Join(root, "safe", "data")
	createWithACL(t, filepath.Dir(data), "")
	if err := prepareDirectory(data, false); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("inspect absent directory: %v", err)
	}
	if err := prepareDirectory(data, true); err != nil {
		t.Fatalf("create private directory: %v", err)
	}
	if err := prepareDirectory(data, false); err != nil {
		t.Fatalf("verify created directory: %v", err)
	}
	for _, sid := range []string{"S-1-15-2-2", "S-1-15-3-1"} {
		capability := filepath.Join(root, sid)
		createWithACL(t, capability, "(A;OICI;FA;;;"+sid+")")
		if err := prepareDirectory(capability, false); err != nil {
			t.Fatalf("AppContainer SID %s must not grant another account authority: %v", sid, err)
		}
	}

	untrusted := filepath.Join(root, "untrusted")
	createWithACL(t, untrusted, "(A;OICI;FA;;;WD)")
	if err := prepareDirectory(untrusted, false); err == nil {
		t.Fatal("accepted a directory writable by Everyone")
	}
	if err := prepareDirectory(filepath.Join(untrusted, "data"), true); err == nil {
		t.Fatal("accepted an ancestor that grants delete-child to Everyone")
	}
	if _, err := os.Stat(filepath.Join(untrusted, "data")); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("unsafe parent changed: %v", err)
	}

	inheritOnly := filepath.Join(root, "inherit-only")
	createWithACL(t, inheritOnly, "(A;OICIIO;FA;;;WD)")
	if err := prepareDirectory(inheritOnly, false); err == nil {
		t.Fatal("accepted a bin directory that would give Everyone write access to new files")
	}
}

func TestArchiveAccessFailureIsReportedBeforeDirectoryAuthority(t *testing.T) {
	old := packagePins
	t.Cleanup(func() { packagePins = old })
	pins, err := json.Marshal(identity{
		Target: hostTarget(), Version: "0.91.0", Bytes: 1,
		ArchiveSHA: strings.Repeat("a", 64), JarSHA: strings.Repeat("b", 64),
	})
	if err != nil {
		t.Fatal(err)
	}
	packagePins = string(pins)
	root := t.TempDir()
	unsafe := filepath.Join(root, "untrusted")
	createWithACL(t, unsafe, "(A;OICI;FA;;;WD)")
	missing := filepath.Join(root, "missing.zip")
	unreadable := filepath.Join(root, "unreadable.zip")
	if err := os.WriteFile(unreadable, []byte("archive"), 0o600); err != nil {
		t.Fatal(err)
	}
	// The held handle prevents the installer from opening this file for reading.
	handle, err := openWindowsObject(unreadable, windows.GENERIC_WRITE, 0)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() {
		if err := windows.CloseHandle(handle); err != nil {
			t.Error(err)
		}
	})
	for _, test := range []struct {
		name, path string
		want       error
	}{
		{"missing", missing, os.ErrNotExist},
		{"unreadable", unreadable, windows.ERROR_SHARING_VIOLATION},
	} {
		t.Run(test.name, func(t *testing.T) {
			err := run(context.Background(), []string{"install", "--archive", test.path, "--data-dir", unsafe}, io.Discard)
			if !errors.Is(err, test.want) {
				t.Fatalf("archive access failure should be reported first: %v", err)
			}
		})
	}
}

func TestLinkedDirectoryRefusalNamesWindowsPhysicalPath(t *testing.T) {
	t.Run("junction", func(t *testing.T) {
		checkLinkedDirectoryRefusal(t, createTestJunction)
	})
	t.Run("symlink", func(t *testing.T) {
		checkLinkedDirectoryRefusal(t, func(physical, linked string) error {
			err := os.Symlink(physical, linked)
			if errors.Is(err, windows.ERROR_PRIVILEGE_NOT_HELD) {
				t.Skip("creating Windows symbolic links requires Developer Mode or SeCreateSymbolicLinkPrivilege")
			}
			return err
		})
	})
}

func createTestJunction(physical, linked string) error {
	cmd := exec.Command(filepath.Join(os.Getenv("SystemRoot"), "System32", "cmd.exe"))
	cmd.SysProcAttr = &syscall.SysProcAttr{CmdLine: `cmd.exe /d /v:off /c mklink /J "%GG_TEST_LINK%" "%GG_TEST_TARGET%"`}
	cmd.Env = append(os.Environ(), "GG_TEST_LINK="+linked, "GG_TEST_TARGET="+physical)
	if output, err := cmd.CombinedOutput(); err != nil {
		return fmt.Errorf("mklink /J: %w: %s", err, output)
	}
	return nil
}

func checkLinkedDirectoryRefusal(t *testing.T, link func(physical, linked string) error) {
	t.Helper()
	parent := privateWorkbookParent(t)
	physical, linked := filepath.Join(parent, "physical"), filepath.Join(parent, "linked")
	if err := os.Mkdir(physical, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := link(physical, linked); err != nil {
		t.Fatal(err)
	}
	err := prepareDirectory(filepath.Join(linked, "data"), true)
	if err == nil || !strings.Contains(err.Error(), strconv.Quote(linked)) || !strings.Contains(err.Error(), strconv.Quote(physical)) ||
		!strings.Contains(err.Error(), "physical path") {
		t.Fatalf("expected linked component and physical path: %v", err)
	}
	if _, err := os.Stat(filepath.Join(physical, "data")); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("installer wrote through a link: %v", err)
	}
}

func TestWindowsNoClobberAndSelectorReplace(t *testing.T) {
	dir := t.TempDir()
	source := filepath.Join(dir, "pending")
	active := filepath.Join(dir, "active")
	for name, content := range map[string]string{source: "new", active: "old"} {
		if err := os.WriteFile(name, []byte(content), 0o600); err != nil {
			t.Fatal(err)
		}
	}
	if err := publishPath(source, active, false); !errors.Is(err, os.ErrExist) {
		t.Fatalf("occupied selector was not refused: %v", err)
	}
	handle, err := openWindowsObject(active, windows.GENERIC_READ, windows.FILE_SHARE_READ|windows.FILE_SHARE_DELETE)
	if err != nil {
		t.Fatal(err)
	}
	previous := os.NewFile(uintptr(handle), active)
	defer previous.Close()
	if err := publishPath(source, active, true); err != nil {
		t.Fatalf("replace selector while old reader is open: %v", err)
	}
	old, err := io.ReadAll(previous)
	if err != nil || string(old) != "old" {
		t.Fatalf("open reader saw %q: %v", old, err)
	}
	current, err := os.ReadFile(active)
	if err != nil || string(current) != "new" {
		t.Fatalf("new reader saw %q: %v", current, err)
	}
}

func TestWindowsRemovalRetriesWhileEntryIsHeld(t *testing.T) {
	name := filepath.Join(t.TempDir(), "held.exe")
	if err := os.WriteFile(name, []byte("owned"), 0o600); err != nil {
		t.Fatal(err)
	}
	id, err := fileIdentity(name)
	if err != nil {
		t.Fatal(err)
	}
	hold, err := openWindowsObject(name, windows.GENERIC_READ, windows.FILE_SHARE_READ)
	if err != nil {
		t.Fatal(err)
	}
	closed := make(chan error, 1)
	time.AfterFunc(250*time.Millisecond, func() { closed <- windows.CloseHandle(hold) })
	removed := removeOwned(name, id)
	if err := <-closed; err != nil {
		t.Fatal(err)
	}
	if removed != nil {
		t.Fatalf("release during backoff did not allow removal: %v", removed)
	}
	if _, err := os.Stat(name); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("entry survived removal: %v", err)
	}
}

func TestWindowsRemovalWaitsForPendingDeletion(t *testing.T) {
	name := filepath.Join(t.TempDir(), "pending.exe")
	if err := os.WriteFile(name, []byte("owned"), 0o600); err != nil {
		t.Fatal(err)
	}
	id, err := fileIdentity(name)
	if err != nil {
		t.Fatal(err)
	}
	const share = noDeleteShare | windows.FILE_SHARE_DELETE
	hold, err := openWindowsObject(name, windows.GENERIC_READ, share)
	if err != nil {
		t.Fatal(err)
	}
	deleting, err := openWindowsObject(name, windows.DELETE, share)
	if err != nil {
		_ = windows.CloseHandle(hold)
		t.Fatal(err)
	}
	disposition := byte(1)
	marked := windows.NtSetInformationFile(deleting, &windows.IO_STATUS_BLOCK{}, &disposition, 1, windows.FileDispositionInformation)
	if err := errors.Join(marked, windows.CloseHandle(deleting)); err != nil {
		_ = windows.CloseHandle(hold)
		t.Fatal(err)
	}
	closed := make(chan error, 1)
	time.AfterFunc(250*time.Millisecond, func() { closed <- windows.CloseHandle(hold) })
	removed := removeOwned(name, id)
	if err := <-closed; err != nil {
		t.Fatal(err)
	}
	if !errors.Is(removed, os.ErrNotExist) {
		t.Fatalf("expected the pending deletion to finish: %v", removed)
	}
}

func TestWindowsUninstallResumesAfterHeldDataDirectory(t *testing.T) {
	parent := privateWorkbookParent(t)
	l := locations{data: filepath.Join(parent, "data"), bin: filepath.Join(parent, "bin")}
	for _, dir := range []string{l.data, l.bin} {
		if err := prepareDirectory(dir, true); err != nil {
			t.Fatal(err)
		}
	}
	id, err := fileIdentity(l.data)
	if err != nil {
		t.Fatal(err)
	}
	s := &state{Schema: stateSchema, DataID: id, DataCreated: true,
		Bin: l.bin, Installed: make(map[string]generation)}
	if err := l.recordBootstrap(s); err != nil {
		t.Fatal(err)
	}
	hold, err := openWindowsObject(l.data, windows.GENERIC_READ, noDeleteShare)
	if err != nil {
		t.Fatal(err)
	}
	refused := uninstallRelease(l, true, io.Discard)
	if err := windows.CloseHandle(hold); err != nil {
		t.Fatal(err)
	}
	if refused == nil || !strings.Contains(refused.Error(), strconv.Quote(l.data)) ||
		!strings.Contains(refused.Error(), "run uninstall again") {
		t.Errorf("expected a removal refusal naming %q and its remedy: %v", l.data, refused)
	}
	if err := uninstallRelease(l, true, io.Discard); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Stat(l.data); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("owned directory survived retry: %v", err)
	}
}

func TestWindowsRemovalBindsIdentityAndPreservesForeignStreams(t *testing.T) {
	root := t.TempDir()
	name := filepath.Join(root, "recorded.exe")
	if err := os.WriteFile(name, []byte("first"), 0o600); err != nil {
		t.Fatal(err)
	}
	first, err := fileIdentity(name)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.Rename(name, filepath.Join(root, "original.exe")); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(name, []byte("replacement"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := removeOwned(name, first); err == nil {
		t.Fatal("a replacement with the same name was removed")
	}
	current, err := fileIdentity(name)
	if err != nil {
		t.Fatal(err)
	}
	foreignPath := name + ":caller-notes"
	if err := os.WriteFile(foreignPath, []byte("keep"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := removeOwned(name, current); err == nil {
		t.Fatal("a file with an unowned data stream was removed")
	}
	if contents, err := os.ReadFile(foreignPath); err != nil || string(contents) != "keep" {
		t.Fatalf("unowned stream contents = %q, err = %v", contents, err)
	}
	if err := os.Remove(foreignPath); err != nil {
		t.Fatal(err)
	}
	if err := removeOwned(name, current); err != nil {
		t.Fatal(err)
	}
	if err := removeOwned(name, current); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("second removal error = %v", err)
	}
}

func TestWindowsGenerationInUse(t *testing.T) {
	directory := t.TempDir()
	handle, err := openWindowsObject(directory, windows.GENERIC_READ, noDeleteShare)
	if err != nil {
		t.Fatal(err)
	}
	busy := checkGenerationIdle(directory)
	if err := windows.CloseHandle(handle); err != nil {
		t.Fatal(err)
	}
	if !isInUse(busy) {
		t.Fatalf("busy generation error = %v", busy)
	}
	if err := checkGenerationIdle(directory); err != nil {
		t.Fatalf("released generation error = %v", err)
	}
}

func TestWindowsArchiveProvenance(t *testing.T) {
	dir := t.TempDir()
	source := filepath.Join(dir, "input.zip")
	target := filepath.Join(dir, "staged.exe")
	for _, name := range []string{source, target} {
		if err := os.WriteFile(name, []byte("payload"), 0o600); err != nil {
			t.Fatal(err)
		}
	}
	mark := []byte("[ZoneTransfer]\r\nZoneId=3\r\n")
	if err := os.WriteFile(source+zoneStream, mark, 0o600); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(source+":caller-notes", []byte("keep"), 0o600); err != nil {
		t.Fatal(err)
	}
	archive, err := openArchiveSource(source)
	if err != nil {
		t.Fatal(err)
	}
	defer archive.Close()
	received, err := readArchiveMark(archive)
	if err != nil || !bytes.Equal(received, mark) {
		t.Fatalf("archive zone = %q, err = %v", received, err)
	}
	for _, mark := range [][]byte{received, received, nil} {
		if err := applyArchiveMark(target, mark); err != nil {
			t.Fatal(err)
		}
	}
	if err := applyArchiveMark(target, []byte("[ZoneTransfer]\r\nZoneId=1\r\n")); err == nil {
		t.Fatal("accepted weaker provenance")
	}
	if stored, err := os.ReadFile(target + zoneStream); err != nil || !bytes.Equal(stored, mark) {
		t.Fatalf("stored zone = %q, err = %v", stored, err)
	}
}

func TestWindowsPathRegistryValuePreservesTypeAndBytes(t *testing.T) {
	name := "GridGrind-Path-Test-" + rand.Text()
	key, _, err := registry.CreateKey(registry.CURRENT_USER, name, registry.ALL_ACCESS)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() {
		if err := errors.Join(key.Close(), registry.DeleteKey(registry.CURRENT_USER, name)); err != nil {
			t.Error(err)
		}
	})
	const bin = `C:\Users\Account\GridGrind\bin`
	for _, test := range []struct {
		name string
		base registryPath
	}{
		{name: "unset"},
		{name: "empty", base: registryPath{Exists: true, Kind: registry.SZ, TrailingNULs: 1}},
		{name: "ordinary", base: registryPath{Exists: true, Kind: registry.SZ, TrailingNULs: 1, Value: `C:\Other;;C:\KEEP;`}},
		{name: "expandable", base: registryPath{Exists: true, Kind: registry.EXPAND_SZ, TrailingNULs: 1, Value: `%USERPROFILE%\日本語;;C:\Keep;`}},
	} {
		t.Run(test.name, func(t *testing.T) {
			unset := registryPath{}
			if err := writeRegistryPath(key, unset, test.base); err != nil {
				t.Fatal(err)
			}
			withBin := test.base
			withBin.Exists = true
			if withBin.Kind == 0 {
				withBin.Kind = registry.SZ
				withBin.TrailingNULs = 1
			}
			if withBin.Value != "" {
				withBin.Value += ";"
			}
			withBin.Value += bin
			if err := writeRegistryPath(key, test.base, withBin); err != nil {
				t.Fatal(err)
			}
			if observed, err := readRegistryPath(key); err != nil || observed != withBin {
				t.Fatalf("updated PATH = %#v, err = %v", observed, err)
			}
			if err := writeRegistryPath(key, unset, test.base); err == nil || !strings.Contains(err.Error(), "changed") {
				t.Fatalf("unexpected PATH update outcome: %v", err)
			}
			if err := writeRegistryPath(key, withBin, test.base); err != nil {
				t.Fatal(err)
			}
			if observed, err := readRegistryPath(key); err != nil || observed != test.base {
				t.Fatalf("restored PATH = %#v, err = %v", observed, err)
			}
			if err := writeRegistryPath(key, test.base, unset); err != nil {
				t.Fatal(err)
			}
		})
	}
}

func TestWindowsPruneSkipsInUseGenerationAndRetries(t *testing.T) {
	install := locations{data: t.TempDir(), bin: t.TempDir()}
	s, err := install.begin(false, false)
	if err != nil {
		t.Fatalf("initialize installation: %v", err)
	}
	if err := install.prepareGenerations(s); err != nil {
		t.Fatalf("initialize generations: %v", err)
	}
	pins := identity{Version: "1.2.3", Target: "windows-x64", Bytes: 1, ArchiveSHA: strings.Repeat("a", 64), JarSHA: strings.Repeat("b", 64)}
	name := installlayout.Generation(pins.Version, pins.ArchiveSHA)
	directory := install.generation(name)
	if err := os.Mkdir(directory, 0o700); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(directory, "payload")
	if err := os.WriteFile(path, []byte("keep during use"), 0o600); err != nil {
		t.Fatal(err)
	}
	entries, err := inventory(directory)
	if err != nil {
		t.Fatal(err)
	}
	s.Installed[name] = generation{Pins: pins, Entries: entries}
	if err := install.save(s); err != nil {
		t.Fatal(err)
	}
	handle, err := openWindowsObject(directory, windows.GENERIC_READ, noDeleteShare)
	if err != nil {
		t.Fatal(err)
	}
	var output bytes.Buffer
	busyErr := install.prune(s, &output)
	if err := windows.CloseHandle(handle); err != nil {
		t.Fatal(err)
	}
	if busyErr != nil || !strings.Contains(output.String(), "1.2.3 is in use") {
		t.Fatalf("busy prune: %v, output: %s", busyErr, &output)
	}
	if len(s.Installed) != 1 {
		t.Fatal("busy generation was dropped from the installation record")
	}
	if bytes, err := os.ReadFile(path); err != nil || string(bytes) != "keep during use" {
		t.Fatalf("busy generation changed: %q, %v", bytes, err)
	}
	if err := install.prune(s, io.Discard); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Stat(directory); len(s.Installed) != 0 || !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("released generation survived prune: %v", err)
	}
	recorded, err := install.read()
	if err != nil {
		t.Fatalf("read pruned installation record: %v", err)
	}
	if len(recorded.Installed) != 0 {
		t.Fatal("pruned generation remained in the saved state")
	}
}

func TestWindowsPathRemovalLeavesDuplicateCandidates(t *testing.T) {
	l := locations{bin: `C:\Tools\GridGrind\bin`}
	s := &state{Path: &pathChange{
		Before: registryPath{Exists: true, Kind: registry.EXPAND_SZ, Value: `%USERPROFILE%\bin;`},
		After:  registryPath{Exists: true, Kind: registry.EXPAND_SZ, Value: `%USERPROFILE%\bin;;` + l.bin},
	}}
	duplicate := s.Path.After
	duplicate.Value += ";" + l.bin
	observed, err := l.pathAfterRemoval(s, duplicate)
	if err == nil || observed != duplicate {
		t.Fatalf("duplicate PATH candidates were modified: %#v, %v", observed, err)
	}
	edited := s.Path.After
	edited.Value += `;C:\Other;;`
	expected := edited
	expected.Value = s.Path.Before.Value + `;C:\Other;;`
	if observed, err := l.pathAfterRemoval(s, edited); err != nil || observed != expected {
		t.Fatalf("edited PATH changed beyond its owned entry: %#v, %v", observed, err)
	}
}

func TestWindowsPathFallbackPreservesPendingReceipt(t *testing.T) {
	l := locations{data: t.TempDir(), bin: t.TempDir()}
	s, err := l.begin(false, false)
	if err != nil {
		t.Fatal(err)
	}
	before := registryPath{Exists: true, Kind: registry.EXPAND_SZ, Value: `%USERPROFILE%\Tools`, TrailingNULs: 2}
	after := before
	after.Value += ";" + l.bin
	pending := pathChange{Before: before, After: after}
	s.Path = &pending
	if err := l.save(s); err != nil {
		t.Fatal(err)
	}

	// Model a previously applied edit followed by an unrelated PATH addition,
	// with only the pending receipt saved before the installer was interrupted.
	current := after
	const unrelated = `;C:\NewTools`
	current.Value += unrelated
	var output bytes.Buffer
	if err := l.leavePathUnchanged(s, &output, errors.New("the Windows user PATH changed during installation")); err != nil {
		t.Fatal(err)
	}
	recorded, err := l.read()
	if err != nil {
		t.Fatal(err)
	}
	if recorded.Path == nil || *recorded.Path != pending || recorded.PathApplied {
		t.Fatalf("recovery altered the pending edit receipt: %+v", recorded.Path)
	}
	if !strings.Contains(output.String(), "could not confirm a previous Windows user PATH edit") {
		t.Fatalf("missing guidance about the pending edit: %q", output.String())
	}
	want := before
	want.Value += unrelated
	restored, err := l.pathAfterRemoval(recorded, current)
	if err != nil || restored != want {
		t.Fatalf("removing the pending edit produced %#v, %v; want %#v", restored, err, want)
	}
}
