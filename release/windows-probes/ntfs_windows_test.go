// These feasibility probes are independent of the product and run only on Windows.
package ntfs_test

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"syscall"
	"testing"
	"unsafe"
)

const (
	synchronize           = 0x00100000
	deleteAccess          = 0x00010000
	readAttributes        = 0x00000080
	shareAll              = syscall.FILE_SHARE_READ | syscall.FILE_SHARE_WRITE | syscall.FILE_SHARE_DELETE
	openReparsePoint      = 0x00200000
	checkDirectory        = 0x00000001
	checkFile             = 0x00000040
	synchronousIO         = 0x00000020
	fileRenameInformation = 10
)

var (
	kernel            = syscall.NewLazyDLL("kernel32.dll")
	nt                = syscall.NewLazyDLL("ntdll.dll")
	createRelative    = nt.NewProc("NtCreateFile")
	renameHandle      = nt.NewProc("NtSetInformationFile")
	processMachine    = kernel.NewProc("IsWow64Process2")
	volumeInformation = kernel.NewProc("GetVolumeInformationByHandleW")
	driveType         = kernel.NewProc("GetDriveTypeW")
)

type unicodeString struct {
	length, capacity uint16
	buffer           *uint16
}

type objectAttributes struct {
	length            uint32
	root              syscall.Handle
	name              *unicodeString
	flags             uint32
	security, quality uintptr
}

type ioStatusBlock struct {
	status, information uintptr
}

type renameInfo struct {
	replaceIfExists byte
	parent          syscall.Handle
	byteLength      uint32
	name            [256]uint16
}

type ntStatus uint32

func (status ntStatus) Error() string { return fmt.Sprintf("NTSTATUS 0x%08x", uint32(status)) }

func openRelative(parent syscall.Handle, name string, access, kind uint32) (syscall.Handle, error) {
	if name == "" || name == "." || name == ".." || strings.ContainsAny(name, `\/: `) ||
		strings.HasSuffix(name, ".") {
		return 0, fmt.Errorf("invalid probe component %q", name)
	}
	chars, err := syscall.UTF16FromString(name)
	if err != nil || len(chars) > 256 {
		return 0, fmt.Errorf("invalid probe component %q", name)
	}

	unicode := unicodeString{uint16(2 * (len(chars) - 1)), uint16(2 * len(chars)), &chars[0]}
	attr := objectAttributes{length: uint32(unsafe.Sizeof(objectAttributes{})), root: parent, name: &unicode}
	var handle syscall.Handle
	var result ioStatusBlock
	status, _, _ := createRelative.Call(
		uintptr(unsafe.Pointer(&handle)), uintptr(access|synchronize|readAttributes), uintptr(unsafe.Pointer(&attr)),
		uintptr(unsafe.Pointer(&result)), 0, 0, shareAll, 1, uintptr(kind|openReparsePoint|synchronousIO), 0, 0,
	)
	runtime.KeepAlive(chars)
	runtime.KeepAlive(unicode)
	if int32(status) < 0 {
		return 0, fmt.Errorf("NtCreateFile %q: NTSTATUS 0x%08x", name, uint32(status))
	}
	var info syscall.ByHandleFileInformation
	err = syscall.GetFileInformationByHandle(handle, &info)
	if err == nil && info.FileAttributes&syscall.FILE_ATTRIBUTE_REPARSE_POINT != 0 {
		err = fmt.Errorf("reparse point %q", name)
	}
	if err != nil {
		syscall.CloseHandle(handle)
		return 0, err
	}
	return handle, nil
}

func renameAbsent(source, parent syscall.Handle, name string) error {
	chars, err := syscall.UTF16FromString(name)
	info := renameInfo{parent: parent}
	if err != nil || len(chars) > len(info.name) {
		return fmt.Errorf("invalid rename probe component %q", name)
	}
	info.byteLength = uint32(2 * (len(chars) - 1))
	copy(info.name[:], chars)
	var result ioStatusBlock
	status, _, _ := renameHandle.Call(uintptr(source), uintptr(unsafe.Pointer(&result)),
		uintptr(unsafe.Pointer(&info)), unsafe.Sizeof(info), fileRenameInformation)
	if int32(status) < 0 {
		return fmt.Errorf("NtSetInformationFile %q: %w", name, ntStatus(status))
	}
	return nil
}

func requireABI(t *testing.T) {
	t.Helper()
	var attr objectAttributes
	var text unicodeString
	var rename renameInfo
	if unsafe.Sizeof(attr) != 48 || unsafe.Offsetof(attr.root) != 8 || unsafe.Offsetof(attr.name) != 16 ||
		unsafe.Sizeof(text) != 16 || unsafe.Offsetof(text.buffer) != 8 || unsafe.Sizeof(ioStatusBlock{}) != 16 ||
		unsafe.Offsetof(rename.parent) != 8 || unsafe.Offsetof(rename.name) != 20 {
		t.Fatal("unexpected Win64 structure layout")
	}
	var process, native uint16
	current, err := syscall.GetCurrentProcess()
	if err != nil {
		t.Fatal(err)
	}
	result, _, lastError := processMachine.Call(uintptr(current), uintptr(unsafe.Pointer(&process)), uintptr(unsafe.Pointer(&native)))
	t.Logf("GOARCH=%s IsWow64Process2 process=%#04x native=%#04x", runtime.GOARCH, process, native)
	expected := map[string]uint16{"amd64": 0x8664, "arm64": 0xaa64}[runtime.GOARCH]
	if result == 0 || process != 0 || expected == 0 || native != expected {
		t.Fatalf("native Windows x64 or ARM64 required: %v", lastError)
	}
}

func workdir(t *testing.T) (string, syscall.Handle) {
	t.Helper()
	requireABI(t)
	path := t.TempDir()
	root, err := syscall.UTF16PtrFromString(filepath.VolumeName(path) + "\\")
	if err != nil {
		t.Fatal(err)
	}
	if kind, _, _ := driveType.Call(uintptr(unsafe.Pointer(root))); kind != 3 {
		t.Fatalf("expected a local fixed drive, got type %d", kind)
	}
	name, err := syscall.UTF16PtrFromString(path)
	if err != nil {
		t.Fatal(err)
	}
	directory, err := syscall.CreateFile(name, syscall.GENERIC_READ|syscall.GENERIC_WRITE, shareAll, nil,
		syscall.OPEN_EXISTING, syscall.FILE_FLAG_BACKUP_SEMANTICS|openReparsePoint, 0)
	if err != nil {
		t.Fatal(err)
	}
	closeAfter(t, directory)
	var fs [32]uint16
	result, _, lastError := volumeInformation.Call(uintptr(directory), 0, 0, 0, 0, 0,
		uintptr(unsafe.Pointer(&fs[0])), uintptr(len(fs)))
	t.Logf("probe volume file system=%s", syscall.UTF16ToString(fs[:]))
	if result == 0 || syscall.UTF16ToString(fs[:]) != "NTFS" {
		t.Fatalf("local NTFS required: %v", lastError)
	}
	return path, directory
}

func closeAfter(t *testing.T, h syscall.Handle) {
	t.Helper()
	t.Cleanup(func() {
		if err := syscall.CloseHandle(h); err != nil {
			t.Error(err)
		}
	})
}

func open(t *testing.T, parent syscall.Handle, name string, access, kind uint32) syscall.Handle {
	t.Helper()
	h, err := openRelative(parent, name, access, kind)
	if err != nil {
		t.Fatal(err)
	}
	closeAfter(t, h)
	return h
}

func write(t *testing.T, path, text string) {
	t.Helper()
	if err := os.WriteFile(path, []byte(text), 0600); err != nil {
		t.Fatal(err)
	}
}

func checkHandleBytes(t *testing.T, h syscall.Handle, expected string) {
	t.Helper()
	buf := make([]byte, len(expected)+1)
	var n uint32
	if err := syscall.ReadFile(h, buf, &n, nil); err != nil || string(buf[:n]) != expected {
		t.Fatalf("read from held handle got %q, error %v, want %q", buf[:n], err, expected)
	}
}

func TestRelativeReadAfterNamespaceReplacement(t *testing.T) {
	path, root := workdir(t)
	old := filepath.Join(path, "parent")
	if err := os.Mkdir(old, 0700); err != nil {
		t.Fatal(err)
	}
	write(t, filepath.Join(old, "input"), "original")
	held := open(t, root, "parent", syscall.GENERIC_READ, checkDirectory)
	if err := os.Rename(old, filepath.Join(path, "previous")); err != nil {
		t.Fatal(err)
	}
	if err := os.Mkdir(old, 0700); err != nil {
		t.Fatal(err)
	}
	write(t, filepath.Join(old, "input"), "replacement")
	input := open(t, held, "input", syscall.GENERIC_READ, checkFile)
	checkHandleBytes(t, input, "original")
	replacement := open(t, root, "parent", syscall.GENERIC_READ, checkDirectory)
	checkHandleBytes(t, open(t, replacement, "input", syscall.GENERIC_READ, checkFile), "replacement")
}

func TestHandlePublicationDoesNotClobberFileOrDirectory(t *testing.T) {
	for _, tc := range []struct {
		name string
		kind uint32
	}{{"file", checkFile}, {"directory", checkDirectory}} {
		t.Run(tc.name, func(t *testing.T) {
			path, root := workdir(t)
			if err := os.Mkdir(filepath.Join(path, "staging"), 0700); err != nil {
				t.Fatal(err)
			}
			stagedName := filepath.Join("staging", "staged")
			for name, contents := range map[string]string{stagedName: "staged", "occupied": "occupied"} {
				entry := filepath.Join(path, name)
				if tc.kind == checkDirectory {
					if err := os.Mkdir(entry, 0700); err != nil {
						t.Fatal(err)
					}
					entry = filepath.Join(entry, "marker")
				}
				write(t, entry, contents)
			}
			staging := open(t, root, "staging", syscall.GENERIC_READ, checkDirectory)
			stage := open(t, staging, "staged", syscall.GENERIC_READ|deleteAccess, tc.kind)
			if err := renameAbsent(stage, root, "occupied"); !errors.Is(err, ntStatus(0xc0000035)) {
				t.Fatalf("no-replace rename did not report an occupied destination: %v", err)
			}
			if err := renameAbsent(stage, root, "published"); err != nil {
				t.Fatal(err)
			}
			for name, expected := range map[string]string{"published": "staged", "occupied": "occupied"} {
				if tc.kind == checkFile {
					// The held staging handle still has DELETE access after rename.
					// The verifier must open with FILE_SHARE_DELETE, too.
					checkHandleBytes(t, open(t, root, name, syscall.GENERIC_READ, checkFile), expected)
					continue
				}
				entry := filepath.Join(path, name)
				entry = filepath.Join(entry, "marker")
				if got, err := os.ReadFile(entry); err != nil || string(got) != expected {
					t.Fatalf("read %s: got %q, error %v, want %q", entry, got, err, expected)
				}
			}
			if _, err := os.Lstat(filepath.Join(path, stagedName)); !os.IsNotExist(err) {
				t.Fatalf("staging entry survived rename: %v", err)
			}
		})
	}
}

func TestHandleFlushRequiresWriteAccess(t *testing.T) {
	path, root := workdir(t)
	write(t, filepath.Join(path, "staged"), "old")
	reader := open(t, root, "staged", syscall.GENERIC_READ, checkFile)
	if err := syscall.FlushFileBuffers(reader); err != syscall.ERROR_ACCESS_DENIED {
		t.Fatalf("read-only FlushFileBuffers: got %v, want access denied", err)
	}
	writer := open(t, root, "staged", syscall.GENERIC_WRITE, checkFile)
	var n uint32
	if err := syscall.WriteFile(writer, []byte("new"), &n, nil); err != nil || n != 3 {
		t.Fatalf("WriteFile: wrote %d bytes, error %v", n, err)
	}
	if err := syscall.FlushFileBuffers(writer); err != nil {
		t.Fatal(err)
	}
	checkHandleBytes(t, reader, "new")
}

func TestHardlinkIdentityIsNotStoredName(t *testing.T) {
	path, root := workdir(t)
	first := filepath.Join(path, "first")
	write(t, first, "same file")
	if err := os.Link(first, filepath.Join(path, "second")); err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"first", "second"} {
		h := open(t, root, name, syscall.GENERIC_READ, checkFile)
		var info syscall.ByHandleFileInformation
		if err := syscall.GetFileInformationByHandle(h, &info); err != nil || info.NumberOfLinks != 2 {
			t.Fatalf("expected two stored entries for %s: %+v, %v", name, info, err)
		}
		t.Logf("entry %q volume=%#x file-index=%08x%08x", name, info.VolumeSerialNumber, info.FileIndexHigh, info.FileIndexLow)
		checkHandleBytes(t, h, "same file")
	}
	names, err := os.ReadDir(path)
	if err != nil || len(names) != 2 || names[0].Name() != "first" || names[1].Name() != "second" {
		t.Fatalf("expected distinct stored names: %v, %v", names, err)
	}
}

func TestReparsePointCannotBecomeReadAuthority(t *testing.T) {
	path, root := workdir(t)
	target := filepath.Join(path, "target")
	write(t, target, "foreign")
	if err := os.Symlink(target, filepath.Join(path, "link")); err != nil {
		t.Fatalf("could not create the required symlink control under current Windows policy: %v", err)
	}
	if h, err := openRelative(root, "link", syscall.GENERIC_READ, checkFile); err == nil {
		syscall.CloseHandle(h)
		t.Fatal("relative no-follow open admitted the symlink")
	} else if !strings.Contains(err.Error(), "reparse point") {
		t.Fatalf("failed before proving held-handle reparse inspection: %v", err)
	}
	checkHandleBytes(t, open(t, root, "target", syscall.GENERIC_READ, checkFile), "foreign")
}
