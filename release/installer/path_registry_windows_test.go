package main

import (
	"bytes"
	"encoding/binary"
	"errors"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"syscall"
	"testing"
	"unicode/utf16"
	"unsafe"

	"golang.org/x/sys/windows"
	"golang.org/x/sys/windows/registry"
)

func verifySealedRegistryPath(t *testing.T, installer, archive string) {
	t.Helper()
	key, err := registry.OpenKey(registry.CURRENT_USER, environmentKey, registry.QUERY_VALUE|registry.SET_VALUE)
	if err != nil {
		t.Fatal(err)
	}
	defer key.Close()
	for _, test := range []struct {
		name      string
		kind      uint32
		value     string
		nulls     int
		unchanged bool
	}{
		{name: "zero-byte", kind: registry.SZ},
		{name: "unterminated", kind: registry.EXPAND_SZ, value: `C:\Existing;;`},
		{name: "double-NUL", kind: registry.SZ, value: `C:\Existing`, nulls: 2},
		{name: "expandable", kind: registry.EXPAND_SZ, value: `%USERPROFILE%\bin;C:\KEEP;`, nulls: 1},
		{name: "embedded-NUL", kind: registry.SZ, value: "before\x00after", nulls: 1, unchanged: true},
	} {
		t.Run(test.name, func(t *testing.T) {
			beforeKind, before := readTestPathBytes(t, key)
			defer func() {
				var err error
				if beforeKind == 0 {
					err = key.DeleteValue("Path")
					if errors.Is(err, os.ErrNotExist) {
						err = nil
					}
				} else {
					err = setTestPathBytes(key, beforeKind, before)
				}
				if err != nil {
					t.Errorf("restore original user PATH: %v", err)
				}
			}()
			original := encodeTestPath(test.value, test.nulls)
			if err := setTestPathBytes(key, test.kind, original); err != nil {
				t.Fatal(err)
			}
			assertTestPathBytes(t, key, test.kind, original)
			parent := privateWorkbookParent(t)
			data, bin := filepath.Join(parent, "data"), filepath.Join(parent, "bin")
			output, err := exec.Command(installer, "install", "--archive", archive, "--data-dir", data, "--bin-dir", bin).CombinedOutput()
			if err != nil {
				t.Fatalf("install with %s user PATH: %v\n%s", test.name, err, output)
			}
			t.Logf("%s", output)
			next := original
			if test.unchanged {
				if !strings.Contains(string(output), "PATH manually") {
					t.Fatalf("install did not give manual PATH guidance: %s", output)
				}
			} else {
				value := bin
				if test.value != "" {
					value = test.value + ";" + bin
				}
				next = encodeTestPath(value, test.nulls)
			}
			assertTestPathBytes(t, key, test.kind, next)
			output, err = exec.Command(installer, "uninstall", "--data-dir", data).CombinedOutput()
			if err != nil {
				t.Fatalf("uninstall with %s user PATH: %v\n%s", test.name, err, output)
			}
			t.Logf("%s", output)
			assertTestPathBytes(t, key, test.kind, original)
		})
	}
}

func encodeTestPath(value string, nulls int) []byte {
	units := utf16.Encode([]rune(value))
	data := make([]byte, 2*(len(units)+nulls))
	for i, unit := range units {
		binary.LittleEndian.PutUint16(data[2*i:], unit)
	}
	return data
}

func setTestPathBytes(key registry.Key, kind uint32, data []byte) error {
	proc := windows.NewLazySystemDLL("advapi32.dll").NewProc("RegSetValueExW")
	name, err := windows.UTF16PtrFromString("Path")
	if err != nil {
		return err
	}
	result, _, _ := proc.Call(uintptr(key), uintptr(unsafe.Pointer(name)), 0, uintptr(kind),
		uintptr(unsafe.Pointer(unsafe.SliceData(data))), uintptr(len(data)))
	runtime.KeepAlive(name)
	runtime.KeepAlive(data)
	if result != 0 {
		return syscall.Errno(result)
	}
	return nil
}

func readTestPathBytes(t *testing.T, key registry.Key) (uint32, []byte) {
	t.Helper()
	length, kind, err := key.GetValue("Path", nil)
	if errors.Is(err, os.ErrNotExist) {
		return 0, nil
	}
	if err != nil {
		t.Fatal(err)
	}
	if length == 0 {
		return kind, nil
	}
	data := make([]byte, length)
	read, readKind, err := key.GetValue("Path", data)
	if err != nil || read != length || readKind != kind {
		t.Fatalf("read fixture PATH: read=%d kind=%d error=%v", read, readKind, err)
	}
	return kind, data
}

func assertTestPathBytes(t *testing.T, key registry.Key, kind uint32, bytesWanted []byte) {
	t.Helper()
	gotKind, data := readTestPathBytes(t, key)
	if gotKind != kind || !bytes.Equal(data, bytesWanted) {
		t.Fatalf("PATH kind and raw bytes = %d, %x. Want %d, %x", gotKind, data, kind, bytesWanted)
	}
}
