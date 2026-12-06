package main

import (
	"encoding/binary"
	"errors"
	"fmt"
	"os"
	"runtime"
	"slices"
	"unicode/utf8"
	"unsafe"

	"golang.org/x/sys/windows"
	"golang.org/x/sys/windows/registry"
)

const (
	environmentKey = "Environment"
	maxPathUTF16   = 32767
)

func readUserPath() (registryPath, error) {
	key, err := registry.OpenKey(registry.CURRENT_USER, environmentKey, registry.QUERY_VALUE)
	if errors.Is(err, os.ErrNotExist) {
		return registryPath{}, nil
	}
	if err != nil {
		return registryPath{}, err
	}
	defer key.Close()
	return readRegistryPath(key)
}

func readRegistryPath(key registry.Key) (registryPath, error) {
	const maxUTF16Bytes = 2 * maxPathUTF16
	length, kind, err := key.GetValue("Path", nil)
	if errors.Is(err, os.ErrNotExist) {
		return registryPath{}, nil
	}
	if err != nil {
		return registryPath{}, err
	}
	if kind != registry.SZ && kind != registry.EXPAND_SZ {
		return registryPath{}, fmt.Errorf("the Windows user PATH uses unsupported registry type %d", kind)
	}
	if length%2 != 0 || length > maxUTF16Bytes {
		return registryPath{}, errors.New("the Windows user PATH has invalid registry data")
	}
	data := make([]byte, length)
	read, readKind, err := key.GetValue("Path", data)
	if err != nil {
		return registryPath{}, err
	}
	if read != len(data) || readKind != kind {
		return registryPath{}, errors.New("the Windows user PATH changed while reading it")
	}
	units := make([]uint16, length/2)
	for index := range units {
		units[index] = binary.LittleEndian.Uint16(data[index*2:])
	}
	end := len(units)
	for end > 0 && units[end-1] == 0 {
		end--
	}
	value := windows.UTF16ToString(units[:end])
	roundTrip, err := windows.UTF16FromString(value)
	if err != nil || !utf8.ValidString(value) || !slices.Equal(roundTrip[:len(roundTrip)-1], units[:end]) {
		return registryPath{}, errors.New("the Windows user PATH has invalid registry data")
	}
	return registryPath{Exists: true, Kind: kind, Value: value, TrailingNULs: len(units) - end}, nil
}

func writeUserPath(previous, next registryPath) error {
	if previous == next {
		return nil
	}
	const access = registry.QUERY_VALUE | registry.SET_VALUE
	key, err := registry.OpenKey(registry.CURRENT_USER, environmentKey, access)
	if errors.Is(err, os.ErrNotExist) && !previous.Exists && next.Exists {
		key, _, err = registry.CreateKey(registry.CURRENT_USER, environmentKey, access)
	}
	if err != nil {
		return err
	}
	defer key.Close()
	return writeRegistryPath(key, previous, next)
}

func writeRegistryPath(key registry.Key, previous, next registryPath) error {
	current, err := readRegistryPath(key)
	if err != nil {
		return err
	}
	if current != previous {
		return errors.New("the Windows user PATH changed before it could be updated")
	}
	if !next.Exists {
		if previous.Exists {
			return key.DeleteValue("Path")
		}
		return nil
	}
	if next.Kind != registry.SZ && next.Kind != registry.EXPAND_SZ {
		return fmt.Errorf("the Windows user PATH uses unsupported registry type %d", next.Kind)
	}
	encoded, err := windows.UTF16FromString(next.Value)
	if err != nil || !utf8.ValidString(next.Value) {
		return errors.New("the Windows user PATH cannot be represented in the registry")
	}
	units := encoded[:len(encoded)-1]
	if next.TrailingNULs < 0 || next.TrailingNULs > maxPathUTF16-len(units) {
		return errors.New("the Windows user PATH cannot be represented in the registry")
	}
	data := make([]byte, 2*(len(units)+next.TrailingNULs))
	for i, unit := range units {
		binary.LittleEndian.PutUint16(data[2*i:], unit)
	}
	return setRawRegistryPath(key, next.Kind, data)
}

// RegSetValueExW can add a terminator to a string. The native call writes
// an exact byte count so an edit and its removal preserve the stored style.
func setRawRegistryPath(key registry.Key, kind uint32, data []byte) error {
	proc := windows.NewLazySystemDLL("ntdll.dll").NewProc("NtSetValueKey")
	if err := proc.Find(); err != nil {
		return err
	}
	name, err := windows.NewNTUnicodeString("Path")
	if err != nil {
		return err
	}
	result, _, _ := proc.Call(uintptr(key), uintptr(unsafe.Pointer(name)), 0, uintptr(kind),
		uintptr(unsafe.Pointer(unsafe.SliceData(data))), uintptr(len(data)))
	runtime.KeepAlive(name)
	runtime.KeepAlive(data)
	if status := windows.NTStatus(result); status != 0 {
		return windowsError(status)
	}
	return nil
}

func notifyUserPath() {
	const (
		hwndBroadcast   = 0xffff
		wmSettingChange = 0x001a
		abortIfHung     = 0x0002
		timeoutMS       = 100
	)
	proc := windows.NewLazySystemDLL("user32.dll").NewProc("SendMessageTimeoutW")
	if err := proc.Find(); err != nil {
		return
	}
	environment, err := windows.UTF16PtrFromString(environmentKey)
	if err != nil {
		return
	}
	proc.Call(hwndBroadcast, wmSettingChange, 0, uintptr(unsafe.Pointer(environment)), abortIfHung, timeoutMS, 0)
	runtime.KeepAlive(environment)
}
