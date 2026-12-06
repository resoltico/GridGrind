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
	if length < 2 || length%2 != 0 || length > maxUTF16Bytes {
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
	value := windows.UTF16ToString(units)
	roundTrip, err := windows.UTF16FromString(value)
	if err != nil || !utf8.ValidString(value) || !slices.Equal(roundTrip, units) {
		return registryPath{}, errors.New("the Windows user PATH has invalid registry data")
	}
	return registryPath{Exists: true, Kind: kind, Value: value}, nil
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
	if next.Exists {
		encoded, err := windows.UTF16FromString(next.Value)
		if err != nil || !utf8.ValidString(next.Value) || len(encoded) > maxPathUTF16 {
			return errors.New("the Windows user PATH cannot be represented in the registry")
		}
	}
	current, err := readRegistryPath(key)
	if err != nil {
		return err
	}
	if current != previous {
		return errors.New("the Windows user PATH changed before it could be updated")
	}
	switch {
	case !next.Exists:
		if previous.Exists {
			return key.DeleteValue("Path")
		}
		return nil
	case next.Kind == registry.SZ:
		return key.SetStringValue("Path", next.Value)
	case next.Kind == registry.EXPAND_SZ:
		return key.SetExpandStringValue("Path", next.Value)
	default:
		return fmt.Errorf("the Windows user PATH uses unsupported registry type %d", next.Kind)
	}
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
