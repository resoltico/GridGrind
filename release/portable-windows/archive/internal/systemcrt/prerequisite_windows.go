package systemcrt

import (
	"debug/pe"
	"encoding/binary"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"
	"unsafe"

	"golang.org/x/sys/windows"
)

const arm64x = 0xa64e

func checkSystem(required string) error {
	directory, err := windows.GetSystemDirectory()
	if err != nil {
		return fmt.Errorf("cannot locate the Windows system directory: %w", err)
	}
	var process, native uint16
	if err := windows.IsWow64Process2(windows.CurrentProcess(), &process, &native); err != nil {
		return fmt.Errorf("cannot determine native Windows architecture: %w", err)
	}
	if process != pe.IMAGE_FILE_MACHINE_UNKNOWN {
		return fmt.Errorf("use the GridGrind package for your native Windows architecture")
	}
	if err := checkDirectory(directory, native, required); err != nil {
		return fmt.Errorf("GridGrind requires the native Microsoft Visual C++ v14 Redistributable %s or newer. Install it separately from Microsoft or ask your administrator. %w", required, err)
	}
	return nil
}

func checkDirectory(directory string, native uint16, required string) error {
	floor, err := parseVersion(required)
	if err != nil {
		return err
	}
	names := []string{"msvcp140.dll", "vcruntime140.dll", "ucrtbase.dll"}
	switch native {
	case pe.IMAGE_FILE_MACHINE_AMD64:
		names = append(names, "vcruntime140_1.dll")
	case pe.IMAGE_FILE_MACHINE_ARM64:
	default:
		return fmt.Errorf("unsupported native Windows architecture: %#x", native)
	}
	for _, name := range names {
		path := filepath.Join(directory, name)
		if err := checkMachine(path, native); err != nil {
			return err
		}
		if name == "ucrtbase.dll" {
			continue // Windows services the Universal CRT independently of VC v14.
		}
		version, err := fileVersion(path)
		if err != nil {
			return fmt.Errorf("cannot read the system %s file version: %w", name, err)
		}
		if version>>48 != 14 || version < floor {
			return fmt.Errorf("system %s is %d.%d.%d.%d", name, uint16(version>>48), uint16(version>>32), uint16(version>>16), uint16(version))
		}
	}
	return nil
}

func checkMachine(path string, native uint16) error {
	name := filepath.Base(path)
	pointer, err := windows.UTF16PtrFromString(path)
	if err != nil {
		return err
	}
	handle, err := windows.CreateFile(pointer, windows.GENERIC_READ, windows.FILE_SHARE_READ,
		nil, windows.OPEN_EXISTING, windows.FILE_FLAG_OPEN_REPARSE_POINT, 0)
	if err != nil {
		return fmt.Errorf("cannot open system %s: %w", name, err)
	}
	file := os.NewFile(uintptr(handle), path)
	defer file.Close()
	var info windows.ByHandleFileInformation
	if err := windows.GetFileInformationByHandle(handle, &info); err != nil {
		return err
	}
	if info.FileAttributes&(windows.FILE_ATTRIBUTE_DIRECTORY|windows.FILE_ATTRIBUTE_REPARSE_POINT) != 0 {
		return fmt.Errorf("system %s is not an ordinary file", name)
	}
	var dos [64]byte
	if _, err := file.ReadAt(dos[:], 0); err != nil || string(dos[:2]) != "MZ" {
		return fmt.Errorf("invalid DOS header in system %s", name)
	}
	offset := binary.LittleEndian.Uint32(dos[60:])
	var header [24]byte
	if _, err := file.ReadAt(header[:], int64(offset)); err != nil || offset < uint32(len(dos)) || string(header[:4]) != "PE\x00\x00" {
		return fmt.Errorf("invalid PE header in system %s", name)
	}
	machine := binary.LittleEndian.Uint16(header[4:])
	if machine != native && !(native == pe.IMAGE_FILE_MACHINE_ARM64 && machine == arm64x) {
		return fmt.Errorf("system %s has the wrong machine type", name)
	}
	if binary.LittleEndian.Uint16(header[22:])&pe.IMAGE_FILE_DLL == 0 {
		return fmt.Errorf("system %s is not a DLL", name)
	}
	return nil
}

func parseVersion(value string) (uint64, error) {
	parts := strings.Split(value, ".")
	if (len(parts) != 3 && len(parts) != 4) || parts[0] != "14" {
		return 0, fmt.Errorf("invalid packaged Microsoft v14 toolset version %q", value)
	}
	var version uint64
	for index, part := range parts {
		number, err := strconv.ParseUint(part, 10, 16)
		if err != nil {
			return 0, fmt.Errorf("invalid packaged Microsoft v14 toolset version %q", value)
		}
		version |= number << (uint(3-index) * 16)
	}
	return version, nil
}

func fileVersion(path string) (uint64, error) {
	var zero windows.Handle
	size, err := windows.GetFileVersionInfoSize(path, &zero)
	if err != nil {
		return 0, err
	}
	if size == 0 || size > 1<<20 {
		return 0, fmt.Errorf("invalid version resource size")
	}
	buffer := make([]byte, size)
	if err := windows.GetFileVersionInfo(path, 0, size, unsafe.Pointer(&buffer[0])); err != nil {
		return 0, err
	}
	var fixed *windows.VS_FIXEDFILEINFO
	var length uint32
	if err := windows.VerQueryValue(unsafe.Pointer(&buffer[0]), `\`, unsafe.Pointer(&fixed), &length); err != nil {
		return 0, err
	}
	if fixed == nil || uintptr(length) < unsafe.Sizeof(*fixed) || fixed.Signature != 0xfeef04bd {
		return 0, fmt.Errorf("invalid fixed file version")
	}
	version := uint64(fixed.FileVersionMS)<<32 | uint64(fixed.FileVersionLS)
	runtime.KeepAlive(buffer)
	return version, nil
}
