// Package launcherargs checks that the bundled Windows Java launcher will receive
// a path unchanged by its conversion to the active ANSI code page.
package launcherargs

import (
	"errors"
	"fmt"
	"slices"
	"unsafe"

	"golang.org/x/sys/windows"
)

const UTF8CodePage uint32 = 65001

var wideCharToMultiByte = windows.NewLazySystemDLL("kernel32.dll").NewProc("WideCharToMultiByte")

// Refusal identifies an argument or path that Java's ANSI conversion would change.
func Refusal(codePage uint32) string {
	return fmt.Sprintf("the bundled Java runtime cannot represent a command-line path or argument in Windows ANSI code page %d. Use paths and arguments supported by that code page", codePage)
}

// Check validates the Java-bound paths and arguments without changing them.
func Check(values ...string) error {
	return checkCodePage(windows.GetACP(), values)
}

func checkCodePage(codePage uint32, values []string) error {
	for _, value := range values {
		same, err := roundTrip(codePage, value)
		if err != nil {
			return fmt.Errorf("could not check command-line encoding in Windows ANSI code page %d: %w", codePage, err)
		}
		if !same {
			return errors.New(Refusal(codePage))
		}
	}
	return nil
}

func roundTrip(codePage uint32, value string) (bool, error) {
	const (
		useDefaultChar = 0x0040
		errInvalidChar = 0x0080
		compositeCheck = 0x0200
		noBestFit      = 0x0400
	)
	wide, err := windows.UTF16FromString(value)
	if err != nil {
		return false, err
	}

	// Match the bundled Java command-line conversion for ANSI pages. The
	// Win32 conversion API requires the UTF-8-specific flags on that page.
	flags := uintptr(useDefaultChar | compositeCheck | noBestFit)
	if codePage == UTF8CodePage || codePage == 54936 { // GB18030 uses the same flag restriction.
		flags = errInvalidChar
	}
	size, _, err := wideCharToMultiByte.Call(uintptr(codePage), flags, uintptr(unsafe.Pointer(&wide[0])),
		uintptr(len(wide)), 0, 0, 0, 0)
	if size == 0 {
		return false, err
	}
	encoded := make([]byte, size)
	written, _, err := wideCharToMultiByte.Call(uintptr(codePage), flags, uintptr(unsafe.Pointer(&wide[0])),
		uintptr(len(wide)), uintptr(unsafe.Pointer(&encoded[0])), size, 0, 0)
	if written == 0 {
		return false, err
	}
	decoded := make([]uint16, written)
	count, err := windows.MultiByteToWideChar(codePage, 0, &encoded[0], int32(written), &decoded[0], int32(len(decoded)))
	if err != nil {
		return false, err
	}
	return slices.Equal(wide, decoded[:count]), nil
}
