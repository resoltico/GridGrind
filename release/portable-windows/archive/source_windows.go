package main

import (
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"golang.org/x/sys/windows"
)

func openArchiveSource(name string) (_ *os.File, err error) {
	volume := filepath.VolumeName(name)
	if !filepath.IsAbs(name) && (volume != "" || strings.HasPrefix(name, `\`) || strings.HasPrefix(name, "/")) {
		return nil, fmt.Errorf("archive requires a drive-letter path or an ordinary relative path")
	}
	absolute, err := filepath.Abs(name)
	if err != nil {
		return nil, err
	}
	volume = filepath.VolumeName(absolute)
	if len(volume) != 2 || volume[1] != ':' || len(absolute) <= 3 {
		return nil, fmt.Errorf("archive requires a local drive-letter file path")
	}
	for _, part := range strings.Split(absolute[3:], `\`) {
		if !filepath.IsLocal(part) || strings.ContainsAny(part, ":~") || strings.TrimRight(part, " .") != part {
			return nil, fmt.Errorf("unsupported NTFS archive path spelling: %q", part)
		}
	}
	drive, err := windows.UTF16PtrFromString(volume + `\`)
	if err != nil || windows.GetDriveType(drive) != windows.DRIVE_FIXED {
		return nil, fmt.Errorf("archive requires a fixed local NTFS drive")
	}
	// Use the checked drive-letter spelling literally, with no DOS device or stream alias.
	extended := `\\?\` + absolute
	path, err := windows.UTF16PtrFromString(extended)
	if err != nil {
		return nil, err
	}
	handle, err := windows.CreateFile(path, windows.GENERIC_READ, windows.FILE_SHARE_READ, nil,
		windows.OPEN_EXISTING, windows.FILE_FLAG_OPEN_REPARSE_POINT, 0)
	if err != nil {
		return nil, fmt.Errorf("open archive without following a reparse point: %w", err)
	}
	defer func() {
		if err != nil {
			windows.CloseHandle(handle)
		}
	}()
	if kind, err := windows.GetFileType(handle); err != nil || kind != windows.FILE_TYPE_DISK {
		return nil, fmt.Errorf("archive requires an ordinary disk file")
	}
	var filesystem [32]uint16
	if err := windows.GetVolumeInformationByHandle(handle, nil, 0, nil, nil, nil, &filesystem[0], uint32(len(filesystem))); err != nil ||
		windows.UTF16ToString(filesystem[:]) != "NTFS" {
		return nil, fmt.Errorf("archive requires a fixed local NTFS drive")
	}
	info, err := fileInfo(handle)
	if err != nil {
		return nil, err
	}
	if info.FileAttributes&(windows.FILE_ATTRIBUTE_DIRECTORY|windows.FILE_ATTRIBUTE_REPARSE_POINT) != 0 || info.NumberOfLinks != 1 {
		return nil, fmt.Errorf("archive requires an ordinary file without reparse points or hard-link aliases")
	}
	var stored [32768]uint16
	count, err := windows.GetFinalPathNameByHandle(handle, &stored[0], uint32(len(stored)), 0)
	if err != nil || count >= uint32(len(stored)) || windows.UTF16ToString(stored[:count]) != extended {
		return nil, fmt.Errorf("archive path differs from the held file's exact stored spelling")
	}
	return os.NewFile(uintptr(handle), absolute), nil
}

func readArchiveZone(file *os.File, marked bool) ([]byte, *os.File, error) {
	handle := windows.Handle(file.Fd())
	if marked {
		return readZone(handle, file.Name(), windows.FILE_SHARE_READ)
	}
	// The public installer keeps its gate until desktop launch preserves Windows policy.
	if err := requireOrdinaryStreams(handle, file.Name(), false); err != nil {
		return nil, nil, fmt.Errorf("cannot take an archive with named or unverified NTFS data streams before desktop policy qualification: %w", err)
	}
	return nil, nil, nil
}

func recheckArchiveZone(file *os.File, length int) error {
	size, err := zoneSize(windows.Handle(file.Fd()), file.Name(), false, length != 0)
	if err != nil || size != length {
		return fmt.Errorf("archive NTFS data streams changed before installation: %v", err)
	}
	return nil
}
