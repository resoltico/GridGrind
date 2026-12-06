package main

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"unsafe"

	"golang.org/x/sys/windows"
)

func discardStage(scratch, scratchID string, stage object) error {
	return inspectOrDiscardStage(scratch, scratchID, stage, false)
}

func verifyEmptyStage(scratch, scratchID string, stage object) error {
	return inspectOrDiscardStage(scratch, scratchID, stage, true)
}

func inspectOrDiscardStage(scratch, scratchID string, stage object, emptyOnly bool) error {
	ancestors, err := openDirectoryAncestry(scratch, false, true, nil)
	defer func() {
		for i := len(ancestors) - 1; i >= 0; i-- {
			windows.CloseHandle(ancestors[i])
		}
	}()
	if err != nil {
		return err
	}
	parent := ancestors[len(ancestors)-1]
	info, err := windowsFileInfo(parent)
	if err != nil {
		return err
	}
	if windowsIdentity(info) != scratchID {
		return refuseScratch(scratch)
	}
	handle, err := openStageChild(parent, stage.Path)
	if !emptyOnly && errors.Is(err, os.ErrNotExist) {
		return nil
	}
	path := filepath.Join(scratch, stage.Path)
	if err != nil {
		return &os.PathError{Op: "open recorded stage", Path: path, Err: err}
	}
	account, err := currentAccount()
	if err != nil {
		windows.CloseHandle(handle)
		return err
	}
	if err := discardStageObject(handle, account, info.VolumeSerialNumber, path, stage.ID, emptyOnly); err != nil {
		return fmt.Errorf("check incomplete stage %q: %w", path, err)
	}
	return nil
}

func openStageChild(parent windows.Handle, name string) (windows.Handle, error) {
	if !filepath.IsLocal(name) || strings.ContainsAny(name, `/:\`) || strings.TrimRight(name, " .") != name {
		return 0, fmt.Errorf("ambiguous stage entry name %q", name)
	}
	component, err := windows.NewNTUnicodeString(name)
	if err != nil {
		return 0, err
	}
	attributes := windows.OBJECT_ATTRIBUTES{RootDirectory: parent, ObjectName: component}
	attributes.Length = uint32(unsafe.Sizeof(attributes))
	var handle windows.Handle
	err = windows.NtCreateFile(&handle, windows.SYNCHRONIZE|windows.READ_CONTROL|windows.FILE_READ_ATTRIBUTES|windows.FILE_READ_DATA|windows.DELETE,
		&attributes, &windows.IO_STATUS_BLOCK{}, nil, windows.FILE_ATTRIBUTE_NORMAL, noDeleteShare,
		windows.FILE_OPEN, windows.FILE_OPEN_REPARSE_POINT|windows.FILE_SYNCHRONOUS_IO_NONALERT, 0, 0)
	return handle, windowsError(err)
}

func discardStageObject(handle windows.Handle, account *windows.SID, volume uint32, path, recorded string, emptyOnly bool) (err error) {
	file := os.NewFile(uintptr(handle), path)
	defer func() { err = errors.Join(err, file.Close()) }()
	// Reparse points are refused by windowsFileInfo before any traversal.
	info, err := windowsFileInfo(handle)
	if err != nil {
		return &os.PathError{Op: "inspect stage entry", Path: path, Err: err}
	}
	directory := info.FileAttributes&windows.FILE_ATTRIBUTE_DIRECTORY != 0
	if info.VolumeSerialNumber != volume {
		return fmt.Errorf("stage entry %q crosses a volume boundary", path)
	}
	if emptyOnly && !directory || recorded != "" && (!directory || windowsIdentity(info) != recorded) {
		return refuseScratch(path)
	}
	if err := inspectRemovalStreams(handle, path, directory); err != nil {
		return err
	}
	if directory {
		// Elevated tokens can give new directories to Administrators by
		// default. Scratch itself is required to belong to the account.
		if err := checkWindowsDirectoryAuthority(handle, path, account, true, false); err != nil {
			return err
		}
		names, err := file.Readdirnames(-1)
		if err != nil {
			return err
		}
		if emptyOnly {
			if len(names) != 0 {
				return refuseScratch(path)
			}
			return nil
		}
		for _, name := range names {
			childPath := filepath.Join(path, name)
			child, err := openStageChild(handle, name)
			if err != nil {
				return &os.PathError{Op: "open stage entry", Path: childPath, Err: err}
			}
			if err := discardStageObject(child, account, volume, childPath, "", false); err != nil {
				return err
			}
		}
	}
	disposition := byte(1)
	return windowsError(windows.NtSetInformationFile(handle, &windows.IO_STATUS_BLOCK{}, &disposition, 1, windows.FileDispositionInformation))
}
