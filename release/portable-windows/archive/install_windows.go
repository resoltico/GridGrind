package main

import (
	"archive/zip"
	"crypto/rand"
	"crypto/sha256"
	"encoding/binary"
	"errors"
	"fmt"
	"io"
	"os"
	"path"
	"path/filepath"
	"strings"
	"unsafe"

	"golang.org/x/sys/windows"
	"gridgrind/windows-archive/internal/installlayout"
)

const directoryAccess = windows.FILE_GENERIC_READ | windows.FILE_GENERIC_WRITE
const shareWithoutDelete = windows.FILE_SHARE_READ | windows.FILE_SHARE_WRITE

func newFrozenArchive() (*os.File, error) {
	name := filepath.Join(os.TempDir(), "gridgrind-archive-"+rand.Text())
	pointer, err := windows.UTF16PtrFromString(name)
	if err != nil {
		return nil, err
	}
	handle, err := windows.CreateFile(pointer, windows.GENERIC_READ|windows.GENERIC_WRITE|windows.DELETE,
		0, nil, windows.CREATE_NEW, windows.FILE_ATTRIBUTE_TEMPORARY|windows.FILE_FLAG_DELETE_ON_CLOSE, 0)
	if err != nil {
		return nil, err
	}
	return os.NewFile(uintptr(handle), name), nil
}

func diskDirectory(handle windows.Handle, name string) error {
	var info windows.ByHandleFileInformation
	if err := windows.GetFileInformationByHandle(handle, &info); err != nil {
		return err
	}
	if info.FileAttributes&windows.FILE_ATTRIBUTE_DIRECTORY == 0 || info.FileAttributes&windows.FILE_ATTRIBUTE_REPARSE_POINT != 0 {
		return fmt.Errorf("expected an ordinary directory at %q", name)
	}
	var caseInfo [4]byte
	if err := windows.GetFileInformationByHandleEx(handle, windows.FileCaseSensitiveInfo, &caseInfo[0], uint32(len(caseInfo))); err != nil {
		return err
	}
	if binary.LittleEndian.Uint32(caseInfo[:]) != 0 {
		return fmt.Errorf("case-sensitive directory is outside this installation path: %q", name)
	}
	return nil
}

func openRelative(parent windows.Handle, name string, access, disposition, options uint32, security *windows.SECURITY_DESCRIPTOR) (windows.Handle, error) {
	return openShared(parent, name, access, shareWithoutDelete, disposition, options, security)
}

func openShared(parent windows.Handle, name string, access, share, disposition, options uint32, security *windows.SECURITY_DESCRIPTOR) (windows.Handle, error) {
	component, err := windows.NewNTUnicodeString(name)
	if err != nil {
		return 0, err
	}
	attributes := windows.OBJECT_ATTRIBUTES{RootDirectory: parent, ObjectName: component, SecurityDescriptor: security}
	attributes.Length = uint32(unsafe.Sizeof(attributes))
	var result windows.Handle
	err = windows.NtCreateFile(&result, access|windows.FILE_READ_ATTRIBUTES|windows.SYNCHRONIZE, &attributes,
		&windows.IO_STATUS_BLOCK{}, nil, windows.FILE_ATTRIBUTE_NORMAL, share, disposition,
		options|windows.FILE_OPEN_REPARSE_POINT|windows.FILE_SYNCHRONOUS_IO_NONALERT, 0, 0)
	if err != nil {
		return 0, fmt.Errorf("open %q: %w", name, err)
	}
	return result, nil
}

func requirePrivate(handle windows.Handle, account *windows.SID) error {
	security, err := windows.GetSecurityInfo(handle, windows.SE_FILE_OBJECT,
		windows.OWNER_SECURITY_INFORMATION|windows.DACL_SECURITY_INFORMATION)
	if err != nil {
		return err
	}
	owner, _, err := security.Owner()
	if err != nil || owner == nil || !owner.Equals(account) {
		return fmt.Errorf("the installation parent must be owned by the current account")
	}
	dacl, _, err := security.DACL()
	if err != nil || dacl == nil {
		return fmt.Errorf("the installation parent must have an explicit private DACL")
	}
	for index := uint32(0); index < uint32(dacl.AceCount); index++ {
		var ace *windows.ACCESS_ALLOWED_ACE
		if err := windows.GetAce(dacl, index, &ace); err != nil {
			return err
		}
		if ace.Header.AceType != windows.ACCESS_ALLOWED_ACE_TYPE {
			return fmt.Errorf("the installation parent DACL contains an unsupported entry")
		}
		sid := (*windows.SID)(unsafe.Pointer(&ace.SidStart))
		if !sid.Equals(account) && !sid.IsWellKnown(windows.WinLocalSystemSid) && !sid.IsWellKnown(windows.WinBuiltinAdministratorsSid) {
			return fmt.Errorf("the installation parent grants access to an unqualified principal")
		}
	}
	return nil
}

func holdInstallParent(directory string) (handles []windows.Handle, err error) {
	volume := filepath.VolumeName(directory)
	if len(volume) != 2 || !filepath.IsAbs(directory) || filepath.Clean(directory) != directory || len(directory) <= 3 {
		return nil, fmt.Errorf("expected an absolute, canonical directory on a drive-letter path")
	}
	drive, err := windows.UTF16PtrFromString(volume + "\\")
	if err != nil || windows.GetDriveType(drive) != windows.DRIVE_FIXED {
		return nil, fmt.Errorf("installation requires a local fixed drive")
	}
	root, err := windows.CreateFile(drive, windows.FILE_GENERIC_READ, shareWithoutDelete, nil,
		windows.OPEN_EXISTING, windows.FILE_FLAG_BACKUP_SEMANTICS|windows.FILE_FLAG_OPEN_REPARSE_POINT, 0)
	if err != nil {
		return nil, err
	}
	opened := []windows.Handle{root}
	defer func() {
		if err != nil {
			closeHandles(opened)
		}
	}()
	var fsName [32]uint16
	if err := windows.GetVolumeInformationByHandle(root, nil, 0, nil, nil, nil, &fsName[0], uint32(len(fsName))); err != nil ||
		windows.UTF16ToString(fsName[:]) != "NTFS" {
		return nil, fmt.Errorf("installation requires a local NTFS volume")
	}
	parts := strings.Split(directory[3:], "\\")
	for index, part := range parts {
		if strings.ContainsAny(part, "/:~") || strings.TrimRight(part, " .") != part {
			return nil, fmt.Errorf("unsafe Windows directory spelling: %q", part)
		}
		access := uint32(windows.FILE_GENERIC_READ)
		if index == len(parts)-1 {
			access = directoryAccess
		}
		child, err := openRelative(opened[len(opened)-1], part, access, windows.FILE_OPEN, windows.FILE_DIRECTORY_FILE, nil)
		if err != nil {
			return nil, err
		}
		opened = append(opened, child)
		if err := diskDirectory(child, part); err != nil {
			return nil, err
		}
		var stored [32768]uint16
		count, err := windows.GetFinalPathNameByHandle(child, &stored[0], uint32(len(stored)), 0)
		if err != nil || count >= uint32(len(stored)) || filepath.Base(windows.UTF16ToString(stored[:])) != part {
			return nil, fmt.Errorf("directory spelling differs from its stored name: %q", part)
		}
	}
	return opened, nil
}

func closeHandles(handles []windows.Handle) {
	for index := len(handles) - 1; index >= 0; index-- {
		windows.CloseHandle(handles[index])
	}
}

type renameInformation struct {
	replace  byte
	parent   windows.Handle
	length   uint32
	filename [256]uint16
}

func publish(stage, destination windows.Handle, name string, replace bool) error {
	chars, err := windows.UTF16FromString(name)
	if err != nil || len(chars) > 256 {
		return fmt.Errorf("invalid installation name %q", name)
	}
	info := renameInformation{parent: destination, length: uint32(2 * (len(chars) - 1))}
	if replace {
		info.replace = 1
	}
	copy(info.filename[:], chars)
	return windows.NtSetInformationFile(stage, &windows.IO_STATUS_BLOCK{}, (*byte)(unsafe.Pointer(&info)),
		uint32(unsafe.Sizeof(info)), windows.FileRenameInformation)
}

type stagedEntry struct {
	handle windows.Handle
	file   *os.File
}

func closeStage(entries []stagedEntry, remove bool) error {
	var result error
	for index := len(entries) - 1; index >= 0; index-- {
		entry := entries[index]
		if remove {
			deleteEntry := byte(1)
			result = errors.Join(result, windows.NtSetInformationFile(entry.handle, &windows.IO_STATUS_BLOCK{},
				&deleteEntry, 1, windows.FileDispositionInformation))
		}
		if entry.file != nil {
			result = errors.Join(result, entry.file.Close())
		} else {
			result = errors.Join(result, windows.CloseHandle(entry.handle))
		}
	}
	return result
}

func reopenStage(stage windows.Handle, archive *zip.Reader) ([]stagedEntry, error) {
	entries := []stagedEntry{{handle: stage}}
	directories := map[string]windows.Handle{strings.TrimSuffix(archive.File[0].Name, "/"): stage}
	for _, item := range archive.File[1:] {
		entry := strings.TrimSuffix(item.Name, "/")
		kind := uint32(windows.FILE_NON_DIRECTORY_FILE)
		if item.Mode().IsDir() {
			kind = windows.FILE_DIRECTORY_FILE
		}
		handle, err := openRelative(directories[path.Dir(entry)], path.Base(entry), windows.FILE_GENERIC_READ|windows.DELETE,
			windows.FILE_OPEN, kind, nil)
		if err != nil {
			return entries, err
		}
		entries = append(entries, stagedEntry{handle: handle})
		if item.Mode().IsDir() {
			if err := diskDirectory(handle, entry); err != nil {
				return entries, err
			}
			directories[entry] = handle
		}
	}
	return entries, nil
}

func stageGeneration(parent, destination windows.Handle, acl *windows.SECURITY_DESCRIPTOR, pins identity, archive *zip.Reader, zone []byte) (err error) {
	stageName := ".gridgrind-stage-" + rand.Text()
	stage, err := openRelative(parent, stageName, directoryAccess|windows.DELETE, windows.FILE_CREATE, windows.FILE_DIRECTORY_FILE, acl)
	if err != nil {
		return err
	}
	entries := []stagedEntry{{handle: stage}}
	removeStage := true
	defer func() {
		if cleanup := closeStage(entries, removeStage); cleanup != nil {
			err = errors.Join(err, fmt.Errorf("closing installation stage %q: %w", stageName, cleanup))
		}
	}()
	name := installlayout.Generation(pins.Version)
	receipt := generationReceipt{Package: pins, Zone: zoneEvidence(zone)}
	directories := map[string]windows.Handle{name: stage}
	for _, item := range archive.File[1:] {
		entry := strings.TrimSuffix(item.Name, "/")
		relative := strings.TrimPrefix(entry, name+"/")
		if strings.EqualFold(relative, installlayout.Receipt) {
			return fmt.Errorf("package member uses the reserved installation receipt name")
		}
		if item.Mode().IsDir() {
			handle, err := openRelative(directories[path.Dir(entry)], path.Base(entry), directoryAccess|windows.DELETE,
				windows.FILE_CREATE, windows.FILE_DIRECTORY_FILE, nil)
			if err != nil {
				return err
			}
			entries = append(entries, stagedEntry{handle: handle})
			directories[entry] = handle
			key, err := filesystemKey(handle)
			if err != nil {
				return err
			}
			receipt.Entries = append(receipt.Entries, ownedEntry{Name: relative, Directory: true, Key: key})
			continue
		}
		handle, err := openRelative(directories[path.Dir(entry)], path.Base(entry), windows.FILE_GENERIC_WRITE|windows.DELETE,
			windows.FILE_CREATE, windows.FILE_NON_DIRECTORY_FILE, nil)
		if err != nil {
			return err
		}
		file := os.NewFile(uintptr(handle), entry)
		entries = append(entries, stagedEntry{handle: handle, file: file})
		input, err := item.Open()
		if err != nil {
			return err
		}
		hash := sha256.New()
		size, copyErr := io.Copy(io.MultiWriter(file, hash), input)
		if err := errors.Join(copyErr, input.Close()); err != nil {
			return err
		}
		if err := file.Sync(); err != nil {
			return err
		}
		// Every transported regular file inherits the archive's origin. Generated
		// control records and directories are never archive members' data streams.
		if len(zone) != 0 {
			if err := writeZone(handle, zone); err != nil {
				return err
			}
			if err := verifyZone(handle, entry, receipt.Zone); err != nil {
				return err
			}
		}
		key, err := filesystemKey(handle)
		if err != nil {
			return err
		}
		receipt.Entries = append(receipt.Entries, ownedEntry{Name: relative, Size: size, SHA256: fmt.Sprintf("%x", hash.Sum(nil)), Key: key})
	}
	receiptBytes, err := encodeRecord(receipt)
	if err != nil {
		return err
	}
	meta, err := newOwnedFile(stage, installlayout.Receipt)
	if err != nil {
		return err
	}
	entries = append(entries, meta)
	if err := writeSynced(meta.file, receiptBytes); err != nil {
		return err
	}
	// Close descendants before the directory rename. The stage handle keeps the
	// directory pinned, and its private DACL protects closed entries from other users.
	closeErr := closeStage(entries[1:], false)
	entries = entries[:1]
	removeStage = false
	if closeErr != nil {
		return fmt.Errorf("installation stage %q remains after a close failure: %w", stageName, closeErr)
	}
	if err := publish(stage, destination, name, false); err != nil {
		if errors.Is(err, windows.STATUS_OBJECT_NAME_COLLISION) {
			var inspectErr error
			entries, inspectErr = reopenStage(stage, archive)
			if inspectErr == nil {
				var handle windows.Handle
				handle, inspectErr = openRelative(stage, installlayout.Receipt, windows.DELETE,
					windows.FILE_OPEN, windows.FILE_NON_DIRECTORY_FILE, nil)
				if inspectErr == nil {
					entries = append(entries, stagedEntry{handle: handle})
				}
			}
			removeStage = inspectErr == nil
			if inspectErr != nil {
				return fmt.Errorf("installation stage %q remains after a name collision: %w", stageName, errors.Join(err, inspectErr))
			}
			return fmt.Errorf("installation already exists at %q: %w", name, err)
		}
		return fmt.Errorf("publishing %q from stage %q without replacement: %w", name, stageName, err)
	}
	return nil
}
