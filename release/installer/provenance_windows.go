package main

import (
	"bytes"
	"encoding/binary"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"
	"unsafe"

	"golang.org/x/sys/windows"
)

const (
	zoneStream = ":Zone.Identifier:$DATA"
	maxZone    = 64 << 10
)

func openArchiveSource(name string) (*os.File, error) {
	absolute, err := filepath.Abs(name)
	if err != nil {
		return nil, err
	}
	volume := filepath.VolumeName(absolute)
	if len(absolute) <= len(volume)+1 || strings.HasPrefix(volume, `\\.\`) || strings.HasPrefix(volume, `\\?\`) {
		return nil, fmt.Errorf("use an ordinary archive filename at %q", name)
	}
	for part := range strings.SplitSeq(absolute[len(volume)+1:], `\`) {
		if !filepath.IsLocal(part) || strings.Contains(part, ":") {
			return nil, fmt.Errorf("use an ordinary archive filename at %q", name)
		}
	}
	handle, err := openWindowsObject(absolute, windows.GENERIC_READ, windows.FILE_SHARE_READ)
	if err != nil {
		return nil, err
	}
	info, err := windowsFileInfo(handle)
	kind, kindErr := windows.GetFileType(handle)
	if err != nil || kindErr != nil || kind != windows.FILE_TYPE_DISK || info.FileAttributes&windows.FILE_ATTRIBUTE_DIRECTORY != 0 {
		windows.CloseHandle(handle)
		return nil, fmt.Errorf("use an ordinary archive file at %q", name)
	}
	return os.NewFile(uintptr(handle), absolute), nil
}

func readArchiveMark(source *os.File) ([]byte, error) {
	var capabilities uint32
	handle := windows.Handle(source.Fd())
	if err := windows.GetVolumeInformationByHandle(handle, nil, 0, nil, nil, &capabilities, nil, 0); err != nil {
		return nil, err
	}
	if capabilities&windows.FILE_NAMED_STREAMS == 0 {
		return nil, nil
	}
	return readMark(handle, windows.FILE_SHARE_READ)
}

func readMark(base windows.Handle, share uint32) ([]byte, error) {
	stream, err := openMark(base, windows.GENERIC_READ, share, windows.OPEN_EXISTING)
	if errors.Is(err, os.ErrNotExist) {
		return nil, nil
	}
	if err != nil {
		return nil, err
	}
	data, err := io.ReadAll(io.LimitReader(stream, maxZone+1))
	if err = errors.Join(err, stream.Close()); err != nil {
		return nil, err
	}
	if len(data) == 0 || len(data) > maxZone {
		return nil, fmt.Errorf("the archive or executable Windows zone has an invalid length at %q", stream.Name())
	}
	return data, nil
}

func applyArchiveMark(name string, mark []byte) error {
	if len(mark) == 0 {
		return nil
	}
	if len(mark) > maxZone {
		return errors.New("the Windows archive zone exceeds the allowed length")
	}
	handle, err := openWindowsObject(name, windows.FILE_READ_ATTRIBUTES, noDeleteShare|windows.FILE_SHARE_DELETE)
	if err != nil {
		return err
	}
	defer windows.CloseHandle(handle)
	existing, err := readMark(handle, windows.FILE_SHARE_READ|windows.FILE_SHARE_DELETE)
	if err != nil {
		return err
	}
	if bytes.Equal(existing, mark) {
		return nil
	}
	if len(existing) != 0 {
		return fmt.Errorf("the existing Windows zone differs at %q", name)
	}
	stream, err := openMark(handle, windows.GENERIC_WRITE, windows.FILE_SHARE_READ|windows.FILE_SHARE_DELETE, windows.CREATE_NEW)
	if err != nil {
		return err
	}
	_, err = stream.Write(mark)
	err = errors.Join(err, stream.Close())
	if err != nil {
		// This invocation created this stream exclusively. Keep the original file
		// open while removing the failed new stream.
		path, pathErr := windows.UTF16PtrFromString(stream.Name())
		if pathErr == nil {
			pathErr = windows.DeleteFile(path)
		}
		return errors.Join(err, pathErr)
	}
	return nil
}

func openMark(base windows.Handle, access, share, disposition uint32) (*os.File, error) {
	info, err := windowsFileInfo(base)
	if err != nil {
		return nil, err
	}
	if info.FileAttributes&windows.FILE_ATTRIBUTE_DIRECTORY != 0 {
		return nil, errors.New("a Windows zone requires an ordinary file")
	}
	path, err := finalWindowsPath(base)
	if err != nil {
		return nil, err
	}
	name := path + zoneStream
	pointer, err := windows.UTF16PtrFromString(name)
	if err != nil {
		return nil, err
	}
	handle, err := windows.CreateFile(pointer, access|windows.FILE_READ_ATTRIBUTES, share, nil, disposition,
		windows.FILE_FLAG_OPEN_REPARSE_POINT, 0)
	if err != nil {
		return nil, &os.PathError{Op: "open Windows zone", Path: name, Err: err}
	}
	marked, err := windowsFileInfo(handle)
	if err != nil || windowsIdentity(marked) != windowsIdentity(info) {
		windows.CloseHandle(handle)
		return nil, fmt.Errorf("the Windows zone is outside its held file at %q", path)
	}
	return os.NewFile(uintptr(handle), name), nil
}

func inspectRemovalStreams(handle windows.Handle, name string, directory bool) error {
	// FILE_STREAM_INFO uses eight-byte aligned offsets relative to each record.
	var storage [256]uint64
	raw := unsafe.Slice((*byte)(unsafe.Pointer(&storage[0])), int(unsafe.Sizeof(storage)))
	if err := windows.GetFileInformationByHandleEx(handle, windows.FileStreamInfo, &raw[0], uint32(len(raw))); err != nil {
		if errors.Is(err, windows.ERROR_HANDLE_EOF) {
			return nil
		}
		return fmt.Errorf("could not verify the Windows data streams at %q: %w", name, err)
	}
	for buffer := raw; ; {
		if len(buffer) < 24 {
			break
		}
		next := binary.LittleEndian.Uint32(buffer[:4])
		size := binary.LittleEndian.Uint32(buffer[4:8])
		if size%2 != 0 || size > uint32(len(buffer)-24) ||
			next != 0 && (next < 24+size || next >= uint32(len(buffer)) || next%8 != 0) {
			break
		}
		stream := make([]uint16, size/2)
		for index := range stream {
			stream[index] = binary.LittleEndian.Uint16(buffer[24+2*index:])
		}
		switch value := windows.UTF16ToString(stream); {
		case value == "::$DATA", value == "" && next == 0:
		case !directory && strings.EqualFold(value, zoneStream):
		default:
			return fmt.Errorf("the installation has an unowned Windows data stream at %q", name)
		}
		if next == 0 {
			return nil
		}
		buffer = buffer[next:]
	}
	return fmt.Errorf("the Windows data stream information is invalid at %q", name)
}
