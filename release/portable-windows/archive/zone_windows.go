package main

import (
	"crypto/sha256"
	"encoding/binary"
	"errors"
	"fmt"
	"io"
	"os"
	"unsafe"

	"golang.org/x/sys/windows"
)

const zoneStream = ":Zone.Identifier:$DATA"
const maxZone = 64 << 10

type zoneFact struct {
	Size   int
	SHA256 string
}

func zoneEvidence(data []byte) zoneFact {
	if len(data) == 0 {
		return zoneFact{}
	}
	return zoneFact{len(data), fmt.Sprintf("%x", sha256.Sum256(data))}
}

func (fact zoneFact) valid() bool {
	return fact == (zoneFact{}) || fact.Size > 0 && fact.Size <= maxZone && digestPattern.MatchString(fact.SHA256)
}

func zoneSize(handle windows.Handle, name string, directory, allowZone bool) (int, error) {
	// FILE_STREAM_INFO's offsets are relative to the current record and 8-byte aligned.
	var storage [256]uint64
	buffer := unsafe.Slice((*byte)(unsafe.Pointer(&storage[0])), int(unsafe.Sizeof(storage)))
	err := windows.GetFileInformationByHandleEx(handle, windows.FileStreamInfo, &buffer[0], uint32(len(buffer)))
	if directory && errors.Is(err, windows.ERROR_HANDLE_EOF) {
		return 0, nil
	}
	invalid := func() (int, error) {
		return 0, fmt.Errorf("cannot establish ordinary NTFS data streams for %q", name)
	}
	if err != nil {
		return invalid()
	}
	dataSeen, length := false, 0
	for {
		if len(buffer) < 24 {
			return invalid()
		}
		next := binary.LittleEndian.Uint32(buffer[:4])
		size := binary.LittleEndian.Uint32(buffer[4:8])
		if size%2 != 0 || size > uint32(len(buffer)-24) || next != 0 && (next < 24+size || next >= uint32(len(buffer)) || next%8 != 0) {
			return invalid()
		}
		chars := make([]uint16, size/2)
		for i := range chars {
			chars[i] = binary.LittleEndian.Uint16(buffer[24+2*i:])
			if chars[i] == 0 {
				return invalid()
			}
		}
		stream := windows.UTF16ToString(chars)
		switch {
		case directory && stream == "" && next == 0:
			return 0, nil
		case !directory && !dataSeen && (stream == "::$DATA" || stream == "" && next == 0):
			dataSeen = true
		case !directory && allowZone && length == 0 && stream == zoneStream:
			bytes := binary.LittleEndian.Uint64(buffer[8:16])
			if bytes == 0 || bytes > maxZone {
				return 0, fmt.Errorf("NTFS zone data stream length is outside 1–%d bytes: %q", maxZone, name)
			}
			length = int(bytes)
		default:
			return 0, fmt.Errorf("unowned NTFS data stream on %q", name)
		}
		if next == 0 {
			if !dataSeen {
				return invalid()
			}
			return length, nil
		}
		buffer = buffer[next:]
	}
}

// An ADS has its own sharing state. Bind the only supported stream name, and
// require the volume/file identity of the still-open unnamed stream before use.
func openZone(base windows.Handle, access, share, disposition uint32) (_ *os.File, err error) {
	var stored [32768]uint16
	count, err := windows.GetFinalPathNameByHandle(base, &stored[0], uint32(len(stored)), 0)
	if err != nil || count == 0 || count >= uint32(len(stored)) {
		return nil, fmt.Errorf("cannot establish the held NTFS file name for its zone stream")
	}
	name := windows.UTF16ToString(stored[:count]) + zoneStream
	pointer, err := windows.UTF16PtrFromString(name)
	if err != nil {
		return nil, err
	}
	handle, err := windows.CreateFile(pointer, access|windows.FILE_READ_ATTRIBUTES, share, nil,
		disposition, windows.FILE_FLAG_OPEN_REPARSE_POINT, 0)
	if err != nil {
		action := "read"
		if disposition == windows.CREATE_NEW {
			action = "create"
		}
		return nil, fmt.Errorf("%s the NTFS zone data stream: %w", action, err)
	}
	defer func() {
		if err != nil {
			windows.CloseHandle(handle)
		}
	}()
	baseKey, err := filesystemKey(base)
	if err != nil {
		return nil, err
	}
	info, err := fileInfo(handle)
	if err != nil {
		return nil, err
	}
	zoneKey := directoryKey{info.VolumeSerialNumber, info.FileIndexHigh, info.FileIndexLow}
	if zoneKey != baseKey || info.NumberOfLinks != 1 ||
		info.FileAttributes&(windows.FILE_ATTRIBUTE_DIRECTORY|windows.FILE_ATTRIBUTE_REPARSE_POINT) != 0 {
		return nil, fmt.Errorf("NTFS zone data stream is outside the held file")
	}
	return os.NewFile(uintptr(handle), name), nil
}

func readZone(handle windows.Handle, name string, share uint32) (data []byte, held *os.File, err error) {
	length, err := zoneSize(handle, name, false, true)
	if err != nil || length == 0 {
		return nil, nil, err
	}
	stream, err := openZone(handle, windows.GENERIC_READ, share, windows.OPEN_EXISTING)
	if err != nil {
		return nil, nil, err
	}
	data, err = io.ReadAll(io.LimitReader(stream, int64(length)+1))
	if err != nil || len(data) != length {
		return nil, nil, errors.Join(err, stream.Close(), fmt.Errorf("NTFS zone data stream length changed: %q", name))
	}
	return data, stream, nil
}

func verifyZone(handle windows.Handle, name string, expected zoneFact) error {
	if expected == (zoneFact{}) {
		return requireOrdinaryStreams(handle, name, false)
	}
	// An owned file may already be held with DELETE for staged publication or
	// removal. NTFS evaluates delete sharing across all streams of the file.
	data, held, err := readZone(handle, name, windows.FILE_SHARE_READ|windows.FILE_SHARE_DELETE)
	if err != nil {
		return err
	}
	if held != nil {
		if err := held.Close(); err != nil {
			return err
		}
	}
	if zoneEvidence(data) != expected {
		return fmt.Errorf("installed NTFS zone data stream changed: %q", name)
	}
	return nil
}

func writeZone(handle windows.Handle, data []byte) error {
	if len(data) == 0 {
		return nil
	}
	stream, err := openZone(handle, windows.GENERIC_WRITE, windows.FILE_SHARE_READ|windows.FILE_SHARE_DELETE, windows.CREATE_NEW)
	if err != nil {
		return err
	}
	return errors.Join(writeSynced(stream, data), stream.Close())
}
